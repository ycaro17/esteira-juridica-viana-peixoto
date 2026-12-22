# -*- coding: utf-8 -*-
"""
gravador_receitas.py
Gravador Visual, Cadastro Direto e Executor Dinâmico de Receitas por Tribunal.
Inclui:
- Varredura de todos os IDs posteriores ao Word (Projudi e Eproc)
- Tratamento de processo não encontrado na tabela de resultados (replicado do PJe)
- Suporte a encerramento sem mais movimentações ("Não há mais para onde ir")
"""

import base64
import io
import json
import os
import re
import shutil
import subprocess
import time
import uuid
import zipfile
from datetime import datetime

try:
    import pypdf
except ImportError:
    pypdf = None

from filtro_movimentacoes import movimentacao_no_corte, parse_data_movimentacao
import eproc
import esaj
import projudi
import pje
import captcha_compartilhado as _modulo_captcha

# Pasta dedicada para PDFs baixados durante a execução
PASTA_PDFS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "PDFs")

ARQUIVO_RECEITAS = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "receitas_tribunais.json",
)

MSGS_NAO_ENCONTRADO_RECEITA = (
    "não encontrad",
    "nao encontrad",
    "não foi encontrado",
    "nao foi encontrado",
    "nenhum registro",
    "nenhum processo",
    "nenhum resultado",
    "não há processos",
    "nada encontrado",
    "não existem informações",
    "não foram encontrados",
)

RECEITAS_INICIAIS = {
}


# =============================================================================
# PERSISTÊNCIA DAS RECEITAS (JSON)
# =============================================================================
def carregar_receitas() -> dict:
    dados = {}
    if os.path.exists(ARQUIVO_RECEITAS):
        try:
            with open(ARQUIVO_RECEITAS, "r", encoding="utf-8") as f:
                lido = json.load(f)
                if isinstance(lido, dict):
                    dados = lido
        except Exception:
            dados = {}

    alterou = False
    receitas_padrao = {**projudi.RECEITAS_INICIAIS_PROJUDI, **RECEITAS_INICIAIS, **eproc.RECEITAS_INICIAIS_EPROC}
    for k, v in receitas_padrao.items():
        if k not in dados:
            dados[k] = v
            alterou = True
    if alterou:
        salvar_receitas(dados)
    return dados


def salvar_receitas(dados: dict) -> None:
    with open(ARQUIVO_RECEITAS, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def gerar_chave_receita(sistema: str, uf: str, grau: str = "1") -> str:
    sis = str(sistema or "").strip().upper()
    uf_up = str(uf or "").strip().upper() or "*"
    g = "2" if str(grau or "1").strip() == "2" else "1"
    return f"{sis}_{uf_up}_{g}"


def obter_registro_receita(sistema: str, uf: str, grau: str = "1") -> dict:
    dados = carregar_receitas()
    chave_exata = gerar_chave_receita(sistema, uf, grau)
    item = dados.get(chave_exata)
    if item is None:
        chave_coringa = gerar_chave_receita(sistema, "*", grau)
        item = dados.get(chave_coringa)

    if isinstance(item, dict):
        return item
    if isinstance(item, list):
        return {
            "sistema": str(sistema).upper(),
            "uf": str(uf).upper(),
            "grau": str(grau),
            "incompleta": False,
            "sem_mais_movimentacao": False,
            "tipo_ref_word": "ID",
            "passos": item,
        }
    return {}


def obter_receita_tribunal(sistema: str, uf: str, grau: str = "1") -> list:
    reg = obter_registro_receita(sistema, uf, grau)
    return reg.get("passos") or []


def salvar_receita_tribunal(
    sistema: str,
    uf: str,
    grau: str,
    passos: list,
    incompleta: bool = False,
    tipo_ref_word: str = "ID",
    sem_mais_movimentacao: bool = False,
) -> str:
    dados = carregar_receitas()
    chave = gerar_chave_receita(sistema, uf, grau)
    dados[chave] = {
        "sistema": str(sistema).upper(),
        "uf": str(uf).upper(),
        "grau": str(grau),
        "incompleta": bool(incompleta),
        "sem_mais_movimentacao": bool(sem_mais_movimentacao),
        "tipo_ref_word": str(tipo_ref_word or "ID").upper(),
        "atualizado_em": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "passos": passos,
    }
    salvar_receitas(dados)
    return chave


def _descrever_passo(passo: dict) -> str:
    acao = str(passo.get("acao") or "CLICAR").upper()
    if acao == "SEM_MAIS_MOVIMENTACAO":
        return "SEM_MAIS_MOVIMENTACAO (Encerrar sem mais passos)"
    desc = (passo.get("descricao") or "").strip()
    fb = passo.get("fallback") or {}
    rotulo = desc or fb.get("texto") or fb.get("aria_label") or fb.get("id") or fb.get("name") or ""
    rotulo = re.sub(r"\s+", " ", str(rotulo)).strip()
    if rotulo:
        return f"{acao} ({rotulo[:45]})"
    xp = (passo.get("xpath") or "").strip()
    if xp:
        partes_xp = [p for p in xp.split("/") if p]
        final_xp = "/".join(partes_xp[-3:]) if partes_xp else xp
        return f"{acao} [.../{final_xp}]"
    return acao


# =============================================================================
# RESOLUÇÃO DE FRAMES E ELEMENTOS (XPATH ABSOLUTO + FALLBACK)
# =============================================================================
def _obter_caminho_frame(page, target_frame) -> list:
    if target_frame == page.main_frame:
        return []
    caminho = []
    atual = target_frame
    while atual and atual != page.main_frame:
        pai = atual.parent_frame
        if not pai:
            break
        filhos = list(pai.child_frames)
        try:
            idx = filhos.index(atual)
        except ValueError:
            idx = 0
        caminho.insert(0, idx)
        atual = pai
    return caminho


def _resolver_frame_por_caminho(page, caminho_frame: list):
    atual = page.main_frame
    for idx in (caminho_frame or []):
        filhos = list(atual.child_frames)
        if 0 <= idx < len(filhos):
            atual = filhos[idx]
        else:
            return None
    return atual


def _localizar_elemento_passo(page, passo: dict):
    xpath = (passo.get("xpath") or "").strip()
    caminho_frame = passo.get("frame_path") or []
    fallback = passo.get("fallback") or {}

    frames_candidatos = []
    fr_especifico = _resolver_frame_por_caminho(page, caminho_frame)
    if fr_especifico is not None:
        frames_candidatos.append(fr_especifico)
    for fr in [page.main_frame] + list(page.frames):
        if fr not in frames_candidatos:
            frames_candidatos.append(fr)

    if xpath:
        xp_fmt = xpath if xpath.startswith("xpath=") else f"xpath={xpath}"
        for fr in frames_candidatos:
            try:
                loc = fr.locator(xp_fmt).first
                if loc.count() > 0 and loc.is_visible():
                    return loc
            except Exception:
                continue

    seletores_fb = []
    if fallback.get("id"):
        seletores_fb.append(f"#{fallback['id']}")
    if fallback.get("name"):
        seletores_fb.append(f"[name='{fallback['name']}']")
    if fallback.get("aria_label"):
        seletores_fb.append(f"[aria-label='{fallback['aria_label']}']")
    if fallback.get("texto") and len(fallback["texto"]) <= 45:
        tag = fallback.get("tag") or "*"
        txt_esc = fallback["texto"].replace("'", "\\'")
        seletores_fb.append(f"{tag}:has-text('{txt_esc}')")

    for fr in frames_candidatos:
        for sel in seletores_fb:
            try:
                loc = fr.locator(sel).locator("visible=true").first
                if loc.count() > 0:
                    return loc
            except Exception:
                continue

    return None


# =============================================================================
# GRAVADOR VISUAL INJETADO NO EDGE
# =============================================================================
_JS_INJETAR_GRAVADOR = r"""
(cfg) => {
    if (window.__roboGravadorInstalado) return;
    window.__roboGravadorInstalado = true;

    const isTop = (window === window.top);

    function getAbsoluteXPath(el) {
        if (!el || el.nodeType !== 1) return '';
        if (el === document.body) return '/html/body';
        if (el === document.documentElement) return '/html';
        let ix = 0;
        const siblings = el.parentNode ? el.parentNode.childNodes : [];
        for (let i = 0; i < siblings.length; i++) {
            const sib = siblings[i];
            if (sib === el) {
                const parentPath = getAbsoluteXPath(el.parentNode);
                return parentPath + '/' + el.tagName.toLowerCase() + '[' + (ix + 1) + ']';
            }
            if (sib.nodeType === 1 && sib.tagName === el.tagName) {
                ix++;
            }
        }
        return '';
    }

    function getFallbackInfo(el) {
        return {
            tag: (el.tagName || '').toLowerCase(),
            id: el.id || '',
            name: el.getAttribute('name') || '',
            aria_label: el.getAttribute('aria-label') || '',
            texto: (el.innerText || el.value || '').replace(/\s+/g, ' ').trim().slice(0, 50)
        };
    }

    let ultimoDestaque = null;
    document.addEventListener('mouseover', (e) => {
        const el = e.target;
        if (!el || el.closest('#__robo_gravador_barra')) return;
        if (ultimoDestaque && ultimoDestaque !== el) {
            ultimoDestaque.style.outline = ultimoDestaque.__origOutline || '';
        }
        el.__origOutline = el.style.outline;
        el.style.outline = '2px solid #ff2a2a';
        ultimoDestaque = el;
    }, true);

    document.addEventListener('mouseout', (e) => {
        const el = e.target;
        if (el && !el.closest('#__robo_gravador_barra')) {
            el.style.outline = el.__origOutline || '';
        }
    }, true);

    document.addEventListener('click', async (e) => {
        const el = e.target;
        if (!el || el.closest('#__robo_gravador_barra')) return;

        let modoAtual = 'AUTO';
        try {
            modoAtual = await window.__pyGetModoGravacao();
        } catch (_) {}

        let acao = modoAtual;
        if (modoAtual === 'AUTO') {
            const tag = (el.tagName || '').toLowerCase();
            const tipo = (el.getAttribute('type') || '').toLowerCase();
            if ((tag === 'input' && !['submit', 'button', 'checkbox', 'radio', 'image'].includes(tipo)) || tag === 'textarea') {
                acao = 'PREENCHER_COMPLETO';
            } else {
                acao = 'CLICAR';
            }
        }

        const payload = {
            acao: acao,
            xpath: getAbsoluteXPath(el),
            fallback: getFallbackInfo(el)
        };

        try {
            await window.__pyRegistrarPasso(payload);
        } catch (_) {}
    }, true);

    if (isTop) {
        const barra = document.createElement('div');
        barra.id = '__robo_gravador_barra';
        barra.style.cssText = [
            'position:fixed', 'top:0', 'left:0', 'right:0', 'z-index:2147483647',
            'background:#111827', 'color:#f9fafb', 'padding:8px 14px',
            'font-family:Segoe UI,Arial,sans-serif', 'font-size:13px',
            'display:flex', 'align-items:center', 'gap:8px', 'flex-wrap:wrap',
            'box-shadow:0 3px 12px rgba(0,0,0,0.45)', 'border-bottom:2px solid #ef4444'
        ].join(';');

        barra.innerHTML = `
            <span style="background:#ef4444;color:#fff;font-weight:700;padding:2px 8px;border-radius:4px;">
                GRAVANDO: ${cfg.chave}
            </span>
            <span>Tipo do próximo clique:</span>
            <select id="__robo_sel_acao" style="padding:4px 8px;border-radius:4px;border:1px solid #374151;background:#1f2937;color:#fff;">
                <option value="AUTO">Automático (Clicar ou Preencher CNJ)</option>
                <option value="CLICAR">Clicar (Menu / Aba / Botão)</option>
                <option value="HOVER">Passar o Mouse (Hover Menu)</option>
                <option value="PREENCHER_COMPLETO">Colar Processo Completo (CNJ)</option>
                <option value="PREENCHER_PJE_6">Preencher PJe (6 campos)</option>
                <option value="PREENCHER_ESAJ_2">Preencher e-SAJ (13 dígitos + Foro)</option>
                <option value="CAPTURAR_ID">Capturar ID (clique no número do ID)</option>
                <option value="CAPTURAR_FLS">Capturar fls. (clique no nº de folhas)</option>
                <option value="CLICAR_EXPANDIR">Clicar no Sinal de + (Expandir)</option>
                <option value="ABRIR_PDF_NOVA_ABA">Link do PDF (abre em nova aba p/ Word)</option>
            </select>
            <button id="__robo_btn_2fa" style="padding:4px 8px;border-radius:4px;border:none;background:#d97706;color:#fff;cursor:pointer;font-weight:600;">
                + 2FA/Captcha
            </button>
            <button id="__robo_btn_sem_mov" style="padding:4px 8px;border-radius:4px;border:none;background:#7c3aed;color:#fff;cursor:pointer;font-weight:600;">
                Não há mais p/ onde ir
            </button>
            <button id="__robo_btn_nao_encontrado" style="padding:4px 8px;border-radius:4px;border:none;background:#b91c1c;color:#fff;cursor:pointer;font-weight:600;">
                Processo não encontrado
            </button>
            <button id="__robo_btn_desfazer" style="padding:4px 8px;border-radius:4px;border:none;background:#4b5563;color:#fff;cursor:pointer;">
                Desfazer
            </button>
            <span id="__robo_contador" style="margin-left:auto;color:#93c5fd;font-weight:600;">
                Passos: ${cfg.qtdInicial || 0}
            </span>
            <button id="__robo_btn_salvar" style="padding:5px 12px;border-radius:4px;border:none;background:#10b981;color:#fff;cursor:pointer;font-weight:700;">
                Salvar Receita e Continuar
            </button>
        `;
        document.body.appendChild(barra);
        document.body.style.marginTop = '48px';

        const sel = document.getElementById('__robo_sel_acao');
        sel.addEventListener('change', () => window.__pySetModoGravacao(sel.value));
        document.getElementById('__robo_btn_2fa').addEventListener('click', () => window.__pyAdicionarPausa2FA());
        document.getElementById('__robo_btn_sem_mov').addEventListener('click', () => window.__pyEncerrarSemMaisMovimentacao());
        document.getElementById('__robo_btn_nao_encontrado').addEventListener('click', () => window.__pyMarcarProcessoNaoEncontrado());
        document.getElementById('__robo_btn_desfazer').addEventListener('click', () => window.__pyDesfazerPasso());
        document.getElementById('__robo_btn_salvar').addEventListener('click', () => window.__pyConcluirGravacao());
    }
}
"""


def gravar_receita_interativa(
    page,
    sistema: str,
    uf: str,
    grau: str = "1",
    passos_iniciais: list = None,
    stop_event=None,
    finalizar_event=None,
    status_gravacao_cb=None,
) -> list:
    chave = gerar_chave_receita(sistema, uf, grau)
    estado = {
        "modo": "AUTO",
        "passos": list(passos_iniciais or []),
        "concluido": False,
        "sem_mais_mov": False,
        "processo_nao_encontrado": False,
    }

    def _atualizar_contador_ui():
        qtd = len(estado["passos"])
        try:
            page.evaluate(
                f"() => {{ const el = document.getElementById('__robo_contador'); if (el) el.innerText = 'Passos: {qtd}'; }}"
            )
        except Exception:
            pass
        if status_gravacao_cb is not None:
            ultimo_desc = _descrever_passo(estado["passos"][-1]) if estado["passos"] else "aguardando cliques"
            try:
                status_gravacao_cb(True, chave, qtd, f"{chave}: {qtd} passo(s) — último: {ultimo_desc}")
            except Exception:
                pass

    _atualizar_contador_ui()

    def _py_get_modo(source):
        return estado["modo"]

    def _py_set_modo(source, novo_modo):
        estado["modo"] = str(novo_modo or "AUTO")

    def _py_registrar_passo(source, payload):
        frame_atual = source.get("frame") if isinstance(source, dict) else page.main_frame
        caminho_fr = _obter_caminho_frame(page, frame_atual)
        passo = {
            "acao": payload.get("acao", "CLICAR"),
            "descricao": "",
            "xpath": payload.get("xpath", ""),
            "frame_path": caminho_fr,
            "fallback": payload.get("fallback", {}),
        }
        estado["passos"].append(passo)
        qtd = len(estado["passos"])
        print(f"  [GRAVADOR {chave}] Passo #{qtd} (total: {qtd}) -> {_descrever_passo(passo)} | XPath: {passo['xpath']}")
        estado["modo"] = "AUTO"
        try:
            page.evaluate("() => { const s = document.getElementById('__robo_sel_acao'); if (s) s.value = 'AUTO'; }")
        except Exception:
            pass
        _atualizar_contador_ui()

    def _py_adicionar_pausa_2fa(source):
        passo = {"acao": "PAUSA_2FA", "descricao": "Pausa 2FA/Captcha", "xpath": "", "frame_path": [], "fallback": {}}
        estado["passos"].append(passo)
        qtd = len(estado["passos"])
        print(f"  [GRAVADOR {chave}] Passo #{qtd} (total: {qtd}) -> PAUSA_2FA/Captcha.")
        _atualizar_contador_ui()

    def _py_encerrar_sem_mais_mov(source):
        passo = {
            "acao": "SEM_MAIS_MOVIMENTACAO",
            "descricao": "Não há mais para onde ir / Sem movimentação",
            "xpath": "",
            "frame_path": [],
            "fallback": {},
        }
        estado["passos"].append(passo)
        estado["sem_mais_mov"] = True
        estado["concluido"] = True
        print(f"  [GRAVADOR {chave}] Marcado como SEM_MAIS_MOVIMENTACAO.")
        _atualizar_contador_ui()

    def _py_marcar_processo_nao_encontrado(source):
        estado["processo_nao_encontrado"] = True
        estado["concluido"] = True
        print(f"  [GRAVADOR {chave}] Processo marcado como não encontrado; receita não será salva.")

    def _py_desfazer_passo(source):
        if estado["passos"]:
            removido = estado["passos"].pop()
            qtd = len(estado["passos"])
            print(f"  [GRAVADOR {chave}] Removido '{_descrever_passo(removido)}'. Total atual: {qtd} passo(s).")
            _atualizar_contador_ui()

    def _py_concluir_gravacao(source):
        estado["concluido"] = True

    try:
        page.expose_binding("__pyGetModoGravacao", _py_get_modo)
        page.expose_binding("__pySetModoGravacao", _py_set_modo)
        page.expose_binding("__pyRegistrarPasso", _py_registrar_passo)
        page.expose_binding("__pyAdicionarPausa2FA", _py_adicionar_pausa_2fa)
        page.expose_binding("__pyEncerrarSemMaisMovimentacao", _py_encerrar_sem_mais_mov)
        page.expose_binding("__pyMarcarProcessoNaoEncontrado", _py_marcar_processo_nao_encontrado)
        page.expose_binding("__pyDesfazerPasso", _py_desfazer_passo)
        page.expose_binding("__pyConcluirGravacao", _py_concluir_gravacao)
    except Exception:
        pass

    print(
        f"\n  [GRAVADOR VISUAL] Sistema: {sistema.upper()} | UF: {uf.upper()} | {grau}º Grau ({chave}).\n"
        f"  Execute os cliques no Edge e clique em 'Salvar Receita e Continuar' (ou 'Não há mais p/ onde ir')."
    )
    try:
        page.bring_to_front()
    except Exception:
        pass

    while not estado["concluido"]:
        if stop_event is not None and stop_event.is_set():
            if status_gravacao_cb is not None:
                try:
                    status_gravacao_cb(False, chave, len(estado["passos"]), "")
                except Exception:
                    pass
            return []
        if finalizar_event is not None and finalizar_event.is_set():
            finalizar_event.clear()
            estado["concluido"] = True
            break
        for fr in [page.main_frame] + list(page.frames):
            try:
                fr.evaluate(_JS_INJETAR_GRAVADOR, {"chave": chave, "qtdInicial": len(estado["passos"])})
            except Exception:
                continue
        _atualizar_contador_ui()
        time.sleep(0.5)

    try:
        page.evaluate("() => { const b = document.getElementById('__robo_gravador_barra'); if (b) b.remove(); document.body.style.marginTop = ''; }")
    except Exception:
        pass

    if estado["processo_nao_encontrado"]:
        if status_gravacao_cb is not None:
            try:
                status_gravacao_cb(False, chave, 0, "")
            except Exception:
                pass
        return [{"acao": "PROCESSO_NAO_ENCONTRADO"}]

    qtd_final = len(estado["passos"])
    if qtd_final > 0:
        tem_fls = any(p.get("acao") == "CAPTURAR_FLS" for p in estado["passos"])
        tipo_ref = "FLS" if tem_fls else "ID"
        salvar_receita_tribunal(
            sistema,
            uf,
            grau,
            estado["passos"],
            incompleta=False,
            tipo_ref_word=tipo_ref,
            sem_mais_movimentacao=estado["sem_mais_mov"],
        )
        print(f"  [GRAVADOR VISUAL] Receita '{chave}' salva com {qtd_final} passo(s) (Referência Word: {tipo_ref}):")
        for idx_p, p_item in enumerate(estado["passos"], 1):
            print(f"    {idx_p}. {_descrever_passo(p_item)}")
    else:
        print(f"  [GRAVADOR VISUAL] Nenhum passo gravado para '{chave}'.")

    if status_gravacao_cb is not None:
        try:
            status_gravacao_cb(False, chave, qtd_final, "")
        except Exception:
            pass

    return estado["passos"]


# =============================================================================
# LEITURA DE PDF EM NOVA ABA / JANELA PARA O WORD (GERAL E POR FOLHA)
# =============================================================================
def _ler_clipboard_windows() -> str:
    try:
        res = subprocess.run(
            ["powershell", "-NoProfile", "-Command", "Get-Clipboard"],
            capture_output=True,
            text=True,
            timeout=4,
            encoding="utf-8",
            errors="ignore",
        )
        return (res.stdout or "").strip()
    except Exception:
        return ""


def _baixar_bytes_pdf_sessao(pagina_origem, context, url_pdf: str) -> bytes:
    if not url_pdf or not url_pdf.startswith("http") or "chrome-extension://" in url_pdf:
        return b""

    if pagina_origem and not pagina_origem.is_closed():
        try:
            res_fetch = pagina_origem.evaluate(
                """async (u) => {
                    const ctrl = new AbortController();
                    const timer = setTimeout(() => ctrl.abort(), 15000);
                    try {
                        const r = await fetch(u, { credentials: 'include', signal: ctrl.signal });
                        const ct = r.headers.get('content-type') || '';
                        if (!r.ok) return { ok: false, status: r.status, ct, b64: '', preview: '' };
                        const buf = await r.arrayBuffer();
                        const bytes = new Uint8Array(buf);
                        if (bytes.length < 5) return { ok: true, status: r.status, ct, b64: '', preview: 'vazio' };
                        let bin = '';
                        const chunk = 0x8000;
                        for (let i = 0; i < bytes.length; i += chunk) {
                            bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
                        }
                        const txtPrev = new TextDecoder('utf-8', { fatal: false }).decode(bytes.slice(0, 180));
                        return { ok: true, status: r.status, ct, b64: btoa(bin), preview: txtPrev };
                    } catch (e) {
                        return { ok: false, status: 0, ct: '', b64: '', preview: String(e) };
                    }
                }""",
                url_pdf,
            )
            if isinstance(res_fetch, dict):
                b64 = res_fetch.get("b64") or ""
                if b64:
                    raw = base64.b64decode(b64)
                    if b"%PDF" in raw[:2048]:
                        return raw
                prev = re.sub(r"\s+", " ", str(res_fetch.get("preview") or ""))[:140]
                print(
                    f"  [PDF FETCH SESSAO] status={res_fetch.get('status')} | "
                    f"ct={res_fetch.get('ct')!r} | sem %PDF | preview={prev!r}"
                )
        except Exception as e_fetch:
            print(f"  [PDF FETCH SESSAO ERRO] {e_fetch}")

    try:
        resp = context.request.get(url_pdf, timeout=8000)
        raw = resp.body() if resp.ok else b""
        ct_req = resp.headers.get("content-type", "")
        if raw and b"%PDF" in raw[:2048]:
            return raw
        prev_req = re.sub(r"\s+", " ", raw[:180].decode("utf-8", errors="ignore")) if raw else ""
        print(
            f"  [PDF REQUEST.GET] status={resp.status} | ct={ct_req!r} | "
            f"bytes={len(raw)} | preview={prev_req[:140]!r}"
        )
    except Exception as e_req:
        print(f"  [PDF REQUEST.GET ERRO] {e_req}")

    return b""


def _resumir_texto_pdf_para_word(texto_bruto: str, limite: int = 360, sistema: str = "") -> str:
    if not texto_bruto:
        return ""
    txt_limpo_check = str(texto_bruto or "").strip()
    if limite >= 300 and len(txt_limpo_check) >= 40:
        try:
            import integracao_google as _ia_g
            if _ia_g.ia_disponivel():
                resumo_ia = _ia_g.resumir_texto_juridico_ia(
                    txt_limpo_check,
                    tipo_doc=str(sistema or "").strip(),
                )
                if resumo_ia:
                    print(f"  [RESUMO GEMINI {sistema or 'PDF'}] -> {resumo_ia[:140]!r}")
                    return resumo_ia
        except Exception as _e_ia:
            try:
                import integracao_google as _ia_g
                _ia_g.confirmar_fallback_sem_api(f"resumo PDF ({sistema or 'PDF'})", _e_ia)
            except Exception as _e_abort:
                if type(_e_abort).__name__ == "ErroApiGeminiAbortar":
                    raise

    texto = re.split(
        r"(?:Assinado eletronicamente por|Documento assinado eletronicamente|Este documento foi assinado|Este documento est[áa] assinado|Confer[êe]ncia de documento)",
        str(texto_bruto),
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]

    texto = re.sub(r"Documento assinado digitalmente\s*-\s*TJ[A-Z]{2}.*", " ", texto, flags=re.IGNORECASE)
    texto = re.sub(r"Valida[çc][ãa]o deste em\s*https?://\S+", " ", texto, flags=re.IGNORECASE)
    texto = re.sub(
        r"(?:Este documento [ée] c[óo]pia do original[^\n.]*[.\n]?|"
        r"Para conferir o original,?\s*acesse o site[^\n.]*[.\n]?|"
        r"N[ãa]o foi poss[íi]vel verificar algumas assinaturas[^\n.]*[.\n]?|"
        r"Exibir assinaturas[^\n.]*[.\n]?|"
        r"Assinatura v[áa]lida[^\n]*|Protocolado em[^\n]*|"
        r"Assinado digitalmente por[^\n]*|ICP-Brasil[^\n]*|"
        r"C[óo]digo de verifica[çc][ãa]o[^\n]*)",
        " ",
        texto,
        flags=re.IGNORECASE,
    )

    tipo_ato = ""
    m_tipo = re.search(
        r"\b(DECIS[ÃA]O(?:\s+INTERLOCUT[ÓO]RIA)?|SENTEN[ÇC]A|DESPACHO|CERTID[ÃA]O|AC[ÓO]RD[ÃA]O)\b",
        texto,
        re.IGNORECASE,
    )
    if m_tipo:
        tipo_ato = m_tipo.group(1).strip().capitalize()
        pos_titulo = texto[m_tipo.end():].strip()
        if len(pos_titulo) > 40:
            texto = pos_titulo

    prefixo_projudi = r"PROJUDI\s*-|" if str(sistema or "").strip().upper() == "PROJUDI" else ""
    linhas_limpas = []
    for raw_l in texto.splitlines():
        l = re.sub(r"\s+", " ", raw_l).strip()
        if len(l) <= 2:
            continue
        if re.search(
            rf"^({prefixo_projudi}PODER JUDICI[ÁA]RIO|TRIBUNAL DE JUSTI[ÇC]A|COMARCA DE|"
            r"\d+[ªºa]\s*VARA|CEP[:\s]|Fone[:\s]|Telefone[:\s]|E-?mail[:\s]|"
            r"Processo\s*n[\.\º°:]?|Classe\s+processual[:\s]|Assunto\s+principal[:\s]|"
            r"Autor\(s\)[:\s]|R[ée]u\(s\)[:\s]|Exequente[:\s]|Executad[oa][:\s]|"
            r"P[áa]gina\s+\d+|fls\.\s*[\d\.]+|Vistos\.?$)",
            l,
            re.IGNORECASE,
        ):
            continue
        linhas_limpas.append(l)

    limpo = re.sub(r"\s+", " ", " ".join(linhas_limpas)).strip()
    if not limpo:
        limpo = re.sub(r"\s+", " ", texto).strip()

    trecho_inicial = limpo[:210].strip()
    marcadores = list(re.finditer(
        r"\b(ANTE O EXPOSTO|DIANTE DO EXPOSTO|ISSO POSTO|DECIDO|JULGO|DEFIRO|INDEFIRO|INDEFERIDA|ACOLHO|ACOLHIDOS|HOMOLOGO|DETERMINO|INTIME-SE)\b",
        limpo,
        re.IGNORECASE,
    ))
    if marcadores:
        pos_disp = marcadores[-1].start()
        if pos_disp > 160:
            resumo = f"{trecho_inicial}... {limpo[pos_disp:pos_disp + 220].strip()}"
        else:
            resumo = limpo[marcadores[0].start():].strip()[:limite]
    else:
        resumo = limpo[:limite]

    if tipo_ato and not resumo.lower().startswith(tipo_ato.lower()):
        resumo = f"{tipo_ato}: {resumo}"

    resumo_final = resumo[:limite].strip()
    if resumo_final:
        sis_tag = str(sistema or "RECEITA").upper()
        print(f"  [RESUMO AUDITORIA {sis_tag}] ({len(str(texto_bruto))} chars) -> {resumo_final[:140]!r}")
    return resumo_final


def _extrair_pdfs_zip_evento_eproc(
    caminho_zip: str,
    id_evento: str,
    data_evento: str = "",
    sistema: str = "EPROC",
    pasta_download_pdf: str = None,
) -> list:
    if pypdf is None:
        raise RuntimeError("A biblioteca pypdf não está disponível para analisar os documentos do ZIP.")

    pasta_pdf = pasta_download_pdf or PASTA_PDFS
    os.makedirs(pasta_pdf, exist_ok=True)
    resultado = []

    with zipfile.ZipFile(caminho_zip) as arquivo_zip:
        membros_pdf = [
            membro for membro in arquivo_zip.infolist()
            if not membro.is_dir() and membro.filename.lower().endswith(".pdf")
        ]
        if not membros_pdf:
            raise ValueError("O ZIP do evento não contém arquivos PDF.")

        for indice, membro in enumerate(membros_pdf, start=1):
            conteudo_pdf = arquivo_zip.read(membro)
            if b"%PDF" not in conteudo_pdf[:2048]:
                raise ValueError(f"O arquivo {membro.filename!r} não contém um PDF válido.")

            nome_original = os.path.basename(membro.filename.replace("\\", "/"))
            nome_seguro = re.sub(r"[^A-Za-z0-9._-]", "_", nome_original) or f"documento_{indice}.pdf"
            nome_saida = f"EPROC_evento_{id_evento}_{uuid.uuid4().hex[:8]}_{indice}_{nome_seguro}"
            caminho_pdf = os.path.join(pasta_pdf, nome_saida)
            with open(caminho_pdf, "wb") as arquivo_pdf:
                arquivo_pdf.write(conteudo_pdf)

            print(f"  [EPROC ZIP ID {id_evento}] Analisando PDF {nome_original}...")
            leitor = pypdf.PdfReader(io.BytesIO(conteudo_pdf))
            textos_paginas = [
                (pagina.extract_text() or "").strip()
                for pagina in leitor.pages[:15]
            ]
            texto_bruto = "\n".join(textos_paginas).strip()
            if not texto_bruto:
                raise ValueError(f"O PDF {nome_original!r} não contém texto extraível.")

            resumo = _resumir_texto_pdf_para_word(texto_bruto, sistema=sistema)
            if not resumo:
                raise ValueError(f"Não foi possível gerar resumo para o PDF {nome_original!r}.")

            match_data = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", texto_bruto)
            resultado.append({
                "id_mov": str(id_evento),
                "data": match_data.group(1) if match_data else data_evento,
                "ref_doc": nome_original,
                "caminho_pdf": caminho_pdf,
                "texto_resumo": resumo,
                "paginas_resumo": [],
            })
            print(f"  [EPROC ZIP ID {id_evento}] PDF salvo e analisado: {caminho_pdf}")

    return resultado


def _conferir_titulo_aba_eproc(titulo: str, id_evento) -> tuple:
    """
    Confere tolerante o título da aba do documento HTML do Eproc.

    Esperado: "<evento> - <documento>" (ex.: "52 - CERTMIGRA1").
    Retorna: (status, nome_documento)
      status: "ok" | "divergente_numero" | "formato_divergente" | "sem_titulo"
    """
    texto_titulo = " ".join(str(titulo or "").split()).strip()
    if not texto_titulo:
        return "sem_titulo", ""
    try:
        id_num = int(re.sub(r"\D", "", str(id_evento or "")) or 0)
    except Exception:
        id_num = 0

    # Variação observada no TJSP: "Evento 159 - AR1" (prefixo "Evento " antes do número).
    match_prefixo = re.match(r"^Evento\s+(\d+)\s*[-–—:]\s*(.*)$", texto_titulo, flags=re.IGNORECASE)
    if match_prefixo:
        numero_titulo = int(match_prefixo.group(1))
        nome_doc = match_prefixo.group(2).strip()
        return ("ok" if id_num and numero_titulo == id_num else "divergente_numero"), nome_doc

    match_ini = re.match(r"^(\d+)\s*[-–—:]\s*(.*)$", texto_titulo)
    if match_ini:
        numero_titulo = int(match_ini.group(1))
        nome_doc = match_ini.group(2).strip()
        return ("ok" if id_num and numero_titulo == id_num else "divergente_numero"), nome_doc

    match_fim = re.search(r"\s[-–—:]\s*(\d+)\s*$", texto_titulo)
    if match_fim:
        numero_titulo = int(match_fim.group(1))
        nome_doc = texto_titulo[:match_fim.start()].strip()
        return ("ok" if id_num and numero_titulo == id_num else "divergente_numero"), nome_doc

    match_espaco = re.match(r"^(\d+)\s+(.+)$", texto_titulo)
    if match_espaco and id_num and int(match_espaco.group(1)) == id_num:
        return "ok", match_espaco.group(2).strip()

    return "formato_divergente", texto_titulo


def _salvar_bytes_pdf_evento_eproc(
    pdf_bytes: bytes,
    id_evento: str,
    nome_ref: str = "",
    pasta_download_pdf: str = None,
) -> str:
    pasta_pdf = pasta_download_pdf or PASTA_PDFS
    os.makedirs(pasta_pdf, exist_ok=True)
    nome_base = os.path.basename(re.sub(r"\\", "/", str(nome_ref or ""))) if nome_ref else ""
    nome_base = re.sub(r"\.pdf$", "", nome_base, flags=re.IGNORECASE)
    slug = re.sub(r"[^A-Za-z0-9._-]", "_", nome_base).strip("._-")[:48] or "documento"
    caminho_pdf = os.path.join(
        pasta_pdf,
        f"EPROC_evento_{id_evento}_{slug}_{int(time.time() * 1000)}.pdf",
    )
    with open(caminho_pdf, "wb") as arquivo_pdf:
        arquivo_pdf.write(pdf_bytes)
    return caminho_pdf


def _extrair_pdf_bytes_evento_eproc(
    pdf_bytes: bytes,
    id_evento: str,
    data_evento: str = "",
    sistema: str = "EPROC",
    pasta_download_pdf: str = None,
    nome_ref: str = "",
) -> list:
    """Salva um PDF solto de evento Eproc (seta de download) e extrai o resumo."""
    if pypdf is None:
        raise RuntimeError("A biblioteca pypdf não está disponível para analisar o PDF do evento Eproc.")
    if not pdf_bytes or b"%PDF" not in pdf_bytes[:2048]:
        raise ValueError("O arquivo baixado do evento Eproc não é um PDF válido.")

    caminho_pdf = _salvar_bytes_pdf_evento_eproc(
        pdf_bytes, id_evento=str(id_evento), nome_ref=nome_ref, pasta_download_pdf=pasta_download_pdf
    )
    leitor = pypdf.PdfReader(io.BytesIO(pdf_bytes))
    textos_paginas = [(pagina.extract_text() or "").strip() for pagina in leitor.pages[:15]]
    texto_bruto = "\n".join(textos_paginas).strip()
    if not texto_bruto:
        raise ValueError("O PDF baixado do evento Eproc não contém texto extraível.")
    resumo = _resumir_texto_pdf_para_word(texto_bruto, sistema=sistema)
    if not resumo:
        raise ValueError("Não foi possível gerar resumo para o PDF baixado do evento Eproc.")
    match_data = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", texto_bruto)
    return [{
        "id_mov": str(id_evento),
        "data": match_data.group(1) if match_data else data_evento,
        "ref_doc": nome_ref or f"ID({id_evento})",
        "caminho_pdf": caminho_pdf,
        "texto_resumo": resumo,
        "paginas_resumo": [],
    }]


def _gerar_pdf_pagina_print_cdp(pagina, xpath_botao_imprimir: str = None) -> tuple:
    """
    Gera o PDF da página HTML aberta via CDP Page.printToPDF (sem o diálogo de impressão).
    Tentativa 2: anula window.print, clica o botão da impressora (preparo da página) e repete.
    Retorna: (pdf_bytes, erro)
    """
    erros = []

    def _cdp_send(sessao_cdp, metodo_cdp, params_cdp, timeout_ms):
        # CDPSession.send aceita timeout nas versões atuais; sem ele um
        # printToPDF pendurado (ex.: prévia de impressão aberta) trava a esteira.
        try:
            return sessao_cdp.send(metodo_cdp, params_cdp, timeout=timeout_ms)
        except TypeError:
            return sessao_cdp.send(metodo_cdp, params_cdp)

    def _tentar_print_to_pdf() -> bytes:
        sessao = pagina.context.new_cdp_session(pagina)
        try:
            try:
                _cdp_send(sessao, "Emulation.setEmulatedMedia", {"media": "print"}, 10000)
            except Exception:
                pass
            resultado = _cdp_send(
                sessao,
                "Page.printToPDF",
                {
                    "printBackground": True,
                    "displayHeaderFooter": True,
                    "headerTemplate": (
                        '<div style="font-size:9px;font-family:Arial,sans-serif;width:100%;">'
                        '<span class="title"></span></div>'
                    ),
                    "footerTemplate": (
                        '<div style="font-size:9px;font-family:Arial,sans-serif;width:100%;text-align:right;">'
                        '<span class="pageNumber"></span>/<span class="totalPages"></span></div>'
                    ),
                    "preferCSSPageSize": False,
                    "paperWidth": 8.27,
                    "paperHeight": 11.69,
                    "marginTop": 0.4,
                    "marginBottom": 0.4,
                    "marginLeft": 0.4,
                    "marginRight": 0.4,
                    "scale": 1,
                },
                60000,
            )
            dados_b64 = resultado.get("data") if isinstance(resultado, dict) else None
            return base64.b64decode(dados_b64) if dados_b64 else b""
        finally:
            try:
                sessao.detach()
            except Exception:
                pass

    try:
        pagina.evaluate("async () => { try { if (document.fonts && document.fonts.ready) { await document.fonts.ready; } } catch (e) {} }")
    except Exception:
        pass

    try:
        corpo = _tentar_print_to_pdf()
        if corpo and b"%PDF" in corpo[:2048]:
            return corpo, ""
        erros.append("Page.printToPDF direto retornou vazio/sem PDF")
    except Exception as erro_direto:
        erros.append(f"Page.printToPDF direto falhou: {erro_direto}")

    # Tentativa 2: o botão da impressora pode apenas preparar a página e chamar window.print().
    try:
        pagina.evaluate("() => { window.print = function () {}; }")
    except Exception as erro_override:
        erros.append(f"Falha ao anular window.print: {erro_override}")

    candidatos_imprimir = []
    for cand in (xpath_botao_imprimir, "/html/body/button", "/html/body/button/i"):
        cand = str(cand or "").strip()
        if cand and cand not in candidatos_imprimir:
            candidatos_imprimir.append(cand)
    clicou_imprimir = False
    for xpath_imp in candidatos_imprimir:
        try:
            botao_imp = pagina.locator(f"xpath={xpath_imp}").first
            if botao_imp.count() == 0:
                continue
            botao_imp.click(force=True, no_wait_after=True)
            clicou_imprimir = True
            print(f"  [EPROC PRINT] Botão da impressora clicado com window.print anulado: {xpath_imp}")
            break
        except Exception:
            continue
    if not clicou_imprimir:
        erros.append("Botão da impressora não localizado para a 2ª tentativa de printToPDF")

    try:
        pagina.wait_for_timeout(800)
        corpo = _tentar_print_to_pdf()
        if corpo and b"%PDF" in corpo[:2048]:
            return corpo, ""
        erros.append("Page.printToPDF após o botão da impressora retornou vazio/sem PDF")
    except Exception as erro_segunda:
        erros.append(f"Page.printToPDF após o botão da impressora falhou: {erro_segunda}")

    return b"", "; ".join(erros)


def _extrair_pdf_aba_html_print_cdp(
    context,
    pagina_origem,
    elemento_clique=None,
    id_evento: str = "",
    data_evento: str = "",
    sistema: str = "EPROC",
    pasta_download_pdf: str = None,
    xpath_botao_imprimir: str = None,
) -> dict:
    """
    Abre o documento HTML do evento em nova aba, confere o título da aba com o
    ID do evento e gera o PDF via CDP Page.printToPDF (sem o diálogo do Edge/PDF24).
    Retorna o mesmo dict de extrair_resumo_nova_aba_pdf, com titulo_aba,
    conferencia_titulo ("ok"/"divergente_numero"/"formato_divergente"/"sem_titulo")
    e erro_geracao preenchidos.
    """
    resultado = {
        "texto_resumo": "",
        "data": data_evento or "",
        "ref_doc": f"ID({id_evento})" if id_evento else "",
        "caminho_pdf": "",
        "paginas_resumo": [],
        "titulo_aba": "",
        "conferencia_titulo": "sem_titulo",
        "erro_geracao": "",
    }
    pagina_doc = None
    abas_antes = set(context.pages)
    try:
        if elemento_clique is not None:
            try:
                with context.expect_page(timeout=10000) as pop_info:
                    elemento_clique.click(force=True, no_wait_after=True)
                pagina_doc = pop_info.value
            except Exception:
                try:
                    pagina_origem.wait_for_timeout(1200)
                except Exception:
                    pass
                novas = [p for p in context.pages if p not in abas_antes and not p.is_closed()]
                if novas:
                    pagina_doc = novas[-1]
        else:
            try:
                pagina_doc = context.wait_for_event("page", timeout=10000)
            except Exception:
                pagina_doc = None

        if pagina_doc is None or pagina_doc.is_closed():
            resultado["erro_geracao"] = "Nova aba do documento HTML do Eproc não abriu."
            return resultado

        try:
            pagina_doc.set_default_timeout(10000)
        except Exception:
            pass
        try:
            pagina_doc.wait_for_load_state("domcontentloaded", timeout=10000)
        except Exception:
            pass
        pagina_doc.wait_for_timeout(700)

        titulo_aba = ""
        for _ in range(12):
            try:
                titulo_aba = pagina_doc.title() or ""
            except Exception:
                titulo_aba = ""
            if titulo_aba.strip():
                break
            pagina_doc.wait_for_timeout(250)

        conferencia, nome_doc_titulo = _conferir_titulo_aba_eproc(titulo_aba, id_evento)
        resultado["titulo_aba"] = titulo_aba
        resultado["conferencia_titulo"] = conferencia
        print(
            f"  [EPROC PRINT ID {id_evento}] Título da aba: {titulo_aba!r} "
            f"| conferência: {conferencia}"
            + (f" | documento: {nome_doc_titulo!r}" if nome_doc_titulo else "")
        )

        pdf_bytes, erro_geracao = _gerar_pdf_pagina_print_cdp(
            pagina_doc, xpath_botao_imprimir=xpath_botao_imprimir
        )
        if erro_geracao:
            resultado["erro_geracao"] = erro_geracao
            print(f"  [EPROC PRINT ID {id_evento}] Falha no printToPDF: {erro_geracao}")

        texto_bruto = ""
        if pdf_bytes:
            try:
                resultado["caminho_pdf"] = _salvar_bytes_pdf_evento_eproc(
                    pdf_bytes,
                    id_evento=str(id_evento),
                    nome_ref=nome_doc_titulo or titulo_aba,
                    pasta_download_pdf=pasta_download_pdf,
                )
                print(f"  [EPROC PRINT ID {id_evento}] PDF gerado e salvo: {resultado['caminho_pdf']}")
            except Exception as erro_salvar:
                resultado["erro_geracao"] = (
                    f"{resultado['erro_geracao']} Falha ao salvar o PDF gerado: {erro_salvar}"
                ).strip()
                print(f"  [EPROC PRINT ID {id_evento}] Falha ao salvar PDF gerado: {erro_salvar}")
            if pypdf is not None:
                try:
                    leitor = pypdf.PdfReader(io.BytesIO(pdf_bytes))
                    texto_bruto = "\n".join(
                        (pg.extract_text() or "").strip() for pg in leitor.pages[:15]
                    ).strip()
                    print(
                        f"  [EPROC PRINT ID {id_evento}] PDF lido localmente: "
                        f"{len(leitor.pages)} página(s) no arquivo, texto das 15 primeiras: {len(texto_bruto)} caractere(s)."
                    )
                except Exception as erro_pdf:
                    print(f"  [EPROC PRINT ID {id_evento}] Falha ao ler o PDF gerado com pypdf: {erro_pdf}")

        if not texto_bruto:
            try:
                texto_body = pagina_doc.evaluate(
                    "() => document.body ? (document.body.innerText || '') : ''"
                ) or ""
                if len(str(texto_body).strip()) > 25:
                    texto_bruto = str(texto_body).strip()
                    print(f"  [EPROC PRINT ID {id_evento}] Texto obtido do corpo da aba HTML ({len(texto_bruto)} caractere(s)).")
            except Exception:
                pass

        if texto_bruto:
            match_data = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", texto_bruto)
            if match_data:
                resultado["data"] = match_data.group(1)
            resultado["texto_resumo"] = _resumir_texto_pdf_para_word(texto_bruto, sistema=sistema)
        return resultado
    finally:
        try:
            if pagina_doc is not None and pagina_doc is not pagina_origem and not pagina_doc.is_closed():
                pagina_doc.close()
        except Exception as erro_fechar:
            print(f"  [EPROC PRINT] Falha ao fechar aba do documento: {erro_fechar}")
        try:
            if pagina_origem and not pagina_origem.is_closed():
                pagina_origem.bring_to_front()
        except Exception:
            pass


def _conferir_ref_mov_pdf(texto_bruto: str, ref_esperado="") -> tuple:
    """
    Confere a referência de movimentação impressa no PDF do Projudi.

    Procura padrões tolerantes como "Ref. mov.: 88", "Ref mov 88" ou
    "Ref. movimentação nº 88" no texto extraído.
    Retorna: (status, ref_encontrada)
      status: "ok" | "divergente" | "ausente"
      ref_esperado vazio/True significa apenas exigir a presença da referência.
    """
    texto = str(texto_bruto or "")
    if not texto.strip():
        return "ausente", ""
    padrao_ref_mov = re.compile(
        r"(?:Ref\.?|Refer[eê]ncia)\s*\.?\s*mov(?:\.|imenta\w*|imento)?\s*"
        r"(?:n[.º°]|no\.?|#)?\s*[:\-]?\s*(\d+)",
        re.IGNORECASE,
    )
    match_ref = padrao_ref_mov.search(texto)
    if not match_ref:
        return "ausente", ""
    ref_encontrada = str(int(match_ref.group(1)))
    if ref_esperado is True or str(ref_esperado or "").strip() == "":
        return "ok", ref_encontrada
    ref_esperada_digits = re.sub(r"\D", "", str(ref_esperado or ""))
    if not ref_esperada_digits:
        return "ok", ref_encontrada
    return ("ok" if int(ref_encontrada) == int(ref_esperada_digits) else "divergente"), ref_encontrada


def extrair_resumo_nova_aba_pdf(
    context,
    pagina_origem,
    timeout_seg: float = 8.0,
    por_folha: bool = False,
    elemento_clique=None,
    sistema: str = "",
    xpath_download_pdf: str = None,
    pasta_download_pdf: str = None,
    nome_arquivo_pdf: str = None,
    conferir_ref_mov=None,
    ref_mov_esperado=None,
) -> dict:
    bytes_interceptados = {"data": b""}
    urls_pdf_interceptadas = []

    def _on_response(resp):
        try:
            ct = (resp.headers.get("content-type") or "").lower()
            u_resp = resp.url or ""
            if ("pdf" in ct or "octet-stream" in ct) and u_resp.startswith("http"):
                if u_resp not in urls_pdf_interceptadas:
                    urls_pdf_interceptadas.append(u_resp)
        except Exception:
            pass

    def _frames_seguros(pg):
        if pg is None or pg.is_closed():
            return []
        seguros = []
        for fr in [pg.main_frame] + list(pg.frames):
            try:
                u_fr = (fr.url or "").lower()
                if u_fr.startswith("chrome-extension://") or u_fr.startswith("edge://"):
                    continue
                seguros.append(fr)
            except Exception:
                continue
        return seguros

    context.on("response", _on_response)
    pagina_pdf = None
    abas_antes = set(context.pages)

    try:
        # PASSO 1: Clicar no elemento_clique (link do documento) para abrir a aba do PDF
        if elemento_clique is not None:
            try:
                with context.expect_page(timeout=int(timeout_seg * 1000)) as pop_info:
                    elemento_clique.click(force=True, no_wait_after=True)
                pagina_pdf = pop_info.value
                print("  [PDF DOWNLOAD] Clique no link do documento executado, nova aba aberta")
            except Exception:
                pagina_origem.wait_for_timeout(1200)
                novas = set(context.pages) - abas_antes
                if novas:
                    pagina_pdf = list(novas)[0]
        else:
            try:
                pagina_pdf = context.wait_for_event("page", timeout=int(timeout_seg * 1000))
            except Exception:
                for pg in reversed(list(context.pages)):
                    if pg != pagina_origem and not pg.is_closed():
                        pagina_pdf = pg
                        break

        if pagina_pdf is not None and not pagina_pdf.is_closed():
            pagina_pdf.set_default_timeout(5000)
            fim_url = time.time() + 5.0
            while time.time() < fim_url:
                try:
                    if pagina_pdf.url and pagina_pdf.url != "about:blank":
                        break
                except Exception:
                    break
                time.sleep(0.2)
            time.sleep(0.25)

        # PASSO 2: Se há XPath de download (eProc), tenta somente em frames do próprio site (ignora chrome-extension://)
        if xpath_download_pdf and pagina_pdf is not None and not pagina_pdf.is_closed():
            for fr in _frames_seguros(pagina_pdf):
                try:
                    loc = fr.locator(f"xpath={xpath_download_pdf}").first
                    if loc.count() == 0 or not loc.is_visible():
                        continue
                    try:
                        with pagina_pdf.expect_download(timeout=4000) as dl_info:
                            loc.click(force=True, no_wait_after=True)
                        dl = dl_info.value
                        caminho_dl = dl.path()
                        if caminho_dl and os.path.exists(caminho_dl):
                            with open(caminho_dl, "rb") as f_dl:
                                corpo_dl = f_dl.read()
                            if corpo_dl and b"%PDF" in corpo_dl[:2048]:
                                bytes_interceptados["data"] = corpo_dl
                                print(f"  [PDF DOWNLOAD] PDF baixado pelo botão ({len(corpo_dl)} bytes)")
                        try:
                            dl.delete()
                        except Exception:
                            pass
                    except Exception:
                        pass
                    break
                except Exception:
                    continue

        # PASSO 3: Tenta baixar primeiro pelas URLs já conhecidas (interceptadas / URL da aba),
        # evitando travar com evaluate() no visualizador nativo de PDF do Edge.
        urls_candidatas = list(urls_pdf_interceptadas)
        if pagina_pdf is not None and not pagina_pdf.is_closed():
            u_pag = pagina_pdf.url or ""
            if u_pag.startswith("http") and u_pag not in urls_candidatas:
                urls_candidatas.append(u_pag)

        paginas_textos = []
        texto_bruto = ""
        pdf_bytes = bytes_interceptados["data"]

        if not pdf_bytes:
            for u_cand in urls_candidatas:
                if not u_cand.startswith("http"):
                    continue
                print(f"  [PDF ETAPA 3/5] Baixando via sessão: {u_cand[:90]}...")
                pdf_bytes = _baixar_bytes_pdf_sessao(pagina_origem, context, u_cand)
                if pdf_bytes:
                    print(f"  [PDF DOWNLOAD] PDF obtido pela sessão ({len(pdf_bytes)} bytes)")
                    break

        # Só inspeciona frames internos via evaluate() se as URLs diretas não retornaram PDF
        # (ex.: página HTML com <iframe>/<embed> interno).
        if not pdf_bytes:
            for fr in _frames_seguros(pagina_pdf):
                try:
                    u_fr = fr.url or ""
                    if u_fr.startswith("http") and u_fr not in urls_candidatas:
                        urls_candidatas.append(u_fr)
                    internas = fr.evaluate(r"""() => {
                        const out = [];
                        for (const el of document.querySelectorAll('iframe[src], embed[src], object[data]')) {
                            const s = el.getAttribute('src') || el.getAttribute('data') || '';
                            if (s && !s.startsWith('about:') && !s.startsWith('chrome-extension:')) {
                                out.push(el.src || el.data || s);
                            }
                        }
                        return out;
                    }""") or []
                    for u_int in internas:
                        if u_int and u_int not in urls_candidatas:
                            urls_candidatas.append(u_int)
                except Exception:
                    continue

            print(
                f"  [PDF ETAPA 2/5] Aba={(pagina_pdf.url if pagina_pdf and not pagina_pdf.is_closed() else '(fechada)')[:90]} | "
                f"URLs candidatas ({len(urls_candidatas)}): {[u[:70] for u in urls_candidatas]}"
            )
            for u_cand in urls_candidatas:
                if u_cand.startswith("/") and pagina_pdf is not None:
                    from urllib.parse import urljoin
                    u_cand = urljoin(pagina_pdf.url or "", u_cand)
                if not u_cand.startswith("http"):
                    continue
                print(f"  [PDF ETAPA 3/5] Baixando via sessão: {u_cand[:90]}...")
                pdf_bytes = _baixar_bytes_pdf_sessao(pagina_origem, context, u_cand)
                if pdf_bytes:
                    print(f"  [PDF DOWNLOAD] PDF obtido pela sessão ({len(pdf_bytes)} bytes)")
                    break
        caminho_pdf_salvo = ""
        # Salva o PDF na pasta dedicada (sessão autenticada/interceptação de bytes;
        # nunca pelo download da toolbar do Edge). Com nome_arquivo_pdf informado
        # (fluxo PROJUDI por Seq.), sobrescreve silenciosamente o arquivo anterior.
        if pdf_bytes:
            try:
                pasta_destino_pdf = pasta_download_pdf or PASTA_PDFS
                os.makedirs(pasta_destino_pdf, exist_ok=True)
                if nome_arquivo_pdf:
                    nome_seguro_pdf = os.path.basename(
                        re.sub(r"\\", "/", str(nome_arquivo_pdf))
                    ).strip()
                    nome_seguro_pdf = re.sub(
                        r"[^A-Za-z0-9._-]", "_", nome_seguro_pdf
                    ).strip("._-") or f"pdf_{int(time.time()*1000)}.pdf"
                    if not nome_seguro_pdf.lower().endswith(".pdf"):
                        nome_seguro_pdf = f"{nome_seguro_pdf}.pdf"
                else:
                    nome_seguro_pdf = f"pdf_{int(time.time()*1000)}.pdf"
                caminho_pdf_salvo = os.path.join(pasta_destino_pdf, nome_seguro_pdf)
                with open(caminho_pdf_salvo, "wb") as f_pdf:
                    f_pdf.write(pdf_bytes)
                print(f"  [PDF SALVO] {caminho_pdf_salvo}")
            except Exception as e_salvar_pdf:
                caminho_pdf_salvo = ""
                print(f"  [AVISO PDF SALVO] Falha ao salvar PDF: {e_salvar_pdf}")

        if pdf_bytes and pypdf is not None:
            try:
                leitor = pypdf.PdfReader(io.BytesIO(pdf_bytes))
                paginas_textos = [
                    {"folha": idx + 1, "texto": (pg.extract_text() or "").strip()}
                    for idx, pg in enumerate(leitor.pages[:15])
                ]
                texto_bruto = "\n".join(p["texto"] for p in paginas_textos).strip()
            except Exception as e_pypdf:
                print(f"  [AVISO PDF] Falha ao ler bytes com pypdf: {e_pypdf}")

        if (not texto_bruto or len(texto_bruto) < 30) and pagina_pdf is not None and not pagina_pdf.is_closed():
            for fr in _frames_seguros(pagina_pdf):
                try:
                    res_js = fr.evaluate(r"""async () => {
                        if (window.PDFViewerApplication && window.PDFViewerApplication.pdfDocument) {
                            const pdf = window.PDFViewerApplication.pdfDocument;
                            const total = pdf.numPages;
                            const maxPgs = Math.min(total, 15);
                            let paginas = [];
                            for (let idx = 1; idx <= maxPgs; idx++) {
                                const pg = await pdf.getPage(idx);
                                const tc = await pg.getTextContent();
                                const txt = tc.items.map(it => it.str || '').join(' ');
                                paginas.push({folha: idx, texto: txt});
                            }
                            return {paginas: paginas, completo: paginas.map(p => p.texto).join('\n')};
                        }
                        const tl = document.querySelectorAll('.textLayer');
                        if (tl.length > 0) {
                            const paginas = Array.from(tl).map((e, i) => ({folha: i + 1, texto: e.innerText || ''}));
                            return {paginas: paginas, completo: paginas.map(p => p.texto).join('\n')};
                        }
                        const bodyTxt = document.body ? (document.body.innerText || '') : '';
                        return {paginas: bodyTxt ? [{folha: 1, texto: bodyTxt}] : [], completo: bodyTxt};
                    }""")
                    if isinstance(res_js, dict) and len(str(res_js.get("completo") or "").strip()) > 25:
                        texto_bruto = str(res_js.get("completo") or "").strip()
                        paginas_textos = res_js.get("paginas") or []
                        break
                except Exception:
                    continue

        if (
            (not texto_bruto or len(texto_bruto) < 30)
            and not urls_pdf_interceptadas
            and pagina_pdf is not None
            and not pagina_pdf.is_closed()
        ):
            print("  [PDF ETAPA 4/5] Sem texto via pypdf/JS; tentando cópia rápida da página...")
            try:
                pagina_pdf.bring_to_front()
                pagina_pdf.mouse.click(450, 350, timeout=2000)
                pagina_pdf.wait_for_timeout(200)
                pagina_pdf.keyboard.press("Control+a")
                pagina_pdf.wait_for_timeout(200)
                pagina_pdf.keyboard.press("Control+c")
                pagina_pdf.wait_for_timeout(250)
                txt_clip = _ler_clipboard_windows()
                if txt_clip and len(txt_clip) > 30:
                    texto_bruto = txt_clip
                    paginas_textos = [{"folha": 1, "texto": txt_clip}]
            except Exception as e_clip:
                print(f"  [AVISO PDF CLIPBOARD] {e_clip}")

        m_data = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", texto_bruto)
        data_doc = m_data.group(1) if m_data else ""

        m_fls = re.search(r"(?:fls?|folhas?|p[áa]g(?:ina)?s?)\.?\s*:?\s*(\d+(?:\.\d{3})*)", texto_bruto, re.IGNORECASE)
        ref_doc = f"fls. {m_fls.group(1).replace('.', '')}" if m_fls else ""

        paginas_resumo = []
        if por_folha and paginas_textos:
            for item_pg in paginas_textos:
                res_pg = _resumir_texto_pdf_para_word(item_pg.get("texto", ""), limite=240, sistema=sistema)
                if res_pg:
                    paginas_resumo.append({"folha": item_pg.get("folha", 1), "resumo": res_pg})

        resumo = _resumir_texto_pdf_para_word(texto_bruto, sistema=sistema)

        # Conferência opcional da referência de movimentação impressa no PDF
        # (fluxo PROJUDI por Seq.): ok | divergente | ausente. Sem pedido de
        # conferência, os campos retornam vazios e o comportamento é o legado.
        ref_esperada_conferencia = (
            ref_mov_esperado if ref_mov_esperado is not None else conferir_ref_mov
        )
        conferencia_ref_mov = ""
        ref_mov_encontrada = ""
        ref_mov_esperada_txt = ""
        if ref_esperada_conferencia is not None:
            conferencia_ref_mov, ref_mov_encontrada = _conferir_ref_mov_pdf(
                texto_bruto, ref_esperada_conferencia
            )
            ref_mov_esperada_txt = (
                ""
                if ref_esperada_conferencia is True
                else re.sub(r"\D", "", str(ref_esperada_conferencia or ""))
            )
            print(
                f"  [PDF REF MOV] Esperado={ref_mov_esperada_txt or '(qualquer)'} "
                f"| Encontrado={ref_mov_encontrada or '(ausente)'} "
                f"| Conferência={conferencia_ref_mov}"
            )

        return {
            "texto_resumo": resumo,
            "data": data_doc,
            "ref_doc": ref_doc,
            "caminho_pdf": caminho_pdf_salvo,
            "paginas_resumo": paginas_resumo,
            "conferencia_ref_mov": conferencia_ref_mov,
            "ref_mov_encontrada": ref_mov_encontrada,
            "ref_mov_esperada": ref_mov_esperada_txt,
        }
    finally:
        print("  [PDF ETAPA 5/5] Encerrando aba do documento e retornando ao processo...")
        try:
            context.remove_listener("response", _on_response)
        except Exception:
            pass
        try:
            if (
                pagina_pdf
                and pagina_pdf is not pagina_origem
                and not pagina_pdf.is_closed()
            ):
                pagina_pdf.close()
                fim_fechamento = time.time() + 3.0
                while time.time() < fim_fechamento:
                    try:
                        if pagina_pdf not in context.pages:
                            break
                    except Exception:
                        break
                    time.sleep(0.2)
                try:
                    if pagina_pdf in context.pages:
                        print("  [AVISO PDF] Aba do documento ainda aberta após 3s; não foi possível fechá-la.")
                except Exception:
                    pass
        except Exception as erro_fechar:
            print(f"  [AVISO PDF] Falha ao fechar a aba do documento: {erro_fechar}")
        try:
            if pagina_origem and not pagina_origem.is_closed():
                pagina_origem.bring_to_front()
        except Exception as erro_foco:
            print(f"  [AVISO PDF] Falha ao retornar o foco para a página do tribunal: {erro_foco}")


# =============================================================================
# VARREDURA DE TODOS OS IDS POSTERIORES AO WORD (PROJUDI E EPROC)
# =============================================================================
def _coletar_linhas_novas_projudi(
    page, xpath_id: str, xpath_mais: str, xpath_pdf: str,
    ultimo_id_word: str = None,
    ids_vistos=None,
    ultima_data_word: str = None,
    gerar_pdf_seq: bool = False,
) -> dict:
    """Compatibilidade: a implementação Projudi está no módulo projudi."""
    return projudi._coletar_linhas_novas_projudi(
        page, xpath_id, xpath_mais, xpath_pdf, ultimo_id_word,
        ids_vistos=ids_vistos,
        ultima_data_word=ultima_data_word,
        gerar_pdf_seq=gerar_pdf_seq,
    )



def _coletar_linhas_novas_eproc(
    page,
    xpath_doc_base: str,
    xpath_id_base: str,
    ultimo_id_word: str = None,
    permitir_botao: bool = False,
    ids_vistos=None,
    ultima_data_word=None,
    xpath_seta_download=None,
) -> dict:
    """Compatibilidade: a implementação eproc está no módulo eproc."""
    return eproc._coletar_linhas_novas_eproc(
        page,
        xpath_doc_base,
        xpath_id_base,
        ultimo_id_word,
        permitir_botao=permitir_botao,
        ids_vistos=ids_vistos,
        ultima_data_word=ultima_data_word,
        xpath_seta_download=xpath_seta_download,
    )



def _verificar_sem_processo_na_tela(page) -> bool:
    for fr in [page.main_frame] + list(page.frames):
        try:
            txt = (fr.locator("body").inner_text(timeout=800) or "").lower()
            if any(
                m in txt
                for m in (
                    "processo não encontrado",
                    "processo nao encontrado",
                    "não existem informações",
                    "nao existem informacoes",
                )
            ):
                return True
        except Exception:
            continue
    for fr in [page.main_frame] + list(page.frames):
        try:
            # Se já há capa/movimentações/eventos ou link de processo na tabela, não aborta por sub-tabela vazia.
            tem_processo = fr.evaluate(r"""() => {
                const bodyTxt = (document.body ? document.body.innerText : '') || '';
                if (/movimenta[cç][oõ]es|dados do processo|capa do processo|lista de eventos/i.test(bodyTxt)) return true;
                const links = Array.from(document.querySelectorAll('table a'));
                for (const a of links) {
                    if (/\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}/.test(a.innerText || '')) return true;
                }
                return false;
            }""")
            if tem_processo:
                return False
        except Exception:
            pass
    for fr in [page.main_frame] + list(page.frames):
        try:
            txt = (fr.locator("body").inner_text(timeout=800) or "").lower()
            if any(m in txt for m in MSGS_NAO_ENCONTRADO_RECEITA):
                return True
        except Exception:
            continue
    return False


_SELETORES_CAPTCHA_RECEITA = _modulo_captcha.SELETORES_CAPTCHA_PADRAO
_TOKENS_CAPTCHA_RECEITA = _modulo_captcha.TOKENS_CAPTCHA_PADRAO

_TEXTOS_DESAFIO_RECEITA = (
    "deslize para completar",
    "deslize a peca",
    "arraste a peca",
    "quebra-cabeca",
    "quebra cabeca",
    "verificação de segurança",
    "verificacao de seguranca",
    "verificar que você é humano",
    "verificar que voce e humano",
    "confirme que você não é um robô",
    "confirme que voce nao e um robo",
    "não sou um robô",
    "nao sou um robo",
    "checking your browser before accessing",
    "just a moment...",
    "ddos-guard",
    "attention required! | cloudflare",
)


def _possui_token_resolvido_receita(fr) -> bool:
    try:
        return bool(
            fr.evaluate(
                """(nomesTokens) => {
                    for (const nome of nomesTokens) {
                        const els = document.querySelectorAll(`[name="${nome}"], #${nome}`);
                        for (const el of els) {
                            const val = (el.value || '').trim();
                            if (val.length > 10) return true;
                        }
                    }
                    if (window.grecaptcha && typeof window.grecaptcha.getResponse === 'function') {
                        try {
                            const r = window.grecaptcha.getResponse();
                            if (r && String(r).trim().length > 10) return true;
                        } catch (_) {}
                    }
                    return false;
                }""",
                list(_TOKENS_CAPTCHA_RECEITA),
            )
        )
    except Exception:
        return False


def ha_captcha_ou_bloqueio_receita(page) -> bool:
    if page is None:
        return False
    try:
        if page.is_closed():
            return False
    except Exception:
        return False

    for fr in [page.main_frame] + list(page.frames):
        try:
            if _possui_token_resolvido_receita(fr):
                continue
            for sel in _SELETORES_CAPTCHA_RECEITA:
                try:
                    locs = fr.locator(sel)
                    for idx in range(locs.count()):
                        loc = locs.nth(idx)
                        nome_lower = sel.lower()
                        if "response" in nome_lower:
                            return True
                        if loc.is_visible():
                            return True
                except Exception:
                    continue
            try:
                txt_body = (fr.locator("body").inner_text(timeout=600) or "").lower()
                if any(marc in txt_body for marc in _TEXTOS_DESAFIO_RECEITA):
                    return True
            except Exception:
                pass
        except Exception:
            continue

    return False


def aguardar_resolucao_captcha_receita(
    page,
    motivo: str = "CAPTCHA / verificação humana detectada no tribunal.",
    retomar_event=None,
    stop_event=None,
    timeout_seg: float = 180.0,
) -> str:
    """
    Traz o navegador para frente e aguarda a resolução manual do CAPTCHA/desafio.
    Retornos possíveis:
      - "RESOLVIDO"
      - "RETOMADO_MANUAL"
      - "TIMEOUT"
      - "PARADO"
    """
    if not ha_captcha_ou_bloqueio_receita(page):
        return _modulo_captcha.ESTADO_RESOLVIDO

    print(f"  [CAPTCHA RECEITA] {motivo} Aguardando até {int(timeout_seg)}s para resolução manual...")
    try:
        if page and not page.is_closed():
            page.bring_to_front()
    except Exception:
        pass

    inicio = time.time()
    while (time.time() - inicio) < float(timeout_seg):
        if stop_event is not None and stop_event.is_set():
            print("  [CAPTCHA RECEITA] Execução interrompida (stop_event acionado).")
            return _modulo_captcha.ESTADO_PARADO

        if retomar_event is not None and retomar_event.is_set():
            retomar_event.clear()
            print("  [CAPTCHA RECEITA] Retomada manual acionada pelo usuário.")
            return _modulo_captcha.ESTADO_RETOMADO_MANUAL

        if not ha_captcha_ou_bloqueio_receita(page):
            print("  [CAPTCHA RECEITA] Desafio resolvido / removido da tela. Retomando execução.")
            return _modulo_captcha.ESTADO_RESOLVIDO

        try:
            if page and not page.is_closed():
                page.bring_to_front()
        except Exception:
            pass

        time.sleep(0.6)

    print(f"  [CAPTCHA RECEITA TIMEOUT] Tempo limite de {int(timeout_seg)}s esgotado sem resolução.")
    return _modulo_captcha.ESTADO_TIMEOUT


# =============================================================================
# EXECUTOR DINÂMICO DE RECEITAS
# =============================================================================
def executar_receita_tribunal(
    page,
    passos: list,
    numero_processo: str,
    ultimo_id_word: str = None,
    ultima_fls_word: str = None,
    aguardar_2fa_cb=None,
    retomar_event=None,
    stop_event=None,
    captcha_cb=None,
    resultado_extracao: dict = None,
    sistema: str = "",
    grau: str = "1",
    xpath_download_pdf: str = None,
    pasta_download_pdf: str = None,
    uf: str = "",
) -> bool:
    if not passos:
        return False

    digitos = re.sub(r"\D", "", str(numero_processo or ""))
    if resultado_extracao is None:
        resultado_extracao = {}

    sis_label = str(sistema or "TRIBUNAL").upper()
    eproc_sp = sis_label == "EPROC" and str(uf or "").strip().upper() == "SP"
    timeout_carregamento_seg = 25 if eproc_sp else 18

    # PROJUDI (ex.: TJBA): aguarda até 12s pela tela "Selecione uma OAB:" e espera carregar o menu pós-clique
    if sis_label == "PROJUDI":
        try:
            uf_alvo = str(uf or "").strip().upper()
            fim_oab = time.time() + 12.0
            oab_tratada = False
            while time.time() < fim_oab and not oab_tratada:
                for fr_oab in [page.main_frame] + list(page.frames):
                    try:
                        txt_oab = (fr_oab.locator("body").inner_text(timeout=800) or "").lower()
                        if "buscas" in txt_oab or "mesa do advogado" in txt_oab or "área do advogado" in txt_oab:
                            oab_tratada = True
                            break
                        if "selecione uma oab" not in txt_oab:
                            continue
                        clicou_oab = fr_oab.evaluate(r"""(ufAlvo) => {
                            const linhas = Array.from(document.querySelectorAll('table tr'));
                            let fallback = null;
                            for (const tr of linhas) {
                                const tds = Array.from(tr.querySelectorAll('td'));
                                if (tds.length < 3) continue;
                                const txt = tds.map(td => (td.innerText || '').trim().toUpperCase());
                                const link = tr.querySelector('a');
                                if (!link) continue;
                                if (!fallback) fallback = link;
                                if (ufAlvo && txt.includes(ufAlvo)) {
                                    link.click();
                                    return true;
                                }
                            }
                            if (fallback) { fallback.click(); return true; }
                            return false;
                        }""", uf_alvo)
                        if clicou_oab:
                            print(f"  [PROJUDI {uf}] OAB selecionada automaticamente; aguardando carregar menu...")
                            fim_pos_oab = time.time() + 12.0
                            while time.time() < fim_pos_oab:
                                carregou_menu = False
                                for fr_pos in [page.main_frame] + list(page.frames):
                                    try:
                                        t_pos = (fr_pos.locator("body").inner_text(timeout=800) or "").lower()
                                        if "selecione uma oab" not in t_pos and ("buscas" in t_pos or "ações 1º grau" in t_pos or "área do advogado" in t_pos or "mesa do advogado" in t_pos):
                                            carregou_menu = True
                                            break
                                    except Exception:
                                        continue
                                if carregou_menu:
                                    break
                                page.wait_for_timeout(400)
                            oab_tratada = True
                            break
                    except Exception:
                        continue
                if not oab_tratada:
                    page.wait_for_timeout(300)
        except Exception:
            pass

    # EPROC (ex.: TJSP): se já abriu na tela de troca de senha expirada, tenta ir direto para consulta.
    if sis_label == "EPROC" and ("senha_alterar" in (page.url or "").lower() or "exigirtrocarsenha" in (page.url or "").lower()):
        try:
            url_cons = eproc._extrair_url_eproc(
                page,
                "controlador.php?acao=processo_consultar&acao_origem=principal",
            )
            if url_cons:
                print(f"  [EPROC {uf}] Tela de senha expirada detectada; redirecionando para Consulta Processual...")
                page.goto(url_cons, wait_until="domcontentloaded", timeout=15000)
                page.wait_for_timeout(700)
        except Exception:
            pass
        if "senha_alterar" in (page.url or "").lower() or "exigirtrocarsenha" in (page.url or "").lower():
            resultado_extracao["erro_detalhe"] = (
                f"EPROC {uf} {grau}ºG exigiu troca de senha expirada ({page.url}). "
                "Atualize a senha da conta no Doc9/Whom."
            )
            print(f"  [EPROC {uf} BLOQUEIO] {resultado_extracao['erro_detalhe']}")
            return False

    passos_exec = [dict(p) for p in passos]

    # PROJUDI BA: fluxo próprio (Buscas -> Buscar Processo 1º e 2º Graus -> Número Processo -> Submeter -> TCaptcha)
    if sis_label == "PROJUDI" and str(uf or "").strip().upper() == "BA":
        try:
            def _frame_visivel_ba(seletor: str):
                for fr_ba in [page.main_frame] + list(page.frames):
                    try:
                        loc_ba = fr_ba.locator(seletor).first
                        if loc_ba.count() > 0 and loc_ba.is_visible():
                            return fr_ba, loc_ba
                    except Exception:
                        continue
                return None, None

            # 1) Abrir tela de busca pelo menu Buscas -> Buscar Processo 1º e 2º Graus
            _, campo_ja = _frame_visivel_ba("input[name*='numeroProcesso' i], input[id*='numeroProcesso' i]")
            if campo_ja is None:
                _, loc_buscas = _frame_visivel_ba("a:has-text('Buscas'), td:has-text('Buscas'), span:has-text('Buscas')")
                if loc_buscas is not None:
                    loc_buscas.hover(force=True)
                    page.wait_for_timeout(400)
                _, loc_sub = _frame_visivel_ba(
                    "a:has-text('Buscar Processo 1º e 2º Graus'), a:has-text('Buscar Qualquer Processo')"
                )
                if loc_sub is not None:
                    loc_sub.click(force=True, timeout=5000)
                    try:
                        page.wait_for_load_state("domcontentloaded", timeout=10000)
                    except Exception:
                        pass
                    page.wait_for_timeout(700)

            # 2) Preencher Número Processo 1º Grau (ou 2º Grau) e clicar em Submeter
            fr_form, _ = _frame_visivel_ba("input[value*='Submeter' i], button:has-text('Submeter')")
            if fr_form is None:
                fr_form = page.main_frame
            preencheu_ba = False
            try:
                preencheu_ba = bool(
                    fr_form.evaluate(
                        r"""([numProc, grauAlvo]) => {
                            const linhas = Array.from(document.querySelectorAll('tr'));
                            const alvoTxt = String(grauAlvo) === '2'
                                ? 'número processo 2º grau'
                                : 'número processo 1º grau';
                            for (const tr of linhas) {
                                const txt = (tr.innerText || '').toLowerCase();
                                if (txt.includes(alvoTxt)) {
                                    const inp = tr.querySelector('input[type="text"], input:not([type])');
                                    if (inp) {
                                        inp.focus();
                                        inp.value = numProc;
                                        inp.dispatchEvent(new Event('input', { bubbles: true }));
                                        inp.dispatchEvent(new Event('change', { bubbles: true }));
                                        return true;
                                    }
                                }
                            }
                            const fb = document.querySelector('input[name*="numeroProcesso" i], input[id*="numeroProcesso" i]');
                            if (fb) {
                                fb.focus();
                                fb.value = numProc;
                                fb.dispatchEvent(new Event('input', { bubbles: true }));
                                fb.dispatchEvent(new Event('change', { bubbles: true }));
                                return true;
                            }
                            return false;
                        }""",
                        [numero_processo, str(grau)],
                    )
                )
            except Exception:
                preencheu_ba = False

            if not preencheu_ba:
                resultado_extracao["erro_detalhe"] = f"Campo 'Número Processo {grau}º Grau' não localizado no PROJUDI BA."
                return False

            _, btn_sub = _frame_visivel_ba("input[value*='Submeter' i], button:has-text('Submeter')")
            if btn_sub is None:
                resultado_extracao["erro_detalhe"] = "Botão 'Submeter' não localizado no PROJUDI BA."
                return False

            btn_sub.click(force=True, timeout=5000)
            page.wait_for_timeout(1200)

            # 3) Tratar CAPTCHA Tencent (mesmo do PJe BA) se surgir após clicar em Submeter
            if captcha_cb is not None:
                try:
                    ret_cap_ba = captcha_cb(page)
                except TypeError:
                    ret_cap_ba = captcha_cb()
                if ret_cap_ba in ("TIMEOUT", "PULAR", "PULADO", "PARADO", False):
                    if ret_cap_ba == "TIMEOUT":
                        resultado_extracao["captcha_timeout"] = True
                    elif ret_cap_ba == "PARADO":
                        resultado_extracao["interrompido"] = True
                    return False
            elif ha_captcha_ou_bloqueio_receita(page):
                res_cap_ba = aguardar_resolucao_captcha_receita(
                    page,
                    motivo="Resolva o quebra-cabeça (TCaptcha) no PROJUDI BA e clique em Retomar.",
                    retomar_event=retomar_event,
                    stop_event=stop_event,
                    timeout_seg=180.0,
                )
                if res_cap_ba in ("TIMEOUT", "PARADO"):
                    if res_cap_ba == "TIMEOUT":
                        resultado_extracao["captcha_timeout"] = True
                    else:
                        resultado_extracao["interrompido"] = True
                    return False

            try:
                page.wait_for_load_state("domcontentloaded", timeout=10000)
            except Exception:
                pass
            page.wait_for_timeout(800)

            # 4) Clicar no link do processo na tabela de resultados
            fim_res_ba = time.time() + 12.0
            clicou_proc_ba = False
            while time.time() < fim_res_ba:
                if _verificar_sem_processo_na_tela(page):
                    resultado_extracao["sem_processo"] = True
                    print(f"  [AVISO] Processo {numero_processo} não localizado no PROJUDI BA {grau}ºG.")
                    return True
                for fr_r in [page.main_frame] + list(page.frames):
                    try:
                        links_r = fr_r.locator("a")
                        for i_r in range(links_r.count()):
                            cand_r = links_r.nth(i_r)
                            if not cand_r.is_visible():
                                continue
                            txt_r = re.sub(r"\D", "", cand_r.inner_text() or "")
                            if digitos and txt_r == digitos:
                                cand_r.click(force=True, timeout=5000)
                                clicou_proc_ba = True
                                break
                        if clicou_proc_ba:
                            break
                    except Exception:
                        continue
                if clicou_proc_ba:
                    break
                page.wait_for_timeout(400)

            if not clicou_proc_ba:
                resultado_extracao["sem_processo"] = True
                print(f"  [AVISO] Link do processo {numero_processo} não localizado nos resultados do PROJUDI BA {grau}ºG.")
                return True

            try:
                page.wait_for_load_state("domcontentloaded", timeout=10000)
            except Exception:
                pass
            page.wait_for_timeout(800)

            # Pula os passos iniciais de navegação da receita genérica (já abrimos o processo)
            passos_exec = [
                p for p in passos_exec
                if str(p.get("acao") or "").upper() not in ("PREENCHER_COMPLETO",)
                and not any(
                    k in (p.get("descricao") or "").lower()
                    for k in ("menu processos", "submenu", "pesquisar", "link do processo")
                )
            ]
        except Exception as e_ba:
            resultado_extracao["erro_detalhe"] = f"Falha na consulta do PROJUDI BA: {e_ba}"
            return False

    idx_passo = 0

    while idx_passo < len(passos_exec):
        passo = passos_exec[idx_passo]
        num_passo_humano = idx_passo + 1
        acao = str(passo.get("acao") or "CLICAR").upper()
        print(
            f"  [RECEITA {sis_label} {grau}ºG] Passo {num_passo_humano}/{len(passos_exec)}: "
            f"{_descrever_passo(passo)} | XPath={passo.get('xpath') or '(nenhum)'}"
        )

        if acao == "SEM_MAIS_MOVIMENTACAO":
            resultado_extracao["sem_mais_movimentacao"] = True
            print(f"  [{sis_label} {grau}ºG] Receita encerrada: não há mais movimentações para percorrer.")
            return True

        if acao == "PROCESSO_NAO_ENCONTRADO":
            resultado_extracao["sem_processo"] = True
            resultado_extracao["processo_nao_encontrado_manual"] = True
            print(f"  [{sis_label} {grau}ºG] Processo marcado como não encontrado pelo operador.")
            return True

        if acao == "PAUSA_2FA":
            print(f"  [RECEITA Passo {num_passo_humano}] Aguardando confirmação humana (2FA / Captcha)...")
            try:
                if page and not page.is_closed():
                    page.bring_to_front()
            except Exception:
                pass
            if retomar_event is not None:
                retomar_event.clear()
            if aguardar_2fa_cb is not None:
                aguardar_2fa_cb(f"Conclua o 2FA/Captcha no {sis_label} ({grau}ºG) e clique em Retomar.")
            if retomar_event is not None:
                fim_pausa = time.time() + 180.0
                while time.time() < fim_pausa:
                    if stop_event is not None and stop_event.is_set():
                        resultado_extracao["interrompido"] = True
                        return False
                    if retomar_event.is_set():
                        retomar_event.clear()
                        break
                    try:
                        if page and page.is_closed():
                            resultado_extracao["interrompido"] = True
                            return False
                    except Exception:
                        resultado_extracao["interrompido"] = True
                        return False
                    time.sleep(0.25)
                else:
                    resultado_extracao["captcha_timeout"] = True
                    resultado_extracao["erro_detalhe"] = (
                        f"Timeout de 180s aguardando resolução de 2FA/CAPTCHA no {sis_label} ({grau}ºG)."
                    )
                    return False
                try:
                    page.wait_for_load_state("domcontentloaded", timeout=10000)
                except Exception:
                    pass
            else:
                res_pausa = aguardar_resolucao_captcha_receita(
                    page,
                    motivo=f"Passo PAUSA_2FA no {sis_label} ({grau}ºG).",
                    stop_event=stop_event,
                    timeout_seg=180.0,
                )
                if res_pausa == "PARADO":
                    resultado_extracao["interrompido"] = True
                    return False
                if res_pausa == "TIMEOUT":
                    resultado_extracao["captcha_timeout"] = True
                    resultado_extracao["erro_detalhe"] = f"Timeout de 180s aguardando resolução de 2FA/CAPTCHA no {sis_label} ({grau}ºG)."
                    return False
            idx_passo += 1
            continue

        # =====================================================================
        # PROJUDI: SEGREDO DE JUSTIÇA ("Acesso à íntegra dos autos")
        # =====================================================================
        if sis_label == "PROJUDI" and acao in ("CAPTURAR_ID", "CLICAR_EXPANDIR"):
            try:
                seletores_integra = (
                    "input[value*='íntegra dos autos' i], "
                    "input[value*='integra dos autos' i], "
                    "button:has-text('Acesso à íntegra dos autos'), "
                    "a:has-text('Acesso à íntegra dos autos')"
                )
                btn_integra = None
                for fr_int in [page.main_frame] + list(page.frames):
                    try:
                        cand_int = fr_int.locator(seletores_integra).first
                        if cand_int.count() > 0 and cand_int.is_visible():
                            btn_integra = cand_int
                            break
                    except Exception:
                        continue
                if btn_integra is not None:
                    print(f"  [PROJUDI {uf}] Botão 'Acesso à íntegra dos autos' detectado (segredo de justiça); liberando...")
                    def _aceitar_dlg_integra(dlg):
                        try:
                            dlg.accept()
                        except Exception:
                            pass
                    try:
                        page.on("dialog", _aceitar_dlg_integra)
                    except Exception:
                        pass
                    try:
                        btn_integra.click(force=True, timeout=5000)
                        try:
                            page.wait_for_load_state("domcontentloaded", timeout=8000)
                        except Exception:
                            pass
                        page.wait_for_timeout(600)
                        # Marca checkbox de concordância com os termos (se houver) e clica em avançar/confirmar
                        for fr_termo in [page.main_frame] + list(page.frames):
                            try:
                                cbs = fr_termo.locator("input[type='checkbox']")
                                for i_cb in range(cbs.count()):
                                    cb = cbs.nth(i_cb)
                                    if cb.is_visible() and not cb.is_checked():
                                        cb.check(force=True)
                            except Exception:
                                pass
                        seletores_concordo = (
                            "input[value*='Concordo' i], input[value*='Aceito' i], "
                            "input[value*='Avançar' i], input[value*='Avancar' i], "
                            "input[value*='Confirmar' i], input[value*='Prosseguir' i], "
                            "button:has-text('Concordo'), button:has-text('Aceito'), "
                            "button:has-text('Avançar'), button:has-text('Confirmar'), "
                            "button:has-text('Prosseguir')"
                        )
                        for fr_termo in [page.main_frame] + list(page.frames):
                            try:
                                btn_ok = fr_termo.locator(seletores_concordo).first
                                if btn_ok.count() > 0 and btn_ok.is_visible():
                                    btn_ok.click(force=True, timeout=5000)
                                    try:
                                        page.wait_for_load_state("domcontentloaded", timeout=10000)
                                    except Exception:
                                        pass
                                    page.wait_for_timeout(700)
                                    print(f"  [PROJUDI {uf}] Termos confirmados; acesso à íntegra dos autos liberado.")
                                    break
                            except Exception:
                                continue
                    finally:
                        try:
                            page.remove_listener("dialog", _aceitar_dlg_integra)
                        except Exception:
                            pass
            except Exception as e_integra:
                print(f"  [PROJUDI {uf} AVISO] Falha ao liberar 'Acesso à íntegra dos autos': {e_integra}")

        # =====================================================================
        # BLOCO PROJUDI MULTI-ID (VARRE TODOS OS IDS POSTERIORES AO WORD)
        # =====================================================================
        if (
            sis_label == "PROJUDI"
            and (
                str(grau) == "1"
                or (str(grau) == "2" and str(uf or "").strip().upper() == "AM")
            )
            and
            idx_passo + 2 < len(passos_exec)
            and acao == "CAPTURAR_ID"
            and str(passos_exec[idx_passo + 1].get("acao") or "").upper() == "CLICAR_EXPANDIR"
            and str(passos_exec[idx_passo + 2].get("acao") or "").upper() == "ABRIR_PDF_NOVA_ABA"
        ):
            deve_encerrar = projudi.processar_multi_id(
                page=page,
                passos_exec=passos_exec,
                idx_passo=idx_passo,
                ultimo_id_word=ultimo_id_word,
                resultado_extracao=resultado_extracao,
                sis_label=sis_label,
                grau=grau,
                localizar_elemento_passo=_localizar_elemento_passo,
                verificar_sem_processo_na_tela=_verificar_sem_processo_na_tela,
                extrair_resumo_nova_aba_pdf=extrair_resumo_nova_aba_pdf,
                uf=uf,
                ids_vistos=resultado_extracao.get("ids_vistos_snapshot"),
                ultima_data_word=resultado_extracao.get("ultima_data_word"),
                gerar_pdf_seq=projudi._detectar_gerar_pdf_seq(passos_exec, idx_passo),
                pasta_download_pdf=pasta_download_pdf,
            )
            # Seq. Projudi pendentes (Ref. divergente/ausente, sem PDF/texto,
            # segredo sem acesso) entram na fila de revisão manual final.
            for item_revisao in resultado_extracao.get("revisao_manual_projudi") or []:
                motivo_rev = str(item_revisao.get("motivo") or "Documento Projudi pendente de revisão manual.")
                motivo_rev_low = motivo_rev.lower()
                if "sob segredo" in motivo_rev_low or "sem acesso" in motivo_rev_low or "restrição na visualização" in motivo_rev_low:
                    print(f"  [PROJUDI RESTRITO] Seq. {item_revisao.get('id_mov')}: {motivo_rev[:110]} (não enviado para revisão manual).")
                    continue
                try:
                    import automacao as _automacao_modulo

                    _automacao_modulo.adicionar_scan_para_revisao(
                        cliente=str(resultado_extracao.get("cliente") or ""),
                        numero_processo=str(resultado_extracao.get("numero_processo") or numero_processo or ""),
                        id_mov=str(item_revisao.get("id_mov") or ""),
                        descricao=motivo_rev,
                        caminho_pdf=str(item_revisao.get("caminho_pdf") or ""),
                        tribunal=sis_label,
                        uf=str(uf or ""),
                        grau=str(grau or ""),
                        modulo=str(getattr(_automacao_modulo, "_MODULO_ATUAL", "") or ""),
                    )
                except Exception as erro_fila:
                    print(f"  [PROJUDI REVISAO] Falha ao enfileirar revisão manual da Seq. {item_revisao.get('id_mov')}: {erro_fila}")
            if resultado_extracao.get("erro_detalhe"):
                return False
            if deve_encerrar:
                return True
            idx_passo += 3
            continue

        # =====================================================================
        # BLOCO EPROC MULTI-ID (VARRE TODOS OS IDS POSTERIORES AO WORD)
        # =====================================================================
        if acao == "EPROC_CAPTURAR_E_ABRIR_PDF":
            ok_eproc = eproc.executar_acao_eproc(
                page=page,
                passo=passo,
                ultimo_id_word=ultimo_id_word,
                resultado_extracao=resultado_extracao,
                sis_label=sis_label,
                grau=grau,
                localizar_elemento_passo=_localizar_elemento_passo,
                verificar_sem_processo_na_tela=_verificar_sem_processo_na_tela,
                extrair_resumo_nova_aba_pdf=extrair_resumo_nova_aba_pdf,
                xpath_download_pdf=xpath_download_pdf,
                pasta_download_pdf=pasta_download_pdf,
                timeout_carregamento_seg=timeout_carregamento_seg,
                processar_zip_evento_pdf=_extrair_pdfs_zip_evento_eproc,
                gerar_pdf_print_aba_cb=_extrair_pdf_aba_html_print_cdp,
                processar_pdf_bytes_evento_pdf=_extrair_pdf_bytes_evento_eproc,
                ids_vistos=resultado_extracao.get("ids_vistos_snapshot"),
                ultima_data_word=resultado_extracao.get("ultima_data_word"),
                uf=uf,
                numero_processo=numero_processo,
            )
            # Eventos Eproc pendentes (título divergente/PDF não gerado) entram na
            # fila de revisão manual exibida ao final da execução (viana._cb_revisar_scans).
            for item_revisao in resultado_extracao.get("revisao_manual_eproc") or []:
                try:
                    import automacao as _automacao_modulo

                    _automacao_modulo.adicionar_scan_para_revisao(
                        cliente=str(resultado_extracao.get("cliente") or ""),
                        numero_processo=str(resultado_extracao.get("numero_processo") or numero_processo or ""),
                        id_mov=str(item_revisao.get("id_mov") or ""),
                        descricao=str(item_revisao.get("motivo") or "Documento Eproc pendente de revisão manual."),
                        caminho_pdf=str(item_revisao.get("caminho_pdf") or ""),
                        tribunal=sis_label,
                        uf=str(uf or ""),
                        grau=str(grau or ""),
                        modulo=str(getattr(_automacao_modulo, "_MODULO_ATUAL", "") or ""),
                    )
                except Exception as erro_fila:
                    print(f"  [EPROC REVISAO] Falha ao enfileirar revisão manual do ID {item_revisao.get('id_mov')}: {erro_fila}")
            return ok_eproc

        # =====================================================================
        # PASSOS INDIVIDUAIS (CLICAR, PREENCHER, CAPTURAR_FLS, ETC.)
        # =====================================================================
        el = None
        fim_espera = time.time() + timeout_carregamento_seg
        while time.time() < fim_espera:
            el = _localizar_elemento_passo(page, passo)
            if el is not None:
                break
            if _verificar_sem_processo_na_tela(page):
                resultado_extracao["sem_processo"] = True
                print(f"  [AVISO] Processo nao encontrado na tabela de resultados do {sis_label} {grau}ºG.")
                return True
            page.wait_for_timeout(300)

        if el is None:
            if _verificar_sem_processo_na_tela(page):
                resultado_extracao["sem_processo"] = True
                print(f"  [AVISO] Processo nao encontrado na tabela de resultados do {sis_label} {grau}ºG.")
                return True

            # Replica o comportamento do PJe: se o passo buscava o link do processo na tabela de resultados
            # e a tabela veio vazia, trata como aviso "não encontrado" em vez de erro de código
            desc_low = (passo.get("descricao") or "").lower()
            xp_low = (passo.get("xpath") or "").lower()
            if "link do processo" in desc_low or ("table[2]" in xp_low and xp_low.endswith("/a")):
                resultado_extracao["sem_processo"] = True
                print(f"  [AVISO] Processo nao encontrado na tabela de resultados do {sis_label} {grau}ºG.")
                return True

            # Fallback semântico para menu/submenu do PROJUDI (ex.: PROJUDI AM 2ºG na Mesa do Advogado)
            if sis_label == "PROJUDI" and acao == "CLICAR":
                seletores_sem = []
                if "menu processos" in desc_low:
                    seletores_sem = [
                        "a:has-text('Buscas')",
                        "a:has-text('Processos')",
                        "font:has-text('Buscas')",
                        "font:has-text('Processos')",
                    ]
                elif "submenu" in desc_low and ("2º grau" in desc_low or str(grau) == "2"):
                    # No PROJUDI o submenu só aparece após hover em "Buscas" ou "Processos"
                    for sel_hover in ("a:has-text('Buscas')", "a:has-text('Processos')", "font:has-text('Buscas')"):
                        for fr_h in [page.main_frame] + list(page.frames):
                            try:
                                loc_h = fr_h.locator(sel_hover).first
                                if loc_h.count() > 0 and loc_h.is_visible():
                                    loc_h.hover(force=True)
                                    page.wait_for_timeout(350)
                                    break
                            except Exception:
                                continue
                    seletores_sem = [
                        "a:has-text('2º Grau')",
                        "font:has-text('2º Grau')",
                        "td:has-text('2º Grau')",
                    ]
                elif "submenu" in desc_low and ("1º grau" in desc_low or str(grau) == "1"):
                    for sel_hover in ("a:has-text('Buscas')", "a:has-text('Processos')", "font:has-text('Buscas')"):
                        for fr_h in [page.main_frame] + list(page.frames):
                            try:
                                loc_h = fr_h.locator(sel_hover).first
                                if loc_h.count() > 0 and loc_h.is_visible():
                                    loc_h.hover(force=True)
                                    page.wait_for_timeout(350)
                                    break
                            except Exception:
                                continue
                    seletores_sem = [
                        "a:has-text('1º Grau')",
                        "font:has-text('1º Grau')",
                        "td:has-text('1º Grau')",
                    ]
                for sel_s in seletores_sem:
                    for fr_s in [page.main_frame] + list(page.frames):
                        try:
                            cand_s = fr_s.locator(sel_s).first
                            if cand_s.count() > 0 and cand_s.is_visible():
                                el = cand_s
                                print(f"  [PROJUDI {uf}] Passo {num_passo_humano} localizado via fallback semântico: {sel_s}")
                                break
                        except Exception:
                            continue
                    if el is not None:
                        break

        if el is None:
            desc_p_low = (passo.get("descricao") or "").lower()
            if (
                sis_label == "EPROC"
                and acao == "CLICAR"
                and "processo_consultar" in (page.url or "").lower()
                and any(k in desc_p_low for k in ("menu eproc", "submenu", "consulta processual"))
            ):
                print(f"  [EPROC {uf}] Passo {num_passo_humano} pulado (já na tela de Consulta Processual).")
                continue
            print(f"  [RECEITA FALHA] Passo {num_passo_humano} ({_descrever_passo(passo)}) não localizado: {passo.get('xpath')}")
            return False

        try:
            if acao == "HOVER":
                el.hover(force=True)
                page.wait_for_timeout(400)

            elif acao == "CLICAR":
                if captcha_cb is not None:
                    try:
                        ret_cap = captcha_cb(page)
                    except TypeError:
                        ret_cap = captcha_cb()
                    except Exception as e_cap:
                        ret_cap = None
                        print(f"  [CAPTCHA RECEITA AVISO] Falha no callback de CAPTCHA antes do clique: {e_cap}")
                    if ret_cap in ("TIMEOUT", "PULAR", "PULADO", "PARADO", False):
                        if ret_cap == "TIMEOUT":
                            resultado_extracao["captcha_timeout"] = True
                            resultado_extracao["erro_detalhe"] = f"Timeout aguardando CAPTCHA antes do clique ({_descrever_passo(passo)}) no {sis_label}."
                        elif ret_cap == "PARADO":
                            resultado_extracao["interrompido"] = True
                        return False
                elif ha_captcha_ou_bloqueio_receita(page):
                    res_cap = aguardar_resolucao_captcha_receita(
                        page,
                        motivo=f"CAPTCHA/bloqueio antes do passo {_descrever_passo(passo)} no {sis_label}.",
                        timeout_seg=180.0,
                    )
                    if res_cap == "TIMEOUT":
                        resultado_extracao["captcha_timeout"] = True
                        resultado_extracao["erro_detalhe"] = f"Timeout de 180s aguardando CAPTCHA no {sis_label}."
                        return False
                    if res_cap == "PARADO":
                        resultado_extracao["interrompido"] = True
                        return False
                qtd_abas_antes = len(page.context.pages)
                clicou_semantico_eproc = False
                if sis_label == "EPROC":
                    try:
                        info_el = el.evaluate("""(node) => {
                            const a = node.closest ? (node.closest('a') || node) : node;
                            return {
                                txt: (a.innerText || node.innerText || '').toLowerCase(),
                                href: (a.getAttribute ? (a.getAttribute('href') || '') : '').toLowerCase(),
                                title: (a.getAttribute ? (a.getAttribute('title') || '') : '').toLowerCase(),
                            };
                        }""")
                        desc_passo_low = (passo.get("descricao") or "").lower()
                        eh_passo_menu_consulta = any(
                            k in desc_passo_low for k in ("menu eproc", "consulta processual", "submenu")
                        )
                        aponta_senha = any(
                            k in (info_el.get("txt", "") + " " + info_el.get("href", "") + " " + info_el.get("title", ""))
                            for k in ("senha", "alterar_senha", "trocar_senha")
                        )
                        if aponta_senha or (eh_passo_menu_consulta and "consulta" not in info_el.get("txt", "")):
                            print(f"  [EPROC {uf}] Desviando de clique em '{info_el.get('txt', '').strip()}' (indo direto para Consulta Processual)...")
                            link_consulta = None
                            for sel_cons in (
                                "a[href*='processo_consultar']",
                                "a:has-text('Consultar Processos')",
                                "a:has-text('Consulta Processual')",
                            ):
                                cand = page.locator(sel_cons).first
                                if cand.count() > 0 and cand.is_visible():
                                    link_consulta = cand
                                    break
                            if link_consulta is not None:
                                link_consulta.click(force=True)
                                clicou_semantico_eproc = True
                            else:
                                url_base_ep = eproc._extrair_url_eproc(
                                    page,
                                    "controlador.php?acao=processo_consultar&acao_origem=principal",
                                )
                                if url_base_ep:
                                    page.goto(url_base_ep, wait_until="domcontentloaded", timeout=15000)
                                    clicou_semantico_eproc = True
                    except Exception:
                        pass

                if not clicou_semantico_eproc:
                    if sis_label == "PROJUDI" and "menu processos" in (passo.get("descricao") or "").lower():
                        try:
                            el.hover(force=True)
                            page.wait_for_timeout(300)
                        except Exception:
                            pass
                    el.click(force=True)
                try:
                    timeout_load_ms = 20000 if eproc_sp else 8000
                    page.wait_for_load_state("domcontentloaded", timeout=timeout_load_ms)
                except Exception:
                    pass
                page.wait_for_timeout(600)

                if sis_label == "EPROC" and "senha" in (page.url or "").lower():
                    try:
                        url_cons = eproc._extrair_url_eproc(
                            page,
                            "controlador.php?acao=processo_consultar&acao_origem=principal",
                        )
                        if url_cons:
                            print(f"  [EPROC {uf}] Redirecionando da tela de senha para Consulta Processual...")
                            page.goto(url_cons, wait_until="domcontentloaded", timeout=15000)
                            page.wait_for_timeout(600)
                    except Exception:
                        pass

                if len(page.context.pages) > qtd_abas_antes:
                    info_pdf = extrair_resumo_nova_aba_pdf(
                        page.context, page, timeout_seg=5.0, sistema=sistema
                    )
                    if info_pdf.get("texto_resumo"):
                        resultado_extracao.setdefault("pdfs", []).append(info_pdf)

            elif acao == "PREENCHER_COMPLETO":
                el.click(force=True)
                el.press("Control+A")
                el.press("Delete")
                el.fill("")
                el.press_sequentially(numero_processo, delay=15)
                page.wait_for_timeout(200)
                if sis_label == "EPROC" and "processo_consultar" in (page.url or "").lower():
                    try:
                        campo_np = page.locator("#txtNumProcesso, input[name='txtNumProcesso']").first
                        if campo_np.count() > 0 and campo_np.is_visible() and not (campo_np.input_value() or "").strip():
                            campo_np.click(force=True)
                            campo_np.fill(numero_processo)
                            page.wait_for_timeout(150)
                    except Exception:
                        pass

            elif acao == "PREENCHER_PJE_6" and len(digitos) == 20:
                pje.preencher_numero_receita_pje(page, el, digitos, numero_processo)

            elif acao == "PREENCHER_ESAJ_2" and len(digitos) == 20:
                esaj.preencher_processo_unificado_receita(page, el, digitos)

            elif acao == "CAPTURAR_ID":
                txt_id = re.sub(r"\D", "", (el.inner_text() or "").strip())
                if txt_id:
                    resultado_extracao["id_capturado"] = txt_id
                    print(f"  [RECEITA ID] Último ID identificado no tribunal: {txt_id} (Word: {ultimo_id_word})")
                    ids_vistos = {
                        str(item or "").strip()
                        for item in resultado_extracao.get("ids_vistos_snapshot", [])
                    }
                    id_word_limpo = str(ultimo_id_word or "").strip()
                    id_ja_superado = (
                        txt_id.isdigit()
                        and id_word_limpo.isdigit()
                        and int(txt_id) <= int(id_word_limpo)
                    )
                    if (
                        (id_word_limpo and (str(txt_id) == id_word_limpo or id_ja_superado))
                        or txt_id in ids_vistos
                    ):
                        resultado_extracao["iguais"] = True
                        print(
                            "  [RECEITA] ID já registrado no Word ou no snapshot diário. "
                            "Encerrando antes de abrir documentos."
                        )
                        break

            elif acao == "CAPTURAR_FLS":
                txt_fls = re.sub(r"\D", "", (el.inner_text() or "").strip())
                if txt_fls:
                    resultado_extracao["fls_capturada"] = txt_fls
                    print(f"  [RECEITA FLS] Última fls. identificada: {txt_fls} (Word: {ultima_fls_word})")
                    refs_vistas = {
                        str(item or "").strip().upper()
                        for item in resultado_extracao.get("refs_vistas_snapshot", [])
                    }
                    fls_word_limpa = str(ultima_fls_word or "").strip()
                    fls_ja_superada = (
                        txt_fls.isdigit()
                        and fls_word_limpa.isdigit()
                        and int(txt_fls) <= int(fls_word_limpa)
                    )
                    if (
                        (fls_word_limpa and (str(txt_fls) == fls_word_limpa or fls_ja_superada))
                        or f"FLS:{txt_fls}".upper() in refs_vistas
                    ):
                        resultado_extracao["iguais"] = True
                        print(
                            "  [RECEITA] Fls. já registrada no Word ou no snapshot diário. "
                            "Encerrando antes de abrir documentos."
                        )
                        break

            elif acao == "CLICAR_EXPANDIR":
                if resultado_extracao.get("iguais"):
                    print("  [RECEITA] ID/fls. idêntico ao Word. Pulando abertura do PDF.")
                    break
                el.click(force=True)
                page.wait_for_timeout(700)

            elif acao == "ABRIR_PDF_NOVA_ABA":
                if resultado_extracao.get("iguais"):
                    break
                print("  [RECEITA PDF] Abrindo PDF em nova aba e extraindo texto para o Word...")
                info_pdf = extrair_resumo_nova_aba_pdf(
                    page.context, page, timeout_seg=8.0, elemento_clique=el, sistema=sistema
                )
                ultima_data_word = resultado_extracao.get("ultima_data_word")
                data_pdf = str(info_pdf.get("data") or "").strip()
                if (
                    ultima_data_word
                    and parse_data_movimentacao(ultima_data_word) is not None
                    and data_pdf
                    and parse_data_movimentacao(data_pdf) is not None
                    and not movimentacao_no_corte(data_pdf, ultima_data_word)
                ):
                    resultado_extracao["iguais"] = True
                    print(
                        f"  [RECEITA] PDF descartado por data ({data_pdf}) anterior "
                        f"ao corte do Word ({ultima_data_word})."
                    )
                elif info_pdf.get("texto_resumo"):
                    resultado_extracao.setdefault("pdfs", []).append(info_pdf)
                    print(f"  [PDF -> WORD] Resumo extraído: {info_pdf['texto_resumo'][:85]}...")
                else:
                    print("  [AVISO PDF] Não foi possível extrair texto do PDF aberto.")

        except Exception as e_exec:
            print(f"  [RECEITA ERRO] Falha ao executar passo {num_passo_humano} ({_descrever_passo(passo)}): {e_exec}")
            return False

        idx_passo += 1

    return True
