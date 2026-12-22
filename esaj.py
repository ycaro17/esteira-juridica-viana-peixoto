# -*- coding: utf-8 -*-
"""
esaj.py
Módulo especialista do sistema e-SAJ (1º e 2º Graus).
"""

import io
import os
import re
import time
import unicodedata
import urllib.parse
from datetime import datetime

from filtro_movimentacoes import movimentacao_no_corte, motivo_data_corte_invalida, parse_data_movimentacao

try:
    import pypdf
except ImportError:
    pypdf = None


def _normalizar_texto_esaj(texto: str) -> str:
    s = unicodedata.normalize("NFKD", str(texto or ""))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s).strip().lower()

XPATH_ESAJ_VISUALIZAR_AUTOS = "/html/body/div[1]/div[1]/div/div/div[2]/a[1]"
XPATH_ESAJ_TIMELINE_AUTOS = "/html/body/div[1]/div[1]/div[3]"
# Árvore da Pasta Digital (TJAC): ul > li (tipo do documento) > ul > li > a (página/grupo)
XPATH_ESAJ_ARVORE_UL = "/html/body/div[1]/div[1]/div[3]/div[2]/ul"
XPATH_ESAJ_BAIXAR_PDF = "/html/body/div[1]/div[2]/div/div/input[3]"
XPATH_ESAJ_GERAR_DOCUMENTO = "/html/body/div[4]/div/form/div[2]/p[1]/input"
XPATH_ESAJ_SALVAR_DOCUMENTO = "/html/body/div[6]/div/form/input[4]"
XPATH_ESAJ_SALVAR_DOCUMENTO_ALT = "/html/body/div[7]/div/form/input[4]"

# XPaths do fluxo AGRO no e-SAJ (informados a partir do layout real):
#   11 = valor da causa, 12 = última atividade/status, 10 = polo passivo (réus).
# Os toggles abrem os quadros "Dados do processo" e "Partes" antes da leitura.
XPATHS_ESAJ_AGRO = {
    "toggle_dados_processo": "/html/body/div[1]/div[3]/div/div[1]/a/span[1]",
    "valor_causa_11": "/html/body/div[1]/div[3]/div/div[2]/div/div[4]/div",
    "status_ultima_atividade_12": "/html/body/div[2]/table[3]/tbody[1]/tr[1]/td[3]/span",
    "toggle_partes": "/html/body/div[1]/div[2]/div/div[2]/div[1]/div/span",
    "tbody_polo_passivo_10": "/html/body/div[2]/table[2]/tbody",
    "primeiro_documento_pasta": "/html/body/div[1]/div[1]/div[3]/div[2]/ul/li[1]/ul/li/a",
}
TIMEOUT_ABRIR_AUTOS_ESAJ_SEG = 25.0
TIMEOUT_CARREGAR_TIMELINE_ESAJ_SEG = 45.0
TIMEOUT_ATUALIZAR_PAINEL_ESAJ_SEG = 25.0
TIMEOUT_GERAR_DOCUMENTO_ESAJ_SEG = 120.0
TIMEOUT_DOWNLOAD_ESAJ_SEG = 30.0


def formatar_numero_cnj(numero_processo):
    digitos = re.sub(r"\D", "", str(numero_processo or ""))
    if len(digitos) != 20:
        return str(numero_processo or "").strip()
    return f"{digitos[:7]}-{digitos[7:9]}.{digitos[9:13]}.{digitos[13]}.{digitos[14:16]}.{digitos[16:]}"


def normalizar_data(data_str):
    if not data_str:
        return None
    s = str(data_str).strip()
    m = re.search(r"(\d{2})[/.-](\d{2})[/.-](\d{4})", s)
    if m:
        return f"{m.group(1)}/{m.group(2)}/{m.group(3)}"
    m_iso = re.search(r"(\d{4})-(\d{2})-(\d{2})", s)
    if m_iso:
        return f"{m_iso.group(3)}/{m_iso.group(2)}/{m_iso.group(1)}"
    return None


def _eh_url_esaj(url_atual: str) -> bool:
    url_l = str(url_atual or "").lower()
    return bool(url_l and any(k in url_l for k in ("esaj", "saj", "tjal", "/cpopg", "/cposg")))


def _montar_url_consulta_esaj(url_atual, grau="1"):
    if not _eh_url_esaj(url_atual):
        return None
    u = urllib.parse.urlparse(url_atual)
    base = f"{u.scheme}://{u.netloc}"
    host = (u.netloc or "").lower()
    if str(grau) == "2":
        if "tjce" in host:
            return f"{base}/cposg5/open.do"
        if "tjam" in host:
            return f"{base}/cposgcr/open.do"
        return f"{base}/cposg/open.do"
    return f"{base}/cpopg/open.do"


def _tem_campos_pesquisa_esaj(page) -> bool:
    """Retorna True se algum frame já exibir os campos de número do processo do e-SAJ."""
    seletores = (
        "#numeroDigitoAnoUnificado",
        "input[name='numeroDigitoAnoUnificado']",
        "#nuProcesso",
        "input[name*='nuProcesso' i]",
    )
    for fr in [page.main_frame] + [f for f in page.frames if f != page.main_frame]:
        for sel in seletores:
            try:
                loc = fr.locator(sel).first
                if loc.count() > 0 and loc.is_visible():
                    return True
            except Exception:
                continue
    return False


def _abrir_consulta_pelo_menu_esaj(page, grau: str = "1") -> bool:
    """Se cair na tela inicial 'Bem-vindo' do Portal de Serviços, abre a consulta pelo menu."""
    alvo_grau = "2º Grau" if str(grau) == "2" else "1º Grau"
    try:
        for sel_menu in (
            "a:has-text('Consultas')",
            "span:has-text('Consultas')",
            "div:has-text('Consultas')",
        ):
            loc_m = page.locator(sel_menu).first
            if loc_m.count() > 0 and loc_m.is_visible():
                loc_m.click(force=True)
                page.wait_for_timeout(500)
                break
        for sel_sub in (
            f"a:has-text('Consulta de Processos do {alvo_grau}')",
            f"a:has-text('Processos do {alvo_grau}')",
            f"a:has-text('{alvo_grau}')",
        ):
            loc_s = page.locator(sel_sub).first
            if loc_s.count() > 0 and loc_s.is_visible():
                loc_s.click(force=True)
                try:
                    page.wait_for_load_state("domcontentloaded", timeout=12000)
                except Exception:
                    pass
                page.wait_for_timeout(700)
                if _tem_campos_pesquisa_esaj(page):
                    return True
    except Exception:
        pass
    return _tem_campos_pesquisa_esaj(page)


def _candidatos_url_consulta_esaj_2g(url_atual: str) -> list:
    if not _eh_url_esaj(url_atual):
        return []
    u = urllib.parse.urlparse(url_atual)
    base = f"{u.scheme}://{u.netloc}"
    principal = _montar_url_consulta_esaj(url_atual, grau="2")
    todos = [
        principal,
        f"{base}/cposg5/open.do",
        f"{base}/cposgcr/open.do",
        f"{base}/cposg/open.do",
    ]
    vistos = []
    for item in todos:
        if item and item not in vistos:
            vistos.append(item)
    return vistos


def _preencher_processo_esaj(target_frame, digitos):
    cnj_fmt = formatar_numero_cnj(digitos)
    parte_inicial = f"{digitos[:7]}-{digitos[7:9]}.{digitos[9:13]}"
    foro_final = digitos[16:20]

    try:
        radio_unif = target_frame.locator("#radioNumeroAntigo, input[value='UNIFICADO']").first
        if radio_unif.count() > 0 and radio_unif.is_visible():
            radio_unif.click(force=True)
    except Exception:
        pass

    try:
        inp_ini = target_frame.locator("#numeroDigitoAnoUnificado, input[name='numeroDigitoAnoUnificado']").first
        inp_foro = target_frame.locator("#foroNumeroUnificado, input[name='foroNumeroUnificado']").first
        if inp_ini.count() > 0 and inp_ini.is_visible() and inp_foro.count() > 0 and inp_foro.is_visible():
            inp_ini.click(force=True)
            inp_ini.fill("")
            inp_ini.press_sequentially(parte_inicial, delay=12)

            inp_foro.click(force=True)
            inp_foro.fill("")
            inp_foro.press_sequentially(foro_final, delay=12)
            return True
    except Exception:
        pass

    for sel in (
        "#nuProcesso",
        "input[name='nuProcesso']",
        "input[id*='numeroProcesso' i]",
        "input[placeholder*='processo' i]",
        "input[type='text']",
    ):
        try:
            loc = target_frame.locator(sel).first
            if loc.count() > 0 and loc.is_visible():
                loc.click(force=True)
                loc.fill("")
                loc.press_sequentially(cnj_fmt, delay=12)
                return True
        except Exception:
            pass

    return False


def _clicar_pesquisar_esaj(target_frame):
    for sel in (
        "#botaoConsultarProcessos",
        "#pbEnviar",
        "input[value='Consultar']",
        "input[value='Pesquisar']",
        "button:has-text('Consultar')",
        "button:has-text('Pesquisar')",
        "input[type='submit']",
    ):
        try:
            btn = target_frame.locator(sel).first
            if btn.count() > 0 and btn.is_visible():
                btn.click(force=True)
                return True
        except Exception:
            pass
    return False


def _aguardar_resultado_esaj(page, target_frame, digitos, timeout_seg=14.0, grau="1"):
    cnj_fmt = formatar_numero_cnj(digitos)
    fim = time.time() + timeout_seg

    while time.time() < fim:
        for fr in [target_frame] + [f for f in page.frames if f != target_frame]:
            try:
                if fr.locator("#tabelaTodasMovimentacoes, #tabelaUltimasMovimentacoes, #numeroProcesso").count() > 0:
                    return fr, "DETALHES"
            except Exception:
                pass

            # Modal "SELECIONE O PROCESSO" (ex.: e-SAJ CE 2ºG quando há incidente/recurso)
            try:
                clicou_modal = fr.evaluate(r"""(cnjFmt) => {
                    const txt = (document.body && document.body.innerText) ? document.body.innerText : '';
                    if (!/SELECIONE O PROCESSO/i.test(txt)) return false;
                    const radios = Array.from(document.querySelectorAll('input[type="radio"]')).filter(r => r.offsetParent !== null);
                    let escolhido = null;
                    for (const r of radios) {
                        const row = r.closest('tr, li, div, label') || r.parentElement;
                        const rowTxt = row ? (row.innerText || '') : '';
                        if (rowTxt.includes(cnjFmt) && /2º\s*Grau|Principal/i.test(rowTxt)) {
                            escolhido = r;
                            break;
                        }
                        if (!escolhido && rowTxt.includes(cnjFmt)) {
                            escolhido = r;
                        }
                    }
                    if (!escolhido && radios.length > 0) escolhido = radios[0];
                    if (escolhido) {
                        escolhido.click();
                        const btns = Array.from(document.querySelectorAll('#botaoEnviarIncidente, input[type="submit"], input[type="button"], button'))
                            .filter(b => b.offsetParent !== null && /selecionar|abrir|continuar|confirmar/i.test((b.value || b.innerText || '').trim()));
                        if (btns.length > 0) {
                            btns[0].click();
                            return true;
                        }
                    }
                    return false;
                }""", cnj_fmt)
                if clicou_modal:
                    page.wait_for_timeout(1200)
                    return fr, "CLICOU_LISTA"
            except Exception:
                pass

            try:
                link_proc = fr.locator(f"a:has-text('{cnj_fmt}')").first
                if link_proc.count() > 0 and link_proc.is_visible():
                    link_proc.click(force=True)
                    page.wait_for_timeout(1200)
                    return fr, "CLICOU_LISTA"
            except Exception:
                pass

            # Lista no 2ºG exibindo apenas recursos/agravos ("Outros números") de um processo de 1ºG
            if str(grau) == "2" and not str(digitos).endswith("0000"):
                try:
                    so_outros = fr.evaluate(r"""(cnjFmt) => {
                        const txt = (document.body && document.body.innerText) ? document.body.innerText : '';
                        if (!/processos?\s+encontrados?/i.test(txt)) return false;
                        if (!/outros\s+n[uú]meros\s*:/i.test(txt)) return false;
                        const links = Array.from(document.querySelectorAll('a')).filter(a => a.offsetParent !== null && (a.innerText || '').includes(cnjFmt));
                        return links.length === 0;
                    }""", cnj_fmt)
                    if so_outros:
                        return fr, "NAO_ENCONTRADO:Apenas recursos/agravos vinculados ('Outros números') no 2º Grau."
                except Exception:
                    pass

            try:
                for sel_msg in ("#mensagemRetorno", ".mensagemRetorno", ".alert", "#spnMensagem", "td.mensagem"):
                    el = fr.locator(sel_msg).first
                    if el.count() > 0 and el.is_visible():
                        txt = " ".join((el.inner_text() or "").split())
                        if txt and any(
                            termo in txt.lower()
                            for termo in (
                                "não existem informações",
                                "nenhum processo",
                                "não encontrado",
                                "não foi possível",
                                "inválido",
                            )
                        ):
                            return fr, f"NAO_ENCONTRADO:{txt}"
            except Exception:
                pass

        page.wait_for_timeout(300)

    return target_frame, "TIMEOUT"


def _extrair_movimentacoes_esaj(target_frame):
    try:
        for sel_mais in ("#linkmovimentacoes", "a:has-text('Todas as movimentações')", "a[id*='movimentacoes' i]"):
            btn_mais = target_frame.locator(sel_mais).first
            if btn_mais.count() > 0 and btn_mais.is_visible():
                btn_mais.click(force=True)
                target_frame.wait_for_timeout(600)
                break
    except Exception:
        pass

    movs = []
    vistas = set()

    for sel_tab in ("#tabelaTodasMovimentacoes", "#tabelaUltimasMovimentacoes", "table[id*='Movimentacoes']"):
        try:
            tab = target_frame.locator(sel_tab).first
            if tab.count() == 0:
                continue
            linhas = tab.locator("tr")
            qtd = linhas.count()
            for i in range(qtd):
                try:
                    row = linhas.nth(i)
                    cols = row.locator("td")
                    if cols.count() < 2:
                        continue
                    data_txt = ""
                    desc_txt = ""
                    for c in range(cols.count()):
                        t = " ".join((cols.nth(c).inner_text() or "").split()).strip()
                        if not t:
                            continue
                        if not data_txt and normalizar_data(t):
                            data_txt = normalizar_data(t)
                        elif data_txt:
                            desc_txt = f"{desc_txt} - {t}".strip(" -") if desc_txt else t
                    if data_txt and desc_txt:
                        dt_obj = datetime.strptime(data_txt, "%d/%m/%Y")
                        chave = (data_txt, desc_txt[:120].lower())
                        if chave not in vistas:
                            vistas.add(chave)
                            movs.append((dt_obj, data_txt, desc_txt))
                except Exception:
                    continue
            if movs:
                break
        except Exception:
            continue

    movs.sort(key=lambda x: x[0], reverse=True)
    return [(dt, desc) for _, dt, desc in movs]


def _consultar_e_abrir_processo_esaj(page, digitos, uf="", grau="1", timeout_campos_seg=10.0):
    """
    Consulta base do e-SAJ compartilhada por RJ/FL e AGRO: prepara a tela de
    consulta, preenche o número (com retentativa enquanto a página carrega),
    clica em Pesquisar e aguarda os detalhes do processo. As particularidades
    de cada fluxo (movimentações/autos vs. capa/petição/CTR do AGRO) vêm
    depois, sobre o frame retornado.

    Retorna (frame_resultado, status, mensagem):
      status: "DETALHES" | "NAO_ENCONTRADO:<msg>" |
              "CAMPOS_NAO_LOCALIZADOS" | "TIMEOUT_DETALHES"
    """
    target_frame = page.main_frame
    url_dest = None
    try:
        url_atual = page.url or ""
        ja_no_grau = (
            any(p in url_atual.lower() for p in ("/cposg/", "/cposg5/", "/cposgcr/"))
            if str(grau) == "2"
            else "/cpopg/" in url_atual.lower()
        )
        if not ja_no_grau or not _tem_campos_pesquisa_esaj(page):
            candidatos_url = (
                _candidatos_url_consulta_esaj_2g(url_atual)
                if str(grau) == "2"
                else [
                    _montar_url_consulta_esaj(url_atual, grau=grau),
                    f"{urllib.parse.urlparse(url_atual).scheme}://{urllib.parse.urlparse(url_atual).netloc}/cpopg5/open.do",
                ]
            )
            for cand_u in candidatos_url:
                if not cand_u:
                    continue
                url_dest = cand_u
                try:
                    resp_nav = page.goto(cand_u, wait_until="domcontentloaded", timeout=15000)
                    page.wait_for_timeout(700)
                    status_http = resp_nav.status if resp_nav is not None else 200
                    txt_nav = (page.locator("body").inner_text(timeout=800) or "").lower()
                    if status_http == 404 or "http status 404" in txt_nav or "is not available" in txt_nav:
                        continue
                    if _tem_campos_pesquisa_esaj(page):
                        break
                    if _abrir_consulta_pelo_menu_esaj(page, grau=grau):
                        break
                except Exception:
                    continue
    except Exception:
        pass

    def _tentar_preencher(timeout_seg):
        fim_t = time.time() + float(timeout_seg)
        while time.time() < fim_t:
            for fr in [page.main_frame] + [f for f in page.frames if f != page.main_frame]:
                try:
                    if _preencher_processo_esaj(fr, digitos):
                        return fr
                except Exception:
                    continue
            try:
                page.wait_for_timeout(400)
            except Exception:
                break
        return None

    frame_campo = _tentar_preencher(timeout_campos_seg)
    if frame_campo is None and url_dest:
        # Segunda chance: recarrega o destino da consulta e tenta de novo
        # (portais lentos/redirect do Whom podem não ter os campos prontos).
        try:
            page.goto(url_dest, wait_until="domcontentloaded", timeout=15000)
            page.wait_for_timeout(800)
            frame_campo = _tentar_preencher(6.0)
        except Exception:
            frame_campo = None

    if frame_campo is None:
        return target_frame, "CAMPOS_NAO_LOCALIZADOS", (
            f"Campos de pesquisa não localizados no e-SAJ {uf} ({grau}ºG)."
        )
    target_frame = frame_campo

    if not _clicar_pesquisar_esaj(target_frame):
        try:
            target_frame.keyboard.press("Enter")
        except Exception:
            pass

    fr_res, status = _aguardar_resultado_esaj(page, target_frame, digitos, timeout_seg=14.0, grau=grau)
    if status == "CLICOU_LISTA":
        fr_res, status = _aguardar_resultado_esaj(page, fr_res, digitos, timeout_seg=10.0, grau=grau)
    if status == "TIMEOUT":
        status = "TIMEOUT_DETALHES"
    mensagem = status.split(":", 1)[1] if status.startswith("NAO_ENCONTRADO:") else ""
    return fr_res, status, mensagem


def extrair_dados_esaj(page, numero_processo, uf, grau="1", cliente=""):
    """
    Pesquisa e extrai movimentações de um processo no e-SAJ (1º ou 2º Grau).
    Retorna: (lista_movimentacoes, sucesso_bool)
    """
    digitos = re.sub(r"\D", "", str(numero_processo or ""))
    if len(digitos) != 20:
        print(f"    [ESAJ {uf}] Número de processo inválido: {numero_processo}")
        return [], False

    try:
        fr_res, status, _msg_status = _consultar_e_abrir_processo_esaj(page, digitos, uf=uf, grau=grau)

        if status == "CAMPOS_NAO_LOCALIZADOS":
            print(f"    [AVISO] Campos do processo não localizados no e-SAJ {uf} ({grau}ºG).")
            return [], False

        if status.startswith("NAO_ENCONTRADO:"):
            print(f"    [INFO] Processo {formatar_numero_cnj(digitos)} não encontrado no e-SAJ {uf} ({grau}ºG): {_msg_status}")
            return [], False

        if status != "DETALHES":
            print(f"    [AVISO] Tempo esgotado aguardando detalhes do processo no e-SAJ {uf} ({grau}ºG).")
            return [], False

        movs = _extrair_movimentacoes_esaj(fr_res)
        print(f"    [OK] e-SAJ {uf} ({grau}ºG): {len(movs)} movimentação(ões) extraída(s).")
        return movs, True

    except Exception as e:
        print(f"    [AVISO] Erro ao extrair no e-SAJ {uf} ({grau}ºG): {e}")
        return [], False


def _parse_intervalo_fls_esaj(texto: str):
    match = re.search(
        r"\bp[áa]ginas?\s+([\d.]+)(?:\s*[-–—]\s*([\d.]+))?",
        " ".join(str(texto or "").split()),
        re.IGNORECASE,
    )
    if not match:
        return None
    inicio = int(re.sub(r"\D", "", match.group(1)) or 0)
    fim = int(re.sub(r"\D", "", match.group(2) or match.group(1)) or 0)
    if not inicio or not fim:
        return None
    return (min(inicio, fim), max(inicio, fim))


def _parse_ultima_fls_esaj(valor):
    texto = str(valor or "").strip()
    match = re.search(r"(\d[\d.]*)\s*$", texto)
    if not match:
        return None
    digitos = re.sub(r"\D", "", match.group(1))
    return int(digitos) if digitos else None


def _assinatura_painel_autos_esaj(page):
    try:
        return page.evaluate(r"""() => {
            const fontes = Array.from(document.querySelectorAll('iframe[src], embed[src], object[data]'))
                .map(el => el.getAttribute('src') || el.getAttribute('data') || '')
                .filter(Boolean);
            const texto = document.body ? (document.body.innerText || '') : '';
            return JSON.stringify({fontes, texto: texto.slice(-1200)});
        }""")
    except Exception:
        return ""


def _localizar_botao_modal_esaj(popup, textos_alvo: tuple):
    """Localiza botão/link visível de modal no ESAJ por value/texto (ignora radio/checkbox)."""
    seletores = (
        "input[type='button']",
        "input[type='submit']",
        "button",
        "a",
    )
    alvos = [t.strip().lower() for t in textos_alvo if t]
    frames = [popup.main_frame] + [f for f in popup.frames if f != popup.main_frame]
    for frame in frames:
        for sel in seletores:
            try:
                locs = frame.locator(sel)
                qtd = locs.count()
                for idx in range(qtd):
                    loc = locs.nth(idx)
                    try:
                        if not loc.is_visible():
                            continue
                        val = (loc.get_attribute("value") or "").strip().lower()
                        txt = (loc.inner_text() or "").strip().lower()
                        combinado = val or txt
                        if any(alvo == combinado or alvo in combinado for alvo in alvos):
                            return loc
                    except Exception:
                        continue
            except Exception:
                continue
    return None


def _localizar_em_frames_esaj(popup, seletor_ou_xpath: str):
    """Primeira ocorrência visível do XPath ou seletor CSS no documento principal ou em qualquer frame do popup."""
    s = str(seletor_ou_xpath or "").strip()
    if not s:
        return None
    if s.startswith(("xpath=", "css=")):
        alvo = s
    elif s.startswith(("/", "(")):
        alvo = f"xpath={s}"
    else:
        alvo = s
    frames = [popup.main_frame] + [f for f in popup.frames if f != popup.main_frame]
    for frame in frames:
        try:
            loc = frame.locator(alvo).first
            if loc.count() > 0 and loc.is_visible():
                return loc
        except Exception:
            continue
    return None


def _esaj_linha_marcada(link_el) -> tuple:
    """(marcada, classes) lendo classes do <li> ancestral e do <i> checkbox dentro do <a>."""
    try:
        info = link_el.evaluate(
            r"""(el) => {
                const li = el.closest('li');
                const i = el.querySelector('i');
                return {
                    li: li ? (li.className || '') : '',
                    i: i ? (i.className || '') : '',
                    aria: (li && li.getAttribute('aria-checked')) || el.getAttribute('aria-checked') || '',
                    itexto: i ? (i.textContent || '') : '',
                };
            }"""
        ) or {}
    except Exception:
        return False, ""
    li_cls = str(info.get("li", "") or "")
    i_cls = str(info.get("i", "") or "")
    classes = f"li:[{li_cls}] i:[{i_cls}] aria:{info.get('aria', '')} itexto:{info.get('itexto', '')}".strip()
    aria = str(info.get("aria", "") or "").strip().lower()
    if aria in ("true", "checked", "1"):
        return True, classes
    if aria in ("false", "0"):
        return False, classes
    li_low = li_cls.lower()
    if "jstree-unchecked" in li_low:
        return False, classes
    if "jstree-checked" in li_low:
        return True, classes
    i_low = i_cls.lower()
    itexto = str(info.get("itexto", "") or "").strip().lower()
    if "check_box_outline" in itexto:
        return False, classes
    if "fa-check-square" in i_low or itexto in ("check_box", "check", "done"):
        return True, classes
    if "square-o" in i_low:
        return False, classes
    tokens = re.findall(r"[a-z]+", f"{li_cls} {i_cls}".lower())
    return "checked" in tokens and "unchecked" not in tokens, classes


def _paginas_texto_pdf_esaj(pdf_bytes: bytes) -> list:
    """Textos por página do PDF baixado (leitura local com pypdf)."""
    if not pdf_bytes or pypdf is None:
        return []
    try:
        leitor = pypdf.PdfReader(io.BytesIO(pdf_bytes))
        return [(pg.extract_text() or "").strip() for pg in leitor.pages]
    except Exception as erro:
        print(f"  [ESAJ PDF LOCAL] Falha ao ler PDF baixado com pypdf: {erro}")
        return []


def _baixar_pdf_arvore_esaj(
    popup,
    raiz_arvore,
    itens_download: list,
    uf: str,
    grau: str,
    numero_processo: str,
    pasta_download_pdf: str = None,
    stop_event=None,
) -> tuple:
    """
    Marca os checkboxes das linhas recentes na árvore da Pasta Digital,
    clica em "Baixar PDF", aguarda o modal "Gerando o documento..." ficar
    pronto e clica em "Salvar o documento", capturando o PDF baixado.

    Retorna: (pdf_bytes, caminho_pdf_salvo, erro)
    """
    prefixo = f"  [ESAJ {uf} {grau}ºG DOWNLOAD]"
    digitos = re.sub(r"\D", "", str(numero_processo or ""))

    def _desmarcar_arvore_esaj():
        # 1) Tenta via botão "Nenhuma" visível
        try:
            btn_nenhuma = _localizar_em_frames_esaj(
                popup,
                "a:has-text('Nenhuma'), button:has-text('Nenhuma'), input[value*='Nenhuma' i]",
            )
            if btn_nenhuma is not None and btn_nenhuma.is_visible():
                btn_nenhuma.click(force=True, timeout=3000)
                popup.wait_for_timeout(200)
        except Exception:
            pass
        # 2) Tenta via API jsTree (uncheck_all) no container da árvore
        try:
            raiz_arvore.evaluate(
                """(el) => {
                    if (window.jQuery) {
                        const tree = window.jQuery(el).closest('.jstree');
                        if (tree.length && typeof tree.jstree === 'function') {
                            tree.jstree('uncheck_all');
                        }
                    }
                }"""
            )
            popup.wait_for_timeout(150)
        except Exception:
            pass
        # 3) Fallback por clique em qualquer item ainda marcado
        try:
            marcados = raiz_arvore.locator(
                "li.jstree-checked > a > i.jstree-checkbox, "
                "li.jstree-undetermined > a > i.jstree-checkbox"
            )
            for _ in range(min(marcados.count(), 40)):
                if marcados.count() == 0:
                    break
                try:
                    marcados.nth(0).click(force=True, timeout=2000)
                    popup.wait_for_timeout(120)
                except Exception:
                    break
        except Exception:
            pass

    # Limpa marcações anteriores para baixar apenas o(s) item(ns) atual(is)
    _desmarcar_arvore_esaj()

    # 1) Marcar checkbox de cada linha recente
    for pos, item in enumerate(itens_download):
        if stop_event and stop_event.is_set():
            return b"", "", "Execução interrompida pelo usuário durante a marcação/download do ESAJ."
        try:
            link = raiz_arvore.locator("xpath=./li/ul/li/a").nth(item["indice"])
            marcada, classes = _esaj_linha_marcada(link)
            if pos == 0:
                print(f"{prefixo} classes do 1º checkbox: {classes!r} (marcada={marcada})")
            if marcada:
                print(f"{prefixo} Linha já marcada, mantida: {item['rotulo']}")
                continue
            checkbox = link.locator("xpath=./i[1]").first
            if checkbox.count() == 0:
                checkbox = link.locator("i").first
            if checkbox.count() == 0:
                return b"", "", f"Checkbox não localizado na linha {item['rotulo']!r}."
            checkbox.scroll_into_view_if_needed(timeout=5000)
            checkbox.click(force=True, timeout=5000)
            popup.wait_for_timeout(250)
            print(f"{prefixo} Marcada linha: {item['rotulo']}")
        except Exception as erro_marca:
            return b"", "", f"Falha ao marcar a linha {item.get('rotulo')!r}: {erro_marca}"

    # 2) Clicar em "Baixar PDF"
    botao_baixar = _localizar_em_frames_esaj(popup, XPATH_ESAJ_BAIXAR_PDF)
    if botao_baixar is None:
        return b"", "", f"Botão Baixar PDF não localizado (XPath: {XPATH_ESAJ_BAIXAR_PDF})."
    try:
        botao_baixar.scroll_into_view_if_needed(timeout=5000)
        botao_baixar.click(force=True, timeout=5000)
    except Exception as erro:
        return b"", "", f"Falha ao clicar em Baixar PDF: {erro}"
    print(f"{prefixo} 'Baixar PDF' clicado; aguardando o documento ficar pronto no modal...")

    # 3) Aguardar o modal indicar que o documento foi gerado
    # (Quando vários documentos são selecionados no RJ, aparece antes o botão "Gerar documento")
    texto_pronto = "O documento foi gerado. Você já pode salvá-lo."
    fim_espera = time.monotonic() + TIMEOUT_GERAR_DOCUMENTO_ESAJ_SEG
    pronto = False
    ultimo_clique_gerar = 0.0
    while time.monotonic() < fim_espera:
        if stop_event and stop_event.is_set():
            return b"", "", "Execução interrompida enquanto o ESAJ gerava o documento."
        agora_gerar = time.monotonic()
        if agora_gerar - ultimo_clique_gerar >= 2.0:
            botao_gerar = _localizar_botao_modal_esaj(
                popup, ("continuar", "gerar documento", "gerar")
            )
            if botao_gerar is not None:
                try:
                    popup.wait_for_timeout(250)
                    botao_gerar.scroll_into_view_if_needed(timeout=3000)
                    try:
                        botao_gerar.click(timeout=3000)
                    except Exception:
                        botao_gerar.click(force=True, timeout=3000)
                    ultimo_clique_gerar = time.monotonic()
                    print(f"{prefixo} Botão 'Continuar/Gerar' clicado; aguardando geração...")
                    popup.wait_for_timeout(400)
                except Exception:
                    pass
        for frame in [popup.main_frame] + [f for f in popup.frames if f != popup.main_frame]:
            try:
                loc = frame.locator(f"text={texto_pronto}").first
                if loc.count() > 0 and loc.is_visible():
                    pronto = True
                    break
            except Exception:
                continue
        if pronto:
            break
        popup.wait_for_timeout(500)
    if not pronto:
        return b"", "", (
            f"Modal de geração do PDF não indicou documento pronto em "
            f"{int(TIMEOUT_GERAR_DOCUMENTO_ESAJ_SEG)}s (texto esperado: {texto_pronto!r})."
        )
    print(f"{prefixo} Documento pronto no modal; clicando em 'Salvar o documento'...")

    # 4) Clicar em "Salvar o documento" capturando o download (fallback: resposta interceptada/nova aba)
    botao_salvar = (
        _localizar_em_frames_esaj(popup, "#btnDownloadDocumento")
        or _localizar_botao_modal_esaj(popup, ("salvar o documento", "salvar documento", "salvar"))
        or _localizar_em_frames_esaj(popup, XPATH_ESAJ_SALVAR_DOCUMENTO)
        or _localizar_em_frames_esaj(popup, XPATH_ESAJ_SALVAR_DOCUMENTO_ALT)
    )
    if botao_salvar is None:
        return b"", "", (
            f"Botão 'Salvar o documento' não localizado "
            f"(XPaths: {XPATH_ESAJ_SALVAR_DOCUMENTO} / {XPATH_ESAJ_SALVAR_DOCUMENTO_ALT})."
        )

    pasta_pdf = pasta_download_pdf or os.path.join(os.path.dirname(os.path.abspath(__file__)), "PDFs")
    try:
        os.makedirs(pasta_pdf, exist_ok=True)
    except Exception:
        pass
    timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
    caminho_final = os.path.join(pasta_pdf, f"ESAJ_{uf.upper()}{grau}G_{digitos}_{timestamp}.pdf")

    interceptadas = []

    def _on_response(resp):
        try:
            ct = (resp.headers.get("content-type") or "").lower()
            url_resp = resp.url or ""
            if url_resp.startswith("http") and ("pdf" in ct or "octet-stream" in ct or ".pdf" in url_resp.lower()):
                interceptadas.append(resp)
        except Exception:
            pass

    pdf_bytes = b""
    paginas_antes = set(popup.context.pages)
    try:
        popup.on("response", _on_response)
    except Exception:
        pass
    download = None
    try:
        try:
            with popup.expect_download(timeout=int(TIMEOUT_DOWNLOAD_ESAJ_SEG * 1000)) as dl_info:
                botao_salvar.click(force=True, no_wait_after=True, timeout=5000)
            download = dl_info.value
        except Exception as erro_dl:
            print(f"{prefixo} Sem evento de download ao salvar ({erro_dl}); tentando interceptação/nova aba...")
            download = None

        if download is not None:
            try:
                download.save_as(caminho_final)
                if os.path.exists(caminho_final):
                    with open(caminho_final, "rb") as arq:
                        pdf_bytes = arq.read()
            except Exception:
                caminho_temp = download.path()
                if caminho_temp and os.path.exists(caminho_temp):
                    with open(caminho_temp, "rb") as arq:
                        pdf_bytes = arq.read()

        if not pdf_bytes:
            popup.wait_for_timeout(1500)
            for resp in reversed(interceptadas):
                try:
                    corpo = resp.body() or b""
                    if corpo and b"%PDF" in corpo[:2048]:
                        pdf_bytes = corpo
                        break
                except Exception:
                    continue

        if not pdf_bytes:
            novas = [p for p in popup.context.pages if p not in paginas_antes and not p.is_closed()]
            for pagina_nova in novas:
                candidatas = []
                try:
                    if pagina_nova.url and pagina_nova.url.startswith("http"):
                        candidatas.append(pagina_nova.url)
                    internas = pagina_nova.evaluate(
                        r"""() => Array.from(document.querySelectorAll('iframe[src], embed[src], object[data]'))
                            .map(el => el.src || el.data || el.getAttribute('src') || el.getAttribute('data') || '')
                            .filter(u => u && u.startsWith('http'))"""
                    ) or []
                    candidatas.extend(internas)
                except Exception:
                    pass
                for url_cand in candidatas:
                    try:
                        resp = popup.context.request.get(url_cand, timeout=15000)
                        corpo = resp.body() if resp.ok else b""
                        if corpo and b"%PDF" in corpo[:2048]:
                            pdf_bytes = corpo
                            break
                    except Exception:
                        continue
                if pdf_bytes:
                    break
    finally:
        try:
            popup.remove_listener("response", _on_response)
        except Exception:
            pass
        _desmarcar_arvore_esaj()
        if download is not None:
            try:
                download.delete()
            except Exception:
                pass

    if not pdf_bytes:
        return b"", "", "Nenhum PDF recebido após clicar em 'Salvar o documento' no ESAJ."
    if b"%PDF" not in pdf_bytes[:2048]:
        return b"", "", "O arquivo recebido ao salvar o documento não é um PDF válido."
    if len(pdf_bytes) > 100 * 1024 * 1024:
        return b"", "", f"PDF baixado excede 100 MB ({len(pdf_bytes) // (1024 * 1024)} MB)."

    if not os.path.exists(caminho_final):
        try:
            with open(caminho_final, "wb") as arq:
                arq.write(pdf_bytes)
        except Exception as erro_gravar:
            print(f"{prefixo} Falha ao gravar PDF baixado em disco ({erro_gravar}); seguindo com os bytes em memória.")
            caminho_final = ""
    print(f"{prefixo} PDF baixado: {len(pdf_bytes) // 1024} KB -> {caminho_final or '(sem arquivo)'}")
    return pdf_bytes, caminho_final, ""



def extrair_pasta_digital_esaj(
    page,
    uf: str,
    grau: str,
    numero_processo: str,
    ultima_fls_word,
    cliente: str,
    resultado_extracao: dict,
    ler_conteudo_painel_lateral,
    tipo_processo: str = "RJ",
    stop_event=None,
    ultima_data_word=None,
    pasta_download_pdf: str = None,
) -> bool:
    """Lê os grupos de folhas novos da Pasta Digital e preenche o resultado da receita."""
    if not callable(ler_conteudo_painel_lateral):
        raise ValueError("O e-SAJ precisa receber o leitor compartilhado do painel lateral.")

    popup = None

    def falhar(motivo: str) -> bool:
        resultado_extracao["erro_detalhe"] = motivo
        print(f"  [ESAJ {uf} {grau}ºG | {numero_processo}] {motivo}")
        return False

    try:
        data_corte_word = None
        if str(ultima_data_word or "").strip():
            data_corte_word = parse_data_movimentacao(ultima_data_word)
            if data_corte_word is None:
                return falhar(
                    f"Data de análise no Word inválida no e-SAJ {uf} ({grau}ºG): {ultima_data_word!r}."
                )
            _motivo_data = motivo_data_corte_invalida(ultima_data_word)
            if _motivo_data:
                return falhar(f"{_motivo_data} (e-SAJ {uf} {grau}ºG)")

        def _esaj_deslogado() -> bool:
            try:
                loc_id = page.locator(
                    "a:has-text('Identifique-se'), span:has-text('Identifique-se'), button:has-text('Identifique-se')"
                ).first
                if loc_id.count() > 0 and loc_id.is_visible():
                    return True
            except Exception:
                pass
            return False

        if _esaj_deslogado():
            resultado_extracao["sessao_expirada"] = True
            return falhar(
                f"Sessão não autenticada no e-SAJ {uf} ({grau}ºG) ('Identifique-se' exibido no cabeçalho)."
            )

        botao_autos = None
        for seletor in (
            "#linkPasta",
            "a[href*='abrirPastaDigital']",
            "a:has-text('Visualizar Autos')",
            "a:has-text('Visualizar autos')",
            f"xpath={XPATH_ESAJ_VISUALIZAR_AUTOS}",
        ):
            try:
                candidato = page.locator(seletor).first
                if candidato.count() > 0 and candidato.is_visible():
                    botao_autos = candidato
                    break
            except Exception:
                continue

        if botao_autos is None:
            if _esaj_deslogado():
                resultado_extracao["sessao_expirada"] = True
                return falhar(
                    f"Sessão não autenticada no e-SAJ {uf} ({grau}ºG) ('Identifique-se' exibido no cabeçalho)."
                )
            return falhar(
                f"Link Visualizar Autos não localizado no e-SAJ {uf} ({grau}ºG); "
                f"XPath testado: {XPATH_ESAJ_VISUALIZAR_AUTOS}."
            )

        def _tela_senha_processo_esaj() -> bool:
            try:
                if "#liberarautosporsenha" in (page.url or "").lower() or "#liberarautosporsenha".replace("s", "") in (page.url or "").lower():
                    return True
                txt_modal = (page.locator("body").inner_text(timeout=800) or "").lower()
                return (
                    "senha do processo" in txt_modal
                    or "digite a senha do processo" in txt_modal
                    or "atendendo a resolução 121" in txt_modal
                    or "atendendo a resolucao 121" in txt_modal
                )
            except Exception:
                return False

        if _tela_senha_processo_esaj():
            resultado_extracao["segredo_justica"] = True
            return falhar(
                f"Processo em segredo de justiça / exige senha no e-SAJ {uf} ({grau}ºG) "
                "(tratamento manual necessário)."
            )

        paginas_antes = set(page.context.pages)
        popup = None
        ultimo_erro_popup = None
        for tentar_normal in (True, False):
            alvo_clique = botao_autos
            try:
                if alvo_clique.count() == 0 or not alvo_clique.is_visible():
                    for sel_alt in ("#linkPasta", "a[href*='abrirPastaDigital']", "a:has-text('Visualizar Autos')", "a:has-text('Visualizar autos')"):
                        cand_alt = page.locator(sel_alt).first
                        if cand_alt.count() > 0 and cand_alt.is_visible():
                            alvo_clique = cand_alt
                            break
            except Exception:
                pass
            try:
                alvo_clique.scroll_into_view_if_needed(timeout=3000)
            except Exception:
                pass
            try:
                with page.expect_popup(timeout=int(TIMEOUT_ABRIR_AUTOS_ESAJ_SEG * 1000)) as popup_info:
                    if tentar_normal:
                        alvo_clique.click(timeout=5000)
                    else:
                        alvo_clique.click(force=True, timeout=5000)
                popup = popup_info.value
                break
            except Exception as erro_popup:
                ultimo_erro_popup = erro_popup
                if _tela_senha_processo_esaj():
                    resultado_extracao["segredo_justica"] = True
                    return falhar(
                        f"Processo em segredo de justiça / exige senha no e-SAJ {uf} ({grau}ºG) "
                        "(tratamento manual necessário)."
                    )
                paginas_novas = [p for p in page.context.pages if p not in paginas_antes and not p.is_closed()]
                if paginas_novas:
                    popup = paginas_novas[-1]
                    break
                # Quando o clique navega na mesma aba para abrirPastaDigital.do (retornando a URL em texto puro)
                try:
                    url_atual = (page.url or "").lower()
                    txt_body = (page.locator("body").inner_text(timeout=1500) or "").strip()
                    m_pasta = re.search(r"https?://\S+abrirPastaProcessoDigital\.do\S+", txt_body)
                    if m_pasta or "abrirpastaprocessodigital.do" in url_atual:
                        url_pasta = m_pasta.group(0) if m_pasta else page.url
                        popup = page.context.new_page()
                        popup.goto(url_pasta, wait_until="domcontentloaded", timeout=20000)
                        try:
                            if "abrirpastadigital.do" in url_atual:
                                page.go_back(wait_until="domcontentloaded", timeout=10000)
                        except Exception:
                            pass
                        break
                except Exception:
                    pass
        if popup is None:
            if _tela_senha_processo_esaj():
                resultado_extracao["segredo_justica"] = True
                return falhar(
                    f"Processo em segredo de justiça / exige senha no e-SAJ {uf} ({grau}ºG) "
                    "(tratamento manual necessário)."
                )
            return falhar(
                f"Visualizar Autos não abriu a janela da Pasta Digital no e-SAJ {uf} ({grau}ºG) "
                f"em {int(TIMEOUT_ABRIR_AUTOS_ESAJ_SEG)}s: {ultimo_erro_popup}."
            )

        try:
            popup.wait_for_load_state("domcontentloaded", timeout=15000)
        except Exception as erro_load:
            print(f"  [ESAJ {uf}] DOM da Pasta Digital ainda não confirmou load: {erro_load}")

        raiz_timeline = popup.locator(f"xpath={XPATH_ESAJ_TIMELINE_AUTOS}").first
        try:
            raiz_timeline.wait_for(
                state="visible",
                timeout=int(TIMEOUT_CARREGAR_TIMELINE_ESAJ_SEG * 1000),
            )
        except Exception as erro_timeline:
            return falhar(
                f"Timeline da Pasta Digital não localizada/visível no e-SAJ {uf} ({grau}ºG) "
                f"após {int(TIMEOUT_CARREGAR_TIMELINE_ESAJ_SEG)}s; "
                f"XPath: {XPATH_ESAJ_TIMELINE_AUTOS}. Detalhe: {erro_timeline}."
            )

        # Árvore da Pasta Digital: ul > li (tipo) > ul > li > a (página/grupo, com <i> checkbox).
        # Dependentes/Apensos ficam fora dessa ul e são ignorados.
        raiz_arvore = popup.locator(f"xpath={XPATH_ESAJ_ARVORE_UL}").first
        itens = []
        vistos = set()
        usando_arvore = False
        try:
            if raiz_arvore.count() > 0:
                links_folha = raiz_arvore.locator("xpath=./li/ul/li/a")
                qtd_folha = links_folha.count()
                for indice in range(qtd_folha):
                    link = links_folha.nth(indice)
                    try:
                        rotulo = " ".join((link.inner_text(timeout=1500) or "").split())
                    except Exception:
                        continue
                    intervalo = _parse_intervalo_fls_esaj(rotulo)
                    if not intervalo or intervalo in vistos:
                        continue
                    vistos.add(intervalo)
                    data_item = normalizar_data(rotulo) or ""
                    if not data_item:
                        try:
                            texto_pai = link.evaluate(
                                r"""(el) => {
                                    const li = el.closest('li');
                                    const pai = li && li.parentElement ? li.parentElement.closest('li') : null;
                                    return pai ? (pai.innerText || '') : '';
                                }"""
                            ) or ""
                            data_item = normalizar_data(texto_pai) or ""
                        except Exception:
                            data_item = ""
                    itens.append({
                        "indice": indice,
                        "rotulo": rotulo,
                        "inicio": intervalo[0],
                        "fim": intervalo[1],
                        "data_item": data_item,
                        "arvore": True,
                    })
                usando_arvore = bool(itens)
        except Exception as erro_arvore:
            print(f"  [ESAJ {uf} {grau}ºG] Falha ao ler a árvore da Pasta Digital ({erro_arvore}); usando a timeline.")
            itens = []
            vistos = set()
            usando_arvore = False

        if not usando_arvore:
            # Layout antigo/sem árvore: links de folha sob a timeline (comportamento anterior).
            links = raiz_timeline.locator("a")
            for indice in range(links.count()):
                try:
                    link = links.nth(indice)
                    rotulo = " ".join((link.inner_text(timeout=1500) or "").split())
                except Exception:
                    continue
                intervalo = _parse_intervalo_fls_esaj(rotulo)
                if not intervalo or intervalo in vistos:
                    continue
                vistos.add(intervalo)
                itens.append({
                    "indice": indice,
                    "rotulo": rotulo,
                    "inicio": intervalo[0],
                    "fim": intervalo[1],
                    "data_item": normalizar_data(rotulo) or "",
                    "arvore": False,
                })

        if not itens:
            return falhar(
                f"Nenhum link de folha (ex.: 'Página 2527 - 2530') foi encontrado "
                f"na timeline do e-SAJ {uf} ({grau}ºG)."
            )

        itens.sort(key=lambda item: (item["fim"], item["inicio"]), reverse=True)
        ultima_fls_atual = max(item["fim"] for item in itens)
        ultima_fls_salva = _parse_ultima_fls_esaj(ultima_fls_word)
        resultado_extracao["fls_capturada"] = str(max(ultima_fls_atual, ultima_fls_salva or 0))

        if ultima_fls_salva is not None:
            itens_novos = [item for item in itens if item["fim"] > ultima_fls_salva]
            if not itens_novos:
                resultado_extracao["iguais"] = True
                print(
                    f"  [ESAJ {uf} {grau}ºG] Pasta Digital sem folhas posteriores "
                    f"à fls. {ultima_fls_salva}."
                )
                return True
        else:
            # Sem referência no Word, preserva o comportamento atual de começar pela folha mais recente.
            itens_novos = itens[:1]

        if data_corte_word is not None:
            itens_filtrados_data = [
                item for item in itens_novos
                if not item.get("data_item")
                or movimentacao_no_corte(item["data_item"], ultima_data_word)
            ]
            if not itens_filtrados_data:
                resultado_extracao["iguais"] = True
                print(
                    f"  [ESAJ {uf} {grau}ºG] Nenhum documento na data de corte "
                    f"({ultima_data_word}) ou posterior na Pasta Digital."
                )
                return True
            itens_novos = itens_filtrados_data

        resultado_extracao["iguais"] = False
        pdfs = resultado_extracao.setdefault("pdfs", [])
        referencias_existentes = {
            str(item.get("ref_doc") or "").strip().lower()
            for item in pdfs
            if isinstance(item, dict)
        }
        erros_painel = []

        def _ref_item(item_ref) -> str:
            inicio_ref = (
                max(item_ref["inicio"], ultima_fls_salva + 1)
                if ultima_fls_salva is not None
                else item_ref["inicio"]
            )
            return (
                f"fls. {inicio_ref}"
                if inicio_ref == item_ref["fim"]
                else f"fls. {inicio_ref}-{item_ref['fim']}"
            )

        itens_novos = [
            item for item in itens_novos
            if _ref_item(item).lower() not in referencias_existentes
        ]
        if not itens_novos:
            resultado_extracao["iguais"] = True
            print(
                f"  [ESAJ {uf} {grau}ºG] Folhas recentes já lançadas anteriormente; "
                "nada a baixar/ler."
            )
            return True

        def _deve_ignorar_anexo_esaj(rotulo_doc: str) -> bool:
            txt_n = _normalizar_texto_esaj(rotulo_doc or "")
            if not txt_n:
                return False
            termos_ignorar_sempre = (
                "documento de comprovacao", "documentos de comprovacao",
                "certidao de publicacao", "certidao de disponibilizacao",
                "certidao de envio", "certidao de decurso", "certidao de remessa",
                "certidao djen", "publicacao djen", "termo de juntada",
                "folha de rosto", "capa dos autos",
                "identidade", "carteira de identidade", "documento de identidade",
                "documento de identificacao", "nota fiscal", "notas fiscais",
                "danfe", "nf-e",
            )
            if any(t in txt_n for t in termos_ignorar_sempre):
                return True
            termos_manter = (
                "sisbajud", "renajud", "infojud", "bloqueio", "penhora",
                "relacao de credores", "quadro geral", "plano de recuperacao",
                "certidao", "decisao", "despacho", "sentenca", "acordao",
                "oficio", "alvara", "mandado", "laudo", "parecer",
                "relatorio", "impugnacao", "habilitacao", "contestacao",
                "peticao", "manifestacao", "recurso", "agravo", "embargos",
            )
            if any(t in txt_n for t in termos_manter):
                return False
            termos_pular = (
                "documento de identificacao", "comprovante de endereco",
                "comprovante de residencia", "procuracao", "substabelecimento",
                "contrato social", "estatuto social", "alteracao contratual", "cartao cnpj",
                "guias de recolhimento", "guia de recolhimento", "guia de deposito",
                "boleto", "darf", "gare", "dare", "gru", "preparo", "custas",
                "comprovante de pagamento", "taxa judiciaria", "nota fiscal", "fatura", "duplicata",
                "carta de preposicao", "atos constitutivos", "contrato de honorarios",
                "comprovante de envio", "comprovante de protocolo",
                "outros documentos", "documentos diversos",
            )
            return any(t in txt_n for t in termos_pular)

        # Processa cada bloco de documento separadamente para manter a referência exata de páginas (fls.)
        for pos_item, item in enumerate(itens_novos):
            if stop_event and stop_event.is_set():
                resultado_extracao["interrompido"] = True
                return False

            inicio_novo = max(item["inicio"], ultima_fls_salva + 1) if ultima_fls_salva is not None else item["inicio"]
            ref_doc = (
                f"fls. {inicio_novo}"
                if inicio_novo == item["fim"]
                else f"fls. {inicio_novo}-{item['fim']}"
            )
            if ref_doc.lower() in referencias_existentes:
                continue
            if _deve_ignorar_anexo_esaj(item.get("rotulo") or ""):
                print(f"  [ESAJ ANEXO IGNORADO] {ref_doc} ({item.get('rotulo', '')[:50]}) — anexo burocrático.")
                referencias_existentes.add(ref_doc.lower())
                continue

            assinatura_antes = _assinatura_painel_autos_esaj(popup)
            ja_selecionado = False
            try:
                if item.get("arvore"):
                    link = raiz_arvore.locator("xpath=./li/ul/li/a").nth(item["indice"])
                    try:
                        cls_link = (link.get_attribute("class") or "").lower()
                        ja_selecionado = "jstree-clicked" in cls_link
                    except Exception:
                        ja_selecionado = False
                else:
                    link = raiz_timeline.locator("a").nth(item["indice"])
                link.scroll_into_view_if_needed(timeout=5000)
                try:
                    link.click(timeout=5000)
                except Exception:
                    link.click(force=True, timeout=5000)
            except Exception as erro_click:
                erros_painel.append(f"{item['rotulo']}: falha ao abrir ({erro_click})")
                continue

            painel_atualizado = False
            if ja_selecionado and any(assinatura_antes):
                painel_atualizado = True
            else:
                fim_painel = time.monotonic() + TIMEOUT_ATUALIZAR_PAINEL_ESAJ_SEG
                while time.monotonic() < fim_painel:
                    assinatura_atual = _assinatura_painel_autos_esaj(popup)
                    if assinatura_atual and assinatura_atual != assinatura_antes:
                        painel_atualizado = True
                        break
                    popup.wait_for_timeout(150)
                if not painel_atualizado and pos_item == 0 and any(assinatura_antes):
                    painel_atualizado = True
            if not painel_atualizado:
                erros_painel.append(
                    f"{item['rotulo']}: painel não atualizou em "
                    f"{int(TIMEOUT_ATUALIZAR_PAINEL_ESAJ_SEG)}s"
                )
                continue

            info_painel = {}
            texto = ""
            data_subtitulo = ""
            print(f"  [ESAJ {uf} {grau}ºG] Lendo bloco {ref_doc} ({item['rotulo']})...")
            try:
                try:
                    texto, data_subtitulo = ler_conteudo_painel_lateral(
                        popup,
                        tipo_doc=item["rotulo"],
                        tipo_processo=tipo_processo,
                        nome_empresa=cliente,
                        info_extra=info_painel,
                        permitir_popup_xpath=False,
                    )
                except TypeError:
                    texto, data_subtitulo = ler_conteudo_painel_lateral(
                        popup,
                        tipo_doc=item["rotulo"],
                        tipo_processo=tipo_processo,
                        nome_empresa=cliente,
                        info_extra=info_painel,
                    )
            except Exception as erro_leitura:
                erros_painel.append(f"{item['rotulo']}: falha ao ler o painel ({erro_leitura})")
                continue

            # Se o painel não retornou texto pesquisável e está na árvore, baixa apenas este bloco individualmente
            caminho_pdf_bloco = info_painel.get("caminho_pdf", "") or ""
            if (not texto or texto.strip().startswith("[PDF ESCANEADO")) and usando_arvore:
                pdf_bytes_bloco, caminho_dl_bloco, erro_dl_bloco = _baixar_pdf_arvore_esaj(
                    popup,
                    raiz_arvore,
                    [item],
                    uf,
                    grau,
                    numero_processo,
                    pasta_download_pdf=pasta_download_pdf,
                    stop_event=stop_event,
                )
                if caminho_dl_bloco:
                    caminho_pdf_bloco = caminho_dl_bloco
                    resultado_extracao["caminho_pdf_esaj"] = caminho_dl_bloco
                if pdf_bytes_bloco:
                    pags_bloco = _paginas_texto_pdf_esaj(pdf_bytes_bloco)
                    texto_bloco = "\n".join(pags_bloco).strip()
                    if texto_bloco:
                        if not data_subtitulo:
                            m_dt_bloco = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", texto_bloco)
                            if m_dt_bloco:
                                data_subtitulo = m_dt_bloco.group(1)
                        _dt_bloco_val = parse_data_movimentacao(data_subtitulo)
                        if (
                            data_corte_word is not None
                            and _dt_bloco_val is not None
                            and _dt_bloco_val < data_corte_word
                        ):
                            print(
                                f"  [ESAJ {uf} {grau}ºG] {ref_doc} descartado antes da IA por ser anterior à data do Word "
                                f"({data_subtitulo} < {ultima_data_word})."
                            )
                            continue
                        try:
                            from automacao import resumir_texto_documento_pje
                            resumo_bloco = resumir_texto_documento_pje(
                                texto_bloco,
                                tipo_doc=item.get("rotulo") or "",
                                modulo=tipo_processo,
                            )
                        except Exception:
                            resumo_bloco = ""
                        texto = (
                            str(resumo_bloco).strip()
                            if str(resumo_bloco or "").strip()
                            else f"{item.get('rotulo') or 'Documento'} (sem texto relevante após limpeza)."
                        )
                        print(
                            f"  [ESAJ {uf} {grau}ºG] {ref_doc}: texto obtido e resumido do PDF individual "
                            f"({len(texto_bloco)} -> {len(texto)} caractere(s))."
                        )
                    else:
                        try:
                            from automacao import analisar_scan_pdf_com_ia
                            resumo_scan, data_scan = analisar_scan_pdf_com_ia(
                                pdf_bytes=pdf_bytes_bloco,
                                caminho_pdf=caminho_pdf_bloco,
                                tipo_doc=item.get("rotulo") or "",
                                modulo=tipo_processo,
                            )
                        except Exception:
                            resumo_scan, data_scan = "", ""
                        if resumo_scan:
                            if not data_subtitulo and data_scan:
                                data_subtitulo = data_scan
                            texto = resumo_scan
                            print(
                                f"  [ESAJ {uf} {grau}ºG SCAN GEMINI] {ref_doc}: scan lido via Gemini "
                                f"({len(texto)} caractere(s))."
                            )
                elif erro_dl_bloco:
                    print(f"  [ESAJ {uf} {grau}ºG DOWNLOAD] Bloco {ref_doc}: {erro_dl_bloco}")

            if not texto or texto.strip().startswith("[PDF ESCANEADO"):
                try:
                    from automacao import analisar_documento_tela_com_ia
                    resumo_tela, data_tela = analisar_documento_tela_com_ia(
                        popup,
                        tipo_doc=item.get("rotulo") or "",
                        modulo=tipo_processo,
                        nome_empresa=cliente,
                    )
                    if resumo_tela:
                        texto = resumo_tela
                        if not data_subtitulo and data_tela:
                            data_subtitulo = data_tela
                except Exception as _e_tela_esaj:
                    if type(_e_tela_esaj).__name__ == "ErroApiGeminiAbortar":
                        raise

            data_doc_valida = parse_data_movimentacao(data_subtitulo)
            if (
                data_corte_word is not None
                and data_doc_valida is not None
                and data_doc_valida < data_corte_word
            ):
                print(
                    f"  [ESAJ {uf} {grau}ºG] {ref_doc} descartado por ser anterior à data do Word "
                    f"({data_subtitulo} < {ultima_data_word})."
                )
                continue

            if texto:
                pdfs.append({
                    "data": data_subtitulo or item.get("data_item") or "",
                    "ref_doc": ref_doc,
                    "caminho_pdf": caminho_pdf_bloco,
                    "texto_resumo": texto,
                    "paginas_resumo": [],
                })
                referencias_existentes.add(ref_doc.lower())
                print(f"  [ESAJ {uf} {grau}ºG] Resumo extraído de {ref_doc}: {texto[:85]}...")
            else:
                print(
                    f"  [ESAJ {uf} {grau}ºG] {ref_doc} aberto, mas sem texto pesquisável; "
                    "não é possível confirmar a extração sem OCR."
                )
                erros_painel.append(f"{item['rotulo']}: conteúdo sem texto pesquisável")

        if erros_painel:
            return falhar(
                f"Falha parcial ao percorrer a Pasta Digital do e-SAJ {uf} ({grau}ºG): "
                + "; ".join(erros_painel)
            )

        if data_corte_word is not None and not pdfs:
            resultado_extracao["iguais"] = True

        return True
    except Exception as erro:
        return falhar(f"Erro ao extrair a Pasta Digital no e-SAJ {uf} ({grau}ºG): {erro}")
    finally:
        if popup is not None:
            try:
                if not popup.is_closed():
                    popup.close()
            except Exception:
                pass
        try:
            if not page.is_closed():
                page.bring_to_front()
        except Exception:
            pass


def pesquisar_sem_extracao(
    page,
    numero_processo,
    uf,
    grau="1",
    cliente="",
    sistema_nome=None,
    registrar_falha_localizacao_extracao=None,
    extrair_apenas_digitos=None,
    MSGS_NAO_ENCONTRADO=None,
):
    """
    Pesquisa o processo no e-SAJ sem extrair movimentações.
    Retorna (movimentações, teve_erro_real, motivo_erro).
    """
    digitos = (
        extrair_apenas_digitos(numero_processo)
        if callable(extrair_apenas_digitos)
        else re.sub(r"\D", "", str(numero_processo or ""))
    )

    def registrar_erro(motivo):
        if callable(registrar_falha_localizacao_extracao):
            registrar_falha_localizacao_extracao(
                sistema_nome or "esaj",
                uf,
                grau,
                numero_processo,
                cliente,
                motivo,
                page=page,
            )
        else:
            print(f"    [AVISO] e-SAJ {uf} ({grau}ºG): {motivo}")

    if len(digitos) != 20:
        motivo = f"Número CNJ inválido para consulta no e-SAJ: {numero_processo}."
        registrar_erro(motivo)
        return [], True, motivo

    try:
        _fr_res, status, _msg_status = _consultar_e_abrir_processo_esaj(page, digitos, uf=uf, grau=grau)
        if status == "CAMPOS_NAO_LOCALIZADOS":
            motivo = f"Campos de pesquisa não localizados no e-SAJ {uf} ({grau}ºG)."
            registrar_erro(motivo)
            return [], True, motivo
        if status.startswith("NAO_ENCONTRADO:"):
            motivo = f"Processo {formatar_numero_cnj(digitos)} não localizado no e-SAJ {uf} ({grau}ºG): {_msg_status}"
            print(f"  [ESAJ {uf} {grau}ºG] {motivo}")
            return [], False, f"NAO_ENCONTRADO:{motivo}"
        if status != "DETALHES":
            motivo = f"Resultado da pesquisa não confirmado no e-SAJ {uf} ({grau}ºG) para {numero_processo}."
            registrar_erro(motivo)
            return [], True, motivo
    except Exception as e:
        motivo = f"Erro ao pesquisar no e-SAJ {uf} ({grau}ºG): {e}"
        registrar_erro(motivo)
        return [], True, motivo
    return [], False, None


def _parse_campos_peticao_fallback_esaj(texto: str, cliente: str = "") -> dict:
    dados = {
        "devedor_principal": cliente or "",
        "avalista": "Não consta",
        "garantia": "Não consta",
        "avaliacao_recente": "",
        "valor_causa": "",
    }
    if not texto:
        return dados

    m_val = re.search(
        r"(?:valor\s+da\s+causa|d[áa]-se\s+[àa]\s+causa\s+o\s+valor\s+de)[:\s]*R\$\s*([\d\.,]+)",
        texto,
        re.IGNORECASE,
    )
    if m_val:
        dados["valor_causa"] = f"R$ {m_val.group(1).strip()}"

    m_aval = re.search(
        r"(?:avalista(?:s)?|devedor(?:es)?\s+solid[áa]rio(?:s)?|fiador(?:es)?)[:\s]+([A-ZÀ-Ú][A-ZÀ-Ú\s\.,\-&]{4,120})",
        texto,
        re.IGNORECASE,
    )
    if m_aval:
        aval = re.split(r"(?:inscrit[oa]|cpf|cnpj|portador|residente|\n)", m_aval.group(1), maxsplit=1, flags=re.IGNORECASE)[0]
        aval = aval.strip(" ,.;:-")
        if len(aval) >= 4:
            dados["avalista"] = aval

    m_gar = re.search(
        r"((?:c[ée]dula\s+rural|c[ée]dula\s+de\s+cr[ée]dito|penhor\s+(?:rural|agr[íi]cola|cedular|pecu[áa]rio)|"
        r"hipoteca|aliena[çc][ãa]o\s+fiduci[áa]ria|im[óo]vel\s+rural|fazenda|matr[íi]cula\s+n[º°o\.]*)[^\n\.]{5,240})",
        texto,
        re.IGNORECASE,
    )
    if m_gar:
        dados["garantia"] = " ".join(m_gar.group(1).split()).strip(" ,.;:-")

    m_av_rec = re.search(
        r"(?:avalia[çc][ãa]o|avaliad[oa]\s+em|valor\s+da\s+garantia)[^\nR\$]{0,40}R\$\s*([\d\.,]+)",
        texto,
        re.IGNORECASE,
    )
    if m_av_rec:
        dados["avaliacao_recente"] = f"R$ {m_av_rec.group(1).strip()}"

    return dados


def _esaj_xpath_texto(raiz, xpath: str) -> str:
    """Lê o texto de um XPath em um frame/page, tolerando ausência do nó."""
    try:
        loc = raiz.locator(f"xpath={xpath}").first
        if loc.count() <= 0:
            return ""
        try:
            if not loc.is_visible():
                return ""
        except Exception:
            pass
        return " ".join((loc.inner_text(timeout=1500) or "").split()).strip()
    except Exception:
        return ""


def _esaj_xpath_clicar(raiz, xpath: str) -> bool:
    """Clica em um XPath (toggle) se ele existir e estiver visível."""
    try:
        loc = raiz.locator(f"xpath={xpath}").first
        if loc.count() <= 0 or not loc.is_visible():
            return False
        loc.click(force=True, timeout=2500)
        return True
    except Exception:
        return False


def _extrair_capa_esaj_agro(page, frame=None) -> dict:
    """Extrai os campos 10 (réus), 11 (valor da causa) e 12 (última atividade).

    Usa os XPaths do layout AGRO do e-SAJ e mantém os seletores antigos como
    fallback. A consulta pode estar no frame principal ou em um frame interno.
    """
    dados = {"reus": "", "valor_causa": "", "status_numero": ""}

    raizes = []
    for raiz in (frame, getattr(page, "main_frame", None), page):
        if raiz is not None and all(raiz is not existente for existente in raizes):
            raizes.append(raiz)

    def _esperar(raiz, ms: int = 900):
        try:
            raiz.wait_for_timeout(ms)
        except Exception:
            time.sleep(ms / 1000.0)

    # --- 11) Valor da causa: abre "Dados do processo" se o campo não estiver visível.
    valor = ""
    clicou_dados = False
    for raiz in raizes:
        valor = _esaj_xpath_texto(raiz, XPATHS_ESAJ_AGRO["valor_causa_11"])
        if valor:
            break
    if not valor:
        for raiz in raizes:
            if _esaj_xpath_clicar(raiz, XPATHS_ESAJ_AGRO["toggle_dados_processo"]):
                clicou_dados = True
                _esperar(raiz)
                break
        for raiz in raizes:
            valor = _esaj_xpath_texto(raiz, XPATHS_ESAJ_AGRO["valor_causa_11"])
            if valor:
                break
    dados["valor_causa"] = valor

    # --- 12) Última atividade/status (pode depender do quadro de dados aberto).
    status = ""
    for raiz in raizes:
        status = _esaj_xpath_texto(raiz, XPATHS_ESAJ_AGRO["status_ultima_atividade_12"])
        if status:
            break
    if not status and not clicou_dados:
        for raiz in raizes:
            if _esaj_xpath_clicar(raiz, XPATHS_ESAJ_AGRO["toggle_dados_processo"]):
                _esperar(raiz)
                break
        for raiz in raizes:
            status = _esaj_xpath_texto(raiz, XPATHS_ESAJ_AGRO["status_ultima_atividade_12"])
            if status:
                break
    dados["status_numero"] = status

    # --- 10) Polo passivo: lê todas as linhas da tabela (tr[2], tr[3], ...).
    js_reus = r"""(xpTbody) => {
        let tbody = null;
        try {
            const res = document.evaluate(
                xpTbody, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null
            );
            tbody = res.singleNodeValue;
        } catch (e) { return []; }
        if (!tbody) return [];
        const limpar = (s) => String(s || '').replace(/\s+/g, ' ').trim();
        const reAtivo = /^(?:polo\s+ativo|autor(?:es)?|reqte|requerente|exeqte|exequente|credor(?:es)?|promovente)\b/i;
        const rePassivo = /^(?:polo\s+passivo|r[ée]u(?:s)?|reqd[oa]?s?|requerid[oa]s?|executad[oa]s?|devedor(?:es)?|passiv[oa]?s?|promovid[oa]s?|indiciad[oa]s?|investigad[oa]s?)\b/i;
        const nomes = [];
        let coletando = false;
        const adicionar = (nome) => {
            const t = limpar(nome);
            if (!t || nomes.includes(t)) return;
            if (reAtivo.test(t) || rePassivo.test(t)) return;
            nomes.push(t);
        };
        // A tabela traz o polo ativo nas linhas de cima e o passivo abaixo.
        // Só coletamos a partir do marcador "Polo passivo"/papel passivo.
        for (const tr of tbody.querySelectorAll('tr')) {
            const tds = tr.querySelectorAll('td');
            const linha = limpar(tr.innerText || tr.textContent || '');
            if (!linha) continue;
            if (tds.length < 2) {
                if (/polo\s+passivo|r[ée]us?\s*:/i.test(linha)) coletando = true;
                else if (/polo\s+ativo/i.test(linha)) coletando = false;
                else if (coletando) adicionar(linha);
                continue;
            }
            const papel = limpar(tds[0].innerText || tds[0].textContent || '');
            const nome = limpar(tds[1].innerText || tds[1].textContent || '');
            if (rePassivo.test(papel)) {
                coletando = true;
                adicionar(nome);
                continue;
            }
            if (reAtivo.test(papel)) {
                coletando = false;
                continue;
            }
            if (!nome) continue;
            if (coletando) adicionar(nome);
        }
        if (!nomes.length) {
            // Layout sem papéis/marcadores: a primeira linha com nome é o polo
            // ativo; as seguintes são o polo passivo.
            let indice = 0;
            for (const tr of tbody.querySelectorAll('tr')) {
                const tds = tr.querySelectorAll('td');
                if (tds.length < 2) continue;
                const papel = limpar(tds[0].innerText || tds[0].textContent || '');
                const nome = limpar(tds[1].innerText || tds[1].textContent || '');
                if (!nome) continue;
                if (indice > 0 && !reAtivo.test(papel) && !reAtivo.test(nome)) {
                    adicionar(nome);
                }
                indice += 1;
            }
        }
        return nomes;
    }"""

    nomes = []
    for raiz in raizes:
        try:
            nomes = raiz.evaluate(js_reus, XPATHS_ESAJ_AGRO["tbody_polo_passivo_10"]) or []
        except Exception:
            nomes = []
        if nomes:
            break
    if not nomes:
        for raiz in raizes:
            if _esaj_xpath_clicar(raiz, XPATHS_ESAJ_AGRO["toggle_partes"]):
                _esperar(raiz)
                break
        for raiz in raizes:
            try:
                nomes = raiz.evaluate(
                    js_reus, XPATHS_ESAJ_AGRO["tbody_polo_passivo_10"]
                ) or []
            except Exception:
                nomes = []
            if nomes:
                break
    dados["reus"] = "; ".join(nomes)

    # --- Fallbacks pelos seletores antigos (layouts sem os XPaths acima).
    try:
        info = page.evaluate(
            r"""() => {
                const out = {reus: [], valor_causa: '', status: ''};
                const elVal = document.querySelector(
                    '#valorAcaoProcesso, #valorDaCausa, span[id*="valorAcao"]'
                );
                if (elVal) out.valor_causa = (elVal.innerText || '').trim();
                if (!out.valor_causa) {
                    const mVal = (document.body.innerText || '').match(
                        /Valor\s+da\s+a[çc][ãa]o\s*:?\s*(R\$\s*[\d\.,]+)/i
                    );
                    if (mVal) out.valor_causa = mVal[1].trim();
                }

                const tabs = document.querySelectorAll(
                    '#tablePartesPrincipais tr, #tableTodasPartes tr'
                );
                for (const tr of tabs) {
                    const tds = tr.querySelectorAll('td');
                    if (tds.length < 2) continue;
                    const tipo = (tds[0].innerText || '').trim();
                    const nome = (tds[1].innerText || '').split('\n')[0].trim();
                    if (/Reqd|Executad|R[ée]u|Passiv|Devedor/i.test(tipo) && nome) {
                        if (!out.reus.includes(nome)) out.reus.push(nome);
                    }
                }
                const mov = document.querySelector('span.texto-movimento, .texto-movimento');
                if (mov) out.status = (mov.innerText || '').trim();
                return out;
            }"""
        )
        if info:
            if not dados["reus"] and info.get("reus"):
                dados["reus"] = "; ".join(info.get("reus") or [])
            if not dados["valor_causa"] and info.get("valor_causa"):
                dados["valor_causa"] = info.get("valor_causa") or ""
            if not dados["status_numero"] and info.get("status"):
                dados["status_numero"] = info.get("status") or ""
    except Exception:
        pass
    return dados


def _falha_esaj_agro(
    numero_processo: str,
    uf: str,
    etapa: str,
    estado_consulta: str,
    motivo: str,
) -> dict:
    msg = str(motivo or f"Falha na consulta do processo {numero_processo} no e-SAJ {uf}").strip()
    print(f"  [ESAJ {uf} AGRO - {estado_consulta.upper()}] ({etapa}) {numero_processo}: {msg}")
    return {
        "encontrado": False,
        "numero_processo": numero_processo,
        "sistema": "ESAJ",
        "uf": uf,
        "etapa": etapa,
        "estado_consulta": estado_consulta,
        "motivo": msg,
        "erro": msg,
        "motivo_erro": msg,
        "campos_incompletos": [],
    }


def consultar_processo_esaj_agro(
    page,
    numero_processo: str,
    uf: str,
    grau: str = "1",
    cliente: str = "",
    pasta_ctrs: str = "",
    interpretar_peticao_cb=None,
    servicos=None,
) -> dict:
    """
    Consulta e extrai dados estruturados do e-SAJ para o fluxo AGRO.
    """
    digitos = re.sub(r"\D", "", str(numero_processo or ""))
    if len(digitos) != 20:
        return _falha_esaj_agro(
            numero_processo,
            uf,
            etapa="preparação",
            estado_consulta="consulta não encontrada",
            motivo=f"Número CNJ inválido para {numero_processo} (esperados 20 dígitos, obtidos {len(digitos)}).",
        )

    try:
        print(f"  [ESAJ {uf} {grau}ºG AGRO] Consulta base (mesma do RJ/FL): preparando tela, preenchendo e pesquisando {numero_processo}...")
        fr_res, status, _msg_status = _consultar_e_abrir_processo_esaj(page, digitos, uf=uf, grau=grau)

        if status == "CAMPOS_NAO_LOCALIZADOS":
            return _falha_esaj_agro(
                numero_processo,
                uf,
                etapa="navegação",
                estado_consulta="seletor não localizado",
                motivo=f"Campos de pesquisa não localizados no e-SAJ {uf} ({grau}ºG) para {numero_processo}.",
            )

        if status.startswith("NAO_ENCONTRADO:"):
            return _falha_esaj_agro(
                numero_processo,
                uf,
                etapa="coleta",
                estado_consulta="consulta não encontrada",
                motivo=f"Processo {numero_processo} não localizado no e-SAJ {uf} ({grau}ºG) ({_msg_status}).",
            )

        if status != "DETALHES":
            return _falha_esaj_agro(
                numero_processo,
                uf,
                etapa="coleta",
                estado_consulta="timeout",
                motivo=f"Tempo limite aguardando detalhes do processo {numero_processo} no e-SAJ {uf} ({grau}ºG).",
            )

        capa = _extrair_capa_esaj_agro(page, fr_res)
        movs = _extrair_movimentacoes_esaj(fr_res)
        status_ult = (
            (capa.get("status_numero") or "").strip()
            or (f"{movs[0][0]} - {movs[0][1][:90]}" if movs else "")
        )

        resultado = {
            "encontrado": True,
            "numero_processo": numero_processo,
            "sistema": "ESAJ",
            "uf": uf,
            "etapa": "coleta",
            "estado_consulta": "consultado",
            "motivo": f"Processo {numero_processo} consultado com sucesso no e-SAJ {uf} ({grau}ºG)",
            "reus": capa.get("reus", ""),
            "valor_causa": capa.get("valor_causa", ""),
            "status_numero": status_ult,
            "devedor_principal": cliente or "",
            "avalista": "Não consta",
            "garantia": "Não consta",
            "avaliacao_recente": "",
            "ctr_arquivo": "",
        }

        textos_docs = []
        bytes_ctr_principal = b""
        abriu_ctr = False

        try:
            btn_pasta = None
            for raiz in (fr_res, page):
                for seletor in (
                    f"xpath={XPATH_ESAJ_VISUALIZAR_AUTOS}",
                    "#linkPasta",
                    "a[href*='abrirPastaDigital']",
                    "a:has-text('Visualizar Autos')",
                    "a:has-text('Visualizar autos')",
                ):
                    try:
                        cand = raiz.locator(seletor).first
                        if cand.count() > 0 and cand.is_visible():
                            btn_pasta = cand
                            break
                    except Exception:
                        continue
                if btn_pasta is not None:
                    break

            if btn_pasta is not None:
                abas_antes = set(page.context.pages)
                try:
                    with page.context.expect_page(timeout=8000) as pop:
                        btn_pasta.click(force=True)
                    aba_pasta = pop.value
                except Exception:
                    page.wait_for_timeout(1200)
                    dif = set(page.context.pages) - abas_antes
                    aba_pasta = list(dif)[0] if dif else None

                if aba_pasta is not None:
                    try:
                        aba_pasta.wait_for_load_state("domcontentloaded", timeout=12000)
                        aba_pasta.wait_for_timeout(1200)
                        try:
                            aba_pasta.evaluate(
                                "() => { if (window.scrollTo) window.scrollTo(0, 0); }"
                            )
                        except Exception:
                            pass

                        arvore = aba_pasta.locator(f"xpath={XPATH_ESAJ_ARVORE_UL}").first
                        try:
                            arvore.wait_for(state="visible", timeout=10000)
                        except Exception:
                            pass

                        links_docs = []
                        try:
                            if arvore.count() > 0:
                                folhas = arvore.locator("xpath=./li/ul/li/a")
                                qtd_folhas = min(folhas.count(), 150)
                                for i in range(qtd_folhas):
                                    links_docs.append(folhas.nth(i))
                        except Exception:
                            links_docs = []
                        if not links_docs:
                            links_arvore = aba_pasta.locator("a, span.jstree-anchor, li a")
                            qtd_l = min(links_arvore.count(), 150)
                            for i in range(qtd_l):
                                links_docs.append(links_arvore.nth(i))

                        links_ini = []
                        links_ctr = []
                        for el_l in links_docs:
                            try:
                                txt_l = " ".join(
                                    (el_l.inner_text(timeout=800) or "").split()
                                ).strip()
                            except Exception:
                                continue
                            low_l = txt_l.lower()
                            if not txt_l:
                                continue
                            if any(k in low_l for k in ("petição inicial", "peticao inicial", "inicial")):
                                links_ini.append(el_l)
                            if any(k in low_l for k in ("ctr", "cédula", "cedula", "contrato", "título", "titulo", "garantia")):
                                links_ctr.append(el_l)

                        def _ler_doc_pasta_esaj(el_doc):
                            try:
                                el_doc.scroll_into_view_if_needed(timeout=3000)
                            except Exception:
                                pass
                            try:
                                el_doc.click(force=True, timeout=5000)
                            except Exception:
                                return "", b"", False
                            txt_out = ""
                            pdf_b = b""
                            for _ in range(6):
                                aba_pasta.wait_for_timeout(500)
                                for f_p in [aba_pasta.main_frame] + [f for f in aba_pasta.frames if f != aba_pasta.main_frame]:
                                    try:
                                        tl = f_p.locator(".textLayer")
                                        if tl.count() > 0:
                                            t_tl = "\n".join(tl.all_inner_texts()).strip()
                                            if len(t_tl) > 25:
                                                txt_out = t_tl
                                                break
                                    except Exception:
                                        pass
                                    try:
                                        u_pdf = f_p.evaluate(
                                            r"""() => {
                                                const el = document.querySelector('iframe[src], embed[src], object[data]');
                                                return el ? (el.src || el.data || '') : '';
                                            }"""
                                        )
                                        if u_pdf and u_pdf.startswith("http"):
                                            resp = aba_pasta.context.request.get(u_pdf, timeout=8000)
                                            if resp.ok and b"%PDF" in resp.body()[:2048]:
                                                pdf_b = resp.body()
                                                if not txt_out and pypdf is not None:
                                                    leitor = pypdf.PdfReader(io.BytesIO(pdf_b))
                                                    txt_out = "\n".join(
                                                        (pg.extract_text() or "") for pg in leitor.pages[:25]
                                                    ).strip()
                                    except Exception:
                                        pass
                                if txt_out or pdf_b:
                                    break
                            return txt_out, pdf_b, True

                        # Petição inicial: primeiro pelo nome; se não houver,
                        # usa o primeiro documento da árvore (mais antigo).
                        if links_ini:
                            for el_i in links_ini[:2]:
                                t_i, _, _ = _ler_doc_pasta_esaj(el_i)
                                if t_i:
                                    textos_docs.append(t_i)
                        else:
                            primeiro = None
                            try:
                                primeiro = aba_pasta.locator(
                                    f"xpath={XPATHS_ESAJ_AGRO['primeiro_documento_pasta']}"
                                ).first
                                if primeiro.count() <= 0 or not primeiro.is_visible():
                                    primeiro = links_docs[0] if links_docs else None
                            except Exception:
                                primeiro = links_docs[0] if links_docs else None
                            if primeiro is not None:
                                print(
                                    f"  [ESAJ {uf} AGRO] Lendo o primeiro documento "
                                    "da Pasta Digital..."
                                )
                                t_p, _, _ = _ler_doc_pasta_esaj(primeiro)
                                if t_p:
                                    textos_docs.append(t_p)

                        # O CTR é o último documento lido: pode ser scan (sem
                        # texto), mas o PDF/print é salvo para avaliação manual
                        # do valor da penhora.
                        for el_c in links_ctr[:2]:
                            t_c, b_c, clicou_c = _ler_doc_pasta_esaj(el_c)
                            if clicou_c:
                                abriu_ctr = True
                            if t_c:
                                textos_docs.append(t_c)
                            if b_c and not bytes_ctr_principal:
                                bytes_ctr_principal = b_c

                        if abriu_ctr and pasta_ctrs:
                            os.makedirs(pasta_ctrs, exist_ok=True)
                            nome_safe = re.sub(r"[^A-Za-z0-9_\-]", "_", cliente or "CLIENTE")[:40]
                            if bytes_ctr_principal:
                                cam_ctr = os.path.join(pasta_ctrs, f"CTR_{nome_safe}_{digitos}.pdf")
                                with open(cam_ctr, "wb") as f_out:
                                    f_out.write(bytes_ctr_principal)
                                resultado["ctr_arquivo"] = cam_ctr
                            else:
                                cam_png = os.path.join(pasta_ctrs, f"CTR_{nome_safe}_{digitos}.png")
                                aba_pasta.screenshot(path=cam_png)
                                resultado["ctr_arquivo"] = cam_png
                    finally:
                        try:
                            if not aba_pasta.is_closed():
                                aba_pasta.close()
                        except Exception:
                            pass
                        try:
                            page.bring_to_front()
                        except Exception:
                            pass
        except Exception as e_doc:
            print(f"  [AVISO ESAJ {uf} AGRO] Falha ao ler Pasta Digital: {e_doc}")

        txt_combinado = "\n\n".join(textos_docs).strip()
        if txt_combinado:
            parsed = (
                interpretar_peticao_cb(txt_combinado, cliente=cliente)
                if callable(interpretar_peticao_cb)
                else _parse_campos_peticao_fallback_esaj(txt_combinado, cliente=cliente)
            )
            if isinstance(parsed, dict):
                for campo in ("devedor_principal", "avalista", "garantia", "avaliacao_recente"):
                    if parsed.get(campo):
                        resultado[campo] = parsed[campo]
                if not resultado["valor_causa"] and parsed.get("valor_causa"):
                    resultado["valor_causa"] = parsed["valor_causa"]

        print(
            f"  [ESAJ {uf} AGRO] Processo {numero_processo} | Réus: {resultado['reus'] or '-'} | "
            f"Valor Causa: {resultado['valor_causa'] or '-'} | "
            f"Última mov.: {resultado['status_numero'] or '-'} | "
            f"Devedor: {resultado['devedor_principal'] or '-'}"
        )
        return resultado
    except Exception as e:
        estado_ex = "timeout" if "timeout" in str(e).lower() else "seletor não localizado"
        return _falha_esaj_agro(
            numero_processo,
            uf,
            etapa="coleta",
            estado_consulta=estado_ex,
            motivo=f"Erro ao consultar processo {numero_processo} no e-SAJ {uf} ({grau}ºG): {e}",
        )