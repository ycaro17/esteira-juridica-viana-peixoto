# -*- coding: utf-8 -*-
"""
acessai.py
Módulo de consulta processual via extensão AcessAI (ex.: TJGO).
"""

import html
import io
import os
import re
import time

try:
    import pypdf
except ImportError:
    pypdf = None

from filtro_movimentacoes import movimentacao_no_corte, parse_data_movimentacao

ACESSAI_EXT_ID = "migllecafflikcdhcbefpbfcomjgiabf"
ACESSAI_URL = f"chrome-extension://{ACESSAI_EXT_ID}/painel.html"
TIMEOUT_CONSULTA_ACESSAI_SEG = 35.0
TIMEOUT_DOWNLOAD_ACESSAI_SEG = 20.0


def _formatar_cnj(numero_processo: str) -> str:
    digitos = re.sub(r"\D", "", str(numero_processo or ""))
    if len(digitos) != 20:
        return str(numero_processo or "").strip()
    return f"{digitos[:7]}-{digitos[7:9]}.{digitos[9:13]}.{digitos[13]}.{digitos[14:16]}.{digitos[16:]}"


def obter_ou_abrir_pagina_acessai(context):
    """Localiza a aba aberta da extensão AcessAI ou abre painel.html."""
    for pg in list(context.pages):
        try:
            if not pg.is_closed() and ACESSAI_EXT_ID in (pg.url or "").lower():
                pg.bring_to_front()
                return pg
        except Exception:
            continue

    pg = context.new_page()
    pg.goto(ACESSAI_URL, wait_until="domcontentloaded", timeout=20000)
    pg.wait_for_selector("#numero", state="attached", timeout=15000)
    return pg


def _garantir_login_acessai(context, page) -> bool:
    """Se o AcessAI estiver na tela de login Microsoft 365, clica em #login-entrar e seleciona a conta."""
    try:
        if page.locator("#numero").first.is_visible():
            return True
    except Exception:
        pass

    btn_login = page.locator("#login-entrar").first
    try:
        if btn_login.count() == 0 or not btn_login.is_visible():
            return False
    except Exception:
        return False

    print("  [ACESSAI] Tela de login detectada; clicando em 'Entrar com Microsoft 365'...")
    popup_ms = None
    try:
        with context.expect_page(timeout=10000) as pop_info:
            btn_login.click(timeout=5000)
        popup_ms = pop_info.value
    except Exception:
        try:
            btn_login.click(timeout=5000)
        except Exception:
            pass
        page.wait_for_timeout(1500)
        for pg in reversed(list(context.pages)):
            try:
                if pg != page and not pg.is_closed() and "microsoftonline" in (pg.url or "").lower():
                    popup_ms = pg
                    break
            except Exception:
                continue

    if popup_ms is not None and not popup_ms.is_closed():
        try:
            popup_ms.bring_to_front()
            popup_ms.wait_for_load_state("domcontentloaded", timeout=12000)
        except Exception:
            pass
        # Seleciona a conta Microsoft ("Escolha uma conta" -> @vianapeixoto / Conectado ao Windows)
        fim_ms = time.monotonic() + 20.0
        while time.monotonic() < fim_ms:
            if popup_ms.is_closed():
                break
            try:
                if page.locator("#numero").first.is_visible():
                    break
            except Exception:
                pass
            try:
                conta = popup_ms.locator(
                    "[data-test-id*='@'], div[role='button']:has-text('@'), .table[role='button']:has-text('@')"
                ).locator("visible=true").first
                if conta.count() > 0:
                    print("  [ACESSAI] Selecionando conta Microsoft 365...")
                    conta.click(timeout=5000)
                    popup_ms.wait_for_timeout(1000)
                    continue
                btn_sim = popup_ms.locator("#idSIButton9, input[value='Sim'], button:has-text('Sim'), button:has-text('Aceitar')").locator("visible=true").first
                if btn_sim.count() > 0:
                    btn_sim.click(timeout=4000)
                    popup_ms.wait_for_timeout(1000)
                    continue
            except Exception:
                pass
            time.sleep(0.5)

    try:
        page.bring_to_front()
        page.locator("#numero").first.wait_for(state="visible", timeout=15000)
        print("  [ACESSAI] Login Microsoft 365 concluído.")
        return True
    except Exception:
        return False


def _selecionar_tribunal_acessai(page, uf: str = "GO") -> None:
    """Seleciona o tribunal (ex.: TJGO) e a OAB correspondente no cabeçalho do AcessAI."""
    uf_up = str(uf or "GO").strip().upper()
    alvo_tj = f"TJ{uf_up}"
    alvo_oab = f"OAB {uf_up}"
    try:
        page.evaluate(
            """({ alvoTj, alvoOab }) => {
                const selects = Array.from(document.querySelectorAll('header select, select'));
                for (const sel of selects) {
                    const opts = Array.from(sel.options || []);
                    const optTj = opts.find(o => (o.text || o.value || '').toUpperCase().includes(alvoTj));
                    if (optTj && sel.value !== optTj.value) {
                        sel.value = optTj.value;
                        sel.dispatchEvent(new Event('change', { bubbles: true }));
                        continue;
                    }
                    const optOab = opts.find(o => (o.text || o.value || '').toUpperCase().includes(alvoOab));
                    if (optOab && sel.value !== optOab.value) {
                        sel.value = optOab.value;
                        sel.dispatchEvent(new Event('change', { bubbles: true }));
                    }
                }
            }""",
            {"alvoTj": alvo_tj, "alvoOab": alvo_oab},
        )
        page.wait_for_timeout(200)
    except Exception:
        pass


def _extrair_texto_pdf_bytes(pdf_bytes: bytes) -> str:
    if not pdf_bytes:
        return ""
    if b"%PDF" not in pdf_bytes[:2048]:
        try:
            txt_raw = pdf_bytes.decode("utf-8", errors="ignore")
            if "<" in txt_raw and ">" in txt_raw:
                txt_sem_script = re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", txt_raw, flags=re.IGNORECASE | re.DOTALL)
                txt_limpo = html.unescape(re.sub(r"<[^>]+>", " ", txt_sem_script))
                txt_limpo = re.sub(r"\s+", " ", txt_limpo).strip()
                if len(txt_limpo) >= 15:
                    return txt_limpo
        except Exception:
            pass
        return ""
    if pypdf is None:
        return ""
    try:
        leitor = pypdf.PdfReader(io.BytesIO(pdf_bytes))
        total = len(leitor.pages)
        indices = (
            list(range(total))
            if total <= 25
            else sorted(set(list(range(15)) + [total // 2 - 1, total // 2] + list(range(max(0, total - 5), total))))
        )
        return "\n".join((leitor.pages[i].extract_text() or "").strip() for i in indices).strip()
    except Exception:
        return ""


def _salvar_pdf_acessai(pdf_bytes: bytes, pasta_pdfs: str, uf: str, id_ev: str, codigo_doc: str) -> str:
    if not pdf_bytes or not pasta_pdfs:
        return ""
    try:
        os.makedirs(pasta_pdfs, exist_ok=True)
        cod_limpo = re.sub(r"[^0-9A-Za-z._-]", "_", str(codigo_doc or id_ev))
        nome = f"ACESSAI_{uf.upper()}_{id_ev}_{cod_limpo}_{int(time.time())}.pdf"
        caminho = os.path.join(pasta_pdfs, nome)
        with open(caminho, "wb") as f:
            f.write(pdf_bytes)
        return caminho
    except Exception:
        return ""


def _parse_id_int(id_str: str) -> int:
    m = re.search(r"\d+", str(id_str or ""))
    return int(m.group(0)) if m else -1


def consultar_processo_acessai(
    context,
    numero_processo: str,
    uf: str = "GO",
    proc_info: dict = None,
    cliente: str = "",
    ultima_data_word: str = "",
    ultimo_id_word: str = "",
    ids_vistos_snapshot=None,
    pasta_pdfs: str = "",
    modulo: str = "RJ",
    resumir_fn=None,
    stop_event=None,
    retomar_event=None,
    aguardar_retomada_cb=None,
    modo_cloudflare: str = "PAUSAR",
) -> dict:
    """
    Consulta um processo na extensão AcessAI, lê a Timeline, baixa PDFs novos,
    gera resumos e devolve um dict compatível com _montar_linhas_word_receita.
    """
    cnj = _formatar_cnj(numero_processo)
    digitos = re.sub(r"\D", "", cnj)
    uf_up = str(uf or "GO").strip().upper()
    ids_snapshot_set = {str(x).strip() for x in (ids_vistos_snapshot or []) if str(x).strip()}
    resultado = {
        "pdfs": [],
        "id_capturado": None,
        "fls_capturada": None,
        "iguais": False,
        "sem_processo": False,
        "ids_vistos": [],
        "refs_vistas": [],
        "erro_detalhe": "",
    }

    page = obter_ou_abrir_pagina_acessai(context)
    page.bring_to_front()
    _garantir_login_acessai(context, page)
    _selecionar_tribunal_acessai(page, uf=uf_up)

    campo = page.locator("#numero").first
    try:
        campo.wait_for(state="visible", timeout=10000)
    except Exception:
        resultado["erro_detalhe"] = (
            "AcessAI não exibiu o campo #numero após login (verifique a extensão AcessAI)."
        )
        return resultado
    campo.fill("")
    campo.fill(cnj)
    page.wait_for_timeout(150)

    btn_consultar = page.locator("#consultar").first
    if btn_consultar.count() > 0 and btn_consultar.is_disabled():
        try:
            campo.click()
            campo.fill("")
            campo.type(digitos, delay=10)
            campo.evaluate("el => { el.dispatchEvent(new Event('input', {bubbles: true})); el.dispatchEvent(new Event('change', {bubbles: true})); }")
            page.wait_for_timeout(300)
        except Exception:
            pass
    try:
        btn_consultar.click(timeout=8000)
    except Exception as e_clk:
        resultado["erro_detalhe"] = f"Botão Consultar do AcessAI indisponível/desabilitado: {e_clk}"
        return resultado
    print(f"  [ACESSAI {uf_up}] Consultando {cnj}...")

    # Aguarda o cabeçalho do processo correspondente ou mensagem de não localizado
    fim = time.monotonic() + TIMEOUT_CONSULTA_ACESSAI_SEG
    carregou = False
    while time.monotonic() < fim:
        if stop_event and stop_event.is_set():
            resultado["erro_detalhe"] = "Execução interrompida pelo usuário."
            return resultado
        try:
            estado = page.evaluate(
                """(digitosAlvo) => {
                    const txt = document.body ? (document.body.innerText || '') : '';
                    const txtDig = txt.replace(/\\D/g, '');
                    const temProc = txt.includes('PROCESSO Nº') && txtDig.includes(digitosAlvo);
                    const qtdEventos = document.querySelectorAll('.evento').length;
                    const txtLow = txt.toLowerCase();
                    const naoAchou = (
                        txtLow.includes('não encontrado')
                        || txtLow.includes('nao encontrado')
                        || txtLow.includes('não localizado')
                        || txtLow.includes('nao localizado')
                        || txtLow.includes('nenhum processo')
                    );
                    const carregando = txtLow.includes('carregando') || txtLow.includes('consultando');
                    const temCf = (
                        txtLow.includes('verificação necessária')
                        || txtLow.includes('verificacao necessaria')
                        || txtLow.includes('confirme abaixo para continuar')
                    );
                    return { temProc, qtdEventos, naoAchou, carregando, temCf, txt: txt.slice(0, 300) };
                }""",
                digitos,
            )
            if estado.get("temCf"):
                if str(modo_cloudflare or "PAUSAR").strip().upper() == "PULAR":
                    resultado["erro_detalhe"] = f"Verificação Cloudflare detectada no AcessAI ({uf_up}); pulado conforme configuração."
                    return resultado
                print(f"  [ACESSAI {uf_up}] Verificação Cloudflare detectada; aguardando confirmação manual na tela da extensão...")
                if callable(aguardar_retomada_cb):
                    aguardar_retomada_cb(f"Cloudflare/Turnstile no AcessAI ({uf_up}) — confirme na extensão e retome.")
                    if retomar_event is not None:
                        retomar_event.wait(timeout=180)
                    fim = time.monotonic() + TIMEOUT_CONSULTA_ACESSAI_SEG
                else:
                    # Aguarda na janela visível até o usuário concluir ou cancelar
                    page.wait_for_timeout(1500)
                    fim = max(fim, time.monotonic() + 15.0)
                continue
            if estado.get("naoAchou") and not estado.get("carregando"):
                resultado["sem_processo"] = True
                print(f"  [ACESSAI {uf_up}] Processo {cnj} não localizado no tribunal.")
                return resultado
            if estado.get("temProc") and (estado.get("qtdEventos", 0) > 0 or not estado.get("carregando")):
                carregou = True
                break
        except Exception:
            pass
        page.wait_for_timeout(350)

    if not carregou:
        resultado["erro_detalhe"] = f"Timeout de {int(TIMEOUT_CONSULTA_ACESSAI_SEG)}s aguardando resultado do processo {cnj} no AcessAI ({uf_up})."
        return resultado

    # Garante que a aba Timeline está selecionada
    try:
        aba_tl = page.locator("button:has-text('Timeline'), [role='tab']:has-text('Timeline'), a:has-text('Timeline')").first
        if aba_tl.count() > 0 and aba_tl.is_visible():
            aba_tl.click(timeout=2000)
            page.wait_for_timeout(250)
    except Exception:
        pass

    eventos = page.evaluate(
        """() => {
            const cards = Array.from(document.querySelectorAll('.evento'));
            return cards.map((card, idx) => {
                const topoSpans = Array.from(card.querySelectorAll('.topo > span'));
                const idRaw = topoSpans[0] ? (topoSpans[0].innerText || '').trim() : '';
                const dataRaw = topoSpans[1] ? (topoSpans[1].innerText || '').trim() : '';
                const tipo = card.querySelector('.tipo') ? (card.querySelector('.tipo').innerText || '').trim() : '';
                const descs = Array.from(card.querySelectorAll('.desc'))
                    .map(d => (d.innerText || '').trim())
                    .filter(Boolean);
                const docs = Array.from(card.querySelectorAll('.doc')).map((docEl, dIdx) => {
                    const codEl = docEl.querySelector('.codigo');
                    const codigo = codEl ? (codEl.innerText || '').trim() : '';
                    const infoEl = docEl.querySelector('.info');
                    const infoTxt = infoEl ? (infoEl.innerText || '').trim() : '';
                    const btn = docEl.querySelector('button.icone-botao, button[title^="Baixar"]');
                    const titleBtn = btn ? (btn.getAttribute('title') || '') : '';
                    return { idx_doc: dIdx, codigo, info: infoTxt, title_btn: titleBtn, tem_btn: Boolean(btn) };
                });
                return { idx_card: idx, id_raw: idRaw, data_raw: dataRaw, tipo, descs, docs };
            });
        }"""
    ) or []

    if not eventos:
        resultado["sem_processo"] = True
        print(f"  [ACESSAI {uf_up}] Nenhum evento retornado na Timeline para {cnj}.")
        return resultado

    # Extrai ID e data normalizada de cada evento
    for ev in eventos:
        m_id = re.search(r"\d+", ev.get("id_raw") or "")
        ev["id_ev"] = m_id.group(0) if m_id else ""
        m_dt = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", ev.get("data_raw") or "")
        ev["data"] = m_dt.group(1) if m_dt else ""
        ev["descricao"] = " | ".join([p for p in [ev.get("tipo"), *ev.get("descs", [])] if p])

    id_mais_recente = next((ev["id_ev"] for ev in eventos if ev.get("id_ev")), None)
    resultado["id_capturado"] = id_mais_recente
    resultado["ids_vistos"] = [ev["id_ev"] for ev in eventos if ev.get("id_ev")][:30]

    id_word_int = _parse_id_int(ultimo_id_word)
    data_word_dt = parse_data_movimentacao(ultima_data_word) if ultima_data_word else None

    eventos_novos = []
    for ev in eventos:
        id_ev = ev.get("id_ev") or ""
        id_ev_int = _parse_id_int(id_ev)
        if id_ev and id_ev in ids_snapshot_set:
            continue
        if id_word_int >= 0 and id_ev_int >= 0:
            if id_ev_int <= id_word_int:
                continue
        elif data_word_dt is not None and ev.get("data"):
            if not movimentacao_no_corte(ev["data"], ultima_data_word):
                continue
        eventos_novos.append(ev)

    # Se não há referência anterior no Word, pega apenas o(s) evento(s) da data mais recente
    if id_word_int < 0 and data_word_dt is None and eventos_novos:
        dt_topo = eventos_novos[0].get("data") or ""
        if dt_topo:
            eventos_novos = [ev for ev in eventos_novos if ev.get("data") == dt_topo][:5]
        else:
            eventos_novos = eventos_novos[:3]

    print(
        f"  [ACESSAI {uf_up}] Timeline: {len(eventos)} evento(s); "
        f"último=#{id_mais_recente or '-'}; Word ID={ultimo_id_word or '-'}; "
        f"novos={len(eventos_novos)}."
    )

    if not eventos_novos:
        resultado["iguais"] = True
        return resultado

    # Para cada evento novo, baixa PDFs (quando houver) ou usa a descrição do evento
    for ev in reversed(eventos_novos):
        if stop_event and stop_event.is_set():
            break
        id_ev = ev.get("id_ev") or id_mais_recente or ""
        dt_ev = ev.get("data") or ""
        desc_acessai = str(ev.get("descricao") or "").strip()
        if desc_acessai:
            try:
                from automacao import corresponde_lista_pertinente_local
                if not corresponde_lista_pertinente_local(desc_acessai):
                    print(
                        f"  [ACESSAI FORA DA LISTA] Ev. {id_ev} ({desc_acessai[:60]}) "
                        "— não pertinente na timeline; ignorado sem baixar."
                    )
                    continue
            except Exception:
                pass
        docs = [d for d in (ev.get("docs") or []) if d.get("tem_btn")]
        if not docs:
            resultado["pdfs"].append({
                "data": dt_ev,
                "id_mov": id_ev,
                "ref_doc": f"Ev. #{id_ev}" if id_ev else "AcessAI",
                "caminho_pdf": "",
                "texto_resumo": ev.get("descricao") or "",
                "paginas_resumo": [],
            })
            continue

        for doc_item in docs:
            try:
                import automacao as _svc_ac
                if getattr(_svc_ac, "watchdog_ativo_expirou", lambda: False)():
                    raise RuntimeError("TIMEOUT_PROCESSO_60S")
                if hasattr(_svc_ac, "pulsar_watchdog_progresso"):
                    _svc_ac.pulsar_watchdog_progresso(f"AcessAI {uf_up}: doc {doc_item.get('codigo') or id_ev}")
            except RuntimeError:
                raise
            except Exception:
                pass
            cod = doc_item.get("codigo") or f"{id_ev}"
            title_btn = doc_item.get("title_btn") or f"Baixar {cod}"
            pdf_bytes = b""
            caminho_salvo = ""
            try:
                btn_dl = page.locator(f"button.icone-botao[title='{title_btn}']").first
                if btn_dl.count() == 0:
                    btn_dl = page.locator(".evento").nth(ev["idx_card"]).locator(".doc").nth(doc_item["idx_doc"]).locator("button.icone-botao").first
                if btn_dl.count() > 0:
                    if btn_dl.is_disabled():
                        print(f"  [ACESSAI {uf_up}] Botão {cod} desabilitado no portal (sem arquivo/acesso); pulando.")
                    else:
                        btn_dl.scroll_into_view_if_needed(timeout=3000)
                        with page.expect_download(timeout=int(TIMEOUT_DOWNLOAD_ACESSAI_SEG * 1000)) as dl_info:
                            btn_dl.click(timeout=5000)
                        dl = dl_info.value
                        try:
                            caminho_tmp = dl.path()
                            if caminho_tmp and os.path.exists(caminho_tmp):
                                with open(caminho_tmp, "rb") as f:
                                    pdf_bytes = f.read()
                        finally:
                            try:
                                dl.delete()
                            except Exception:
                                pass
            except Exception as e_dl:
                print(f"  [ACESSAI {uf_up}] Falha ao baixar {cod}: {e_dl}")

            eh_pdf_real = bool(pdf_bytes and b"%PDF" in pdf_bytes[:2048])
            texto_pdf = _extrair_texto_pdf_bytes(pdf_bytes) if pdf_bytes else ""
            if eh_pdf_real:
                caminho_salvo = _salvar_pdf_acessai(pdf_bytes, pasta_pdfs, uf_up, id_ev, cod)

            resumo_doc = ""
            if texto_pdf and callable(resumir_fn):
                try:
                    resumo_doc = resumir_fn(texto_pdf, ev.get("tipo") or "", modulo)
                except Exception:
                    resumo_doc = ""
            elif eh_pdf_real and not texto_pdf:
                try:
                    from automacao import analisar_scan_pdf_com_ia
                    resumo_doc, _ = analisar_scan_pdf_com_ia(
                        pdf_bytes=pdf_bytes,
                        caminho_pdf=caminho_salvo,
                        tipo_doc=ev.get("tipo") or "",
                        modulo=modulo,
                    )
                except Exception:
                    resumo_doc = ""
            if not resumo_doc:
                resumo_doc = ev.get("descricao") or doc_item.get("info") or f"Documento {cod}"

            resultado["pdfs"].append({
                "data": dt_ev,
                "id_mov": id_ev,
                "ref_doc": f"Ev. #{id_ev} ({cod})" if id_ev else cod,
                "caminho_pdf": caminho_salvo,
                "texto_resumo": resumo_doc,
                "paginas_resumo": [],
            })

    return resultado
