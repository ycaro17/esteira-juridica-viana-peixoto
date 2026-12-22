# -*- coding: utf-8 -*-
"""
tjse_portal.py
Módulo de consulta no Portal do Advogado do TJSE (guia anônima/InPrivate).
"""

import io
import os
import re
import shutil
import subprocess
import tempfile
import time
import urllib.request

try:
    import pypdf
except ImportError:
    pypdf = None

from filtro_movimentacoes import movimentacao_no_corte, parse_data_movimentacao

TJSE_PORTAL_URL = "https://www.tjse.jus.br/portaldoadvogado/"
TJSE_INDEX_URL = "https://www.tjse.jus.br/tjnet/portaladv/index.wsp"
TJSE_CONSULTA_URL = "https://www.tjse.jus.br/tjnet/portaladv/consultas/numProcessoUnico.wsp"

_CTX_ANON_TJSE = None
_PAGINA_TJSE = None
_BROWSER_ANON_TJSE = None


def _localizar_edge_exe() -> str:
    candidatos = (
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    )
    return next((c for c in candidatos if os.path.exists(c)), "msedge.exe")


def _formatar_cnj(numero_processo: str) -> str:
    digitos = re.sub(r"\D", "", str(numero_processo or ""))
    if len(digitos) != 20:
        return str(numero_processo or "").strip()
    return f"{digitos[:7]}-{digitos[7:9]}.{digitos[9:13]}.{digitos[13]}.{digitos[14:16]}.{digitos[16:]}"


def _extrair_texto_pdf_bytes(pdf_bytes: bytes) -> str:
    if not pdf_bytes or pypdf is None:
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


def _salvar_pdf_tjse(pdf_bytes: bytes, pasta_pdfs: str, id_mov: str, nome_doc: str = "") -> str:
    if not pdf_bytes or not pasta_pdfs:
        return ""
    try:
        os.makedirs(pasta_pdfs, exist_ok=True)
        nome_limpo = re.sub(r"[^0-9A-Za-z._-]", "_", str(nome_doc or id_mov))[:40]
        nome = f"TJSE_{id_mov}_{nome_limpo}_{int(time.time())}.pdf"
        caminho = os.path.join(pasta_pdfs, nome)
        with open(caminho, "wb") as f:
            f.write(pdf_bytes)
        return caminho
    except Exception:
        return ""


def _obter_contexto_anonimo_tjse(context_principal, playwright_inst=None):
    """Abre um Microsoft Edge dedicado em modo InPrivate (porta 9223) isolado da sessão normal."""
    global _CTX_ANON_TJSE, _PAGINA_TJSE, _BROWSER_ANON_TJSE

    if _CTX_ANON_TJSE is not None:
        try:
            _ = _CTX_ANON_TJSE.pages
            return _CTX_ANON_TJSE
        except Exception:
            _CTX_ANON_TJSE = None
            _PAGINA_TJSE = None
            _BROWSER_ANON_TJSE = None

    if playwright_inst is not None:
        # Tenta conectar se já houver Edge InPrivate rodando na 9223
        for ja_aberto in (True, False):
            if not ja_aberto:
                perfil_tmp = os.path.join(tempfile.gettempdir(), "viana_tjse_inprivate")
                try:
                    if os.path.isdir(perfil_tmp):
                        shutil.rmtree(perfil_tmp, ignore_errors=True)
                    os.makedirs(perfil_tmp, exist_ok=True)
                except Exception:
                    pass
                exe = _localizar_edge_exe()
                subprocess.Popen(
                    [
                        exe,
                        "--inprivate",
                        "--remote-debugging-port=9223",
                        f"--user-data-dir={perfil_tmp}",
                        "--no-first-run",
                        "--no-default-browser-check",
                        TJSE_PORTAL_URL,
                    ],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
            fim_cdp = time.monotonic() + (1.5 if ja_aberto else 12.0)
            pronto_9223 = False
            while time.monotonic() < fim_cdp:
                try:
                    with urllib.request.urlopen("http://127.0.0.1:9223/json/version", timeout=0.8) as r:
                        if r.status == 200:
                            pronto_9223 = True
                            break
                except Exception:
                    time.sleep(0.3)
            if pronto_9223:
                try:
                    _BROWSER_ANON_TJSE = playwright_inst.chromium.connect_over_cdp("http://127.0.0.1:9223")
                    if _BROWSER_ANON_TJSE.contexts:
                        _CTX_ANON_TJSE = _BROWSER_ANON_TJSE.contexts[0]
                        return _CTX_ANON_TJSE
                except Exception:
                    pass

    return context_principal


def _esta_logado_tjse(page) -> bool:
    try:
        url_l = (page.url or "").lower()
        if "index.wsp" in url_l or "numprocessounico.wsp" in url_l:
            return True
        for fr in [page.main_frame] + list(page.frames):
            if fr.locator("#selectedOAB, a[href*='numProcessoUnico.wsp'], #numeroUnico").count() > 0:
                return True
    except Exception:
        pass
    return False


def _selecionar_oab_se(page) -> None:
    """Seleciona a OAB 858A/SE no popup 'Escolha uma OAB' caso esteja visível."""
    for fr in [page.main_frame] + list(page.frames):
        try:
            sel = fr.locator("#selectedOAB, select[name='tmp_selectedOAB']").first
            if sel.count() > 0 and sel.is_visible():
                try:
                    sel.select_option(value="858#A#SE")
                except Exception:
                    sel.select_option(index=1)
                page.wait_for_timeout(150)
                btn = fr.locator("#submitChoice, button:has-text('Enviar')").first
                if btn.count() > 0 and btn.is_visible():
                    btn.click(timeout=5000)
                    page.wait_for_timeout(800)
                return
        except Exception:
            continue


def _garantir_sessao_tjse(
    context_principal,
    aguardar_retomada_cb=None,
    retomar_event=None,
    stop_event=None,
    playwright_inst=None,
):
    """Abre o Portal do Advogado TJSE na guia anônima e aguarda login + captcha se necessário."""
    global _PAGINA_TJSE
    ctx = _obter_contexto_anonimo_tjse(context_principal, playwright_inst=playwright_inst)

    if _PAGINA_TJSE is not None and not _PAGINA_TJSE.is_closed():
        page = _PAGINA_TJSE
    else:
        page = None
        for pg in list(ctx.pages):
            try:
                if not pg.is_closed() and "tjse.jus.br" in (pg.url or "").lower():
                    page = pg
                    break
            except Exception:
                continue
        if page is None:
            page = ctx.new_page()
            page.goto(TJSE_PORTAL_URL, wait_until="domcontentloaded", timeout=25000)
        _PAGINA_TJSE = page

    page.bring_to_front()
    if not _esta_logado_tjse(page):
        print("  [TJSE PORTAL] Aguardando login manual + CAPTCHA na guia anônima...")
        if callable(aguardar_retomada_cb) and retomar_event is not None:
            retomar_event.clear()
            aguardar_retomada_cb(
                "Faça o login com CPF, Senha e CAPTCHA no Portal do Advogado TJSE (guia anônima) "
                "e clique em Retomar."
            )
            while not retomar_event.is_set():
                if stop_event and stop_event.is_set():
                    return None, None
                time.sleep(0.3)
        else:
            fim = time.monotonic() + 180.0
            while time.monotonic() < fim:
                if stop_event and stop_event.is_set():
                    return None, None
                if _esta_logado_tjse(page):
                    break
                time.sleep(0.5)

    _selecionar_oab_se(page)
    return ctx, page


def _abrir_consulta_numero_unico(page):
    """Navega pelo menu Consultas -> Número Único e retorna o frame do formulário."""
    _selecionar_oab_se(page)
    for fr in [page.main_frame] + list(page.frames):
        try:
            if fr.locator("#numeroUnico").count() > 0 and fr.locator("#numeroUnico").first.is_visible():
                return fr
        except Exception:
            continue

    # Tenta clicar em Consultas -> Número Único no menu lateral
    for fr in [page.main_frame] + list(page.frames):
        try:
            link_nu = fr.locator("a[href*='numProcessoUnico.wsp']").first
            if link_nu.count() > 0:
                if not link_nu.is_visible():
                    cons = fr.locator("summary:has-text('Consultas')").first
                    if cons.count() > 0 and cons.is_visible():
                        cons.click(timeout=3000)
                        page.wait_for_timeout(200)
                if link_nu.is_visible():
                    link_nu.click(timeout=5000)
                    page.wait_for_timeout(800)
                    break
        except Exception:
            continue

    for _ in range(15):
        for fr in [page.main_frame] + list(page.frames):
            try:
                if fr.locator("#numeroUnico").count() > 0 and fr.locator("#numeroUnico").first.is_visible():
                    return fr
            except Exception:
                continue
        page.wait_for_timeout(300)

    # Fallback direto no mainFrame ou na página
    try:
        frame_main = page.frame(name="mainFrame")
        if frame_main is not None:
            frame_main.goto(TJSE_CONSULTA_URL, wait_until="domcontentloaded", timeout=15000)
            page.wait_for_timeout(500)
            if frame_main.locator("#numeroUnico").count() > 0:
                return frame_main
    except Exception:
        pass
    return None


def _capturar_pdf_anexo_tjse(ctx, page_anexos) -> list:
    """Clica nos links lerDocumento(...) dentro do popup de anexos e captura os PDFs."""
    pdfs_capturados = []
    links = page_anexos.locator("a[href*='lerDocumento']")
    qtd = links.count()
    for i in range(qtd):
        link = links.nth(i)
        nome_doc = ""
        try:
            nome_doc = (link.inner_text(timeout=1500) or "").strip()
        except Exception:
            nome_doc = f"anexo_{i + 1}.pdf"

        pdf_bytes = b""
        respostas_pdf = []
        dl_capturado = {"dl": None}
        paginas_abertas = []

        def _on_resp(resp):
            try:
                ct = (resp.headers.get("content-type") or "").lower()
                if "pdf" in ct or "octet-stream" in ct or "consultablobservlet" in (resp.url or "").lower():
                    respostas_pdf.append(resp)
            except Exception:
                pass

        def _on_dl(dl):
            if dl_capturado["dl"] is None:
                dl_capturado["dl"] = dl

        def _on_pg(pg):
            paginas_abertas.append(pg)
            pg.on("response", _on_resp)
            pg.on("download", _on_dl)

        page_anexos.on("response", _on_resp)
        page_anexos.on("download", _on_dl)
        ctx.on("page", _on_pg)
        try:
            link.click(timeout=5000)
            fim = time.monotonic() + 15.0
            while time.monotonic() < fim:
                if dl_capturado["dl"] is not None:
                    break
                achou_resp = False
                for r in list(respostas_pdf):
                    try:
                        cd = (r.headers.get("content-disposition") or "").lower()
                        if "attachment" in cd:
                            continue
                        corpo = r.body() or b""
                        if corpo and b"%PDF" in corpo[:1024]:
                            pdf_bytes = corpo
                            achou_resp = True
                            break
                    except Exception:
                        continue
                if achou_resp:
                    break
                page_anexos.wait_for_timeout(200)

            if not pdf_bytes and dl_capturado["dl"] is not None:
                dl = dl_capturado["dl"]
                try:
                    cam = dl.path()
                    if cam and os.path.exists(cam):
                        with open(cam, "rb") as f:
                            dados = f.read()
                        if b"%PDF" in dados[:1024]:
                            pdf_bytes = dados
                finally:
                    try:
                        dl.delete()
                    except Exception:
                        pass
        except Exception as e_pdf:
            print(f"  [TJSE ANEXO] Falha ao capturar PDF {nome_doc!r}: {e_pdf}")
        finally:
            for alvo, ev, fn in (
                (page_anexos, "response", _on_resp),
                (page_anexos, "download", _on_dl),
                (ctx, "page", _on_pg),
            ):
                try:
                    alvo.remove_listener(ev, fn)
                except Exception:
                    pass
            for pg_e in paginas_abertas:
                try:
                    if not pg_e.is_closed():
                        pg_e.close()
                except Exception:
                    pass

        pdfs_capturados.append({"nome": nome_doc, "bytes": pdf_bytes})
    return pdfs_capturados


def consultar_processo_tjse_portal(
    context,
    numero_processo: str,
    cliente: str = "",
    ultima_data_word: str = "",
    ids_vistos_snapshot=None,
    pasta_pdfs: str = "",
    modulo: str = "RJ",
    resumir_fn=None,
    aguardar_retomada_cb=None,
    retomar_event=None,
    stop_event=None,
    playwright_inst=None,
) -> dict:
    """Consulta um processo no Portal do Advogado TJSE (guia anônima) e extrai movimentos/PDFs."""
    cnj = _formatar_cnj(numero_processo)
    digitos = re.sub(r"\D", "", cnj)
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

    ctx, page = _garantir_sessao_tjse(
        context,
        aguardar_retomada_cb=aguardar_retomada_cb,
        retomar_event=retomar_event,
        stop_event=stop_event,
        playwright_inst=playwright_inst,
    )
    if page is None:
        resultado["erro_detalhe"] = "Execução interrompida durante o login no Portal do Advogado TJSE."
        return resultado

    fr_consulta = _abrir_consulta_numero_unico(page)
    if fr_consulta is None:
        resultado["erro_detalhe"] = "Não foi possível abrir a tela 'Consulta por Número Único' no Portal do Advogado TJSE."
        return resultado

    campo = fr_consulta.locator("#numeroUnico").first
    campo.fill("")
    campo.fill(cnj)
    fr_consulta.evaluate(
        """() => {
            const el = document.querySelector('#numeroUnico');
            if (el) {
                el.dispatchEvent(new Event('input', { bubbles: true }));
                el.dispatchEvent(new Event('change', { bubbles: true }));
            }
        }"""
    )

    # Seleciona "10 últimos" (ou o valor equivalente) em Qtde. Movimentos
    try:
        sel_qtd = fr_consulta.locator("xpath=/html/body/form/select").first
        if sel_qtd.count() == 0:
            sel_qtd = fr_consulta.locator("form select").first
        if sel_qtd.count() > 0:
            sel_qtd.evaluate(
                """(sel) => {
                    const opt = Array.from(sel.options || []).find(o => (o.text || o.value || '').includes('10'));
                    if (opt) {
                        sel.value = opt.value;
                        sel.dispatchEvent(new Event('change', { bubbles: true }));
                    }
                }"""
            )
    except Exception:
        pass

    btn_enviar = fr_consulta.locator("xpath=/html/body/form/div[6]/button[1]").first
    if btn_enviar.count() == 0:
        btn_enviar = fr_consulta.locator("button:has-text('Enviar')").first
    btn_enviar.click(timeout=5000)
    print(f"  [TJSE PORTAL] Consultando {cnj}...")

    # Aguarda o link do processo ou mensagem de não encontrado
    link_proc = None
    fim = time.monotonic() + 25.0
    while time.monotonic() < fim:
        if stop_event and stop_event.is_set():
            resultado["erro_detalhe"] = "Execução interrompida pelo usuário."
            return resultado
        try:
            cand = fr_consulta.locator(f"a[href*='respnumprocesso.wsp']:has-text('{cnj}')").first
            if cand.count() > 0 and cand.is_visible():
                link_proc = cand
                break
            cand_dig = fr_consulta.locator("a[href*='respnumprocesso.wsp']").first
            if cand_dig.count() > 0 and cand_dig.is_visible():
                link_proc = cand_dig
                break
            txt_fr = (fr_consulta.locator("body").inner_text(timeout=800) or "").lower()
            if any(m in txt_fr for m in ("nenhum processo", "não encontrado", "nao encontrado", "não localizado", "nenhum registro")):
                resultado["sem_processo"] = True
                print(f"  [TJSE PORTAL] Processo {cnj} não encontrado.")
                return resultado
        except Exception:
            pass
        page.wait_for_timeout(300)

    if link_proc is None:
        resultado["sem_processo"] = True
        print(f"  [TJSE PORTAL] Processo {cnj} não retornado na busca.")
        return resultado

    # Abre a aba de detalhes do processo (respnumprocesso.wsp)
    aba_proc = None
    try:
        with ctx.expect_page(timeout=15000) as pg_info:
            link_proc.click(timeout=5000)
        aba_proc = pg_info.value
        aba_proc.wait_for_load_state("domcontentloaded", timeout=20000)
    except Exception as e_ab:
        resultado["erro_detalhe"] = f"Falha ao abrir detalhes do processo {cnj} no Portal TJSE: {e_ab}"
        return resultado

    try:
        movs = aba_proc.evaluate(
            """() => {
                const linhas = Array.from(document.querySelectorAll('table tr'));
                const res = [];
                for (let idx = 0; idx < linhas.length; idx++) {
                    const tds = Array.from(linhas[idx].querySelectorAll('td'));
                    if (tds.length < 3) continue;
                    const txtData = (tds[0].innerText || '').trim();
                    const mDt = txtData.match(/\\d{2}\\/\\d{2}\\/\\d{4}/);
                    if (!mDt) continue;
                    const mHr = txtData.match(/\\d{2}:\\d{2}:\\d{2}/);
                    const movNome = (tds[1].innerText || '').trim();
                    const descTxt = (tds[2].innerText || '').trim();
                    const linkAnexo = tds[2].querySelector("a[href*='anexoConsultaSINJUV'], a[title*='anexos' i]");
                    const hrefAnexo = linkAnexo ? (linkAnexo.getAttribute('href') || '') : '';
                    res.push({
                        idx_tr: idx,
                        data: mDt[0],
                        hora: mHr ? mHr[0] : '',
                        movimento: movNome,
                        descricao: descTxt,
                        tem_anexo: Boolean(linkAnexo),
                        href_anexo: hrefAnexo,
                    });
                }
                return res;
            }"""
        ) or []

        if not movs:
            resultado["iguais"] = True
            return resultado

        for m in movs:
            dt_compacta = re.sub(r"\D", "", f"{m['data']}{m['hora']}")
            m_seq = re.search(r"tmp_seqmovimento=(\d+)", m.get("href_anexo") or "")
            m["id_ev"] = f"{dt_compacta}_{m_seq.group(1)}" if m_seq else dt_compacta

        id_topo = movs[0]["id_ev"]
        resultado["id_capturado"] = id_topo
        resultado["ids_vistos"] = [m["id_ev"] for m in movs]

        data_word_dt = parse_data_movimentacao(ultima_data_word) if ultima_data_word else None
        movs_novas = []
        for m in movs:
            if m["id_ev"] in ids_snapshot_set:
                continue
            if data_word_dt is not None and not movimentacao_no_corte(m["data"], ultima_data_word):
                continue
            movs_novas.append(m)

        if data_word_dt is None and movs_novas:
            dt_top = movs_novas[0]["data"]
            movs_novas = [m for m in movs_novas if m["data"] == dt_top][:5]

        print(
            f"  [TJSE PORTAL] {len(movs)} movimento(s); mais recente={movs[0]['data']} ({id_topo}); "
            f"novos após corte={len(movs_novas)}."
        )

        if not movs_novas:
            resultado["iguais"] = True
            return resultado

        for m in reversed(movs_novas):
            if stop_event and stop_event.is_set():
                break
            texto_base = f"{m['movimento']}: {m['descricao']}".strip()
            if texto_base:
                try:
                    from automacao import corresponde_lista_pertinente_local
                    if not corresponde_lista_pertinente_local(texto_base):
                        print(
                            f"  [TJSE FORA DA LISTA] {m['data']} ({texto_base[:60]}) "
                            "— não pertinente na timeline; ignorado sem abrir."
                        )
                        continue
                except Exception:
                    pass
            if not m["tem_anexo"]:
                resultado["pdfs"].append({
                    "data": m["data"],
                    "id_mov": m["id_ev"],
                    "ref_doc": f"TJSE {m['data']}",
                    "caminho_pdf": "",
                    "texto_resumo": texto_base,
                    "paginas_resumo": [],
                })
                continue

            anexo_el = aba_proc.locator("table tr").nth(m["idx_tr"]).locator("a[href*='anexoConsultaSINJUV'], a[title*='anexos' i]").first
            if anexo_el.count() == 0:
                continue

            popup_anexos = None
            try:
                href_raw = m.get("href_anexo") or ""
                m_url = re.search(r"['\"](/tjnet/[^'\"]+)['\"]", href_raw)
                if m_url:
                    url_anexo = f"https://www.tjse.jus.br{m_url.group(1)}"
                    popup_anexos = ctx.new_page()
                    popup_anexos.goto(url_anexo, wait_until="domcontentloaded", timeout=15000)
                else:
                    with ctx.expect_page(timeout=12000) as pop_info:
                        anexo_el.evaluate("el => el.click()")
                    popup_anexos = pop_info.value
                    popup_anexos.wait_for_load_state("domcontentloaded", timeout=15000)
                anexos = _capturar_pdf_anexo_tjse(ctx, popup_anexos)
            except Exception as e_pop:
                print(f"  [TJSE PORTAL] Falha ao abrir anexos de {m['data']}: {e_pop}")
                anexos = []
            finally:
                if popup_anexos is not None and not popup_anexos.is_closed():
                    try:
                        popup_anexos.close()
                    except Exception:
                        pass

            if not anexos:
                resultado["pdfs"].append({
                    "data": m["data"],
                    "id_mov": m["id_ev"],
                    "ref_doc": f"TJSE {m['data']}",
                    "caminho_pdf": "",
                    "texto_resumo": texto_base,
                    "paginas_resumo": [],
                })
                continue

            for anx in anexos:
                pdf_b = anx.get("bytes") or b""
                texto_pdf = _extrair_texto_pdf_bytes(pdf_b) if pdf_b else ""
                caminho_salvo = _salvar_pdf_tjse(pdf_b, pasta_pdfs, m["id_ev"], anx.get("nome", ""))
                resumo = ""
                if texto_pdf and callable(resumir_fn):
                    try:
                        resumo = resumir_fn(texto_pdf, m["movimento"], modulo)
                    except Exception:
                        resumo = ""
                elif pdf_b and not texto_pdf:
                    try:
                        from automacao import analisar_scan_pdf_com_ia
                        resumo, _ = analisar_scan_pdf_com_ia(
                            pdf_bytes=pdf_b,
                            caminho_pdf=caminho_salvo,
                            tipo_doc=m["movimento"],
                            modulo=modulo,
                        )
                    except Exception:
                        resumo = ""
                if not resumo:
                    resumo = texto_base or anx.get("nome") or "Documento TJSE"
                resultado["pdfs"].append({
                    "data": m["data"],
                    "id_mov": m["id_ev"],
                    "ref_doc": anx.get("nome") or f"TJSE {m['data']}",
                    "caminho_pdf": caminho_salvo,
                    "texto_resumo": resumo,
                    "paginas_resumo": [],
                })
    finally:
        if aba_proc is not None and not aba_proc.is_closed():
            try:
                aba_proc.close()
            except Exception:
                pass

    return resultado
