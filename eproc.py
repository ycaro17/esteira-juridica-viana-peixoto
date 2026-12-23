# -*- coding: utf-8 -*-
"""
eproc.py
Módulo especialista do sistema Eproc (1º e 2º Graus).
"""

import io
import os
import re
import time
import urllib.parse
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime

from filtro_movimentacoes import movimentacao_no_corte, motivo_data_corte_invalida, parse_data_movimentacao

try:
    import pypdf
except ImportError:
    pypdf = None

RECEITAS_INICIAIS_EPROC = {}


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


def _extrair_url_eproc(page, url_base):
    if not url_base:
        return None
    if url_base.startswith("http"):
        return url_base
    if url_base.startswith("/"):
        u = urllib.parse.urlparse(page.url)
        return f"{u.scheme}://{u.netloc}{url_base}"
    u = urllib.parse.urlparse(page.url)
    base_dir = u.path.rsplit("/", 1)[0]
    return f"{u.scheme}://{u.netloc}{base_dir}/{url_base}"


def _clicar_pesquisar_eproc(page):
    seletores_btn = [
        "button[id*='sbmConsultar']",
        "input[id*='sbmConsultar']",
        "button:has-text('Consultar')",
        "input[value*='Consultar' i]",
        "button:has-text('Pesquisar')",
        "input[value*='Pesquisar' i]",
        "button[type='submit']",
        "input[type='submit']",
    ]
    for sel in seletores_btn:
        try:
            btn = page.locator(sel).first
            if btn.count() > 0 and btn.is_visible():
                btn.click(force=True)
                return True
        except Exception:
            pass
    try:
        page.keyboard.press("Enter")
        return True
    except Exception:
        return False


def _tratar_modal_sigilo_eproc(page):
    try:
        for sel in (
            "button:has-text('Confirmar')",
            "button:has-text('Prosseguir')",
            "button:has-text('Continuar')",
            "button:has-text('OK')",
            "input[value='OK']",
        ):
            btn = page.locator(sel).first
            if btn.count() > 0 and btn.is_visible():
                btn.click(force=True)
                page.wait_for_timeout(500)
                return True
    except Exception:
        pass
    return False


def _esta_na_capa_processo_eproc(page, digitos):
    try:
        tem_estrutura_capa = page.locator(
            "#tblEventos, table[id*='Evento'], #fldAssuntos, #fldPartes, #divCapaProcesso"
        ).count() > 0
        txt = (page.locator("body").inner_text(timeout=1500) or "")
        txt_dig = re.sub(r"\D", "", txt)
        if digitos in txt_dig and (
            tem_estrutura_capa
            or "Eventos" in txt
            or "Autuação" in txt
            or "Assuntos" in txt
            or "Partes" in txt
        ):
            return True
    except Exception:
        pass
    return False


def _coletar_eventos_eproc(page):
    movs = []
    vistas = set()

    def _adicionar(data_raw, desc_raw):
        dt = normalizar_data(data_raw)
        if not dt:
            return
        desc = " ".join(str(desc_raw or "").split()).strip()
        if not desc or len(desc) < 3:
            return
        try:
            dt_obj = datetime.strptime(dt, "%d/%m/%Y")
        except Exception:
            return
        chave = (dt, desc[:120].lower())
        if chave in vistas:
            return
        vistas.add(chave)
        movs.append((dt_obj, dt, desc))

    try:
        for sel_tab in ("#tblEventos", "table[id*='Evento']", "table.infraTable"):
            tabelas = page.locator(sel_tab)
            for idx_t in range(tabelas.count()):
                tab = tabelas.nth(idx_t)
                if not tab.is_visible():
                    continue
                linhas = tab.locator("tr")
                qtd = linhas.count()
                if qtd < 2:
                    continue
                for i in range(qtd):
                    try:
                        cols = linhas.nth(i).locator("td")
                        c_cnt = cols.count()
                        if c_cnt < 2:
                            continue
                        textos_cols = [" ".join((cols.nth(c).inner_text() or "").split()) for c in range(c_cnt)]
                        data_encontrada = None
                        idx_data = -1
                        for c_idx, t_col in enumerate(textos_cols):
                            dt_c = normalizar_data(t_col)
                            if dt_c:
                                data_encontrada = dt_c
                                idx_data = c_idx
                                break
                        if not data_encontrada:
                            continue
                        partes_desc = [
                            t for c_idx, t in enumerate(textos_cols)
                            if c_idx != idx_data and t and not re.fullmatch(r"\d+", t)
                        ]
                        desc_final = " - ".join(partes_desc).strip()
                        _adicionar(data_encontrada, desc_final)
                    except Exception:
                        continue
            if movs:
                break
    except Exception:
        pass

    if not movs:
        try:
            body_txt = page.locator("body").inner_text(timeout=3000) or ""
            for linha in body_txt.splitlines():
                linha_limpa = " ".join(linha.split()).strip()
                m = re.match(r"^(?:\d+\s+)?(\d{2}/\d{2}/\d{4})(?:\s+\d{2}:\d{2}(?::\d{2})?)?\s+(.+)$", linha_limpa)
                if m:
                    _adicionar(m.group(1), m.group(2))
        except Exception:
            pass

    movs.sort(key=lambda x: x[0], reverse=True)
    return [(dt, desc) for _, dt, desc in movs]


def _coletar_linhas_novas_eproc(
    page,
    xpath_doc_base,
    xpath_id_base,
    ultimo_id_word=None,
    permitir_botao=False,
    ids_vistos=None,
    ultima_data_word=None,
    xpath_seta_download=None,
):
    match_id = re.match(r"^(.*?/tbody)/tr\[(\d+)\](.*)$", xpath_id_base or "")
    match_doc = re.match(r"^(.*?/tbody)/tr\[(\d+)\](.*)$", xpath_doc_base or "")
    if not match_id or not match_doc or match_id.group(1) != match_doc.group(1):
        return {
            "maior_id": None,
            "itens": [],
            "erro": "XPaths de ID/documento do Eproc não apontam para o mesmo tbody.",
        }

    base_tbody = match_id.group(1)
    indice_linha_id = int(match_id.group(2))
    indice_linha_doc = int(match_doc.group(2))
    deslocamento_doc = indice_linha_doc - indice_linha_id
    if deslocamento_doc < 0:
        return {
            "maior_id": None,
            "itens": [],
            "erro": "XPath do documento Eproc antecede a linha do ID.",
        }

    id_word_text = str(ultimo_id_word or "").strip()
    id_word_digits = re.sub(r"\D", "", id_word_text)
    if id_word_text and not id_word_digits:
        return {
            "maior_id": None,
            "itens": [],
            "erro": f"ID salvo no Word não é numérico: {id_word_text!r}.",
        }
    _motivo_data = motivo_data_corte_invalida(ultima_data_word)
    if _motivo_data:
        return {
            "maior_id": None,
            "itens": [],
            "ids_vistos": [],
            "erro": _motivo_data,
        }
    id_word_num = int(id_word_digits) if id_word_digits else None
    ids_vistos_set = {
        str(item or "").strip() for item in (ids_vistos or []) if str(item or "").strip()
    }

    print(
        f"  [EPROC COLETA] Buscando tabela de eventos (tbody={base_tbody}) | "
        f"Word ID={ultimo_id_word or '(nenhum)'} | Word Data={ultima_data_word or '(nenhuma)'}..."
    )
    erro_coleta = ""
    for frame in [page.main_frame] + list(page.frames):
        try:
            registros = frame.evaluate(
                r"""([baseXp, porQtdDocs]) => {
                    const res = document.evaluate(
                        baseXp, document, null,
                        XPathResult.FIRST_ORDERED_NODE_TYPE, null
                    );
                    const tbody = res.singleNodeValue;
                    if (!tbody) return [];
                    const rows = Array.from(tbody.children).filter(el => el.tagName === 'TR');
                    const encontrados = [];
                    rows.forEach((tr, i) => {
                        const celulaId =
                            tr.querySelector('td:nth-child(1) span') ||
                            tr.querySelector('td:nth-child(1)');
                        const idMatch = (celulaId ? celulaId.innerText : '').match(/\d+/);
                        if (!idMatch) return;
                        const idNum = parseInt(idMatch[0], 10);
                        if (!Number.isFinite(idNum)) return;
                        const tdDoc = tr.querySelector('td:nth-child(5)');
                        const btnZip = tdDoc ? tdDoc.querySelector('div button, button') : null;
                        const linksPdf = tdDoc ? Array.from(tdDoc.querySelectorAll('a')) : [];
                        let modo = '';
                        if (porQtdDocs) {
                            // Fluxo gerar_pdf_evento: 1 documento abre a aba HTML (printToPDF);
                            // 2+ documentos usam a seta de download do evento uma única vez.
                            if (linksPdf.length === 1) {
                                modo = 'pdf_aba';
                            } else if (linksPdf.length >= 2 || btnZip) {
                                modo = 'zip';
                            }
                        } else if (btnZip) {
                            modo = 'zip';
                        } else if (linksPdf.length > 0) {
                            modo = 'pdf_aba';
                        }
                        const dataMatch = (tr.innerText || '').match(/\b(\d{2}\/\d{2}\/\d{4})\b/);
                        const descricao = Array.from(tr.querySelectorAll('td'))
                            .slice(1)
                            .map(td => (td.innerText || '').replace(/\s+/g, ' ').trim())
                            .filter(Boolean)
                            .join(' - ');
                        encontrados.push({
                            idx1: i + 1,
                            id_num: idNum,
                            data: dataMatch ? dataMatch[1] : '',
                            descricao,
                            modo,
                            qtd_links: linksPdf.length
                        });
                    });
                    return encontrados;
                }""",
                [base_tbody, 1 if permitir_botao else 0],
            )
        except Exception as erro:
            erro_coleta = str(erro)
            continue

        if not registros:
            continue

        maior_id = max(item["id_num"] for item in registros)
        print(f"  [EPROC COLETA] {len(registros)} linha(s) de evento lida(s); maior ID={maior_id}.")
        itens = []
        ids_candidatos = []
        pulados_id = 0
        pulados_chk = 0
        pulados_data = 0
        sem_doc = 0
        for item in registros:
            if id_word_num is not None and item["id_num"] <= id_word_num:
                pulados_id += 1
                continue
            id_texto = str(item["id_num"])
            if id_texto in ids_vistos_set:
                pulados_chk += 1
                continue
            if ultima_data_word and not movimentacao_no_corte(
                item.get("data"), ultima_data_word
            ):
                pulados_data += 1
                continue
            ids_candidatos.append(id_texto)
            modo_item = item.get("modo") or ""
            if not modo_item:
                sem_doc += 1
                continue

            linha_idx = int(item["idx1"])
            if modo_item == "zip":
                xpath_doc = None
                match_seta = re.match(r"^(.*?/tbody)/tr\[\d+\](.*)$", str(xpath_seta_download or ""))
                if match_seta and match_seta.group(1) == base_tbody:
                    xpath_doc = f"{base_tbody}/tr[{linha_idx}]{match_seta.group(2)}"
                if not xpath_doc:
                    xpath_doc = f"{base_tbody}/tr[{linha_idx}]/td[5]/div/button[1]"
                if frame.locator(f"xpath={xpath_doc}").count() == 0:
                    xpath_doc = f"{base_tbody}/tr[{linha_idx}]/td[5]//button[1]"
            else:
                xpath_doc = f"{base_tbody}/tr[{linha_idx}]/td[5]//a"

            if frame.locator(f"xpath={xpath_doc}").count() == 0:
                sem_doc += 1
                continue

            itens.append({
                "id_num": item["id_num"],
                "data": item.get("data", ""),
                "descricao": item.get("descricao", ""),
                "modo": modo_item,
                "qtd_links": int(item.get("qtd_links") or 1),
                "xpath_doc": xpath_doc,
                "frame": frame,
            })

        itens.sort(key=lambda item: item["id_num"])
        print(
            f"  [EPROC FILTRO] {len(itens)} evento(s) com documento após corte "
            f"(pulados: ID={pulados_id}, checkpoint={pulados_chk}, data={pulados_data}, sem_doc={sem_doc})."
        )
        for it_dbg in itens:
            print(
                f"    -> Evento ID({it_dbg['id_num']}) | Data={it_dbg.get('data') or '-'} | "
                f"Modo={it_dbg.get('modo')} | Links={it_dbg.get('qtd_links')} | XPath={it_dbg.get('xpath_doc')}"
            )
        return {
            "maior_id": maior_id,
            "itens": itens,
            "ids_vistos": ids_candidatos,
            "erro": "",
        }

    return {
        "maior_id": None,
        "itens": [],
        "ids_vistos": [],
        "erro": erro_coleta or "Nenhum ID de evento Eproc foi encontrado na tabela.",
    }


def executar_acao_eproc(
    page,
    passo,
    ultimo_id_word,
    resultado_extracao,
    sis_label,
    grau,
    localizar_elemento_passo,
    verificar_sem_processo_na_tela,
    extrair_resumo_nova_aba_pdf,
    xpath_download_pdf: str = None,
    pasta_download_pdf: str = None,
    timeout_carregamento_seg: float = 10.0,
    processar_zip_evento_pdf=None,
    gerar_pdf_print_aba_cb=None,
    processar_pdf_bytes_evento_pdf=None,
    ids_vistos=None,
    ultima_data_word=None,
    uf: str = "",
    numero_processo: str = "",
):
    modo_zip_evento = str(passo.get("tipo_documento") or "").lower() == "zip_evento"
    # Fluxo novo (todas as receitas EPROC atuais): 1 doc via printToPDF/CDP; 2+ docs pela seta.
    gerar_pdf_evento = bool(passo.get("gerar_pdf_evento"))
    xpath_botao_imprimir_passo = str(passo.get("xpath_botao_imprimir") or "/html/body/button").strip()

    def falhar(motivo):
        resultado_extracao["erro_detalhe"] = motivo
        if modo_zip_evento:
            resultado_extracao["eproc_zip_falha_extracao"] = True
        print(f"  [EPROC RECEITA FALHA] {motivo}")
        return False

    xpath_id = passo.get("xpath_id")
    if not xpath_id:
        return falhar("A receita Eproc não informa o XPath do ID do evento.")

    passo_id = dict(passo)
    match_tbody = re.match(r"^(.*?/tbody)/tr\[\d+\].*$", xpath_id)
    if not match_tbody:
        return falhar(f"XPath do evento não contém uma tabela tbody válida: {xpath_id}")
    def _recuperar_consulta_tjto_ou_custas() -> bool:
        num_ref = str(numero_processo or "").strip()
        if not num_ref:
            m_url = re.search(r"num_processo=(\d{20})", page.url or "")
            if m_url:
                num_ref = m_url.group(1)
        if not num_ref:
            return False
        cnj_ref = formatar_numero_cnj(num_ref)
        print(
            f"  [EPROC RECUPERACAO] Tela Custas/TJTO detectada; redirecionando para "
            f"Consulta Processual ({page.url})..."
        )
        try:
            clicou_link_cons = False
            for sel_cons in (
                "a[href*='processo_consultar']",
                "a:has-text('Consultar Processos')",
                "a:has-text('Consulta Processual')",
            ):
                link_cons = page.locator(sel_cons).first
                if link_cons.count() > 0 and link_cons.is_visible():
                    link_cons.click(force=True, timeout=5000)
                    page.wait_for_load_state("domcontentloaded", timeout=10000)
                    page.wait_for_timeout(500)
                    clicou_link_cons = True
                    break
            if not clicou_link_cons:
                # Tenta expandir o menu "Consulta Processual" antes de desistir
                menu_exp = page.locator("a:has-text('Consulta Processual'), span:has-text('Consulta Processual')").first
                if menu_exp.count() > 0 and menu_exp.is_visible():
                    menu_exp.click(force=True, timeout=3000)
                    page.wait_for_timeout(400)
                    link_sub = page.locator("a[href*='processo_consultar'], a:has-text('Consultar Processos')").first
                    if link_sub.count() > 0 and link_sub.is_visible():
                        link_sub.click(force=True, timeout=5000)
                        page.wait_for_load_state("domcontentloaded", timeout=10000)
                        page.wait_for_timeout(500)
                        clicou_link_cons = True
            if not clicou_link_cons:
                url_cons = _extrair_url_eproc(
                    page,
                    "controlador.php?acao=processo_consultar&acao_origem=principal",
                )
                if url_cons:
                    page.goto(url_cons, wait_until="domcontentloaded", timeout=12000)
                    page.wait_for_timeout(500)

            campo_to = None
            for sel_cmp in (
                "input[id*='txtNumProcesso']",
                "input[name*='txtNumProcesso']",
                "input[id*='NumProcesso']",
                "xpath=/html/body/div[1]/div[3]/div[2]/div/div[1]/form/div[4]/fieldset/div[11]/dl/dd/input",
            ):
                cand_cmp = page.locator(sel_cmp).first
                if cand_cmp.count() > 0 and cand_cmp.is_visible():
                    campo_to = cand_cmp
                    break
            if campo_to is None:
                return False
            campo_to.click(force=True)
            campo_to.fill("")
            campo_to.press_sequentially(cnj_ref, delay=15)
            page.wait_for_timeout(200)

            if not _clicar_pesquisar_eproc(page):
                return False
            page.wait_for_load_state("domcontentloaded", timeout=10000)
            page.wait_for_timeout(600)
            return True
        except Exception as erro_rec:
            print(f"  [EPROC RECUPERACAO AVISO] Falha ao redirecionar para Consulta Processual TJTO: {erro_rec}")
            return False

    xpath_espera = match_tbody.group(1)
    passo_id["xpath"] = xpath_espera
    limite_ev_seg = max(10.0, float(timeout_carregamento_seg))
    print(f"  [EPROC PASSO 1/4] Aguardando tabela de eventos (limite {int(limite_ev_seg)}s) | XPath={xpath_espera}")
    fim_espera = time.time() + limite_ev_seg
    elemento_id = None
    recuperacao_custas_tentada = False
    while time.time() < fim_espera:
        elemento_id = localizar_elemento_passo(page, passo_id)
        if elemento_id is not None:
            break
        if verificar_sem_processo_na_tela(page):
            resultado_extracao["sem_processo"] = True
            print(f"  [AVISO] Processo não encontrado na tabela do {sis_label} {grau}ºG.")
            return True
        if not recuperacao_custas_tentada:
            try:
                titulo_atual = (page.title() or "").lower()
            except Exception:
                titulo_atual = ""
            url_atual = (page.url or "").lower()
            if "custas processuais" in titulo_atual or "acao=processo_custas_listar" in url_atual:
                recuperacao_custas_tentada = True
                if _recuperar_consulta_tjto_ou_custas():
                    fim_espera = time.time() + limite_ev_seg
                    continue
        page.wait_for_timeout(300)

    if (
        elemento_id is None
        and not recuperacao_custas_tentada
        and str(uf or "").strip().upper() == "TO"
        and str(grau or "").strip() == "2"
    ):
        recuperacao_custas_tentada = True
        if _recuperar_consulta_tjto_ou_custas():
            fim_espera_to2 = time.time() + limite_ev_seg
            while time.time() < fim_espera_to2:
                elemento_id = localizar_elemento_passo(page, passo_id)
                if elemento_id is not None:
                    break
                if verificar_sem_processo_na_tela(page):
                    resultado_extracao["sem_processo"] = True
                    print(f"  [AVISO] Processo não encontrado na tabela do {sis_label} {grau}ºG.")
                    return True
                page.wait_for_timeout(300)

    if elemento_id is None:
        # Fallback CSS para #tblEventos (ex.: EPROC SP/SE quando há barra de lembretes alterando o XPath absoluto)
        try:
            _tbl_fb = page.locator("#tblEventos tbody tr[id^='trEvento'] td:first-child, #tblEventos tbody tr:nth-child(2) td:first-child").first
            if _tbl_fb.count() > 0 and _tbl_fb.is_visible():
                elemento_id = _tbl_fb
                xpath_id = "xpath=//table[@id='tblEventos']/tbody/tr[1]/td[1]"
                print(f"  [EPROC FALLBACK] Tabela #tblEventos localizada via CSS em {sis_label} {grau}ºG.")
        except Exception:
            pass

    if elemento_id is None:
        url_err = (page.url or "").lower()
        if "externo_controlador.php" in url_err or "sess" in url_err and "encerrada" in url_err:
            return falhar(
                f"Sessão encerrada / Link sem assinatura no {sis_label} {grau}ºG (URL: {page.url})"
            )
        return falhar(
            f"XPath do ID do evento não localizado no {sis_label} {grau}ºG: {xpath_id} (URL: {page.url})"
        )

    print(f"  [EPROC PASSO 2/4] Tabela de eventos visível (URL: {page.url}); lendo linhas...")
    coleta = _coletar_linhas_novas_eproc(
        page,
        passo.get("xpath", ""),
        xpath_id,
        ultimo_id_word,
        permitir_botao=gerar_pdf_evento,
        ids_vistos=ids_vistos,
        ultima_data_word=ultima_data_word,
        xpath_seta_download=passo.get("xpath_seta_download"),
    )
    maior_id = coleta.get("maior_id")
    if maior_id is None:
        return falhar(coleta.get("erro") or "Falha ao coletar IDs dos eventos Eproc.")

    if not modo_zip_evento:
        resultado_extracao["id_capturado"] = str(maior_id)
    resultado_extracao["ids_vistos"] = list(coleta.get("ids_vistos") or [])
    print(
        f"  [EPROC ID] Maior evento identificado: {maior_id} "
        f"(Word: {ultimo_id_word or '(nenhum)'})."
    )
    id_word_digits = re.sub(r"\D", "", str(ultimo_id_word or ""))
    if id_word_digits and maior_id <= int(id_word_digits):
        resultado_extracao["id_capturado"] = str(max(maior_id, int(id_word_digits)))
        resultado_extracao["iguais"] = True
        print("  [EPROC] ID mais recente já consta no Word; nenhum PDF será aberto.")
        return True

    itens_novos = coleta.get("itens") or []
    if not itens_novos:
        resultado_extracao["id_capturado"] = str(maior_id)
        print(
            f"  [EPROC] Nenhum documento de evento posterior ao ID "
            f"({ultimo_id_word or 'não informado'}) encontrado."
        )
        return True

    print(
        f"  [EPROC] {len(itens_novos)} documento(s) associado(s) a eventos novos: "
        f"{[item['id_num'] for item in itens_novos]}."
    )

    print(f"  [EPROC PASSO 3/4] Processando {len(itens_novos)} evento(s) com documentos...")
    pdfs_novos = []
    pendentes_revisao_eproc = []
    for item in itens_novos:
        try:
            import automacao as _svc_ep
            if getattr(_svc_ep, "watchdog_ativo_expirou", lambda: False)():
                raise RuntimeError("TIMEOUT_PROCESSO_60S")
            if hasattr(_svc_ep, "pulsar_watchdog_progresso"):
                _svc_ep.pulsar_watchdog_progresso(f"EPROC {sis_label}: evento {item.get('id_num')}")
        except RuntimeError:
            raise
        except Exception:
            pass
        desc_ev_eproc = str(item.get("descricao") or "").strip()
        if desc_ev_eproc:
            try:
                from automacao import corresponde_lista_pertinente_local
                if not corresponde_lista_pertinente_local(desc_ev_eproc):
                    print(
                        f"  [EPROC FORA DA LISTA] Evento {item['id_num']} ({desc_ev_eproc[:60]}) "
                        "— não pertinente na timeline; ignorado sem abrir."
                    )
                    continue
            except Exception:
                pass
        if page.is_closed():
            return falhar(
                f"Página do tribunal {sis_label} foi fechada durante a abertura dos documentos "
                f"do evento {item['id_num']}; processo ficará pendente para reprocessamento."
            )
        if item.get("modo") == "zip":
            if not callable(processar_zip_evento_pdf):
                return falhar("Não há processador configurado para ZIP de documentos do evento Eproc.")

            xpath_download_item = str(item["xpath_doc"] or "")
            # Preferir o <button> pai quando o XPath aponta para o <i> interno da seta.
            xpath_botao_item = re.sub(r"/i$", "", xpath_download_item)
            btn_zip = item["frame"].locator(f"xpath={xpath_botao_item}").first
            if btn_zip.count() == 0:
                btn_zip = item["frame"].locator(f"xpath={xpath_download_item}").first

            if gerar_pdf_evento:
                # A seta só aparece no hover da linha; nunca usar o ícone de copiar (duas folhas).
                xpath_linha_item = re.sub(r"/td\[5\].*$", "", xpath_download_item)
                if xpath_linha_item and xpath_linha_item != xpath_download_item:
                    try:
                        item["frame"].locator(f"xpath={xpath_linha_item}").first.hover(timeout=3000)
                        page.wait_for_timeout(350)
                    except Exception as erro_hover:
                        print(f"  [EPROC ZIP ID {item['id_num']}] Hover na linha falhou ({erro_hover}); tentando o clique mesmo assim.")

            if btn_zip.count() == 0 or not btn_zip.is_visible():
                return falhar(
                    f"Seta/botão de download do evento {item['id_num']} não está visível no {sis_label}."
                )

            qtd_links_item = max(1, int(item.get("qtd_links") or 1))
            print(
                f"  [EPROC ZIP ID {item['id_num']}] Baixando documentos do evento pela seta "
                f"({qtd_links_item} link(s) na linha)..."
            )

            def _processar_download_seta(download_baixado):
                caminho_baixado = download_baixado.path()
                if not caminho_baixado:
                    raise RuntimeError("O navegador não disponibilizou o arquivo baixado pela seta do Eproc.")
                with open(caminho_baixado, "rb") as arq_baixado:
                    cabeca_baixado = arq_baixado.read(2048)
                if cabeca_baixado.startswith(b"PK\x03\x04"):
                    docs_baixados = processar_zip_evento_pdf(
                        caminho_baixado,
                        id_evento=str(item["id_num"]),
                        data_evento=item.get("data", ""),
                        sistema=sis_label,
                        pasta_download_pdf=pasta_download_pdf,
                    )
                    if not docs_baixados:
                        raise RuntimeError("O ZIP não contém PDFs extraíveis.")
                    return docs_baixados
                if b"%PDF" in cabeca_baixado:
                    with open(caminho_baixado, "rb") as arq_baixado:
                        corpo_pdf_baixado = arq_baixado.read()
                    nome_sugerido = getattr(download_baixado, "suggested_filename", "") or ""
                    if callable(processar_pdf_bytes_evento_pdf):
                        docs_baixados = processar_pdf_bytes_evento_pdf(
                            corpo_pdf_baixado,
                            id_evento=str(item["id_num"]),
                            data_evento=item.get("data", ""),
                            sistema=sis_label,
                            pasta_download_pdf=pasta_download_pdf,
                            nome_ref=nome_sugerido or f"ID{item['id_num']}_seta.pdf",
                        )
                        if not docs_baixados:
                            raise RuntimeError("O PDF baixado pela seta não pôde ser analisado.")
                        return docs_baixados
                    # Fallback local (sem callback do gravador): salva e extrai o texto com pypdf.
                    pasta_pdf_seta = pasta_download_pdf or os.path.join(
                        os.path.dirname(os.path.abspath(__file__)), "PDFs"
                    )
                    os.makedirs(pasta_pdf_seta, exist_ok=True)
                    nome_pdf_seta = re.sub(r"[^A-Za-z0-9._-]", "_", nome_sugerido) or f"EPROC_evento_{item['id_num']}_seta.pdf"
                    caminho_pdf_seta = os.path.join(pasta_pdf_seta, nome_pdf_seta)
                    with open(caminho_pdf_seta, "wb") as arq_pdf_seta:
                        arq_pdf_seta.write(corpo_pdf_baixado)
                    texto_pdf_seta = ""
                    if pypdf is not None:
                        leitor_seta = pypdf.PdfReader(io.BytesIO(corpo_pdf_baixado))
                        texto_pdf_seta = "\n".join(
                            (pag.extract_text() or "").strip() for pag in leitor_seta.pages[:15]
                        ).strip()
                    if not texto_pdf_seta:
                        raise RuntimeError("O PDF baixado pela seta não contém texto extraível.")
                    return [{
                        "id_mov": str(item["id_num"]),
                        "data": item.get("data", ""),
                        "ref_doc": nome_pdf_seta,
                        "caminho_pdf": caminho_pdf_seta,
                        "texto_resumo": texto_pdf_seta[:2000],
                        "paginas_resumo": [],
                    }]
                raise RuntimeError("O arquivo baixado pela seta não é ZIP nem PDF válido.")

            try:
                with page.expect_download(timeout=30000) as download_info:
                    btn_zip.click(force=True)
                download = download_info.value
                downloads_feitos = 1
                pdfs_novos.extend(_processar_download_seta(download))
                try:
                    download.delete()
                except Exception:
                    pass

                if gerar_pdf_evento:
                    # Sondas curtas para PDFs soltos sequenciais disparados pela mesma seta.
                    for _idx_extra in range(max(0, qtd_links_item - downloads_feitos)):
                        try:
                            with page.expect_download(timeout=3000) as download_extra_info:
                                pass
                            download_extra = download_extra_info.value
                        except Exception:
                            break
                        downloads_feitos += 1
                        pdfs_novos.extend(_processar_download_seta(download_extra))
                        try:
                            download_extra.delete()
                        except Exception:
                            pass
                    if downloads_feitos < qtd_links_item:
                        print(
                            f"  [EPROC ZIP ID {item['id_num']}] A seta resultou em {downloads_feitos} download(s) "
                            f"para {qtd_links_item} link(s); um ZIP consolidado explica a diferença."
                        )
            except Exception as erro_download:
                return falhar(
                    f"Falha ao baixar/analisar documentos do evento {item['id_num']} pela seta "
                    f"no {sis_label} {grau}ºG: {erro_download}"
                )
        else:
            links_evento = item["frame"].locator(f"xpath={item['xpath_doc']}")
            qtd_links = min(links_evento.count(), max(1, int(item.get("qtd_links") or 1)))
            for idx_link in range(qtd_links):
                link_doc = links_evento.nth(idx_link)
                if not link_doc.is_visible():
                    print(f"  [EPROC ID {item['id_num']}] Link {idx_link + 1} não está visível; ignorado.")
                    continue

                print(f"  [EPROC PDF ID {item['id_num']}] Abrindo documento em nova aba...")
                info_pdf = None

                def _chamar_legado_nova_aba():
                    return extrair_resumo_nova_aba_pdf(
                        page.context,
                        page,
                        timeout_seg=8.0,
                        elemento_clique=link_doc,
                        sistema=sis_label,
                        xpath_download_pdf=xpath_download_pdf,
                        pasta_download_pdf=pasta_download_pdf,
                    )

                if gerar_pdf_evento and callable(gerar_pdf_print_aba_cb):
                    try:
                        info_print = gerar_pdf_print_aba_cb(
                            page.context,
                            page,
                            elemento_clique=link_doc,
                            id_evento=str(item["id_num"]),
                            data_evento=item.get("data", ""),
                            sistema=sis_label,
                            pasta_download_pdf=pasta_download_pdf,
                            xpath_botao_imprimir=xpath_botao_imprimir_passo,
                        ) or {}
                    except Exception as erro_print:
                        info_print = {"erro_geracao": f"O helper de printToPDF falhou: {erro_print}"}
                        print(f"  [EPROC PRINT ID {item['id_num']}] Falha no helper de printToPDF: {erro_print}")

                    conferencia_titulo = str(info_print.get("conferencia_titulo") or "sem_titulo")
                    titulo_aba_atual = str(info_print.get("titulo_aba") or "")

                    if conferencia_titulo != "ok":
                        # Não aceitar às cegas: tenta ao menos gerar/salvar pelo fluxo legado
                        # para anexar o PDF à revisão manual.
                        caminho_revisao = str(info_print.get("caminho_pdf") or "")
                        try:
                            info_legado_titulo = _chamar_legado_nova_aba()
                            if info_legado_titulo.get("caminho_pdf") and not caminho_revisao:
                                caminho_revisao = str(info_legado_titulo.get("caminho_pdf"))
                        except Exception:
                            pass
                        motivo_titulo = (
                            f"Título da aba não confere para o evento {item['id_num']}: "
                            f"titulo={titulo_aba_atual!r} conferencia={conferencia_titulo}"
                        )
                        pendentes_revisao_eproc.append({
                            "id_mov": str(item["id_num"]),
                            "data": item.get("data", ""),
                            "descricao": item.get("descricao", ""),
                            "titulo_aba": titulo_aba_atual,
                            "conferencia_titulo": conferencia_titulo,
                            "caminho_pdf": caminho_revisao,
                            "erro_geracao": str(info_print.get("erro_geracao") or ""),
                            "motivo": motivo_titulo,
                        })
                        print(f"  [EPROC PRINT ID {item['id_num']}] {motivo_titulo}; evento enviado para revisão manual.")
                        continue

                    if info_print.get("erro_geracao") or not info_print.get("caminho_pdf"):
                        print(
                            f"  [EPROC PRINT ID {item['id_num']}] printToPDF não gerou o PDF "
                            f"({info_print.get('erro_geracao') or 'sem caminho'}); tentando o fluxo atual de nova aba..."
                        )
                        try:
                            info_legado = _chamar_legado_nova_aba()
                        except Exception as erro_legado:
                            info_legado = {"erro_geracao": f"Fluxo legado falhou: {erro_legado}"}
                        info_legado["titulo_aba"] = titulo_aba_atual
                        info_legado["conferencia_titulo"] = conferencia_titulo
                        if info_legado.get("caminho_pdf") and (
                            info_legado.get("texto_resumo") or info_legado.get("paginas_resumo")
                        ):
                            info_pdf = info_legado
                        elif info_print.get("caminho_pdf") and info_print.get("texto_resumo"):
                            info_pdf = info_print
                        else:
                            motivo_sem_pdf = (
                                f"PDF do evento {item['id_num']} não foi gerado "
                                f"(printToPDF: {info_print.get('erro_geracao') or 'sem erro detalhado'}; "
                                f"legado: {info_legado.get('erro_geracao') or 'sem PDF/texto'})."
                            )
                            pendentes_revisao_eproc.append({
                                "id_mov": str(item["id_num"]),
                                "data": item.get("data", ""),
                                "descricao": item.get("descricao", ""),
                                "titulo_aba": titulo_aba_atual,
                                "conferencia_titulo": conferencia_titulo,
                                "caminho_pdf": str(info_legado.get("caminho_pdf") or info_print.get("caminho_pdf") or ""),
                                "erro_geracao": str(info_print.get("erro_geracao") or ""),
                                "motivo": motivo_sem_pdf,
                            })
                            print(f"  [EPROC PRINT ID {item['id_num']}] {motivo_sem_pdf} Evento enviado para revisão manual.")
                            continue
                    else:
                        info_pdf = info_print
                else:
                    info_pdf = _chamar_legado_nova_aba()

                if gerar_pdf_evento:
                    # Com a flag ligada, nunca aceitar documento sem PDF gerado/texto:
                    # isso viraria "sem manifestação" indevido a jusante.
                    if not info_pdf.get("caminho_pdf"):
                        motivo_sem_caminho = (
                            f"PDF do evento {item['id_num']} não foi gerado "
                            f"(erro: {info_pdf.get('erro_geracao') or 'caminho vazio'})."
                        )
                        pendentes_revisao_eproc.append({
                            "id_mov": str(item["id_num"]),
                            "data": item.get("data", ""),
                            "descricao": item.get("descricao", ""),
                            "titulo_aba": str(info_pdf.get("titulo_aba") or ""),
                            "conferencia_titulo": str(info_pdf.get("conferencia_titulo") or ""),
                            "caminho_pdf": "",
                            "erro_geracao": str(info_pdf.get("erro_geracao") or ""),
                            "motivo": motivo_sem_caminho,
                        })
                        print(f"  [EPROC PRINT ID {item['id_num']}] {motivo_sem_caminho} Evento enviado para revisão manual.")
                        continue
                    if not (info_pdf.get("texto_resumo") or info_pdf.get("paginas_resumo")):
                        caminho_scan_eproc = str(info_pdf.get("caminho_pdf") or "").strip()
                        if caminho_scan_eproc:
                            try:
                                from automacao import analisar_scan_pdf_com_ia
                                resumo_scan_ep, data_scan_ep = analisar_scan_pdf_com_ia(
                                    caminho_pdf=caminho_scan_eproc,
                                    tipo_doc=item.get("descricao") or "",
                                )
                                if resumo_scan_ep:
                                    info_pdf["texto_resumo"] = resumo_scan_ep
                                    info_pdf["paginas_resumo"] = [resumo_scan_ep]
                                    if data_scan_ep and not info_pdf.get("data"):
                                        info_pdf["data"] = data_scan_ep
                            except Exception:
                                pass
                    if not (info_pdf.get("texto_resumo") or info_pdf.get("paginas_resumo")):
                        motivo_sem_texto = (
                            f"PDF do evento {item['id_num']} foi gerado, mas sem texto extraível "
                            "(possível documento escaneado/imagem)."
                        )
                        pendentes_revisao_eproc.append({
                            "id_mov": str(item["id_num"]),
                            "data": item.get("data", ""),
                            "descricao": item.get("descricao", ""),
                            "titulo_aba": str(info_pdf.get("titulo_aba") or ""),
                            "conferencia_titulo": str(info_pdf.get("conferencia_titulo") or ""),
                            "caminho_pdf": str(info_pdf.get("caminho_pdf") or ""),
                            "erro_geracao": str(info_pdf.get("erro_geracao") or ""),
                            "motivo": motivo_sem_texto,
                        })
                        print(f"  [EPROC PRINT ID {item['id_num']}] {motivo_sem_texto} Evento enviado para revisão manual.")
                        continue

                info_pdf["id_mov"] = str(item["id_num"])
                info_pdf["ref_doc"] = f"ID({item['id_num']})"
                if not info_pdf.get("data"):
                    info_pdf["data"] = item.get("data", "")
                if not info_pdf.get("texto_resumo") and item.get("descricao"):
                    info_pdf["texto_resumo"] = item["descricao"]
                if info_pdf.get("texto_resumo") or info_pdf.get("paginas_resumo"):
                    pdfs_novos.append(info_pdf)
                try:
                    if not page.is_closed():
                        page.wait_for_timeout(300)
                except Exception as erro_espera:
                    if page.is_closed() or ("Target" in str(erro_espera) and "closed" in str(erro_espera).lower()):
                        return falhar(
                            f"Página do tribunal {sis_label} foi fechada após abrir o documento "
                            f"do evento {item['id_num']}; processo ficará pendente para reprocessamento."
                        )
                    raise

    if gerar_pdf_evento and pendentes_revisao_eproc:
        resultado_extracao.setdefault("revisao_manual_eproc", []).extend(pendentes_revisao_eproc)
        ids_pendentes = {str(p.get("id_mov") or "") for p in pendentes_revisao_eproc if p.get("id_mov")}
        # IDs pendentes não podem ficar em ids_vistos: senão o checkpoint os pula no reprocessamento.
        resultado_extracao["ids_vistos"] = [
            str(v) for v in (resultado_extracao.get("ids_vistos") or [])
            if str(v) not in ids_pendentes
        ]
        if pdfs_novos:
            resultado_extracao.setdefault("pdfs", []).extend(pdfs_novos)
        ids_ok = [
            int(re.sub(r"\D", "", str(p.get("id_mov") or "")) or 0)
            for p in pdfs_novos
            if isinstance(p, dict) and re.sub(r"\D", "", str(p.get("id_mov") or ""))
        ]
        id_word_num_final = int(id_word_digits) if id_word_digits else 0
        candidatos_id = ids_ok + ([id_word_num_final] if id_word_num_final else [])
        if candidatos_id:
            resultado_extracao["id_capturado"] = str(max(candidatos_id))
        else:
            resultado_extracao.pop("id_capturado", None)
        detalhes_pendentes = "; ".join(
            f"ID {p.get('id_mov')}: {p.get('motivo')}"
            for p in pendentes_revisao_eproc
        )
        return falhar(
            f"{len(pendentes_revisao_eproc)} documento(s) Eproc pendente(s) de revisão manual "
            f"({detalhes_pendentes}). O ID capturado não avançou além dos eventos concluídos."
        )

    if pdfs_novos:
        resultado_extracao.setdefault("pdfs", []).extend(pdfs_novos)
    resultado_extracao["id_capturado"] = str(maior_id)
    print(f"  [EPROC PASSO 4/4] Extração concluída: {len(pdfs_novos)} documento(s) extraído(s) | maior ID={maior_id}.")
    return True


def extrair_dados_eproc(page, numero_processo, uf, grau="1", cliente=""):
    """
    Pesquisa e extrai movimentações de um processo no Eproc (1º ou 2º Grau).
    Retorna: (lista_movimentacoes, sucesso_bool)
    """
    digitos = re.sub(r"\D", "", str(numero_processo or ""))
    if len(digitos) != 20:
        print(f"    [EPROC {uf}] Número de processo inválido: {numero_processo}")
        return [], False

    cnj_fmt = formatar_numero_cnj(digitos)

    def primeiro_visivel(seletores):
        for sel in seletores:
            try:
                loc = page.locator(sel).first
                if loc.count() > 0 and loc.is_visible():
                    return loc
            except Exception:
                pass
        return None

    try:
        url_atual = (page.url or "").lower()
        if "processo_consultar" not in url_atual and "num_processo" not in url_atual:
            link_consulta = primeiro_visivel([
                "a[href*='processo_consultar']",
                "a:has-text('Consultar Processos')",
                "a:has-text('Consulta Processual')",
                "span:has-text('Consultar Processos')",
            ])
            if link_consulta:
                link_consulta.click(force=True)
                page.wait_for_timeout(900)
            else:
                inp_rapido = primeiro_visivel([
                    "input[id*='txtNumProcessoPesquisaRapida']",
                    "input[placeholder*='Processo' i]",
                    "input[title*='Processo' i]",
                ])
                if not inp_rapido:
                    url_dest = _extrair_url_eproc(
                        page,
                        "controlador.php?acao=processo_consultar&acao_origem=principal",
                    )
                    if url_dest:
                        page.goto(url_dest, wait_until="domcontentloaded", timeout=15000)
                        page.wait_for_timeout(800)

        campo = primeiro_visivel([
            "input[id*='txtNumProcesso']",
            "input[name*='txtNumProcesso']",
            "input[id*='NumProcesso']",
            "input[placeholder*='Processo' i]",
            "input[type='text']",
        ])
        if not campo:
            print(f"    [AVISO] Campo de número do processo não localizado no Eproc {uf} ({grau}ºG).")
            return [], False

        campo.click(force=True)
        campo.fill("")
        campo.press_sequentially(cnj_fmt, delay=12)
        page.wait_for_timeout(200)

        if not _clicar_pesquisar_eproc(page):
            print(f"    [AVISO] Não foi possível acionar pesquisa no Eproc {uf} ({grau}ºG).")
            return [], False

        fim = time.time() + 14.0
        encontrou_capa = False
        while time.time() < fim:
            _tratar_modal_sigilo_eproc(page)

            if _esta_na_capa_processo_eproc(page, digitos):
                encontrou_capa = True
                break

            link_proc = primeiro_visivel([
                f"a:has-text('{cnj_fmt}')",
                f"a:has-text('{digitos}')",
                "table.infraTable a[href*='processo_selecionar']",
                "a[href*='processo_selecionar']",
            ])
            if link_proc:
                link_proc.click(force=True)
                page.wait_for_timeout(1200)
                _tratar_modal_sigilo_eproc(page)
                if _esta_na_capa_processo_eproc(page, digitos):
                    encontrou_capa = True
                    break

            try:
                msg_el = primeiro_visivel([
                    "#divInfraExcecao",
                    ".infraExcecao",
                    ".alert-warning",
                    ".alert-danger",
                    "#spnInfraMensagem",
                ])
                if msg_el:
                    txt_msg = " ".join((msg_el.inner_text() or "").split())
                    if any(
                        termo in txt_msg.lower()
                        for termo in ("não encontrado", "nenhum processo", "nenhum registro", "inexistente", "inválido")
                    ):
                        print(f"    [INFO] Processo {cnj_fmt} não localizado no Eproc {uf} ({grau}ºG): {txt_msg[:90]}")
                        return [], True
            except Exception:
                pass

            page.wait_for_timeout(350)

        if not encontrou_capa:
            print(f"    [AVISO] Tempo esgotado aguardando capa do processo {cnj_fmt} no Eproc {uf} ({grau}ºG).")
            return [], False

        movs = _coletar_eventos_eproc(page)
        print(f"    [OK] Eproc {uf} ({grau}ºG): {len(movs)} evento(s) extraído(s) para {cnj_fmt}.")
        return movs, True

    except Exception as e:
        print(f"    [AVISO] Erro ao extrair no Eproc {uf} ({grau}ºG): {e}")
        return [], False


def pesquisar_sem_extracao(
    page,
    numero_processo,
    uf,
    grau="1",
    cliente="",
    sistema_nome=None,
    registrar_falha=None,
    mensagens_nao_encontrado=None,
):
    """
    Pesquisa o processo no Eproc sem extrair movimentações.
    Retorna (movimentações, teve_erro_real, motivo_erro).
    """
    digitos = re.sub(r"\D", "", str(numero_processo or ""))

    def registrar_erro(motivo):
        if callable(registrar_falha):
            registrar_falha(
                sistema_nome or "eproc",
                uf,
                grau,
                numero_processo,
                cliente,
                motivo,
                page=page,
            )
        else:
            print(f"    [AVISO] Eproc {uf} ({grau}ºG): {motivo}")

    if len(digitos) != 20:
        motivo = f"Número CNJ inválido para consulta no Eproc: {numero_processo}."
        registrar_erro(motivo)
        return [], True, motivo

    cnj_fmt = formatar_numero_cnj(digitos)
    termos_nao_encontrado = tuple(
        str(termo).lower()
        for termo in (mensagens_nao_encontrado or ())
        if str(termo).strip()
    )

    def primeiro_visivel(seletores):
        for sel in seletores:
            try:
                loc = page.locator(sel).first
                if loc.count() > 0 and loc.is_visible():
                    return loc
            except Exception:
                pass
        return None

    try:
        url_atual = (page.url or "").lower()
        if "processo_consultar" not in url_atual and "num_processo" not in url_atual:
            link_consulta = primeiro_visivel([
                "a[href*='processo_consultar']",
                "a:has-text('Consultar Processos')",
                "a:has-text('Consulta Processual')",
            ])
            if link_consulta:
                link_consulta.click(force=True)
                page.wait_for_timeout(800)

        campo = primeiro_visivel([
            "input[id*='txtNumProcesso']",
            "input[name*='txtNumProcesso']",
            "input[id*='NumProcesso']",
            "input[placeholder*='Processo' i]",
            "input[type='text']",
        ])
        if not campo:
            motivo = f"Campo de consulta não localizado no Eproc {uf} ({grau}ºG)."
            registrar_erro(motivo)
            return [], True, motivo

        campo.click(force=True)
        campo.fill("")
        campo.press_sequentially(cnj_fmt, delay=12)
        if not _clicar_pesquisar_eproc(page):
            motivo = f"Botão de pesquisa não localizado no Eproc {uf} ({grau}ºG)."
            registrar_erro(motivo)
            return [], True, motivo
        page.wait_for_timeout(1500)
        _tratar_modal_sigilo_eproc(page)

        for frame in [page] + list(page.frames):
            try:
                texto = (frame.locator("body").inner_text(timeout=800) or "").lower()
                if any(termo in texto for termo in termos_nao_encontrado):
                    motivo = f"Processo {cnj_fmt} não localizado no Eproc {uf} ({grau}ºG)."
                    registrar_erro(motivo)
                    return [], True, motivo
            except Exception:
                continue

        if _esta_na_capa_processo_eproc(page, digitos):
            return [], False, None

        link_proc = primeiro_visivel([
            f"a:has-text('{cnj_fmt}')",
            "table.infraTable a[href*='processo_selecionar']",
        ])
        if link_proc:
            link_proc.click(force=True)
            page.wait_for_timeout(1000)
            _tratar_modal_sigilo_eproc(page)
            if _esta_na_capa_processo_eproc(page, digitos):
                return [], False, None

        motivo = f"Processo {cnj_fmt} não localizado ou resultado não confirmado no Eproc {uf} ({grau}ºG)."
        registrar_erro(motivo)
        # Não é erro do sistema, apenas processo não existe neste tribunal
        return [], False, motivo
    except Exception as erro:
        motivo = f"Erro ao pesquisar no Eproc {uf} ({grau}ºG): {erro}"
        registrar_erro(motivo)
        return [], True, motivo


def _parse_campos_peticao_fallback_eproc(texto: str, cliente: str = "") -> dict:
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


def _extrair_capa_e_eventos_eproc_agro(page) -> dict:
    dados = {"reus": "", "valor_causa": "", "status_numero": ""}
    try:
        info = page.evaluate(
            r"""() => {
                const out = {reus: [], valor_causa: '', status_numero: ''};
                const bodyTxt = document.body ? document.body.innerText : '';

                const mVal = bodyTxt.match(/Valor\s+da\s+Causa\s*:?\s*(R\$\s*[\d\.,]+)/i);
                if (mVal) out.valor_causa = mVal[1].trim();

                const tabelasPartes = document.querySelectorAll('#fldPartes table, table[id*="Parte"], table.infraTable');
                for (const tab of tabelasPartes) {
                    const txtTab = tab.innerText || '';
                    if (!/Requerid|Executad|R[ée]u|Passiv/i.test(txtTab)) continue;
                    for (const tr of tab.querySelectorAll('tr')) {
                        const tds = tr.querySelectorAll('td');
                        if (tds.length < 2) continue;
                        const col0 = (tds[0].innerText || '').trim();
                        const col1 = (tds[1].innerText || '').trim();
                        if (/Requerid|Executad|R[ée]u|Passiv/i.test(col0)) {
                            const nome = col1.split('\n')[0].replace(/\s*\(CPF.*|\s*\(CNPJ.*/i, '').trim();
                            if (nome && !out.reus.includes(nome)) out.reus.push(nome);
                        } else if (/Requerid|Executad|R[ée]u|Passiv/i.test(col1)) {
                            const nome = col0.split('\n')[0].replace(/\s*\(CPF.*|\s*\(CNPJ.*/i, '').trim();
                            if (nome && !out.reus.includes(nome)) out.reus.push(nome);
                        }
                    }
                }

                const tabEv = document.querySelector('#tblEventos, table[id*="Evento"]');
                if (tabEv) {
                    for (const tr of tabEv.querySelectorAll('tr')) {
                        const tds = tr.querySelectorAll('td');
                        if (tds.length < 2) continue;
                        const numEv = (tds[0].innerText || '').trim();
                        if (/^\d+$/.test(numEv)) {
                            out.status_numero = numEv;
                            break;
                        }
                    }
                }
                return out;
            }"""
        )
        if info:
            dados["reus"] = "; ".join(info.get("reus") or [])
            dados["valor_causa"] = info.get("valor_causa") or ""
            dados["status_numero"] = info.get("status_numero") or ""
    except Exception:
        pass
    return dados


def _falha_eproc_agro(
    numero_processo: str,
    uf: str,
    etapa: str,
    estado_consulta: str,
    motivo: str,
) -> dict:
    msg = str(motivo or f"Falha na consulta do processo {numero_processo} no Eproc {uf}").strip()
    print(f"  [EPROC {uf} AGRO - {estado_consulta.upper()}] ({etapa}) {numero_processo}: {msg}")
    return {
        "encontrado": False,
        "numero_processo": numero_processo,
        "sistema": "EPROC",
        "uf": uf,
        "etapa": etapa,
        "estado_consulta": estado_consulta,
        "motivo": msg,
        "erro": msg,
        "motivo_erro": msg,
        "campos_incompletos": [],
    }


def consultar_processo_eproc_agro(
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
    Consulta e extrai dados estruturados do Eproc para o fluxo AGRO.
    """
    digitos = re.sub(r"\D", "", str(numero_processo or ""))
    if len(digitos) != 20:
        return _falha_eproc_agro(
            numero_processo,
            uf,
            etapa="preparação",
            estado_consulta="consulta não encontrada",
            motivo=f"Número CNJ inválido para {numero_processo} (esperados 20 dígitos, obtidos {len(digitos)}).",
        )

    cnj_fmt = formatar_numero_cnj(digitos)

    def _primeiro_visivel_agro(seletores):
        for sel in seletores:
            try:
                loc = page.locator(sel).first
                if loc.count() > 0 and loc.is_visible(timeout=500):
                    return loc
            except Exception:
                pass
        return None

    try:
        print(f"  [EPROC {uf} {grau}ºG AGRO] Etapa 1/4 (preparação): verificando tela de consulta para {cnj_fmt}...")
        url_atual = (page.url or "").lower()
        if "processo_consultar" not in url_atual and "num_processo" not in url_atual:
            link_consulta = _primeiro_visivel_agro([
                "a[href*='processo_consultar']",
                "a:has-text('Consultar Processos')",
                "a:has-text('Consulta Processual')",
                "span:has-text('Consultar Processos')",
            ])
            if link_consulta:
                link_consulta.click(force=True, timeout=4000)
                page.wait_for_timeout(800)
            else:
                inp_rapido = _primeiro_visivel_agro([
                    "input[id*='txtNumProcessoPesquisaRapida']",
                    "input[placeholder*='Processo' i]",
                    "input[title*='Processo' i]",
                ])
                if not inp_rapido:
                    url_dest = _extrair_url_eproc(
                        page,
                        "controlador.php?acao=processo_consultar&acao_origem=principal",
                    )
                    if url_dest:
                        page.goto(url_dest, wait_until="domcontentloaded", timeout=15000)
                        page.wait_for_timeout(800)

        print(f"  [EPROC {uf} {grau}ºG AGRO] Etapa 2/4 (navegação): localizando e preenchendo campo CNJ para {cnj_fmt}...")
        campo = _primeiro_visivel_agro([
            "input[id*='txtNumProcesso']",
            "input[name*='txtNumProcesso']",
            "input[id*='NumProcesso']",
            "input[placeholder*='Processo' i]",
            "input[type='text']",
        ])
        if not campo:
            return _falha_eproc_agro(
                numero_processo,
                uf,
                etapa="navegação",
                estado_consulta="seletor não localizado",
                motivo=f"Campo de número do processo não localizado no Eproc {uf} ({grau}ºG) para {cnj_fmt}.",
            )

        campo.click(force=True, timeout=3000)
        campo.fill("", timeout=3000)
        campo.press_sequentially(cnj_fmt, delay=12, timeout=4000)
        page.wait_for_timeout(200)

        print(f"  [EPROC {uf} {grau}ºG AGRO] Etapa 3/4 (navegação): acionando pesquisa de {cnj_fmt}...")
        if not _clicar_pesquisar_eproc(page):
            return _falha_eproc_agro(
                numero_processo,
                uf,
                etapa="navegação",
                estado_consulta="seletor não localizado",
                motivo=f"Botão de consulta não localizado ou inacessível no Eproc {uf} ({grau}ºG) para {cnj_fmt}.",
            )

        print(f"  [EPROC {uf} {grau}ºG AGRO] Etapa 4/4 (coleta): aguardando abertura da capa de {cnj_fmt} (limite 14s)...")
        fim = time.time() + 14.0
        encontrou_capa = False
        while time.time() < fim:
            _tratar_modal_sigilo_eproc(page)

            if _esta_na_capa_processo_eproc(page, digitos):
                encontrou_capa = True
                break

            link_proc = _primeiro_visivel_agro([
                f"a:has-text('{cnj_fmt}')",
                f"a:has-text('{digitos}')",
                "table.infraTable a[href*='processo_selecionar']",
                "a[href*='processo_selecionar']",
            ])
            if link_proc:
                link_proc.click(force=True, timeout=4000)
                page.wait_for_timeout(1200)
                _tratar_modal_sigilo_eproc(page)
                if _esta_na_capa_processo_eproc(page, digitos):
                    encontrou_capa = True
                    break

            try:
                msg_el = _primeiro_visivel_agro([
                    "#divInfraExcecao",
                    ".infraExcecao",
                    ".alert-warning",
                    ".alert-danger",
                    "#spnInfraMensagem",
                ])
                if msg_el:
                    txt_msg = " ".join((msg_el.inner_text(timeout=600) or "").split())
                    if any(
                        termo in txt_msg.lower()
                        for termo in ("não encontrado", "nenhum processo", "nenhum registro", "inexistente", "inválido")
                    ):
                        return _falha_eproc_agro(
                            numero_processo,
                            uf,
                            etapa="coleta",
                            estado_consulta="consulta não encontrada",
                            motivo=f"Processo {cnj_fmt} não localizado no Eproc {uf} ({grau}ºG): {txt_msg[:90]}",
                        )
            except Exception:
                pass

            page.wait_for_timeout(350)

        if not encontrou_capa:
            return _falha_eproc_agro(
                numero_processo,
                uf,
                etapa="coleta",
                estado_consulta="timeout",
                motivo=f"Tempo limite (14s) aguardando abertura da capa do processo {cnj_fmt} no Eproc {uf} ({grau}ºG).",
            )

        capa = _extrair_capa_e_eventos_eproc_agro(page)
        resultado = {
            "encontrado": True,
            "numero_processo": numero_processo,
            "sistema": "EPROC",
            "uf": uf,
            "etapa": "coleta",
            "estado_consulta": "consultado",
            "motivo": f"Processo {cnj_fmt} consultado com sucesso no Eproc {uf} ({grau}ºG)",
            "reus": capa.get("reus", ""),
            "valor_causa": capa.get("valor_causa", ""),
            "status_numero": capa.get("status_numero", ""),
            "devedor_principal": cliente or "",
            "avalista": "Não consta",
            "garantia": "Não consta",
            "avaliacao_recente": "",
            "ctr_arquivo": "",
        }

        if not resultado["status_numero"]:
            movs = _coletar_eventos_eproc(page)
            if movs:
                resultado["status_numero"] = f"{movs[0][0]} - {movs[0][1][:90]}"

        textos_docs = []
        bytes_ctr_principal = b""
        abriu_ctr = False

        try:
            links_docs = page.locator("#tblEventos a, table[id*='Evento'] a")
            qtd_links = min(links_docs.count(), 45)
            candidatos_ini = []
            candidatos_ctr = []

            for i in range(qtd_links):
                el = links_docs.nth(i)
                txt_l = " ".join((el.inner_text() or "").split()).strip()
                low_l = txt_l.lower()
                if not txt_l:
                    continue
                if any(k in low_l for k in ("petição inicial", "peticao inicial", "inicial", "inic1")):
                    candidatos_ini.append(el)
                if any(k in low_l for k in ("ctr", "cédula", "cedula", "contrato", "título", "titulo", "garantia")):
                    candidatos_ctr.append(el)

            def _baixar_ou_ler_link_eproc(link_el):
                txt_doc = ""
                pdf_b = b""
                abas_antes = set(page.context.pages)
                try:
                    with page.context.expect_page(timeout=5000) as pop:
                        link_el.click(force=True)
                    aba_doc = pop.value
                except Exception:
                    page.wait_for_timeout(800)
                    dif = set(page.context.pages) - abas_antes
                    aba_doc = list(dif)[0] if dif else None

                if aba_doc is not None:
                    try:
                        aba_doc.wait_for_load_state("domcontentloaded", timeout=10000)
                        aba_doc.wait_for_timeout(900)
                        u_doc = aba_doc.url or ""
                        if u_doc.startswith("http"):
                            resp = aba_doc.context.request.get(u_doc, timeout=8000)
                            if resp.ok and b"%PDF" in resp.body()[:2048]:
                                pdf_b = resp.body()
                                if pypdf is not None:
                                    leitor = pypdf.PdfReader(io.BytesIO(pdf_b))
                                    txt_doc = "\n".join(
                                        (pg.extract_text() or "") for pg in leitor.pages[:25]
                                    ).strip()
                        if not txt_doc:
                            txt_doc = (aba_doc.locator("body").inner_text(timeout=3000) or "").strip()
                    except Exception:
                        pass
                    finally:
                        try:
                            if not aba_doc.is_closed():
                                aba_doc.close()
                        except Exception:
                            pass
                        try:
                            page.bring_to_front()
                        except Exception:
                            pass
                return txt_doc, pdf_b

            for el_i in candidatos_ini[:2]:
                t_i, _ = _baixar_ou_ler_link_eproc(el_i)
                if t_i:
                    textos_docs.append(t_i)

            for el_c in candidatos_ctr[:2]:
                t_c, b_c = _baixar_ou_ler_link_eproc(el_c)
                if t_c:
                    textos_docs.append(t_c)
                    abriu_ctr = True
                if b_c and not bytes_ctr_principal:
                    bytes_ctr_principal = b_c
                    abriu_ctr = True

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
                    page.screenshot(path=cam_png)
                    resultado["ctr_arquivo"] = cam_png

        except Exception as e_doc:
            print(f"  [AVISO EPROC {uf} AGRO] Falha ao ler documentos do processo: {e_doc}")

        txt_combinado = "\n\n".join(textos_docs).strip()
        if txt_combinado:
            parsed = (
                interpretar_peticao_cb(txt_combinado, cliente=cliente)
                if callable(interpretar_peticao_cb)
                else _parse_campos_peticao_fallback_eproc(txt_combinado, cliente=cliente)
            )
            if isinstance(parsed, dict):
                for campo in ("devedor_principal", "avalista", "garantia", "avaliacao_recente"):
                    if parsed.get(campo):
                        resultado[campo] = parsed[campo]
                if not resultado["valor_causa"] and parsed.get("valor_causa"):
                    resultado["valor_causa"] = parsed["valor_causa"]

        print(
            f"  [EPROC {uf} AGRO] Processo {numero_processo} | Réus: {resultado['reus'] or '-'} | "
            f"Valor Causa: {resultado['valor_causa'] or '-'} | "
            f"Último evento: {resultado['status_numero'] or '-'} | "
            f"Devedor: {resultado['devedor_principal'] or '-'}"
        )
        return resultado
    except Exception as e:
        estado_ex = "timeout" if "timeout" in str(e).lower() else "seletor não localizado"
        return _falha_eproc_agro(
            numero_processo,
            uf,
            etapa="coleta",
            estado_consulta=estado_ex,
            motivo=f"Erro ao consultar processo {cnj_fmt} no Eproc {uf} ({grau}ºG): {e}",
        )



def _extrair_texto_html_eproc_mg(html_str: str) -> str:
    txt = re.sub(r"(?is)<(script|style)[^>]*>.*?</\1>", " ", str(html_str or ""))
    txt = re.sub(r"(?s)<[^>]+>", " ", txt)
    import html as _html
    txt = _html.unescape(txt)
    return " ".join(txt.split()).strip()


def consultar_processo_eproc_mg(
    page,
    numero_processo: str,
    grau: str = "1",
    cliente: str = "",
    ultima_data_word: str = None,
    ultimo_id_word: str = None,
    ids_vistos_snapshot: list = None,
    pasta_pdfs: str = "",
    modulo: str = "RJ",
    resumir_fn=None,
    stop_event=None,
) -> dict:
    """Fluxo HTML dedicado para o EPROC MG (1º e 2º Grau), sem receita XPath."""
    digitos = re.sub(r"\D", "", str(numero_processo or ""))
    cnj_fmt = formatar_numero_cnj(digitos) or str(numero_processo or "").strip()
    resultado = {
        "pdfs": [],
        "id_capturado": None,
        "iguais": False,
        "sem_processo": False,
        "erro_detalhe": None,
        "ultima_data_word": ultima_data_word,
    }
    if len(digitos) != 20:
        resultado["erro_detalhe"] = f"Número CNJ inválido para EPROC MG: {numero_processo}"
        return resultado

    try:
        page.bring_to_front()
    except Exception:
        pass

    def _eh_tela_login_eproc() -> bool:
        try:
            u_low = (page.url or "").lower()
            if "externo_controlador.php" in u_low:
                return True
            if page.locator("input[type='password']").count() > 0 and page.locator("button:has-text('Entrar'), input[value='Entrar']").count() > 0:
                return True
        except Exception:
            pass
        return False

    if _eh_tela_login_eproc():
        resultado["erro_detalhe"] = "SESSAO_EXPIRADA"
        return resultado

    # 1) Garante que está na tela Consulta Processual (preservando &hash= da sessão)
    campo = page.locator("#numNrProcesso, input[name='numNrProcesso']").first
    campo_visivel = False
    try:
        campo_visivel = campo.count() > 0 and campo.is_visible()
    except Exception:
        campo_visivel = False

    if not campo_visivel:
        href_assinado = None
        try:
            href_assinado = page.evaluate(
                """() => {
                    const links = Array.from(document.querySelectorAll("a[href*='acao=processo_consultar']"));
                    for (const a of links) {
                        const h = a.getAttribute('href') || '';
                        if (h.includes('hash=')) return h;
                    }
                    return null;
                }"""
            )
        except Exception:
            href_assinado = None

        if href_assinado:
            url_cons = urllib.parse.urljoin(page.url, href_assinado)
            page.goto(url_cons, wait_until="domcontentloaded", timeout=20000)
        else:
            # Expande o menu "Consulta Processual" e clica no link assinado
            try:
                menu_cp = page.locator("a:has-text('Consulta Processual'), span:has-text('Consulta Processual')").first
                if menu_cp.count() > 0 and menu_cp.is_visible():
                    menu_cp.click(force=True, timeout=3000)
                    page.wait_for_timeout(400)
                sub_cp = page.locator("a[href*='acao=processo_consultar'], a:has-text('Consultar Processos')").first
                if sub_cp.count() > 0 and sub_cp.is_visible():
                    sub_cp.click(force=True, timeout=5000)
            except Exception:
                pass

    if _eh_tela_login_eproc():
        resultado["erro_detalhe"] = "SESSAO_EXPIRADA"
        return resultado

    try:
        page.wait_for_load_state("load", timeout=10000)
    except Exception:
        pass

    try:
        campo.wait_for(state="visible", timeout=15000)
    except Exception as e_cmp:
        if _eh_tela_login_eproc():
            resultado["erro_detalhe"] = "SESSAO_EXPIRADA"
            return resultado
        resultado["erro_detalhe"] = f"Campo #numNrProcesso não localizado no EPROC MG ({grau}ºG): {e_cmp}"
        return resultado

    campo.click(force=True)
    campo.fill("")
    campo.fill(cnj_fmt)
    page.wait_for_timeout(200)
    try:
        val_atual = re.sub(r"\D", "", campo.input_value() or "")
        if val_atual != digitos:
            campo.fill("")
            campo.type(digitos, delay=20)
            page.wait_for_timeout(200)
    except Exception:
        pass

    btn_cons = page.locator("#sbmConsultar, button[name='sbmConsultar']").locator("visible=true").first
    if btn_cons.count() > 0:
        btn_cons.click(force=True)
    else:
        campo.press("Enter")

    print(f"  [EPROC MG {grau}ºG] Consultando {cnj_fmt}...")

    # 2) Aguarda tabela #tblEventos ou mensagem de "Processo não encontrado"
    fim = time.monotonic() + 25.0
    encontrou_eventos = False
    while time.monotonic() < fim:
        if stop_event and stop_event.is_set():
            resultado["erro_detalhe"] = "Execução interrompida pelo usuário."
            return resultado
        _tratar_modal_sigilo_eproc(page)
        try:
            if page.locator("#tblEventos").count() > 0 and page.locator("#tblEventos").first.is_visible():
                encontrou_eventos = True
                break
        except Exception:
            pass
        try:
            txt_body = (page.locator("body").inner_text(timeout=1200) or "")
            low = txt_body.lower()
            if (
                "processo não encontrado" in low
                or "processo nao encontrado" in low
                or "nenhum processo" in low
                or "não localizado" in low
                or "nao localizado" in low
            ):
                resultado["sem_processo"] = True
                print(f"  [EPROC MG {grau}ºG] Processo não encontrado no portal ({cnj_fmt}).")
                return resultado
            # Se abriu lista de seleção intermediária, clica no link do processo
            link_res = page.locator(f"a:has-text('{cnj_fmt}'), a:has-text('{digitos}')").first
            if link_res.count() > 0 and link_res.is_visible():
                link_res.click(force=True)
                page.wait_for_timeout(1000)
                continue
        except Exception:
            pass
        page.wait_for_timeout(350)

    if not encontrou_eventos:
        resultado["erro_detalhe"] = f"Timeout aguardando tabela #tblEventos no EPROC MG ({grau}ºG) para {cnj_fmt}."
        return resultado

    # 3) Extrai todos os eventos de #tblEventos
    eventos = page.evaluate(r"""() => {
        const out = [];
        const rows = Array.from(document.querySelectorAll('#tblEventos tbody tr'));
        for (const tr of rows) {
            const tds = Array.from(tr.querySelectorAll('td'));
            if (tds.length < 3) continue;
            const mEv = (tds[0].innerText || '').trim().match(/^\d+/);
            const evNum = mEv ? mEv[0] : '';
            const dtRaw = (tds[1].innerText || '').trim();
            const desc = (tds[2].innerText || '').replace(/\s+/g, ' ').trim();
            const docs = [];
            if (tds.length >= 5) {
                for (const a of Array.from(tds[4].querySelectorAll('a.infraLinkDocumento'))) {
                    docs.push({
                        nome: (a.innerText || '').replace(/\s+/g, ' ').trim(),
                        href: a.getAttribute('href') || '',
                        mimetype: (a.getAttribute('data-mimetype') || '').toLowerCase(),
                        doc_id: a.getAttribute('data-doc') || '',
                    });
                }
            }
            if (evNum || desc) {
                out.push({ evento: evNum, data_raw: dtRaw, descricao: desc, docs });
            }
        }
        return out;
    }""") or []

    if not eventos:
        print(f"  [EPROC MG {grau}ºG] Nenhum evento na tabela #tblEventos.")
        resultado["iguais"] = True
        return resultado

    ultimo_ev = str(eventos[0].get("evento") or "").strip()
    resultado["id_capturado"] = ultimo_ev or None
    ids_vistos = {str(x or "").strip() for x in (ids_vistos_snapshot or []) if str(x or "").strip()}
    id_word_limpo = str(ultimo_id_word or "").strip()

    if id_word_limpo and ultimo_ev == id_word_limpo:
        resultado["iguais"] = True
        print(f"  [EPROC MG {grau}ºG] Último evento #{ultimo_ev} igual ao Word; nada novo.")
        return resultado
    if id_word_limpo and ultimo_ev.isdigit() and id_word_limpo.isdigit() and int(ultimo_ev) <= int(id_word_limpo):
        resultado["iguais"] = True
        print(f"  [EPROC MG {grau}ºG] Último evento #{ultimo_ev} <= Word #{id_word_limpo}; nada novo.")
        return resultado

    from automacao import corresponde_lista_pertinente_local, analisar_scan_pdf_com_ia
    data_corte_dt = parse_data_movimentacao(ultima_data_word) if ultima_data_word else None

    eventos_novos = []
    for ev in eventos:
        ev_id = str(ev.get("evento") or "").strip()
        if ev_id and ev_id in ids_vistos:
            continue
        if id_word_limpo and ev_id.isdigit() and id_word_limpo.isdigit() and int(ev_id) <= int(id_word_limpo):
            continue
        dt_ev_str = normalizar_data(ev.get("data_raw"))
        dt_ev = parse_data_movimentacao(dt_ev_str) if dt_ev_str else None
        if data_corte_dt and dt_ev and dt_ev < data_corte_dt:
            continue
        ev["data"] = dt_ev_str or ""
        eventos_novos.append(ev)

    print(f"  [EPROC MG {grau}ºG] #tblEventos: {len(eventos)} evento(s); último=#{ultimo_ev}; Word={id_word_limpo or '-'}; novos={len(eventos_novos)}.")
    if not eventos_novos:
        resultado["iguais"] = True
        return resultado

    itens_para_resumo = []
    for ev in eventos_novos:
        if stop_event and stop_event.is_set():
            break
        ev_id = ev.get("evento") or ""
        desc_ev = ev.get("descricao") or ""
        if not corresponde_lista_pertinente_local(desc_ev):
            print(f"  [EPROC MG FORA DA LISTA] Ev. {ev_id} ({desc_ev[:65]}) — não pertinente na timeline; ignorado.")
            continue

        docs = ev.get("docs") or []
        if not docs:
            itens_para_resumo.append({
                "id_mov": ev_id,
                "data": ev.get("data") or "",
                "base_resumo": desc_ev,
                "tipo_doc": desc_ev,
                "caminho_pdf": "",
            })
            continue

        for doc in docs:
            try:
                import automacao as _svc_ep2
                if getattr(_svc_ep2, "watchdog_ativo_expirou", lambda: False)():
                    raise RuntimeError("TIMEOUT_PROCESSO_60S")
                if hasattr(_svc_ep2, "pulsar_watchdog_progresso"):
                    _svc_ep2.pulsar_watchdog_progresso(f"EPROC MG: doc {doc.get('nome') or ''}")
            except RuntimeError:
                raise
            except Exception:
                pass
            href = doc.get("href") or ""
            if not href:
                continue
            url_doc = urllib.parse.urljoin(page.url, href)
            mime = doc.get("mimetype") or ""
            nome_doc = doc.get("nome") or "Documento"
            texto_doc = ""
            caminho_pdf = ""

            try:
                resp = page.context.request.get(url_doc, timeout=25000)
                corpo = resp.body() if resp.status < 400 else b""
            except Exception:
                corpo = b""

            if corpo and b"%PDF" in corpo[:2048]:
                if pasta_pdfs:
                    os.makedirs(pasta_pdfs, exist_ok=True)
                    nome_arq = f"EPROC_MG{grau}G_{ev_id}_{re.sub(r'[^0-9A-Za-z_-]', '', nome_doc)}_{int(time.time())}.pdf"
                    caminho_pdf = os.path.join(pasta_pdfs, nome_arq)
                    with open(caminho_pdf, "wb") as f_pdf:
                        f_pdf.write(corpo)
                if pypdf is not None:
                    try:
                        leitor = pypdf.PdfReader(io.BytesIO(corpo))
                        texto_doc = "\n".join((pg_p.extract_text() or "") for pg_p in leitor.pages[:15]).strip()
                    except Exception:
                        texto_doc = ""
                if not texto_doc and caminho_pdf:
                    try:
                        res_scan, _ = analisar_scan_pdf_com_ia(
                            caminho_pdf=caminho_pdf,
                            tipo_doc=f"{desc_ev} ({nome_doc})",
                            modulo=modulo,
                            nome_empresa=cliente,
                        )
                        texto_doc = res_scan or ""
                    except Exception:
                        pass
            elif corpo and (mime == "html" or b"<html" in corpo[:1024].lower() or b"<body" in corpo[:2048].lower()):
                texto_doc = _extrair_texto_html_eproc_mg(corpo.decode("utf-8", errors="replace"))
            else:
                # Fallback abrindo em nova aba como o usuário faz no navegador
                nova_aba = None
                try:
                    nova_aba = page.context.new_page()
                    nova_aba.goto(url_doc, wait_until="domcontentloaded", timeout=20000)
                    texto_doc = (nova_aba.locator("body").inner_text(timeout=3000) or "").strip()
                except Exception:
                    pass
                finally:
                    if nova_aba and not nova_aba.is_closed():
                        try:
                            nova_aba.close()
                        except Exception:
                            pass

            base_resumo = texto_doc or desc_ev
            itens_para_resumo.append({
                "id_mov": ev_id,
                "data": ev.get("data") or "",
                "base_resumo": base_resumo,
                "tipo_doc": f"{desc_ev} - {nome_doc}",
                "caminho_pdf": caminho_pdf,
            })

    if itens_para_resumo:
        if callable(resumir_fn) and len(itens_para_resumo) > 1:
            with ThreadPoolExecutor(max_workers=5) as _pool_ep:
                futs_ep = [
                    _pool_ep.submit(resumir_fn, it_r["base_resumo"], it_r["tipo_doc"], modulo, nome_empresa=cliente)
                    for it_r in itens_para_resumo
                ]
                resumos_ep = [f.result() for f in futs_ep]
        else:
            resumos_ep = [
                resumir_fn(it_r["base_resumo"], it_r["tipo_doc"], modulo, nome_empresa=cliente)
                if callable(resumir_fn)
                else it_r["base_resumo"][:350]
                for it_r in itens_para_resumo
            ]
        for it_r, resumo_final in zip(itens_para_resumo, resumos_ep):
            entry = {
                "id_mov": it_r["id_mov"],
                "data": it_r["data"],
                "texto_resumo": resumo_final or it_r["base_resumo"][:350],
                "ref_doc": f"ID({it_r['id_mov']})",
            }
            if it_r["caminho_pdf"]:
                entry["caminho_pdf"] = it_r["caminho_pdf"]
            resultado["pdfs"].append(entry)

    return resultado
