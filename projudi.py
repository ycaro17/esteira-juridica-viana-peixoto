# -*- coding: utf-8 -*-
"""Receitas e regras específicas do sistema Projudi."""

import re
import time
import os

from filtro_movimentacoes import movimentacao_no_corte, motivo_data_corte_invalida, parse_data_movimentacao

RECEITAS_INICIAIS_PROJUDI = {
    "PROJUDI_AM_1": {
        "sistema": "PROJUDI",
        "uf": "AM",
        "grau": "1",
        "incompleta": False,
        "sem_mais_movimentacao": False,
        "tipo_ref_word": "ID",
        "gerar_pdf_seq": True,
        "atualizado_em": "19/11/2026 13:30:00",
        "passos": [
            {
                "acao": "CLICAR",
                "descricao": "Menu Processos",
                "xpath": "/html/body/div[1]/div/div/table/tbody/tr/td/table/tbody/tr/td[8]/a/div/table/tbody/tr/td/font",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "CLICAR",
                "descricao": "Submenu 1º Grau",
                "xpath": "/html/body/div[11]/table/tbody/tr/td/table/tbody/tr[1]/td",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "PREENCHER_COMPLETO",
                "descricao": "Barra de pesquisa do processo",
                "xpath": "/html/body/div[1]/div[2]/form/fieldset/table/tbody/tr[4]/td[2]/input[1]",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "CLICAR",
                "descricao": "Botão Pesquisar",
                "xpath": "/html/body/div[1]/div[2]/form/table/tbody/tr/td[2]/input",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "CLICAR",
                "descricao": "Link do processo encontrado",
                "xpath": "/html/body/div[1]/div[2]/form/table[2]/tbody/tr/td[2]/a",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "CAPTURAR_ID",
                "descricao": "Último ID válido da movimentação",
                "xpath": "/html/body/div[1]/div[2]/form/fieldset/table[3]/tbody/tr[2]/td/div/div/div/table/tbody/tr[3]/td[2]",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "CLICAR_EXPANDIR",
                "descricao": "Sinal de + da movimentação",
                "xpath": "/html/body/div[1]/div[2]/form/fieldset/table[3]/tbody/tr[2]/td/div/div/div/table/tbody/tr[3]/td[1]/a",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "ABRIR_PDF_NOVA_ABA",
                "descricao": "Link do arquivo PDF (abre em nova aba)",
                "xpath": "/html/body/div[1]/div[2]/form/fieldset/table[3]/tbody/tr[2]/td/div/div/div/table/tbody/tr[4]/td/div/table/tbody/tr/td[5]/a",
                "gerar_pdf_seq": True,
                "frame_path": [],
                "fallback": {},
            },
        ],
    },
    "PROJUDI_AM_2": {
        "sistema": "PROJUDI",
        "uf": "AM",
        "grau": "2",
        "incompleta": False,
        "sem_mais_movimentacao": False,
        "tipo_ref_word": "ID",
        "atualizado_em": "02/12/2026 08:12:18",
        "passos": [
            {
                "acao": "CLICAR",
                "descricao": "Menu Processos",
                "xpath": "/html/body/div[1]/div/div/table/tbody/tr/td/table/tbody/tr/td[8]/a/div/table/tbody/tr/td/font",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "CLICAR",
                "descricao": "Submenu 2º Grau",
                "xpath": "/html/body/div[11]/table/tbody/tr/td/table/tbody/tr[2]/td/a/div/table/tbody/tr/td[1]/font",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "PREENCHER_COMPLETO",
                "descricao": "Barra de pesquisa do processo (2º Grau)",
                "xpath": "/html/body/div[1]/div[2]/form/fieldset/table/tbody/tr[4]/td[2]/input[1]",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "CLICAR",
                "descricao": "Botão Pesquisar (2º Grau)",
                "xpath": "/html/body/div[1]/div[2]/form/table/tbody/tr/td[2]/input",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "CLICAR",
                "descricao": "Link do processo encontrado (2º Grau)",
                "xpath": "/html/body/div[1]/div[2]/form/table[2]/tbody/tr/td[2]",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "CLICAR",
                "descricao": "Aba Movimentações (2º Grau)",
                "xpath": "/html/body/div[1]/div[2]/form/fieldset/table[3]/tbody/tr[1]/td/div/ul/li[3]/div[2]/a",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "CAPTURAR_ID",
                "descricao": "Último ID válido da movimentação (2º Grau)",
                "xpath": "/html/body/div[1]/div[2]/form/fieldset/table[3]/tbody/tr[2]/td/div[3]/div/div/table/tbody/tr[5]/td[2]",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "CLICAR_EXPANDIR",
                "descricao": "Sinal de + da movimentação (2º Grau)",
                "xpath": "/html/body/div[1]/div[2]/form/fieldset/table[3]/tbody/tr[2]/td/div[3]/div/div/table/tbody/tr[5]/td[1]/a/img",
                "frame_path": [],
                "fallback": {},
            },
            {
                "acao": "ABRIR_PDF_NOVA_ABA",
                "descricao": "Link do arquivo PDF (2º Grau; abre em nova aba)",
                "xpath": "/html/body/div[1]/div[2]/form/fieldset/table[3]/tbody/tr[2]/td/div[3]/div/div/table/tbody/tr[6]/td/div/table/tbody/tr/td[5]/a",
                "frame_path": [],
                "fallback": {},
            },
        ],
    },
}

# Coringa 1º grau: espelho da PROJUDI_AM_1 (com gerar_pdf_seq), usado por
# qualquer UF sem receita própria via obter_registro_receita (exata -> "*").
RECEITAS_INICIAIS_PROJUDI["PROJUDI_*_1"] = {
    **RECEITAS_INICIAIS_PROJUDI["PROJUDI_AM_1"],
    "uf": "*",
    "passos": [dict(passo) for passo in RECEITAS_INICIAIS_PROJUDI["PROJUDI_AM_1"]["passos"]],
}


def _coletar_linhas_novas_projudi(
    page,
    xpath_id: str,
    xpath_mais: str,
    xpath_pdf: str,
    ultimo_id_word: str = None,
    ids_vistos=None,
    ultima_data_word: str = None,
    gerar_pdf_seq: bool = False,
) -> dict:
    """
    Identifica o maior ID no Projudi e retorna as linhas com ID > ultimo_id_word.
    Sem referência salva, retorna todas as linhas identificadas para leitura.
    Os itens retornados ficam em ordem cronológica crescente.

    Com ``gerar_pdf_seq`` ligada (receitas novas), ``maior_id`` é o maior Seq.
    numérico de TODAS as linhas da tabela (com ou sem ``+``), usado apenas para
    comparação com o Word/``id_capturado``; ``itens`` continua trazendo só as
    linhas com ``+`` (únicas com documento). As linhas novas sem ``+`` voltam
    separadamente em ``sem_arquivo``. Sem a flag, comportamento legado intacto.
    """
    m = re.match(r"^(.*/table/tbody)/tr\[\d+\](/td\[2\])$", xpath_id or "")
    if not m:
        return {"maior_id": None, "itens": []}

    base_tbody = m.group(1)
    _motivo_data = motivo_data_corte_invalida(ultima_data_word)
    if _motivo_data:
        return {
            "maior_id": None,
            "itens": [],
            "erro": _motivo_data,
        }
    id_word_int = int(ultimo_id_word) if ultimo_id_word and str(ultimo_id_word).strip().isdigit() else None
    ids_vistos_set = {
        str(item or "").strip() for item in (ids_vistos or []) if str(item or "").strip()
    }

    for fr in [page.main_frame] + list(page.frames):
        try:
            resultado_js = fr.evaluate(
                r"""(baseXp) => {
                    const res = document.evaluate(baseXp, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null);
                    const tbody = res.singleNodeValue;
                    if (!tbody) return {candidatas: [], sem_arquivo: [], maior_id_geral: null};
                    const rows = Array.from(tbody.children).filter(el => el.tagName === 'TR');
                    const candidatas = [];
                    const semArquivo = [];
                    let maiorGeral = null;
                    rows.forEach((tr, i) => {
                        const td1Link = tr.querySelector('td:nth-child(1) a');
                        const td2 = tr.querySelector('td:nth-child(2)');
                        const td2Txt = td2 ? td2.innerText.replace(/\s+/g, ' ').trim() : '';
                        const idPuro = /^\d+$/.test(td2Txt) ? parseInt(td2Txt, 10) : null;
                        const idTxt = td2 ? td2.innerText.replace(/\D/g, '') : '';
                        if (idPuro !== null && (maiorGeral === null || idPuro > maiorGeral)) {
                            maiorGeral = idPuro;
                        }
                        const td3 = tr.querySelector('td:nth-child(3)');
                        const td4 = tr.querySelector('td:nth-child(4)');
                        const dataMatch = (td3 ? td3.innerText : tr.innerText).match(/\b(\d{2}\/\d{2}\/\d{4})\b/);
                        const base = {
                            idx1: i + 1,
                            idNum: idPuro !== null ? idPuro : parseInt(idTxt || '0', 10),
                            idPuro: idPuro,
                            data: dataMatch ? dataMatch[1] : '',
                            descricao: (td4 ? td4.innerText : tr.innerText).replace(/\s+/g, ' ').trim()
                        };
                        if (td1Link && idTxt) {
                            candidatas.push(base);
                        } else if (idPuro !== null) {
                            semArquivo.push(base);
                        }
                    });
                    return {candidatas: candidatas, sem_arquivo: semArquivo, maior_id_geral: maiorGeral};
                }""",
                base_tbody,
            )
            if isinstance(resultado_js, dict):
                dados_linhas = resultado_js.get("candidatas") or []
                linhas_sem_arquivo = resultado_js.get("sem_arquivo") or []
                maior_id_geral_js = resultado_js.get("maior_id_geral")
            else:
                # Formato legado (lista pura), mantido por compatibilidade.
                dados_linhas = resultado_js or []
                linhas_sem_arquivo = []
                maior_id_geral_js = None
            if dados_linhas or (gerar_pdf_seq and maior_id_geral_js is not None):
                ordenadas_desc = sorted(dados_linhas, key=lambda x: x["idNum"], reverse=True)
                if gerar_pdf_seq and maior_id_geral_js is not None:
                    maior_id = int(maior_id_geral_js)
                elif ordenadas_desc:
                    maior_id = ordenadas_desc[0]["idNum"]
                else:
                    maior_id = None

                if id_word_int is not None:
                    candidatas_id = [item for item in dados_linhas if item["idNum"] > id_word_int]
                else:
                    candidatas_id = dados_linhas
                novas = [
                    item
                    for item in candidatas_id
                    if str(item["idNum"]) not in ids_vistos_set
                    and (
                        not ultima_data_word
                        or movimentacao_no_corte(item.get("data"), ultima_data_word)
                    )
                ]
                filtradas_por_corte = len(candidatas_id) > 0 and len(novas) == 0

                # Ordem cronológica crescente (do mais antigo novo até o mais recente)
                novas_cronologicas = sorted(novas, key=lambda x: x["idNum"])
                itens_preparados = []
                for item in novas_cronologicas:
                    n = int(item["idx1"])
                    xp_mais_n = re.sub(r"/tr\[\d+\]/td\[1\]/a", f"/tr[{n}]/td[1]/a", xpath_mais or "")
                    xp_pdf_n = re.sub(
                        r"/tr\[\d+\](/td/div/table/tbody/tr/td\[5\]/a)",
                        f"/tr[{n + 1}]\\1",
                        xpath_pdf or "",
                    )
                    itens_preparados.append({
                        "idx1": n,
                        "id_num": item["idNum"],
                        "data": item.get("data", ""),
                        "descricao": item.get("descricao", ""),
                        "base_tbody": base_tbody,
                        "xpath_mais": xp_mais_n,
                        "xpath_pdf": xp_pdf_n,
                        "tem_mais": True,
                        "frame": fr,
                    })

                # Linhas novas SEM sinal de + (só existem com a flag ligada):
                # não têm documento; voltam separadas para o processador emitir
                # o texto da própria linha, sem virar item de PDF.
                candidatas_sem_id = (
                    [item for item in linhas_sem_arquivo if item["idNum"] > id_word_int]
                    if id_word_int is not None
                    else list(linhas_sem_arquivo)
                )
                novas_sem = [
                    item
                    for item in candidatas_sem_id
                    if str(item["idNum"]) not in ids_vistos_set
                    and (
                        not ultima_data_word
                        or movimentacao_no_corte(item.get("data"), ultima_data_word)
                    )
                ]
                sem_arquivo_preparados = [
                    {
                        "idx1": int(item["idx1"]),
                        "id_num": item["idNum"],
                        "data": item.get("data", ""),
                        "descricao": item.get("descricao", ""),
                        "base_tbody": base_tbody,
                        "tem_mais": False,
                        "frame": fr,
                    }
                    for item in sorted(novas_sem, key=lambda x: x["idNum"])
                ]
                return {
                    "maior_id": maior_id,
                    "maior_id_geral": int(maior_id_geral_js) if maior_id_geral_js is not None else maior_id,
                    "itens": itens_preparados,
                    "sem_arquivo": sem_arquivo_preparados,
                    "ids_vistos": [str(item["idNum"]) for item in novas],
                    "filtradas_por_corte": filtradas_por_corte,
                }
        except Exception:
            continue

    return {"maior_id": None, "itens": []}


def _detectar_gerar_pdf_seq(passos_exec: list, idx_passo: int) -> bool:
    """Lê a flag ``gerar_pdf_seq`` nos passos CAPTURAR_ID/CLICAR_EXPANDIR/ABRIR_PDF."""
    for desloc in (0, 1, 2):
        pos = idx_passo + desloc
        if 0 <= pos < len(passos_exec or []) and (passos_exec[pos] or {}).get("gerar_pdf_seq"):
            return True
    return False


def _nome_pdf_seq_projudi(seq, subref: str = "", total_arquivos: int = 1, indice: int = 0) -> str:
    """
    Nome do PDF salvo por Seq. no fluxo novo:
    1 arquivo -> "<seq>.pdf"; 2+ arquivos -> "<subref>.pdf" (ex.: "88.1.pdf").
    """
    seq_digits = re.sub(r"\D", "", str(seq or ""))
    if int(total_arquivos or 1) <= 1:
        return f"{seq_digits}.pdf"
    match_sub = re.match(r"^(\d+)\.(\d+)$", str(subref or "").strip())
    if match_sub and match_sub.group(1) == seq_digits:
        return f"{seq_digits}.{match_sub.group(2)}.pdf"
    return f"{seq_digits}.{int(indice) + 1}.pdf"


def _ler_seq_linha_projudi(frame, xpath_mais: str):
    """Lê o td[2] (Seq.) da linha apontada por xpath_mais; None se não der."""
    if frame is None or not xpath_mais:
        return None
    xpath_td2 = re.sub(r"/td\[1\]/a.*$", "/td[2]", str(xpath_mais))
    if xpath_td2 == str(xpath_mais):
        return None
    try:
        valor = frame.evaluate(
            r"""(xp) => {
                const res = document.evaluate(xp, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null);
                const no = res.singleNodeValue;
                return no ? no.textContent.replace(/\s+/g, ' ').trim() : '';
            }""",
            xpath_td2,
        )
        digitos = re.sub(r"\D", "", str(valor or ""))
        return digitos or None
    except Exception:
        return None


def _coletar_links_pdf_sublinha_projudi(frame, base_tbody: str, idx1: int, seq) -> dict:
    """
    Coleta todos os <a> da sublinha (tr seguinte à linha principal) com texto/href.
    Retorna {"anchors": [...], "links_pdf": [...], "sublinha_texto": "..."}.
    Cada anchor: {"idx", "texto", "href", "subref"}; idx é a posição entre todos
    os <a> da sublinha (para locator(...).nth(idx)).
    """
    vazio = {"anchors": [], "links_pdf": [], "sublinha_texto": ""}
    if frame is None or not base_tbody:
        return vazio
    try:
        resultado = frame.evaluate(
            r"""(args) => {
                const baseXp = args[0]; const idx1 = args[1]; const seq = String(args[2]);
                const res = document.evaluate(baseXp, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null);
                const tbody = res.singleNodeValue;
                if (!tbody) return {anchors: [], sublinha_texto: ''};
                const rows = Array.from(tbody.children).filter(el => el.tagName === 'TR');
                const sub = rows[idx1] || null;
                if (!sub) return {anchors: [], sublinha_texto: ''};
                const subTxt = (sub.innerText || '').replace(/\s+/g, ' ').trim();
                const padraoSub = new RegExp('(^|\\s)(' + seq + '\\.\\d+)\\b');
                const anchors = Array.from(sub.querySelectorAll('a')).map((a, k) => {
                    const trProx = a.closest ? a.closest('tr') : null;
                    const linhaTxt = ((trProx && trProx.innerText) || subTxt).replace(/\s+/g, ' ').trim();
                    const mSub = linhaTxt.match(padraoSub) || subTxt.match(padraoSub);
                    return {
                        idx: k,
                        texto: (a.innerText || '').replace(/\s+/g, ' ').trim(),
                        href: a.getAttribute('href') || a.href || '',
                        subref: mSub ? mSub[2] : ''
                    };
                });
                return {anchors: anchors, sublinha_texto: subTxt};
            }""",
            [base_tbody, int(idx1), str(seq)],
        )
    except Exception:
        return vazio
    if not isinstance(resultado, dict):
        return vazio
    anchors = resultado.get("anchors") or []
    links_pdf = []
    for anc in anchors:
        texto_low = str(anc.get("texto") or "").lower()
        href_low = str(anc.get("href") or "").lower()
        if ".pdf" in texto_low or texto_low.endswith("pdf") or ".pdf" in href_low:
            links_pdf.append(anc)
    return {
        "anchors": anchors,
        "links_pdf": links_pdf,
        "sublinha_texto": str(resultado.get("sublinha_texto") or ""),
    }


def _aceite_estrito_pdf_seq(info_pdf, seq) -> tuple:
    """
    Aceite estrito do fluxo gerar_pdf_seq: caminho_pdf válido no disco +
    texto extraído + conferência de Ref. mov. == "ok". Retorna (aceito, motivo).
    """
    if not isinstance(info_pdf, dict):
        return False, f"PDF da Seq. {seq} sem retorno da extração."
    caminho_pdf = str(info_pdf.get("caminho_pdf") or "").strip()
    if not caminho_pdf:
        return False, f"PDF da Seq. {seq} não foi salvo (caminho vazio)."
    if not os.path.exists(caminho_pdf):
        return False, f"PDF da Seq. {seq} salvo não localizado em disco: {caminho_pdf}."
    if not (str(info_pdf.get("texto_resumo") or "").strip() or info_pdf.get("paginas_resumo")):
        try:
            from automacao import analisar_scan_pdf_com_ia
            resumo_scan_pj, data_scan_pj = analisar_scan_pdf_com_ia(
                caminho_pdf=caminho_pdf,
                tipo_doc=f"Seq. {seq}",
            )
            if resumo_scan_pj:
                info_pdf["texto_resumo"] = resumo_scan_pj
                info_pdf["paginas_resumo"] = [resumo_scan_pj]
                if data_scan_pj and not info_pdf.get("data"):
                    info_pdf["data"] = data_scan_pj
        except Exception:
            pass
    if not (str(info_pdf.get("texto_resumo") or "").strip() or info_pdf.get("paginas_resumo")):
        return False, f"PDF da Seq. {seq} sem texto extraível (possível escaneado)."
    conferencia = str(info_pdf.get("conferencia_ref_mov") or "")
    if conferencia != "ok":
        encontrada = str(info_pdf.get("ref_mov_encontrada") or "(ausente)")
        return False, (
            f"Conferência de Ref. mov. do PDF da Seq. {seq} = {conferencia or 'ausente'} "
            f"(esperado {seq}, encontrado {encontrada})."
        )
    return True, ""


def _processar_multi_id_projudi_pdf_seq(
    page, passos_exec: list, idx_passo: int, ultimo_id_word: str,
    resultado_extracao: dict, sis_label: str, grau: str,
    localizar_elemento_passo, verificar_sem_processo_na_tela,
    extrair_resumo_nova_aba_pdf, uf: str, ids_vistos=None,
    ultima_data_word=None, pasta_download_pdf: str = None,
) -> bool:
    """
    Fluxo novo Projudi (flag ``gerar_pdf_seq`` na receita):

    - ``maior_id`` geral = maior Seq. de todas as linhas (comparação/Word);
    - documentos só das linhas com ``+`` e Seq. > Word, em ordem crescente,
      guardando o td[2] antes de expandir (re-coleta uma vez se divergir);
    - todos os PDFs da sublinha são baixados pela sessão autenticada e salvos
      como ``<seq>.pdf`` (1 arquivo) ou ``<subref>.pdf`` (2+ arquivos);
    - aceite estrito por PDF: caminho válido + texto + Ref. mov. OK;
    - qualquer falha vira pendência em ``revisao_manual_projudi`` (nunca
      "sem manifestação" fabricada), sai de ``ids_vistos`` e o
      ``id_capturado`` não avança além do pendente.
    """
    def falhar(motivo: str) -> bool:
        resultado_extracao["erro_detalhe"] = motivo
        resultado_extracao[f"projudi_{grau}g_falha_extracao"] = True
        print(f"  [RECEITA FALHA] {motivo}")
        return True

    xpath_id = passos_exec[idx_passo].get("xpath", "")
    xpath_mais_base = passos_exec[idx_passo + 1].get("xpath", "")
    xpath_pdf_base = passos_exec[idx_passo + 2].get("xpath", "")
    frame_path_expandir = passos_exec[idx_passo + 1].get("frame_path") or []
    frame_path_pdf = passos_exec[idx_passo + 2].get("frame_path") or []

    def coletar_agora():
        return _coletar_linhas_novas_projudi(
            page, xpath_id, xpath_mais_base, xpath_pdf_base,
            ultimo_id_word=ultimo_id_word,
            ids_vistos=ids_vistos,
            ultima_data_word=ultima_data_word,
            gerar_pdf_seq=True,
        )

    coleta = {"maior_id": None, "itens": []}
    fim_tab = time.monotonic() + 10
    while time.monotonic() < fim_tab:
        coleta = coletar_agora()
        if coleta.get("maior_id") is not None:
            break
        if verificar_sem_processo_na_tela(page):
            resultado_extracao["sem_processo"] = True
            print(f"  [AVISO] Processo nao encontrado na tabela de resultados do {sis_label} {grau}ºG.")
            return True
        page.wait_for_timeout(300)

    if coleta.get("erro"):
        return falhar(coleta["erro"])

    maior_id = coleta.get("maior_id")
    if maior_id is None:
        return falhar(
            f"Tabela de movimentações do Projudi {uf} {grau}ºG não carregou "
            "ou os Seq. não foram localizados."
        )

    print(f"  [RECEITA ID] Último Seq. identificado no tribunal: {maior_id} (Word: {ultimo_id_word})")
    id_word_int = int(ultimo_id_word) if ultimo_id_word and str(ultimo_id_word).strip().isdigit() else None
    if id_word_int is not None and maior_id <= id_word_int:
        resultado_extracao["id_capturado"] = str(maior_id)
        resultado_extracao["iguais"] = True
        print("  [RECEITA] Seq. do tribunal já registrados no Word.")
        return False

    # Lista unificada crescente: documentos (com +) e textos sem arquivo.
    trabalho = []
    for it_doc in coleta.get("itens") or []:
        trabalho.append({"id_num": int(it_doc["id_num"]), "tipo": "doc", "item": it_doc})
    for it_sem in coleta.get("sem_arquivo") or []:
        trabalho.append({"id_num": int(it_sem["id_num"]), "tipo": "sem_arquivo", "item": it_sem})
    trabalho.sort(key=lambda w: w["id_num"])
    # Mesma Seq. nunca pode vir duas vezes (doc tem prioridade).
    ids_trabalho = set()
    trabalho_unico = []
    for w_item in trabalho:
        if w_item["id_num"] not in ids_trabalho:
            ids_trabalho.add(w_item["id_num"])
            trabalho_unico.append(w_item)
    trabalho = trabalho_unico

    if not trabalho:
        if coleta.get("filtradas_por_corte"):
            resultado_extracao["id_capturado"] = str(maior_id)
            resultado_extracao["iguais"] = True
            print(
                f"  [RECEITA] Nenhuma movimentação na data de corte ({ultima_data_word}) "
                f"ou posterior no Projudi {uf} {grau}ºG; nenhum PDF será aberto."
            )
            return False
        resultado_extracao["id_capturado"] = str(maior_id)
        resultado_extracao["iguais"] = True
        print("  [RECEITA] Nenhum Seq. novo após os filtros (corte/ids vistos) no Projudi.")
        return False

    print(
        f"  [RECEITA] {len(trabalho)} movimentação(ões) nova(s) após o Word "
        f"({ultimo_id_word}): {[w['id_num'] for w in trabalho]}"
    )

    pdfs_novos = []
    concluidos = []
    pendentes = []

    def registrar_pendente(seq_num, item_base, caminho_pdf="", conferencia="", motivo=""):
        pendentes.append({
            "id_mov": str(seq_num),
            "data": (item_base or {}).get("data", ""),
            "descricao": (item_base or {}).get("descricao", ""),
            "caminho_pdf": str(caminho_pdf or ""),
            "conferencia_ref_mov": str(conferencia or ""),
            "motivo": str(motivo or "Documento Projudi pendente de revisão manual."),
        })
        print(f"  [PROJUDI PDF SEQ {seq_num} REVISAO] {motivo}")

    for w_trabalho in trabalho:
        seq_num = int(w_trabalho["id_num"])
        id_atual = str(seq_num)
        item_inicial = w_trabalho["item"]
        desc_projudi_tl = (item_inicial.get("descricao") or "").strip()
        if desc_projudi_tl:
            try:
                from automacao import corresponde_lista_pertinente_local
                if not corresponde_lista_pertinente_local(desc_projudi_tl):
                    print(
                        f"  [PROJUDI FORA DA LISTA] Seq. {id_atual} ({desc_projudi_tl[:60]}) "
                        "— não pertinente na timeline; ignorado sem expandir."
                    )
                    concluidos.append(seq_num)
                    continue
            except Exception:
                pass

        if w_trabalho["tipo"] == "sem_arquivo":
            desc_linha = (item_inicial.get("descricao") or "").strip()
            if desc_linha:
                pdfs_novos.append({
                    "id_mov": id_atual,
                    "data": item_inicial.get("data", ""),
                    "texto_resumo": desc_linha,
                    "ref_doc": f"ID({id_atual})",
                    "paginas_resumo": [],
                })
                concluidos.append(seq_num)
                print(f"  [MOV -> WORD ID({id_atual})] Texto da linha (sem arquivo): {desc_linha[:85]}...")
            else:
                registrar_pendente(
                    seq_num, item_inicial,
                    motivo=f"Seq. {id_atual} sem arquivo e sem descrição na linha.",
                )
            continue

        # --- Documento: re-coleta e guarda do Seq. antes de expandir. ---
        it_mov = None
        seq_linha_ok = False
        for _tentativa in range(2):
            coleta_atual = coletar_agora()
            it_mov = next(
                (item for item in coleta_atual.get("itens", []) if int(item["id_num"]) == seq_num),
                None,
            )
            if it_mov is None:
                break
            frame_item = it_mov.get("frame") or page.main_frame
            seq_lida = _ler_seq_linha_projudi(frame_item, it_mov.get("xpath_mais", ""))
            if seq_lida is None or seq_lida == id_atual:
                seq_linha_ok = True
                break
            print(
                f"  [PROJUDI PDF SEQ {id_atual} GUARDA] td[2] divergente ({seq_lida}); "
                "re-coletando uma vez..."
            )
        if it_mov is None:
            registrar_pendente(
                seq_num, item_inicial,
                motivo=(
                    f"Não localizei novamente a Seq. {id_atual} no Projudi {uf} "
                    "após expandir movimentações anteriores."
                ),
            )
            continue
        if not seq_linha_ok:
            registrar_pendente(
                seq_num, it_mov,
                motivo=f"Guarda de Seq. divergente para a Seq. {id_atual} no Projudi {uf} após re-coleta.",
            )
            continue

        print(f"  [RECEITA ID {id_atual}] Expandindo (+) e verificando documento(s)...")
        el_mais = localizar_elemento_passo(page, {
            "xpath": it_mov["xpath_mais"],
            "frame_path": frame_path_expandir,
            "fallback": {},
        })
        if el_mais is None:
            registrar_pendente(
                seq_num, it_mov,
                motivo=f"Não localizei o botão + da Seq. {id_atual} no Projudi {uf}.",
            )
            continue
        try:
            el_mais.click(force=True)
            page.wait_for_timeout(500)
        except Exception as erro_expandir:
            registrar_pendente(
                seq_num, it_mov,
                motivo=f"Falha ao expandir a Seq. {id_atual} no Projudi {uf}: {erro_expandir}",
            )
            continue

        frame_item = it_mov.get("frame") or page.main_frame
        base_tbody = it_mov.get("base_tbody") or ""
        idx1_item = int(it_mov.get("idx1") or 0)
        n_sub = idx1_item + 1

        info_sublinha = {"anchors": [], "links_pdf": [], "sublinha_texto": ""}
        fim_pdf = time.monotonic() + 4
        while time.monotonic() < fim_pdf:
            info_sublinha = _coletar_links_pdf_sublinha_projudi(
                frame_item, base_tbody, idx1_item, id_atual
            )
            if info_sublinha.get("links_pdf"):
                break
            page.wait_for_timeout(250)

        links_pdf = info_sublinha.get("links_pdf") or []
        sublinha_texto = str(info_sublinha.get("sublinha_texto") or "")

        if not links_pdf:
            # Fallback pontual: XPath de PDF da receita (linha já expandida).
            el_pdf_legado = localizar_elemento_passo(page, {
                "xpath": it_mov["xpath_pdf"],
                "frame_path": frame_path_pdf,
                "fallback": {},
            })
            if el_pdf_legado is not None:
                links_pdf = [{"idx": None, "texto": "", "href": "", "subref": "",
                              "xpath_legado": it_mov["xpath_pdf"]}]
            elif "segredo" in sublinha_texto.lower():
                registrar_pendente(
                    seq_num, it_mov,
                    motivo=f"Seq. {id_atual} sob segredo/sem acesso ao arquivo ({sublinha_texto[:120]}).",
                )
                continue
            else:
                desc_linha = (it_mov.get("descricao") or "").strip()
                if desc_linha:
                    pdfs_novos.append({
                        "id_mov": id_atual,
                        "data": it_mov.get("data", ""),
                        "texto_resumo": desc_linha,
                        "ref_doc": f"ID({id_atual})",
                        "paginas_resumo": [],
                    })
                    concluidos.append(seq_num)
                    print(f"  [MOV -> WORD ID({id_atual})] Texto da linha (sem PDF na sublinha): {desc_linha[:85]}...")
                else:
                    registrar_pendente(
                        seq_num, it_mov,
                        motivo=f"A Seq. {id_atual} foi expandida, mas não apresentou PDF nem descrição.",
                    )
                continue

        total_links = len(links_pdf)
        infos_seq = []
        falha_seq = ""
        caminho_falha = ""
        conferencia_falha = ""
        for idx_link, link_pdf in enumerate(links_pdf):
            nome_pdf = _nome_pdf_seq_projudi(
                id_atual, subref=link_pdf.get("subref", ""),
                total_arquivos=total_links, indice=idx_link,
            )
            if link_pdf.get("xpath_legado"):
                el_link = localizar_elemento_passo(page, {
                    "xpath": link_pdf["xpath_legado"],
                    "frame_path": frame_path_pdf,
                    "fallback": {},
                })
                if el_link is None:
                    falha_seq = f"Link do PDF da Seq. {id_atual} não localizado para abertura."
                    break
            else:
                try:
                    el_link = frame_item.locator(
                        f"xpath={base_tbody}/tr[{n_sub}]//a"
                    ).nth(int(link_pdf.get("idx") or 0))
                except Exception as erro_loc:
                    falha_seq = f"Falha ao localizar o link do PDF da Seq. {id_atual}: {erro_loc}"
                    break
            print(
                f"  [RECEITA PDF SEQ {id_atual}] Abrindo arquivo {idx_link + 1}/{total_links} "
                f"({nome_pdf}) em nova aba e extraindo texto..."
            )
            try:
                info_pdf = extrair_resumo_nova_aba_pdf(
                    page.context, page, timeout_seg=8.0, elemento_clique=el_link,
                    sistema="PROJUDI", pasta_download_pdf=pasta_download_pdf,
                    nome_arquivo_pdf=nome_pdf, conferir_ref_mov=id_atual,
                )
            except Exception as erro_pdf:
                falha_seq = f"Falha ao ler o PDF da Seq. {id_atual} ({nome_pdf}) no Projudi {uf}: {erro_pdf}"
                break
            aceito, motivo_aceite = _aceite_estrito_pdf_seq(info_pdf, id_atual)
            if not aceito:
                falha_seq = f"{motivo_aceite} Arquivo esperado: {nome_pdf}."
                caminho_falha = str((info_pdf or {}).get("caminho_pdf") or "")
                conferencia_falha = str((info_pdf or {}).get("conferencia_ref_mov") or "")
                break
            info_pdf = dict(info_pdf)
            info_pdf["id_mov"] = id_atual
            if not info_pdf.get("data") and it_mov.get("data"):
                info_pdf["data"] = it_mov["data"]
            info_pdf["nome_arquivo_pdf"] = nome_pdf
            infos_seq.append(info_pdf)
            print(f"  [PDF -> WORD ID({id_atual})] Resumo: {str(info_pdf.get('texto_resumo') or '')[:85]}...")

        if falha_seq:
            registrar_pendente(
                seq_num, it_mov, caminho_pdf=caminho_falha,
                conferencia=conferencia_falha, motivo=falha_seq,
            )
            continue
        pdfs_novos.extend(infos_seq)
        concluidos.append(seq_num)

    resultado_extracao.setdefault("pdfs", []).extend(pdfs_novos)
    resultado_extracao["ids_vistos"] = [str(seq_ok) for seq_ok in concluidos]

    if pendentes:
        resultado_extracao.setdefault("revisao_manual_projudi", []).extend(pendentes)
        menor_pendente = min(int(p["id_mov"]) for p in pendentes if str(p.get("id_mov") or "").isdigit())
        teto_id = menor_pendente - 1
        candidatos_id = [seq_ok for seq_ok in concluidos if seq_ok <= teto_id]
        if id_word_int is not None and id_word_int <= teto_id:
            candidatos_id.append(id_word_int)
        if candidatos_id:
            resultado_extracao["id_capturado"] = str(max(candidatos_id))
        else:
            resultado_extracao.pop("id_capturado", None)
        detalhes = "; ".join(f"Seq. {p.get('id_mov')}: {p.get('motivo')}" for p in pendentes)
        return falhar(
            f"{len(pendentes)} movimentação(ões) Projudi pendente(s) de revisão manual "
            f"({detalhes}). O ID capturado não avançou além do pendente."
        )

    resultado_extracao["id_capturado"] = str(maior_id)
    print(f"  [RECEITA] Extração Projudi concluída: {len(pdfs_novos)} registro(s) | maior Seq.={maior_id}.")
    return False




def _processar_multi_id_projudi(
    page, passos_exec: list, idx_passo: int, ultimo_id_word: str,
    resultado_extracao: dict, sis_label: str, grau: str,
    localizar_elemento_passo, verificar_sem_processo_na_tela,
    extrair_resumo_nova_aba_pdf, uf: str, ids_vistos=None,
    ultima_data_word=None, gerar_pdf_seq: bool = False,
    pasta_download_pdf: str = None,
) -> bool:
    """Processa a sequência específica Projudi de captura, expansão e PDF.

    Retorna True quando o executor deve encerrar a receita (processo não encontrado
    ou falha explícita de extração); False quando a extração terminou.
    """
    def falhar(motivo: str) -> bool:
        resultado_extracao["erro_detalhe"] = motivo
        resultado_extracao[f"projudi_{grau}g_falha_extracao"] = True
        print(f"  [RECEITA FALHA] {motivo}")
        return True

    if gerar_pdf_seq or _detectar_gerar_pdf_seq(passos_exec, idx_passo):
        return _processar_multi_id_projudi_pdf_seq(
            page, passos_exec, idx_passo, ultimo_id_word,
            resultado_extracao, sis_label, grau,
            localizar_elemento_passo, verificar_sem_processo_na_tela,
            extrair_resumo_nova_aba_pdf, uf, ids_vistos=ids_vistos,
            ultima_data_word=ultima_data_word,
            pasta_download_pdf=pasta_download_pdf,
        )

    passo = passos_exec[idx_passo]
    coleta = {"maior_id": None, "itens": []}
    fim_tab = time.monotonic() + 10
    while time.monotonic() < fim_tab:
        coleta = _coletar_linhas_novas_projudi(
            page,
            passo.get("xpath", ""),
            passos_exec[idx_passo + 1].get("xpath", ""),
            passos_exec[idx_passo + 2].get("xpath", ""),
            ultimo_id_word=ultimo_id_word,
            ids_vistos=ids_vistos,
            ultima_data_word=ultima_data_word,
        )
        if coleta.get("maior_id") is not None:
            break
        if verificar_sem_processo_na_tela(page):
            resultado_extracao["sem_processo"] = True
            print(f"  [AVISO] Processo nao encontrado na tabela de resultados do {sis_label} {grau}ºG.")
            return True
        page.wait_for_timeout(300)

    if coleta.get("erro"):
        return falhar(coleta["erro"])

    maior_id = coleta.get("maior_id")
    itens_novos = coleta.get("itens") or []

    if maior_id is None:
        return falhar(
            f"Tabela de movimentações do Projudi {uf} {grau}ºG não carregou "
            "ou os IDs/links de expansão não foram localizados."
        )

    print(f"  [RECEITA ID] Último ID identificado no tribunal: {maior_id} (Word: {ultimo_id_word})")
    id_word_int = int(ultimo_id_word) if ultimo_id_word and str(ultimo_id_word).strip().isdigit() else None
    if id_word_int is not None and maior_id <= id_word_int:
        resultado_extracao["id_capturado"] = str(maior_id)
        resultado_extracao["iguais"] = True
        print("  [RECEITA] IDs do tribunal já registrados no Word.")
        return False

    if not itens_novos:
        if coleta.get("filtradas_por_corte"):
            resultado_extracao["id_capturado"] = str(maior_id)
            resultado_extracao["iguais"] = True
            print(
                f"  [RECEITA] Nenhuma movimentação na data de corte ({ultima_data_word}) "
                f"ou posterior no Projudi {uf} {grau}ºG; nenhum PDF será aberto."
            )
            return False
        return falhar(
            f"Projudi {uf} {grau}ºG informou ID({maior_id}), mas não foi possível "
            "montar a lista das movimentações posteriores ao Word."
        )
    print(f"  [RECEITA] {len(itens_novos)} movimentação(ões) nova(s) encontrada(s) após ID({ultimo_id_word}): {[it['id_num'] for it in itens_novos]}")

    pdfs_novos = []
    for it_mov in itens_novos:
        id_atual = str(it_mov["id_num"])
        desc_projudi_2g = (it_mov.get("descricao") or "").strip()
        if desc_projudi_2g:
            try:
                from automacao import corresponde_lista_pertinente_local
                if not corresponde_lista_pertinente_local(desc_projudi_2g):
                    print(
                        f"  [PROJUDI 2ºG FORA DA LISTA] ID {id_atual} ({desc_projudi_2g[:60]}) "
                        "— não pertinente na timeline; ignorado sem expandir."
                    )
                    continue
            except Exception:
                pass
        coleta_atual = _coletar_linhas_novas_projudi(
            page,
            passo.get("xpath", ""),
            passos_exec[idx_passo + 1].get("xpath", ""),
            passos_exec[idx_passo + 2].get("xpath", ""),
            ultimo_id_word=ultimo_id_word,
            ids_vistos=ids_vistos,
            ultima_data_word=ultima_data_word,
        )
        it_mov_atual = next(
            (item for item in coleta_atual.get("itens", []) if item["id_num"] == int(id_atual)),
            None,
        )
        if it_mov_atual is None:
            return falhar(
                f"Não localizei novamente a movimentação ID({id_atual}) no Projudi {uf} "
                "após expandir movimentações anteriores."
            )
        it_mov = it_mov_atual
        print(f"  [RECEITA ID {id_atual}] Expandindo (+) e verificando documento...")

        el_mais = localizar_elemento_passo(page, {
            "xpath": it_mov["xpath_mais"],
            "frame_path": passos_exec[idx_passo + 1].get("frame_path") or [],
            "fallback": {},
        })
        if el_mais is None:
            return falhar(
                f"Não localizei o botão + da movimentação ID({id_atual}) no Projudi {uf}."
            )
        try:
            el_mais.click(force=True)
            page.wait_for_timeout(500)
        except Exception as erro_expandir:
            return falhar(
                f"Falha ao expandir a movimentação ID({id_atual}) no Projudi {uf}: {erro_expandir}"
            )

        fim_pdf = time.monotonic() + 4
        el_pdf = None
        while time.monotonic() < fim_pdf:
            el_pdf = localizar_elemento_passo(page, {
                "xpath": it_mov["xpath_pdf"],
                "frame_path": passos_exec[idx_passo + 2].get("frame_path") or [],
                "fallback": {},
            })
            if el_pdf is None and it_mov.get("base_tbody"):
                n_sub = int(it_mov["idx1"]) + 1
                el_pdf = localizar_elemento_passo(page, {
                    "xpath": f"{it_mov['base_tbody']}/tr[{n_sub}]//a[1]",
                    "frame_path": passos_exec[idx_passo + 2].get("frame_path") or [],
                    "fallback": {},
                })
            if el_pdf is not None:
                break
            page.wait_for_timeout(250)

        if el_pdf is not None:
            print(f"  [RECEITA PDF] Abrindo PDF do ID({id_atual}) em nova aba e extraindo texto...")
            try:
                info_pdf = extrair_resumo_nova_aba_pdf(
                    page.context, page, timeout_seg=8.0, elemento_clique=el_pdf,
                    sistema="PROJUDI",
                )
            except Exception as erro_pdf:
                return falhar(
                    f"Falha ao ler o PDF da movimentação ID({id_atual}) no Projudi {uf}: {erro_pdf}"
                )
            if not info_pdf.get("texto_resumo"):
                return falhar(
                    f"O PDF da movimentação ID({id_atual}) abriu, mas não foi possível extrair texto."
                )
            info_pdf["id_mov"] = id_atual
            if not info_pdf.get("data") and it_mov.get("data"):
                info_pdf["data"] = it_mov["data"]
            pdfs_novos.append(info_pdf)
            print(f"  [PDF -> WORD ID({id_atual})] Resumo: {info_pdf['texto_resumo'][:85]}...")
        else:
            # Movimentação sem arquivo anexo: registra o texto do próprio evento.
            desc_linha = (it_mov.get("descricao") or "").strip()
            if desc_linha:
                pdfs_novos.append({
                    "id_mov": id_atual,
                    "data": it_mov.get("data", ""),
                    "texto_resumo": desc_linha,
                    "ref_doc": f"ID({id_atual})",
                    "paginas_resumo": [],
                })
                print(f"  [MOV -> WORD ID({id_atual})] Texto da linha: {desc_linha[:85]}...")
            else:
                return falhar(
                    f"A movimentação ID({id_atual}) foi expandida, mas não apresentou PDF nem descrição."
                )

    resultado_extracao.setdefault("pdfs", []).extend(pdfs_novos)
    resultado_extracao["id_capturado"] = str(maior_id)
    resultado_extracao["ids_vistos"] = list(coleta.get("ids_vistos") or [])
    return False


def processar_multi_id(
    page, passos_exec: list, idx_passo: int, ultimo_id_word: str,
    resultado_extracao: dict, sis_label: str, grau: str,
    localizar_elemento_passo, verificar_sem_processo_na_tela,
    extrair_resumo_nova_aba_pdf, uf: str = "", ids_vistos=None,
    ultima_data_word=None, gerar_pdf_seq: bool = False,
    pasta_download_pdf: str = None,
) -> bool:
    """Processa IDs novos nas receitas Projudi de 1º grau e AM de 2º grau."""
    uf_normalizada = str(uf or "").strip().upper()
    if str(grau) != "1" and not (str(grau) == "2" and uf_normalizada == "AM"):
        return False

    return _processar_multi_id_projudi(
        page=page,
        passos_exec=passos_exec,
        idx_passo=idx_passo,
        ultimo_id_word=ultimo_id_word,
        resultado_extracao=resultado_extracao,
        sis_label=sis_label,
        grau=grau,
        localizar_elemento_passo=localizar_elemento_passo,
        verificar_sem_processo_na_tela=verificar_sem_processo_na_tela,
        extrair_resumo_nova_aba_pdf=extrair_resumo_nova_aba_pdf,
        uf=uf_normalizada,
        ids_vistos=ids_vistos,
        ultima_data_word=ultima_data_word,
        gerar_pdf_seq=gerar_pdf_seq,
        pasta_download_pdf=pasta_download_pdf,
    )


def pesquisar_sem_extracao(
    page, sistema: str, uf: str, grau: str, numero_processo: str,
    cliente: str, registrar_falha, mensagens_nao_encontrado,
    abrir_movimentacoes: bool = False,
) -> tuple:
    """Executa o fallback de pesquisa Projudi sem extrair movimentações."""
    seletores_campo = {
        "projudi": "#numeroProcesso:not([disabled]):not([readonly]), input[name='numeroProcesso']:not([disabled]):not([readonly])",
    }
    seletores_consulta = {
        "projudi": "a:has-text('Consulta'), a:has-text('Processos'), button:has-text('Consulta')",
    }
    seletores_pesquisa = {
        "projudi": "#pesquisar, input[value='Pesquisar'], button:has-text('Pesquisar')",
    }

    def primeiro_visivel(seletores):
        for frame in [page] + list(page.frames):
            for s in seletores.split(","):
                try:
                    loc = frame.locator(s.strip()).first
                    if loc.count() > 0 and loc.is_visible():
                        return loc
                except Exception:
                    continue
        return None

    try:
        numero_digitos = re.sub(r"\D", "", str(numero_processo or ""))
        campo = primeiro_visivel(seletores_campo[sistema])
        if campo is None:
            btn_c = primeiro_visivel(seletores_consulta[sistema])
            if btn_c is not None:
                btn_c.click(force=True)
                page.wait_for_load_state("domcontentloaded")
                page.wait_for_timeout(800)
            campo = primeiro_visivel(seletores_campo[sistema])

        if campo is None:
            registrar_falha(sistema, uf, grau, numero_processo, cliente, "Campo de consulta nao localizado.", page=page)
            return [], True

        campo.fill("")
        campo.fill(numero_processo)
        btn_p = primeiro_visivel(seletores_pesquisa[sistema])
        if btn_p is None:
            registrar_falha(sistema, uf, grau, numero_processo, cliente, "Botao de pesquisa nao localizado.", page=page)
            return [], True

        btn_p.click(force=True)
        page.wait_for_load_state("domcontentloaded")
        page.wait_for_timeout(1200)

        for frame in [page] + list(page.frames):
            try:
                texto = frame.locator("body").inner_text(timeout=800) or ""
                txt_body = texto.lower()
                if numero_digitos and numero_digitos in re.sub(r"\D", "", texto):
                    print(f"  [{sistema.upper()} {uf} {grau}ºG] Processo {numero_processo} confirmado na página.")
                    if abrir_movimentacoes:
                        link_processo = None
                        links = frame.locator("a")
                        for indice_link in range(links.count()):
                            candidato = links.nth(indice_link)
                            if not candidato.is_visible():
                                continue
                            texto_link = candidato.inner_text() or ""
                            if re.sub(r"\D", "", texto_link) == numero_digitos:
                                link_processo = candidato
                                break
                        if link_processo is None:
                            motivo = (
                                f"Processo confirmado no Projudi {uf} ({grau}ºG), "
                                "mas o link para abrir as movimentações não foi localizado."
                            )
                            registrar_falha(sistema, uf, grau, numero_processo, cliente, motivo, page=page)
                            return [], True
                        link_processo.click(force=True)
                        page.wait_for_load_state("domcontentloaded", timeout=10000)
                        page.wait_for_timeout(1000)
                        print(f"  [{sistema.upper()} {uf} {grau}ºG] Movimentações abertas sem extração.")
                    return [], False
                msgs_especificas = [m for m in mensagens_nao_encontrado if str(m).strip().lower() != "nenhum"]
                if any(m in txt_body for m in msgs_especificas):
                    print(f"  [AVISO] Processo nao encontrado na tabela de resultados do {sistema.upper()} {grau}ºG.")
                    registrar_falha(
                        sistema,
                        uf,
                        grau,
                        numero_processo,
                        cliente,
                        f"Processo não localizado no {sistema.upper()} {uf} ({grau}ºG).",
                        page=page,
                    )
                    return [], True
            except Exception:
                continue

        motivo = f"Processo {numero_processo} não localizado ou resultado não confirmado no {sistema.upper()} {uf} ({grau}ºG)."
        registrar_falha(sistema, uf, grau, numero_processo, cliente, motivo, page=page)
        return [], True
    except Exception as erro:
        registrar_falha(sistema, uf, grau, numero_processo, cliente, f"Erro pesquisa: {erro}", page=page)
        return [], True


def _parse_campos_peticao_fallback_projudi(texto: str) -> dict:
    dados = {
        "devedor_principal": "",
        "avalista": "",
        "garantia": "",
        "valor_causa": "",
        "avaliacao_recente": "",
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
        r"(?:avalista|fiador|devedor(?:a)?\s+solid[áa]ri[oa]|coobrigad[oa])[:\s\-]+([^\n\.;]{4,90})",
        texto,
        re.IGNORECASE,
    )
    if m_aval:
        dados["avalista"] = m_aval.group(1).strip()

    m_gar = re.search(
        r"(?:garantia(?:\s+hipotec[áa]ria|\s+fiduci[áa]ria|\s+pignorat[íi]cia)?|penhor\s+rural|hipoteca|aliena[çc][ãa]o\s+fiduci[áa]ria)[:\s\-]+([^\n\.]{6,180})",
        texto,
        re.IGNORECASE,
    )
    if m_gar:
        dados["garantia"] = m_gar.group(1).strip()

    m_av_rec = re.search(
        r"(?:avalia[çc][ãa]o(?:\s+do\s+im[óo]vel|\s+dos\s+bens|\s+recente)?)[:\s\-]*R\$\s*([\d\.,]+)",
        texto,
        re.IGNORECASE,
    )
    if m_av_rec:
        dados["avaliacao_recente"] = f"R$ {m_av_rec.group(1).strip()}"

    return dados


def _extrair_capa_e_movs_projudi_agro(page) -> dict:
    for fr in [page.main_frame] + list(page.frames):
        try:
            info = fr.evaluate(r"""() => {
                const reus = [];
                let valorCausa = '';
                for (const tr of document.querySelectorAll('tr')) {
                    const tds = Array.from(tr.querySelectorAll('th, td'));
                    if (tds.length >= 2) {
                        const rotulo = (tds[0].innerText || '').replace(/\s+/g, ' ').trim();
                        const valor = (tds[1].innerText || '').replace(/\s+/g, ' ').trim();
                        if (/^(?:Polo\s+Passivo|R[ée]u|Requerid[oa]|Executad[oa]|Embargad[oa]|Devedor(?:a)?)\b/i.test(rotulo) && valor) {
                            const limpo = valor.split(/\n|Advogad[oa]:/i)[0].trim();
                            if (limpo && !reus.includes(limpo)) reus.push(limpo);
                        }
                        if (!valorCausa && /Valor\s+da\s+Causa/i.test(rotulo) && valor) {
                            valorCausa = valor;
                        }
                    }
                }
                if (!valorCausa) {
                    const bodyTxt = document.body ? document.body.innerText : '';
                    const mVal = bodyTxt.match(/Valor\s+da\s+Causa\s*:?\s*(R\$\s*[\d\.,]+)/i);
                    if (mVal) valorCausa = mVal[1].trim();
                }

                const movs = [];
                for (const tr of document.querySelectorAll('table tbody tr')) {
                    const td1Link = tr.querySelector('td:nth-child(1) a');
                    const td2 = tr.querySelector('td:nth-child(2)');
                    const idTxt = td2 ? td2.innerText.replace(/\D/g, '') : '';
                    if (td1Link && idTxt) {
                        const td4 = tr.querySelector('td:nth-child(4)');
                        movs.push({
                            id_num: parseInt(idTxt, 10),
                            descricao: (td4 ? td4.innerText : tr.innerText).replace(/\s+/g, ' ').trim()
                        });
                    }
                }
                return {reus: reus.join(' / '), valor_causa: valorCausa, movs};
            }""")
            if info and (info.get("reus") or info.get("valor_causa") or info.get("movs")):
                return info
        except Exception:
            continue
    return {"reus": "", "valor_causa": "", "movs": []}


def _falha_projudi_agro(
    resultado: dict,
    numero_processo: str,
    uf: str,
    grau: str,
    etapa: str,
    estado_consulta: str,
    motivo: str,
    servicos=None,
    cliente: str = "Não informado",
    page=None,
    registrar_log_falha: bool = False,
) -> dict:
    msg = str(motivo or f"Falha na consulta do processo {numero_processo} no Projudi {uf} {grau}ºG").strip()
    print(f"  [PROJUDI {uf} {grau}ºG AGRO - {estado_consulta.upper()}] ({etapa}) {numero_processo}: {msg}")
    if registrar_log_falha and servicos:
        try:
            servicos.registrar_falha_localizacao_extracao("projudi", uf, grau, numero_processo, cliente, msg, page=page)
        except Exception:
            pass
    resultado["encontrado"] = False
    resultado["numero_processo"] = numero_processo
    resultado["sistema"] = "PROJUDI"
    resultado["uf"] = uf
    resultado["etapa"] = etapa
    resultado["estado_consulta"] = estado_consulta
    resultado["motivo"] = msg
    resultado["erro"] = msg
    resultado["motivo_erro"] = msg
    return resultado


def consultar_processo_projudi_agro(
    page,
    numero_processo: str,
    uf: str,
    grau: str = "1",
    cliente: str = "Não informado",
    pasta_ctrs: str = "",
    interpretar_peticao_cb=None,
    servicos=None,
    aguardar_retomada_cb=None,
    retomar_event=None,
    stop_event=None,
) -> dict:
    resultado = {
        "encontrado": False,
        "numero_processo": numero_processo,
        "sistema": "PROJUDI",
        "uf": uf,
        "etapa": "preparação",
        "estado_consulta": "não implementado",
        "motivo": "",
        "reus": "",
        "valor_causa": "",
        "status_numero": "",
        "devedor_principal": "",
        "avalista": "",
        "garantia": "",
        "avaliacao_recente": "",
        "ctr_arquivo": "",
        "ctr_texto_bruto": "",
        "campos_incompletos": [],
        "erro": False,
        "motivo_erro": "",
    }

    if uf == "RR" and aguardar_retomada_cb and retomar_event:
        print(f"  [PROJUDI {uf} {grau}ºG AGRO] Aguardando autenticação 2FA no TJRR para {numero_processo}...")
        retomar_event.clear()
        aguardar_retomada_cb("Aguardando 2FA no TJRR (AGRO).")
        retomar_event.wait()

    if stop_event and stop_event.is_set():
        return _falha_projudi_agro(
            resultado,
            numero_processo,
            uf,
            grau,
            etapa="preparação",
            estado_consulta="não implementado",
            motivo=f"Consulta de {numero_processo} interrompida pelo operador no Projudi {uf} {grau}ºG.",
        )

    digitos = servicos.extrair_apenas_digitos(numero_processo) if servicos else re.sub(r"\D", "", numero_processo or "")
    if len(digitos) != 20:
        return _falha_projudi_agro(
            resultado,
            numero_processo,
            uf,
            grau,
            etapa="preparação",
            estado_consulta="consulta não encontrada",
            motivo=f"Número CNJ inválido para {numero_processo} (esperados 20 dígitos, obtidos {len(digitos)}).",
        )

    msgs_nao_enc = getattr(servicos, "MSGS_NAO_ENCONTRADO", ("nenhum", "não encontrad", "nao encontrad"))

    def _primeiro_visivel(seletores: str):
        for fr in [page] + list(page.frames):
            for s in seletores.split(","):
                try:
                    loc = fr.locator(s.strip()).first
                    if loc.count() > 0 and loc.is_visible(timeout=500):
                        return loc
                except Exception:
                    continue
        return None

    print(f"  [PROJUDI {uf} {grau}ºG AGRO] Etapa 1/4 (preparação): localizando formulário de consulta para {numero_processo}...")
    try:
        campo = _primeiro_visivel("#numeroProcesso:not([disabled]):not([readonly]), input[name='numeroProcesso']:not([disabled]):not([readonly])")
        if campo is None:
            btn_c = _primeiro_visivel("a:has-text('Consulta'), a:has-text('Processos'), button:has-text('Consulta')")
            if btn_c is not None:
                btn_c.click(force=True, timeout=4000)
                page.wait_for_load_state("domcontentloaded", timeout=10000)
                page.wait_for_timeout(800)
            campo = _primeiro_visivel("#numeroProcesso:not([disabled]):not([readonly]), input[name='numeroProcesso']:not([disabled]):not([readonly])")

        if campo is None:
            return _falha_projudi_agro(
                resultado,
                numero_processo,
                uf,
                grau,
                etapa="navegação",
                estado_consulta="seletor não localizado",
                motivo=f"Campo de consulta não localizado no Projudi {uf} {grau}ºG para {numero_processo}.",
                servicos=servicos,
                cliente=cliente,
                page=page,
                registrar_log_falha=True,
            )

        print(f"  [PROJUDI {uf} {grau}ºG AGRO] Etapa 2/4 (navegação): preenchendo número CNJ {numero_processo}...")
        campo.fill("", timeout=3000)
        campo.fill(numero_processo, timeout=3000)

        print(f"  [PROJUDI {uf} {grau}ºG AGRO] Etapa 3/4 (navegação): acionando pesquisa de {numero_processo}...")
        btn_p = _primeiro_visivel("#pesquisar, input[value='Pesquisar'], button:has-text('Pesquisar')")
        if btn_p is None:
            return _falha_projudi_agro(
                resultado,
                numero_processo,
                uf,
                grau,
                etapa="navegação",
                estado_consulta="seletor não localizado",
                motivo=f"Botão Pesquisar não localizado no Projudi {uf} {grau}ºG para {numero_processo}.",
                servicos=servicos,
                cliente=cliente,
                page=page,
                registrar_log_falha=True,
            )

        btn_p.click(force=True, timeout=4000)
        page.wait_for_load_state("domcontentloaded", timeout=12000)
        page.wait_for_timeout(1200)

        print(f"  [PROJUDI {uf} {grau}ºG AGRO] Etapa 4/4 (coleta): verificando retorno da consulta de {numero_processo}...")
        link_proc = _primeiro_visivel(
            f"a:has-text('{numero_processo}'), table tbody tr td:nth-child(2) a, a[href*='processo']"
        )
        if link_proc is not None:
            link_proc.click(force=True, timeout=4000)
            page.wait_for_load_state("domcontentloaded", timeout=10000)
            page.wait_for_timeout(1000)
        else:
            msgs_especificas = [m for m in msgs_nao_enc if str(m).strip().lower() != "nenhum"]
            for fr in [page] + list(page.frames):
                try:
                    txt_body = (fr.locator("body").inner_text(timeout=800) or "").lower()
                    if digitos and digitos in re.sub(r"\D", "", txt_body):
                        continue
                    if any(m in txt_body for m in msgs_especificas):
                        return _falha_projudi_agro(
                            resultado,
                            numero_processo,
                            uf,
                            grau,
                            etapa="coleta",
                            estado_consulta="consulta não encontrada",
                            motivo=f"Processo {numero_processo} não localizado no Projudi {uf} {grau}ºG.",
                        )
                except Exception:
                    continue
    except Exception as e_pj:
        estado_ex = "timeout" if "timeout" in str(e_pj).lower() else "seletor não localizado"
        return _falha_projudi_agro(
            resultado,
            numero_processo,
            uf,
            grau,
            etapa="navegação",
            estado_consulta=estado_ex,
            motivo=f"Erro na consulta Projudi {uf} {grau}ºG ({numero_processo}): {e_pj}",
            servicos=servicos,
            cliente=cliente,
            page=page,
            registrar_log_falha=True,
        )

    capa = _extrair_capa_e_movs_projudi_agro(page)
    movs = capa.get("movs") or []
    if not capa.get("reus") and not capa.get("valor_causa") and not movs:
        return _falha_projudi_agro(
            resultado,
            numero_processo,
            uf,
            grau,
            etapa="coleta",
            estado_consulta="consulta não encontrada",
            motivo=f"Dados da capa/movimentações não encontrados para {numero_processo} no Projudi {uf} {grau}ºG.",
        )

    resultado["encontrado"] = True
    resultado["etapa"] = "coleta"
    resultado["estado_consulta"] = "consultado"
    resultado["motivo"] = f"Processo {numero_processo} consultado com sucesso no Projudi {uf} {grau}ºG"
    resultado["reus"] = capa.get("reus", "")
    resultado["valor_causa"] = capa.get("valor_causa", "")

    if movs:
        maior_id = max(m["id_num"] for m in movs)
        resultado["status_numero"] = f"ID({maior_id}) - {grau}º Grau"

    texto_iniciais = []
    if movs and servicos:
        movs_crescente = sorted(movs, key=lambda x: x["id_num"])
        alvos = movs_crescente[:3]
        for m_ctr in movs_crescente[3:]:
            desc_up = (m_ctr.get("descricao") or "").upper()
            if any(k in desc_up for k in ("CTR", "CÉDULA", "CEDULA", "CONTRATO", "TÍTULO", "TITULO")):
                alvos.append(m_ctr)
                break

        for mv in alvos:
            id_alvo = str(mv["id_num"])
            for fr in [page.main_frame] + list(page.frames):
                try:
                    tr_alvo = fr.locator(f"xpath=//tr[td[2][normalize-space()='{id_alvo}']]").first
                    if tr_alvo.count() == 0:
                        continue
                    btn_mais = tr_alvo.locator("td:nth-child(1) a").first
                    if btn_mais.count() > 0:
                        btn_mais.click(force=True)
                        page.wait_for_timeout(600)
                    tr_sub = fr.locator(f"xpath=//tr[td[2][normalize-space()='{id_alvo}']]/following-sibling::tr[1]").first
                    link_doc = tr_sub.locator("a").first if tr_sub.count() > 0 else None
                    if link_doc and link_doc.count() > 0:
                        abas_antes = set(page.context.pages)
                        aba_doc = None
                        try:
                            with page.context.expect_page(timeout=8000) as pop_doc:
                                link_doc.click(force=True)
                            aba_doc = pop_doc.value
                        except Exception:
                            dif = set(page.context.pages) - abas_antes
                            aba_doc = list(dif)[0] if dif else None
                        if aba_doc:
                            try:
                                aba_doc.bring_to_front()
                                txt_doc, _ = servicos.ler_conteudo_painel_lateral(
                                    aba_doc,
                                    tipo_doc=mv.get("descricao", ""),
                                    tipo_processo="AGRO",
                                    nome_empresa=cliente,
                                    sistema="projudi",
                                    uf=uf,
                                    grau=grau,
                                )
                                if txt_doc:
                                    texto_iniciais.append(txt_doc)
                                    if any(k in (mv.get("descricao") or "").upper() for k in ("CTR", "CÉDULA", "CEDULA", "CONTRATO")) and pasta_ctrs and not resultado["ctr_arquivo"]:
                                        os.makedirs(pasta_ctrs, exist_ok=True)
                                        cam_txt = os.path.join(pasta_ctrs, f"CTR_{digitos}_{grau}G.txt")
                                        with open(cam_txt, "w", encoding="utf-8") as f_ctr:
                                            f_ctr.write(txt_doc)
                                        resultado["ctr_arquivo"] = cam_txt
                                        resultado["ctr_texto_bruto"] = txt_doc
                            finally:
                                try:
                                    if not aba_doc.is_closed():
                                        aba_doc.close()
                                except Exception:
                                    pass
                                page.bring_to_front()
                    break
                except Exception:
                    continue

    texto_combinado = "\n".join(texto_iniciais).strip()
    if texto_combinado:
        if callable(interpretar_peticao_cb):
            parsed = interpretar_peticao_cb(texto_combinado, cliente=cliente) or {}
        else:
            parsed = _parse_campos_peticao_fallback_projudi(texto_combinado)
        for campo_k in ("devedor_principal", "avalista", "garantia", "avaliacao_recente"):
            if parsed.get(campo_k):
                resultado[campo_k] = parsed[campo_k]
        if not resultado["valor_causa"] and parsed.get("valor_causa"):
            resultado["valor_causa"] = parsed["valor_causa"]

    for obrigatorio in ("reus", "valor_causa", "status_numero", "devedor_principal", "garantia"):
        if not resultado.get(obrigatorio):
            resultado["campos_incompletos"].append(obrigatorio)

    return resultado