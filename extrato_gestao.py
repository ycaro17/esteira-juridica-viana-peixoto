# -*- coding: utf-8 -*-
"""
extrato_gestao.py
Módulo da esteira para geração do Extrato da Gestão (a cada 3 dias, Seg-Sex),
combinando leitura rápida dos Relatórios Jurídicos (Word) quando recentes e
consulta aos portais judiciais quando o Word está defasado, gerando uma
planilha dinâmica web interativa (.html) e rascunho no Outlook.
"""

from __future__ import annotations

import html
import json
import os
import re
import sys
import tempfile
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from typing import Callable

import openpyxl
from docx import Document
from playwright.sync_api import sync_playwright

import automacao as svc


def _norm_txt(texto: str) -> str:
    s = unicodedata.normalize("NFKD", str(texto or ""))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s).strip().lower()


def _parse_data_br(data_str: str):
    m = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", str(data_str or ""))
    if not m:
        return None
    try:
        return datetime.strptime(m.group(1), "%d/%m/%Y").date()
    except ValueError:
        return None


def _eh_santander(nome: str) -> bool:
    n = _norm_txt(nome)
    return "santander" in n or "aymore" in n


def _extrair_uf_cnj(cnj: str, estado_fallback: str = "") -> str:
    dig = re.sub(r"\D", "", str(cnj or ""))
    if len(dig) == 20:
        cod_uf = dig[14:16]
        uf_cnj = svc.MAPA_CNJ_UF.get(cod_uf, "")
        if uf_cnj:
            return uf_cnj
    est = str(estado_fallback or "").strip().upper()
    if len(est) == 2 and est in svc.UFS_BRASIL:
        return est
    return est[:2] if len(est) >= 2 else ""


def ler_planilha_gestao(caminho_xlsx: str) -> dict:
    """Lê a planilha enviada pela gestão, pula encerrados e preserva arquivados para avaliação."""
    if not caminho_xlsx or not os.path.exists(caminho_xlsx):
        raise FileNotFoundError(f"Planilha da gestão não encontrada: {caminho_xlsx}")

    wb = openpyxl.load_workbook(caminho_xlsx, read_only=True, data_only=True)
    itens = []
    qtd_encerrados_pulados = 0
    qtd_sem_cnj = 0
    vistos = set()

    try:
        for nome_aba in wb.sheetnames:
            ws = wb[nome_aba]
            rows_iter = ws.iter_rows(values_only=True)
            cab = next(rows_iter, None)
            if not cab:
                continue

            mapa_cols = {}
            for idx, col_val in enumerate(cab):
                c_norm = _norm_txt(col_val)
                if c_norm and c_norm not in mapa_cols:
                    mapa_cols[c_norm] = idx

            def _col(*candidatos):
                for c in candidatos:
                    if c in mapa_cols:
                        return mapa_cols[c]
                return None

            idx_proc = _col("numero do processo", "processo", "numero processo", "cnj")
            if idx_proc is None:
                continue
            idx_uf = _col("estado", "uf")
            idx_autor = _col("autor")
            idx_cnpj_autor = _col("cpf/cnpj do autor", "cnpj autor")
            idx_reu = _col("reu")
            idx_cnpj_reu = _col("cpf/cnpj do reu", "cnpj reu")
            idx_num_int = _col("numero de integracao", "cnpj", "cpf/cnpj")
            idx_fase = _col("fase", "status")
            idx_tipo_fase = _col("tipo de fase")
            idx_tipo_acao = _col("tipo de acao", "acao")
            idx_tipo_proc = _col("tipo de processo", "modulo")
            idx_comarca = _col("comarca")
            idx_resp = _col("responsavel", "advogado")

            for row in rows_iter:
                if not row or idx_proc >= len(row):
                    continue
                raw_proc = str(row[idx_proc] or "").strip()
                dig_proc = re.sub(r"\D", "", raw_proc)
                if len(dig_proc) != 20:
                    if raw_proc:
                        qtd_sem_cnj += 1
                    continue
                cnj_fmt = (
                    f"{dig_proc[:7]}-{dig_proc[7:9]}.{dig_proc[9:13]}."
                    f"{dig_proc[13]}.{dig_proc[14:16]}.{dig_proc[16:]}"
                )

                fase = str(row[idx_fase] or "").strip() if idx_fase is not None and idx_fase < len(row) else ""
                tipo_fase = str(row[idx_tipo_fase] or "").strip() if idx_tipo_fase is not None and idx_tipo_fase < len(row) else ""
                fase_comb = _norm_txt(f"{fase} {tipo_fase}")

                # Encerrados são pulados; Arquivados são mantidos para avaliação de erro de cadastro
                if "encerrad" in fase_comb and "arquivad" not in fase_comb:
                    qtd_encerrados_pulados += 1
                    continue
                if "dossie encerrado" in fase_comb:
                    qtd_encerrados_pulados += 1
                    continue

                eh_arquivado = "arquivad" in fase_comb

                autor = str(row[idx_autor] or "").strip() if idx_autor is not None and idx_autor < len(row) else ""
                reu = str(row[idx_reu] or "").strip() if idx_reu is not None and idx_reu < len(row) else ""
                cnpj_a = str(row[idx_cnpj_autor] or "").strip() if idx_cnpj_autor is not None and idx_cnpj_autor < len(row) else ""
                cnpj_r = str(row[idx_cnpj_reu] or "").strip() if idx_cnpj_reu is not None and idx_cnpj_reu < len(row) else ""
                cnpj_int = str(row[idx_num_int] or "").strip() if idx_num_int is not None and idx_num_int < len(row) else ""

                if reu and not _eh_santander(reu):
                    cliente = reu
                    cnpj_cli = cnpj_r or cnpj_int
                elif autor and not _eh_santander(autor):
                    cliente = autor
                    cnpj_cli = cnpj_a or cnpj_int
                else:
                    cliente = reu or autor or "Não identificado"
                    cnpj_cli = cnpj_int or cnpj_r or cnpj_a

                tipo_acao = str(row[idx_tipo_acao] or "").strip() if idx_tipo_acao is not None and idx_tipo_acao < len(row) else ""
                tipo_proc = str(row[idx_tipo_proc] or "").strip() if idx_tipo_proc is not None and idx_tipo_proc < len(row) else ""
                tipo_comb = _norm_txt(f"{tipo_acao} {tipo_proc} {nome_aba}")
                modulo = "FL" if ("falencia" in tipo_comb or " fl" in f" {tipo_comb}" or "principal fl" in tipo_comb) else "RJ"

                estado_col = str(row[idx_uf] or "").strip() if idx_uf is not None and idx_uf < len(row) else ""
                uf = _extrair_uf_cnj(cnj_fmt, estado_col)
                sistema = svc.MAPA_SISTEMA_POR_UF.get(uf, "pje")

                chave_dup = (dig_proc, modulo)
                if chave_dup in vistos:
                    continue
                vistos.add(chave_dup)

                comarca = str(row[idx_comarca] or "").strip() if idx_comarca is not None and idx_comarca < len(row) else ""
                responsavel = str(row[idx_resp] or "").strip() if idx_resp is not None and idx_resp < len(row) else ""

                itens.append({
                    "numero_processo": cnj_fmt,
                    "digitos": dig_proc,
                    "cliente": cliente,
                    "cnpj": cnpj_cli,
                    "modulo": modulo,
                    "uf": uf,
                    "sistema": sistema,
                    "fase": fase or "ATIVO",
                    "eh_arquivado": eh_arquivado,
                    "comarca": comarca,
                    "responsavel": responsavel,
                    "aba": nome_aba,
                    "grupo_aba": "RJ principal",
                })
    finally:
        wb.close()

    return {
        "itens": itens,
        "qtd_encerrados_pulados": qtd_encerrados_pulados,
        "qtd_sem_cnj": qtd_sem_cnj,
    }


def ler_processos_esteira_rj_fl(log_cb: Callable = None) -> list:
    """Carrega os processos dos módulos RJ e FL (via snapshot recente ou Diário + Words)."""
    itens = []
    vistos = set()
    hoje_str = datetime.now().strftime("%d/%m/%Y")

    for mod in ("RJ", "FL"):
        clientes_snap = None
        data_snap_usada = ""
        for delta_dias in range(0, 8):
            dt_ref_str = (datetime.now() - timedelta(days=delta_dias)).strftime("%d/%m/%Y")
            for rodar_todos in (True, False):
                try:
                    _, snap = svc._carregar_snapshot_diario(dt_ref_str, mod, None, rodar_todos)
                    if snap and snap.get("clientes"):
                        clientes_snap = snap["clientes"]
                        data_snap_usada = dt_ref_str
                        break
                except Exception:
                    continue
            if clientes_snap:
                break

        if clientes_snap:
            if log_cb:
                log_cb(f"[EXTRATO {mod}] Reutilizando {len(clientes_snap)} cliente(s) do snapshot ({data_snap_usada}).")
            for cli in clientes_snap:
                empresa = str(cli.get("empresa") or "").strip()
                cnpj = str(cli.get("cnpj") or "").strip()
                arq_w = str(cli.get("arquivo_word") or "").strip()
                for proc in (cli.get("processos") or []):
                    raw_p = str(proc.get("processo") or "").strip()
                    dig_p = re.sub(r"\D", "", raw_p)
                    if len(dig_p) != 20:
                        continue
                    chave = (dig_p, mod)
                    if chave in vistos:
                        continue
                    vistos.add(chave)
                    uf = str(proc.get("estado") or "").strip().upper() or _extrair_uf_cnj(raw_p)
                    sistema = str(proc.get("sistema") or svc.MAPA_SISTEMA_POR_UF.get(uf, "pje")).lower()
                    itens.append({
                        "numero_processo": raw_p,
                        "digitos": dig_p,
                        "cliente": empresa,
                        "cnpj": cnpj,
                        "modulo": mod,
                        "uf": uf,
                        "sistema": sistema,
                        "fase": "ATIVO",
                        "eh_arquivado": False,
                        "comarca": "",
                        "responsavel": "",
                        "aba": f"Esteira {mod}",
                        "grupo_aba": "RJ e FL",
                        "caminho_word_ref": arq_w,
                    })
            continue

        # Fallback: lê do Diário e dos Words dos clientes do módulo
        lista_cli = []
        try:
            abas = svc.listar_abas_diario(modulo=mod) or [None]
        except Exception:
            abas = [None]
        caminho_diario_mod = svc._resolver_caminho_diario_modulo(mod)
        for aba in abas:
            try:
                lista_cli.extend(svc.obter_clientes_do_diario(caminho_diario_mod, aba_forcada=aba))
            except Exception:
                continue

        empresas_vistas = set()
        for item_cli in lista_cli:
            empresa = str(item_cli.get("empresa") or "").strip()
            cnpj = str(item_cli.get("cnpj") or "").strip()
            if not empresa or empresa.upper() in empresas_vistas:
                continue
            empresas_vistas.add(empresa.upper())
            caminho_w = _localizar_word_cliente(empresa, cnpj, mod)
            if not caminho_w or not os.path.exists(caminho_w):
                continue
            try:
                procs = svc.extrair_processos_do_relatorio(caminho_w, modulo=mod) or []
            except Exception:
                procs = []
            for proc in procs:
                raw_p = str(proc.get("processo") or "").strip()
                dig_p = re.sub(r"\D", "", raw_p)
                if len(dig_p) != 20:
                    continue
                chave = (dig_p, mod)
                if chave in vistos:
                    continue
                vistos.add(chave)
                uf = str(proc.get("estado") or "").strip().upper() or _extrair_uf_cnj(raw_p)
                sistema = str(proc.get("sistema") or svc.MAPA_SISTEMA_POR_UF.get(uf, "pje")).lower()
                itens.append({
                    "numero_processo": raw_p,
                    "digitos": dig_p,
                    "cliente": empresa,
                    "cnpj": cnpj,
                    "modulo": mod,
                    "uf": uf,
                    "sistema": sistema,
                    "fase": "ATIVO",
                    "eh_arquivado": False,
                    "comarca": "",
                    "responsavel": "",
                    "aba": f"Esteira {mod}",
                    "grupo_aba": "RJ e FL",
                    "caminho_word_ref": caminho_w,
                })

    return itens


def _localizar_word_cliente(cliente: str, cnpj: str, modulo: str) -> str:
    """Busca o Word priorizando a pasta organizada espelhada (rápida) e caindo para a legada."""
    caminho_org = svc._obter_caminho_word_organizado(cliente, modulo)
    if caminho_org and os.path.exists(caminho_org):
        return caminho_org
    pasta_cli = svc.localizar_pasta_relatorio_juridico(cliente, cnpj, modulo, permitir_popup=False)
    if pasta_cli:
        arq = svc.localizar_ultimo_relatorio(pasta_cli, ignorar_hoje=False)
        if arq and os.path.exists(arq):
            return arq
    return ""


def _classificar_cabecalho_rj_fl(cabecalho_ctx: str) -> tuple:
    """Classifica cabeçalho de processo no Word como principal (RJ/Falência) e/ou acessório."""
    ctx_u = _norm_txt(cabecalho_ctx or "").upper()
    eh_principal = any(
        termo_p in ctx_u
        for termo_p in (
            "RECUPERACAO JUDICIAL",
            "FALENCIA",
            "AUTOFALENCIA",
            "INSOLVENCIA CIVIL",
            "INSOLVENCIA",
            "CONVOLACAO",
        )
    )
    ctx_sem_email_hab = ctx_u.replace("ENVIO DE HABILITACAO", "").replace("PARA HABILITACAO", "")
    eh_hab_proc = any(
        t_h in ctx_sem_email_hab
        for t_h in (
            "ACAO DE HABILITACAO",
            "HABILITACAO DE CREDITO",
            "HABILITACAO RETARDATARIA",
            "AUTOS DE HABILITACAO",
            "INCIDENTE DE HABILITACAO",
        )
    )
    eh_acessoria_forte = eh_hab_proc or any(
        termo_ex in ctx_u
        for termo_ex in (
            "ACAO AUTONOMA",
            "PROCESSO INCIDENTAL",
            "AGRAVO",
            "APELACAO",
            "EMBARGOS",
            "EXECUCAO",
            "CUMPRIMENTO DE SENTENCA",
            "CUMPRIMENTO DE TUTELA",
            "TUTELA PROVISORIA",
            "IMPUGNAC",
            "INCIDENTE",
            "MANDADO DE SEGURANCA",
            "CAUTELAR",
            "MONITORIA",
            "BUSCA E APREENSAO",
            "COBRANCA",
            "DESPEJO",
            "REINTEGRACAO",
            "ACAO REAJUSTE",
            "REVISIONAL",
        )
    )
    eh_acessoria = eh_acessoria_forte or (
        any(
            t_sec in ctx_u
            for t_sec in ("RECURSO", "RELATORIO MENSAL", "RELATORIO MENSAIS", "RELATORIO FALIMENTAR", "DISSOLUCAO", "INDENIZACAO")
        )
        and not eh_principal
    )
    return eh_principal, eh_acessoria, eh_acessoria_forte


def _eh_linha_referencia_cnj(txt_u: str) -> bool:
    return txt_u.startswith((
        "PROCESSO DE ORIGEM",
        "PROCESSO ORIGINARIO",
        "PROC. PRINCIPAL",
        "PROCESSO PRINCIPAL",
        "PROCESSO SUSPENSO",
        "PROCESSO CONEXO",
        "MEDIDAS REQUERIDA",
        "MEDIDA REQUERIDA",
    )) or any(
        marc in txt_u
        for marc in ("PROCESSO DE ORIGEM:", "PROCESSO ORIGINARIO:", "PROC. PRINCIPAL", "PROCESSO ORIGINARIO ")
    )


def _encontrar_primeiro_principal_word(textos_doc: list) -> str:
    """Encontra o primeiro processo CNJ de RJ/Falência no Word (após PARECER PROCESSUAL)."""
    if not textos_doc:
        return ""
    re_cnj = re.compile(r"\b(\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4})\b")
    idx_parecer = next(
        (i_p for i_p, t_p in enumerate(textos_doc) if "PARECER PROCESSUAL" in t_p.upper()),
        0,
    )
    ultimas_antes = []
    candidato_neutro = ""
    for idx_p in range(idx_parecer, len(textos_doc)):
        txt = (textos_doc[idx_p] or "").strip()
        if not txt:
            continue
        if re.match(r"^\s*\d{2}/\d{2}/\d{4}\b", txt):
            ultimas_antes = []
            continue
        txt_u = _norm_txt(txt).upper()
        if _eh_linha_referencia_cnj(txt_u):
            ultimas_antes.append(txt)
            if len(ultimas_antes) > 12:
                ultimas_antes.pop(0)
            continue
        m_cnj = re_cnj.search(txt)
        if m_cnj:
            cnj_raw = m_cnj.group(1)
            dig = re.sub(r"\D", "", cnj_raw)
            if len(dig) == 20 and not dig.endswith("0000"):
                ctx = " ".join(ultimas_antes[-12:] + [txt])
                eh_p, eh_a, eh_a_forte = _classificar_cabecalho_rj_fl(ctx)
                if eh_p and not eh_a_forte:
                    return cnj_raw
                if not candidato_neutro and not eh_a and not eh_a_forte:
                    candidato_neutro = cnj_raw
        ultimas_antes.append(txt)
        if len(ultimas_antes) > 12:
            ultimas_antes.pop(0)
    return candidato_neutro


def _extrair_movimentacoes_word(
    caminho_word: str,
    digitos_proc: str,
    data_corte,
    paragrafos_cache: list = None,
) -> dict:
    """Lê as movimentações de um processo dentro do Word (.docx) e filtra últimos 3 dias."""
    res = {
        "movs_recentes": [],
        "ultima_mov": "",
        "ultima_data": "",
        "ultimo_id": "",
        "cabecalho_ctx": "",
        "pos_doc": 999999,
    }
    if paragrafos_cache is not None:
        textos_doc = paragrafos_cache
    else:
        if not caminho_word or not os.path.exists(caminho_word):
            return res
        try:
            doc = Document(caminho_word)
            textos_doc = [(p.text or "").strip() for p in doc.paragraphs]
        except Exception:
            return res

    capturando = False
    linhas_proc = []
    ultimas_antes = []
    re_cnj = re.compile(r"\b\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}\b")
    re_data_ini = re.compile(r"^\s*\d{2}/\d{2}/\d{4}\b")
    idx_parecer = next(
        (i_p for i_p, t_p in enumerate(textos_doc) if "PARECER PROCESSUAL" in t_p.upper()),
        0,
    )

    for idx_p in range(idx_parecer, len(textos_doc)):
        txt = textos_doc[idx_p]
        if not txt:
            continue
        eh_data = bool(re_data_ini.match(txt))
        txt_u = _norm_txt(txt).upper()
        dig_linha = re.sub(r"\D", "", txt)
        if not capturando:
            if digitos_proc in dig_linha and not eh_data and not _eh_linha_referencia_cnj(txt_u):
                capturando = True
                res["pos_doc"] = idx_p
                res["cabecalho_ctx"] = " ".join(ultimas_antes[-12:] + [txt])
                continue
            if eh_data:
                ultimas_antes = []
            else:
                ultimas_antes.append(txt)
                if len(ultimas_antes) > 12:
                    ultimas_antes.pop(0)
            continue

        if capturando:
            if re_cnj.search(txt) and digitos_proc not in dig_linha and not eh_data:
                if linhas_proc:
                    break
                if not _eh_linha_referencia_cnj(txt_u) and txt_u.startswith((
                    "PROCESSO", "ACAO", "AGRAVO", "APELACAO", "EMBARGOS",
                    "EXECUCAO", "IMPUGNACAO", "HABILITACAO", "MONITORIA",
                    "BUSCA", "RECUPERACAO", "FALENCIA", "DOSSIE", "CUMPRIMENTO",
                )):
                    break
            if txt.upper().startswith(("PROCESSO:", "AUTOR:", "RÉU:", "REU:", "AÇÃO:", "ACAO:", "COMARCA:", "VARA:")):
                if linhas_proc:
                    break
                res["cabecalho_ctx"] = f"{res['cabecalho_ctx']} {txt}".strip()
                continue
            linhas_proc.append(txt)

    if not linhas_proc:
        return res

    hoje_dt = datetime.now().date()
    re_inicio_data = re.compile(r"^\s*\d{2}/\d{2}/\d{4}\b")

    def _eh_linha_sem_mov_ou_meta(txt_ln: str) -> bool:
        low = str(txt_ln or "").strip().lower()
        if not low:
            return True
        if not re_inicio_data.match(txt_ln):
            return True
        if (
            ("sem movimenta" in low and "pertinent" in low)
            or ("sem manifesta" in low and "pertinent" in low)
            or ("sem altera" in low and "pertinent" in low)
        ):
            return True
        if low.startswith(("data do pedido:", "última análise:", "ultima analise:", "última analise:")):
            return True
        return False

    linhas_reais = [ln for ln in linhas_proc if not _eh_linha_sem_mov_ou_meta(ln)]
    if not linhas_reais:
        return res

    re_id_ln = re.compile(r"(?:ID(?:\s*PJE|\s*PROJUDI|\s*EPROC|\s*ESAJ)?\s*[:.(]?\s*|Seq\.?\s*|mov\.?\s*)(\d+)", re.IGNORECASE)
    meta_reais = []
    for ln in linhas_reais:
        dt_ln = _parse_data_br(ln.lstrip()[:12])
        m_id_ln = re_id_ln.search(ln)
        id_num_ln = int(m_id_ln.group(1)) if m_id_ln else None
        meta_reais.append((dt_ln, id_num_ln))

    # Detecta datas fora de ordem cronológica/ID (ex.: erro de digitação 22/12/2026 com ID antigo acima de 02/12/2026)
    ignorados_idx = set()
    dts_ok_bloco = [dt for dt, _ in meta_reais if dt is not None and dt <= hoje_dt]
    if len(dts_ok_bloco) >= 3 and dts_ok_bloco[-1] >= dts_ok_bloco[0]:
        for idx_k, (dt_k, id_k) in enumerate(meta_reais):
            if dt_k is None or dt_k > hoje_dt:
                continue
            post_menores = 0
            contradix_id = False
            for idx_j in range(idx_k + 1, len(meta_reais)):
                dt_j, id_j = meta_reais[idx_j]
                if dt_j is None or dt_j > hoje_dt or dt_j >= dt_k:
                    continue
                post_menores += 1
                if id_k is not None and id_j is not None and id_j > id_k:
                    contradix_id = True
                    break
            if contradix_id or post_menores >= 2:
                ignorados_idx.add(idx_k)
        if len(ignorados_idx) == len(linhas_reais):
            ignorados_idx.clear()

    # Escolhe a movimentação de data mais recente (nunca futura e coerente cronologicamente)
    melhor_idx = -1
    melhor_dt = None
    for idx_ln, ln in enumerate(linhas_reais):
        if idx_ln in ignorados_idx:
            continue
        dt_ln = meta_reais[idx_ln][0]
        if dt_ln is not None and dt_ln <= hoje_dt and (melhor_dt is None or dt_ln >= melhor_dt):
            melhor_dt = dt_ln
            melhor_idx = idx_ln

    if melhor_idx >= 0:
        ultima_ln = linhas_reais[melhor_idx]
        res["ultima_mov"] = ultima_ln
        m_id_top = re_id_ln.search(ultima_ln)
        if m_id_top:
            res["ultimo_id"] = m_id_top.group(1)
        if melhor_dt is not None:
            res["ultima_data"] = melhor_dt.strftime("%d/%m/%Y")

    recentes_tmp = []
    for idx_ln, ln in enumerate(linhas_reais):
        if idx_ln in ignorados_idx:
            continue
        dt_ln = meta_reais[idx_ln][0]
        if dt_ln is not None and data_corte <= dt_ln <= hoje_dt:
            recentes_tmp.append((dt_ln, {
                "data": dt_ln.strftime("%d/%m/%Y"),
                "texto": ln,
            }))
    recentes_tmp.sort(key=lambda x: x[0], reverse=True)
    res["movs_recentes"] = [item for _, item in recentes_tmp]

    return res


def gerar_html_extrato_gestao(
    registros: list,
    resumo_meta: dict,
    pasta_destino: str,
) -> str:
    """Gera planilha dinâmica estilo web interativa (.html auto-contido) para envio por e-mail."""
    os.makedirs(pasta_destino, exist_ok=True)
    ts = datetime.now().strftime("%Y.%m.%d_%H.%M.%S")
    caminho_html = os.path.join(pasta_destino, f"extrato_gestao_RJ_FL_{ts}.html")

    total = len(registros)
    dados_json = json.dumps(registros, ensure_ascii=False)
    data_geracao = html.escape(resumo_meta.get("data_geracao") or datetime.now().strftime("%d/%m/%Y %H:%M"))
    planilha_nome = html.escape(os.path.basename(resumo_meta.get("planilha") or ""))
    encerrados_pulados = int(resumo_meta.get("qtd_encerrados_pulados") or 0)
    dias_janela = int(resumo_meta.get("dias_janela") or 3)

    conteudo_html = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Extrato Processual RJ/FL — Gestão ({data_geracao})</title>
<style>
  :root {{
    --bg: #f6f4ef;
    --card: #ffffff;
    --border: #e5e0d5;
    --text: #1e293b;
    --muted: #64748b;
    --accent: #c2410c;
    --accent-soft: #fff7ed;
    --green: #15803d;
    --green-soft: #f0fdf4;
    --amber: #b45309;
    --amber-soft: #fffbeb;
    --red: #b91c1c;
    --red-soft: #fef2f2;
    --blue: #1d4ed8;
    --blue-soft: #eff6ff;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    font-family: "Segoe UI", system-ui, -apple-system, sans-serif;
    background: var(--bg);
    color: var(--text);
    padding: 24px;
  }}
  .container {{ max-width: 1440px; margin: 0 auto; }}
  .header {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 20px 24px;
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: center;
    gap: 16px;
    margin-bottom: 14px;
  }}
  .header h1 {{ margin: 0 0 4px 0; font-size: 20px; color: #0f172a; }}
  .header .sub {{ font-size: 13px; color: var(--muted); }}
  .tabs {{
    display: flex;
    gap: 10px;
    margin-bottom: 16px;
  }}
  .tab-btn {{
    background: var(--card);
    border: 1px solid var(--border);
    color: var(--text);
    padding: 10px 18px;
    border-radius: 10px;
    font-size: 14px;
    font-weight: 600;
    cursor: pointer;
    display: flex;
    align-items: center;
    gap: 8px;
  }}
  .tab-btn.active {{
    background: var(--accent);
    color: #fff;
    border-color: var(--accent);
  }}
  .tab-count {{
    background: rgba(15, 23, 42, 0.08);
    padding: 2px 8px;
    border-radius: 999px;
    font-size: 12px;
  }}
  .tab-btn.active .tab-count {{
    background: rgba(255, 255, 255, 0.22);
    color: #fff;
  }}
  .kpis {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
    gap: 12px;
    margin-bottom: 18px;
  }}
  .kpi {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 14px 16px;
  }}
  .kpi .lbl {{ font-size: 12px; color: var(--muted); margin-bottom: 4px; }}
  .kpi .val {{ font-size: 24px; font-weight: 700; color: #0f172a; }}
  .kpi.accent .val {{ color: var(--accent); }}
  .kpi.green .val {{ color: var(--green); }}
  .kpi.amber .val {{ color: var(--amber); }}
  .filters {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 14px 16px;
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
    align-items: center;
    margin-bottom: 16px;
  }}
  .filters input, .filters select {{
    padding: 8px 12px;
    border: 1px solid var(--border);
    border-radius: 8px;
    font-size: 13px;
    background: #fff;
    color: var(--text);
  }}
  .filters input {{ flex: 1 1 260px; }}
  .btn {{
    background: var(--accent);
    color: #fff;
    border: none;
    border-radius: 8px;
    padding: 9px 14px;
    font-size: 13px;
    font-weight: 600;
    cursor: pointer;
  }}
  .btn:hover {{ background: #9a3412; }}
  .btn.sec {{ background: #334155; }}
  .btn.sec:hover {{ background: #1e293b; }}
  .table-wrap {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 14px;
    overflow: hidden;
  }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th {{
    background: #f8fafc;
    text-align: left;
    padding: 12px 14px;
    border-bottom: 1px solid var(--border);
    font-weight: 600;
    color: #334155;
    cursor: pointer;
    user-select: none;
    white-space: nowrap;
  }}
  td {{
    padding: 12px 14px;
    border-bottom: 1px solid #f1efe9;
    vertical-align: top;
  }}
  tr:hover td {{ background: #fcfbf8; }}
  .badge {{
    display: inline-block;
    padding: 2px 8px;
    border-radius: 999px;
    font-size: 11px;
    font-weight: 600;
    white-space: nowrap;
  }}
  .b-rj {{ background: var(--accent-soft); color: var(--accent); border: 1px solid #fed7aa; }}
  .b-fl {{ background: var(--blue-soft); color: var(--blue); border: 1px solid #bfdbfe; }}
  .b-arq {{ background: var(--amber-soft); color: var(--amber); border: 1px solid #fde68a; }}
  .mov-item {{
    padding: 6px 8px;
    background: #faf9f6;
    border-left: 3px solid var(--accent);
    border-radius: 4px;
    margin-bottom: 6px;
    line-height: 1.4;
  }}
  .mov-item.ref {{ border-left-color: #94a3b8; color: #475569; }}
  .mov-dt {{ font-weight: 700; color: #0f172a; margin-right: 6px; }}
  .empty {{ text-align: center; padding: 36px; color: var(--muted); }}
</style>
</head>
<body>
<div class="container">
  <div class="header">
    <div>
      <h1>Extrato Processual RJ / FL — Gestão</h1>
      <div class="sub">Gerado em {data_geracao} &bull; Planilha Gestão: <strong>{planilha_nome}</strong> &bull; Janela: últimos {dias_janela} dias &bull; Encerrados pulados: {encerrados_pulados}</div>
    </div>
    <div style="display:flex; gap:8px;">
      <button class="btn sec" onclick="exportarCSV()">Exportar CSV (Excel)</button>
    </div>
  </div>

  <div class="tabs">
    <button id="tabRjFl" class="tab-btn active" onclick="trocarAba('RJ e FL')">
      RJ e FL <span id="cntRjFl" class="tab-count">0</span>
    </button>
    <button id="tabRjPrincipal" class="tab-btn" onclick="trocarAba('RJ principal')">
      RJ principal <span id="cntRjPrincipal" class="tab-count">0</span>
    </button>
  </div>

  <div class="kpis">
    <div class="kpi"><div class="lbl">Total na Aba</div><div id="kpiTotal" class="val">{total}</div></div>
    <div class="kpi accent"><div class="lbl">RJ / FL</div><div id="kpiRjFl" class="val">0 / 0</div></div>
    <div class="kpi green"><div id="lblKpiNov" class="lbl">Com Mov. (Últ. {dias_janela}d)</div><div id="kpiNov" class="val">0</div></div>
    <div class="kpi amber"><div class="lbl">Arquivados (Avaliar Cadastro)</div><div id="kpiArq" class="val">0</div></div>
  </div>

  <div class="filters">
    <input id="busca" type="text" placeholder="Buscar por nº do processo, cliente, comarca ou texto da movimentação..." oninput="render()" />
    <select id="fMod" onchange="render()">
      <option value="">Todos (RJ + FL)</option>
      <option value="RJ">Somente RJ</option>
      <option value="FL">Somente FL</option>
    </select>
    <select id="fUf" onchange="render()">
      <option value="">Todas as UFs</option>
    </select>
    <select id="fSit" onchange="render()">
      <option value="">Todas as Situações</option>
      <option id="optSitNov" value="novidade">Com movimentação nos últimos {dias_janela} dias</option>
      <option value="arquivado">Arquivados (Avaliar cadastro)</option>
      <option value="erro">Com erro de consulta</option>
    </select>
  </div>

  <div class="table-wrap">
    <table>
      <thead>
        <tr>
          <th onclick="ordenar('numero_processo')">Processo</th>
          <th onclick="ordenar('cliente')">Cliente</th>
          <th onclick="ordenar('modulo')">Tipo</th>
          <th onclick="ordenar('uf')">UF / Sist.</th>
          <th onclick="ordenar('fase')">Fase / Cadastro</th>
          <th onclick="ordenar('ultima_data')">Últ. Mov.</th>
          <th>Últimas Movimentações (últimos {dias_janela} dias)</th>
        </tr>
      </thead>
      <tbody id="tbody"></tbody>
    </table>
    <div id="vazio" class="empty" style="display:none;">Nenhum registro encontrado para os filtros aplicados.</div>
  </div>
</div>

<script>
const DADOS = {dados_json};
let abaAtiva = 'RJ e FL';
let sortCol = 'ultima_data';
let sortAsc = false;

(function initFiltros() {{
  document.getElementById('cntRjFl').textContent = DADOS.filter(d => (d.grupo_aba || 'RJ principal') === 'RJ e FL').length;
  document.getElementById('cntRjPrincipal').textContent = DADOS.filter(d => (d.grupo_aba || 'RJ principal') === 'RJ principal').length;
  if (DADOS.filter(d => (d.grupo_aba || 'RJ principal') === 'RJ e FL').length === 0 && DADOS.length > 0) {{
    abaAtiva = 'RJ principal';
  }}
  atualizarAbasUI();
  popularUfs();
  render();
}})();

function trocarAba(novaAba) {{
  abaAtiva = novaAba;
  atualizarAbasUI();
  popularUfs();
  render();
}}

function atualizarAbasUI() {{
  document.getElementById('tabRjFl').classList.toggle('active', abaAtiva === 'RJ e FL');
  document.getElementById('tabRjPrincipal').classList.toggle('active', abaAtiva === 'RJ principal');
  const ehGeral = (abaAtiva === 'RJ e FL');
  document.getElementById('lblKpiNov').textContent = ehGeral ? 'Com Mov. (Gravadas Robô)' : 'Com Mov. (Últ. {dias_janela}d)';
  document.getElementById('optSitNov').textContent = ehGeral ? 'Com movimentação gravada pelo robô' : 'Com movimentação nos últimos {dias_janela} dias';
}}

function dadosAba() {{
  return DADOS.filter(d => (d.grupo_aba || 'RJ principal') === abaAtiva);
}}

function popularUfs() {{
  const sel = document.getElementById('fUf');
  const atual = sel.value;
  sel.innerHTML = '<option value="">Todas as UFs</option>';
  const ufs = Array.from(new Set(dadosAba().map(d => d.uf).filter(Boolean))).sort();
  ufs.forEach(u => {{
    const o = document.createElement('option');
    o.value = u; o.textContent = u;
    sel.appendChild(o);
  }});
  if (ufs.includes(atual)) sel.value = atual;
}}

function esc(s) {{
  return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}}

function ordenar(col) {{
  if (sortCol === col) sortAsc = !sortAsc;
  else {{ sortCol = col; sortAsc = true; }}
  render();
}}

function filtrados() {{
  const q = document.getElementById('busca').value.trim().toLowerCase();
  const mod = document.getElementById('fMod').value;
  const uf = document.getElementById('fUf').value;
  const sit = document.getElementById('fSit').value;

  return dadosAba().filter(d => {{
    if (mod && d.modulo !== mod) return false;
    if (uf && d.uf !== uf) return false;
    if (sit === 'novidade' && !(d.movs_recentes && d.movs_recentes.length)) return false;
    if (sit === 'arquivado' && !d.eh_arquivado) return false;
    if (sit === 'erro' && !d.erro) return false;
    if (q) {{
      const movsTxt = (d.movs_recentes || []).map(m => m.texto).join(' ') + ' ' + (d.ultima_mov || '');
      const alvo = [d.numero_processo, d.cliente, d.comarca, d.fase, d.uf, movsTxt].join(' ').toLowerCase();
      if (!alvo.includes(q)) return false;
    }}
    return true;
  }}).sort((a, b) => {{
    const va = String(a[sortCol] || '');
    const vb = String(b[sortCol] || '');
    return sortAsc ? va.localeCompare(vb) : vb.localeCompare(va);
  }});
}}

function render() {{
  const baseAba = dadosAba();
  document.getElementById('kpiTotal').textContent = baseAba.length;
  document.getElementById('kpiRjFl').textContent = `${{baseAba.filter(d => d.modulo === 'RJ').length}} / ${{baseAba.filter(d => d.modulo === 'FL').length}}`;
  document.getElementById('kpiNov').textContent = baseAba.filter(d => d.movs_recentes && d.movs_recentes.length).length;
  document.getElementById('kpiArq').textContent = baseAba.filter(d => d.eh_arquivado).length;

  const lista = filtrados();
  const tb = document.getElementById('tbody');
  const vz = document.getElementById('vazio');
  if (!lista.length) {{
    tb.innerHTML = '';
    vz.style.display = 'block';
    return;
  }}
  vz.style.display = 'none';
  tb.innerHTML = lista.map(d => {{
    const badgeMod = d.modulo === 'FL' ? '<span class="badge b-fl">FL</span>' : '<span class="badge b-rj">RJ</span>';
    const badgeFase = d.eh_arquivado
      ? `<span class="badge b-arq">${{esc(d.fase)}} — Avaliar</span>`
      : `<span style="color:#475569">${{esc(d.fase)}}</span>`;

    let movsHtml = '';
    if (d.movs_recentes && d.movs_recentes.length) {{
      movsHtml = d.movs_recentes.map(m =>
        `<div class="mov-item"><span class="mov-dt">${{esc(m.data)}}</span>${{esc(m.texto)}}</div>`
      ).join('');
    }} else if (d.ultima_mov) {{
      const msgSem = (abaAtiva === 'RJ e FL')
        ? 'Sem novas movimentações gravadas pelo robô. Última registrada:'
        : 'Sem movimentação nos últimos {dias_janela} dias. Última registrada:';
      movsHtml = `<div class="mov-item ref"><em>${{msgSem}}</em><br/>${{esc(d.ultima_mov)}}</div>`;
    }} else if (d.erro) {{
      movsHtml = `<div class="mov-item ref" style="border-left-color:#dc2626;color:#991b1b;">${{esc(d.erro)}}</div>`;
    }} else {{
      const msgVazio = (abaAtiva === 'RJ e FL')
        ? 'Sem novas movimentações gravadas pelo robô.'
        : 'Sem movimentação nos últimos {dias_janela} dias.';
      movsHtml = `<span style="color:#64748b;">${{msgVazio}}</span>`;
    }}

    return `<tr>
      <td><strong>${{esc(d.numero_processo)}}</strong></td>
      <td>${{esc(d.cliente)}}<div style="font-size:11px;color:#64748b">${{esc(d.comarca)}}</div></td>
      <td>${{badgeMod}}</td>
      <td>${{esc(d.uf)}}<div style="font-size:11px;color:#64748b">${{esc((d.sistema || '').toUpperCase())}}</div></td>
      <td>${{badgeFase}}</td>
      <td>${{esc(d.ultima_data || '-')}}</td>
      <td>${{movsHtml}}</td>
    </tr>`;
  }}).join('');
}}

function exportarCSV() {{
  const lista = filtrados();
  const cols = ['Aba', 'Processo', 'Cliente', 'RJ/FL', 'UF', 'Sistema', 'Fase', 'Arquivado', 'Ultima Data', 'Movimentacoes Ultimos 3 Dias'];
  const linhas = [cols.join(';')];
  lista.forEach(d => {{
    const movs = (d.movs_recentes && d.movs_recentes.length)
      ? d.movs_recentes.map(m => `${{m.data}} - ${{m.texto}}`).join(' | ')
      : (d.ultima_mov || d.erro || '');
    const vals = [
      abaAtiva, d.numero_processo, d.cliente, d.modulo, d.uf, (d.sistema || '').toUpperCase(),
      d.fase, d.eh_arquivado ? 'SIM' : 'NAO', d.ultima_data || '', movs
    ].map(v => '"' + String(v || '').replace(/"/g, '""') + '"');
    linhas.push(vals.join(';'));
  }});
  const blob = new Blob(['\\uFEFF' + linhas.join('\\r\\n')], {{ type: 'text/csv;charset=utf-8;' }});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `extrato_gestao_${{abaAtiva.replace(/\\s+/g, '_').toLowerCase()}}.csv`;
  a.click();
}}
</script>
</body>
</html>"""

    with open(caminho_html, "w", encoding="utf-8") as arq:
        arq.write(conteudo_html)
    caminho_fixo = os.path.join(pasta_destino, "RELATORIO_UNICO_RJ_FL.html")
    try:
        with open(caminho_fixo, "w", encoding="utf-8") as arq_fixo:
            arq_fixo.write(conteudo_html)
    except Exception:
        pass
    return caminho_html


def _caminho_checkpoint_extrato() -> str:
    nome = "extrato_checkpoint_cache_TESTE.json" if svc.AMBIENTE_TESTE else "extrato_checkpoint_cache.json"
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), nome)


def _carregar_checkpoint_extrato(data_hoje_str: str) -> dict:
    arq = _caminho_checkpoint_extrato()
    if os.path.exists(arq):
        try:
            with open(arq, "r", encoding="utf-8") as f:
                dados = json.load(f) or {}
            if isinstance(dados, dict) and dados.get("data") == data_hoje_str and isinstance(dados.get("itens"), dict):
                return {"data": data_hoje_str, "itens": dict(dados["itens"])}
        except Exception:
            pass
    return {"data": data_hoje_str, "itens": {}}


def _salvar_checkpoint_extrato(chk: dict) -> None:
    arq = _caminho_checkpoint_extrato()
    pasta = os.path.dirname(arq)
    os.makedirs(pasta, exist_ok=True)
    tmp_path = None
    try:
        fd, tmp_path = tempfile.mkstemp(prefix="ext_chk_", suffix=".tmp", dir=pasta)
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(chk, f, ensure_ascii=False, indent=2)
            f.flush()
        os.replace(tmp_path, arq)
    except Exception:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass


def _chave_checkpoint_extrato(it: dict) -> str:
    grupo = str(it.get("grupo_aba") or "RJ principal").strip()
    dig = str(it.get("digitos") or it.get("numero_processo") or "").strip()
    sis = str(it.get("sistema") or "").strip().upper()
    uf = str(it.get("uf") or "").strip().upper()
    return f"{grupo}|{dig}|{sis}|{uf}"


def _caminho_cache_consolidado() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "extrato_consolidado_cache.json")


def _carregar_cache_consolidado() -> dict:
    arq = _caminho_cache_consolidado()
    if os.path.exists(arq):
        try:
            with open(arq, "r", encoding="utf-8") as f:
                dados = json.load(f) or {}
            if isinstance(dados, dict):
                return dados
        except Exception:
            pass
    return {}


def _salvar_cache_consolidado(cache: dict) -> None:
    try:
        with open(_caminho_cache_consolidado(), "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def gerar_excel_extrato_unico(
    registros: list,
    resumo_meta: dict,
    pasta_destino: str,
) -> str:
    """Gera um único arquivo Excel (.xlsx) com as abas 'RJ e FL' e 'RJ principal'."""
    os.makedirs(pasta_destino, exist_ok=True)
    ts = datetime.now().strftime("%Y.%m.%d_%H.%M.%S")
    caminho_xlsx = os.path.join(pasta_destino, f"relatorio_unico_RJ_FL_{ts}.xlsx")
    caminho_fixo = os.path.join(pasta_destino, "RELATORIO_UNICO_RJ_FL.xlsx")

    from openpyxl.styles import Alignment, Font, PatternFill

    wb = openpyxl.Workbook()
    ws_rj_fl = wb.active
    ws_rj_fl.title = "RJ e FL"
    ws_rj_pr = wb.create_sheet("RJ principal")

    header_fill = PatternFill(start_color="C2410C", end_color="C2410C", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)

    def _preencher_aba(ws, itens_aba: list, eh_geral: bool):
        colunas = [
            "Processo",
            "Cliente",
            "Tipo (RJ/FL)",
            "UF",
            "Sistema",
            "Fase / Cadastro",
            "Arquivado",
            "Últ. Mov.",
            "Movimentações Gravadas pelo Robô" if eh_geral else "Movimentações (Últ. 3 dias)",
            "Comarca",
            "Responsável",
            "Origem",
            "Erro",
        ]
        ws.append(colunas)
        for col_idx in range(1, len(colunas) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center")

        for it in itens_aba:
            movs = it.get("movs_recentes") or []
            if movs:
                txt_movs = "\n".join(
                    f"[{m.get('data') or ''}] {m.get('texto') or ''}".strip() for m in movs
                )
            elif it.get("ultima_mov"):
                prefixo_sem = (
                    "Sem novas movimentações gravadas pelo robô."
                    if eh_geral
                    else f"Sem movimentação nos últimos {int(resumo_meta.get('dias_janela') or 3)} dias."
                )
                txt_movs = f"{prefixo_sem} Última registrada: {it.get('ultima_mov')}"
            elif not it.get("erro"):
                txt_movs = (
                    "Sem novas movimentações gravadas pelo robô."
                    if eh_geral
                    else f"Sem movimentação nos últimos {int(resumo_meta.get('dias_janela') or 3)} dias."
                )
            else:
                txt_movs = ""
            ws.append([
                it.get("numero_processo") or "",
                it.get("cliente") or "",
                it.get("modulo") or "",
                it.get("uf") or "",
                str(it.get("sistema") or "").upper(),
                it.get("fase") or "",
                "SIM" if it.get("eh_arquivado") else "NÃO",
                it.get("ultima_data") or "",
                txt_movs,
                it.get("comarca") or "",
                it.get("responsavel") or "",
                it.get("origem") or "",
                it.get("erro") or "",
            ])
            ws.cell(row=ws.max_row, column=9).alignment = Alignment(wrap_text=True, vertical="top")

        larguras = [26, 36, 12, 8, 12, 18, 12, 14, 70, 22, 22, 16, 32]
        for idx_l, w in enumerate(larguras, 1):
            col_letra = openpyxl.utils.get_column_letter(idx_l)
            ws.column_dimensions[col_letra].width = w
        ws.freeze_panes = "A2"
        if ws.max_row >= 1:
            ws.auto_filter.ref = f"A1:M{ws.max_row}"

    itens_rj_fl = [r for r in registros if (r.get("grupo_aba") or "RJ principal") == "RJ e FL"]
    itens_rj_pr = [r for r in registros if (r.get("grupo_aba") or "RJ principal") == "RJ principal"]
    _preencher_aba(ws_rj_fl, itens_rj_fl, eh_geral=True)
    _preencher_aba(ws_rj_pr, itens_rj_pr, eh_geral=False)

    wb.save(caminho_xlsx)
    try:
        wb.save(caminho_fixo)
    except Exception:
        pass
    return caminho_xlsx


def abrir_rascunho_outlook(caminho_html: str, resumo_meta: dict, registros: list) -> bool:
    """Abre um rascunho no Outlook Desktop com o extrato HTML anexado."""
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        print("  [EXTRATO OUTLOOK] Biblioteca pywin32 não instalada; abra o HTML manualmente para anexar.")
        return False

    try:
        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        data_ref = datetime.now().strftime("%d/%m/%Y")
        total = len(registros)
        qtd_nov = sum(1 for r in registros if r.get("movs_recentes"))
        qtd_arq = sum(1 for r in registros if r.get("eh_arquivado"))

        mail.Subject = f"Extrato Processual RJ/FL — Gestão ({data_ref})"
        mail.HTMLBody = (
            f"<p>Prezados,</p>"
            f"<p>Segue em anexo o <strong>Extrato Processual RJ/FL</strong> atualizado em <strong>{data_ref}</strong> "
            f"(janela dos últimos {int(resumo_meta.get('dias_janela') or 3)} dias).</p>"
            f"<ul>"
            f"<li><strong>Processos analisados:</strong> {total} (encerrados pulados: {int(resumo_meta.get('qtd_encerrados_pulados') or 0)})</li>"
            f"<li><strong>Com movimentações nos últimos 3 dias:</strong> {qtd_nov}</li>"
            f"<li><strong>Arquivados para avaliação de cadastro:</strong> {qtd_arq}</li>"
            f"</ul>"
            f"<p>Para visualizar de forma interativa (com filtros por RJ/FL, UF, busca e exportação para Excel), "
            f"basta abrir o arquivo HTML em anexo no navegador.</p>"
            f"<p>Atenciosamente,</p>"
        )
        mail.Attachments.Add(os.path.abspath(caminho_html))
        mail.Display(False)
        print("  [EXTRATO OUTLOOK] Rascunho aberto no Outlook com o extrato HTML anexado.")
        return True
    except Exception as e_out:
        print(f"  [EXTRATO OUTLOOK AVISO] Não foi possível abrir o rascunho no Outlook: {e_out}")
        return False


class _TeeLogStdout:
    """Redireciona prints dos módulos auxiliares para o log da interface sem perder o console."""
    def __init__(self, orig_stdout, log_cb: Callable):
        self._orig = orig_stdout
        self._log_cb = log_cb
        self._buf = ""

    def write(self, data: str):
        if self._orig:
            self._orig.write(data)
        self._buf += str(data or "")
        while "\n" in self._buf:
            linha, self._buf = self._buf.split("\n", 1)
            if linha.strip() and self._log_cb:
                try:
                    self._log_cb(linha)
                except Exception:
                    pass

    def flush(self):
        if self._orig:
            self._orig.flush()
        if self._buf.strip() and self._log_cb:
            try:
                self._log_cb(self._buf.rstrip())
            except Exception:
                pass
            self._buf = ""


def executar_extrato_gestao(
    caminho_planilha: str = "",
    fonte_modo: str = "auto",
    dias_janela: int = 3,
    horas_word_recente: float = 72.0,
    abrir_outlook: bool = True,
    ambiente_teste: bool = False,
    filtros_sistemas: list = None,
    filtro_uf: str = "TODOS",
    incluir_rj_fl: bool = True,
    incluir_gestao: bool = True,
    modo_inicio: str = "zero",
    stop_event=None,
    pause_event=None,
    retomar_event=None,
    log_cb: Callable = None,
    progresso_cb: Callable = None,
    aguardar_retomada_cb: Callable = None,
    contadores_cb: Callable = None,
) -> dict:
    """Executa o fluxo completo do Extrato Gestão (Word recente + Portal quando defasado)."""
    inicio = time.time()
    svc.AMBIENTE_TESTE = bool(ambiente_teste)

    orig_stdout = sys.stdout
    def _log(msg: str):
        if orig_stdout:
            print(msg, file=orig_stdout)
        if log_cb:
            log_cb(msg)

    if incluir_rj_fl:
        _log("[EXTRATO GESTÃO] Carregando processos dos módulos RJ e FL...")
        itens_rj_fl = ler_processos_esteira_rj_fl(log_cb=_log)
    else:
        itens_rj_fl = []

    if incluir_gestao and caminho_planilha and os.path.exists(caminho_planilha):
        _log(f"[EXTRATO GESTÃO] Lendo planilha da gestão (RJ principal): {caminho_planilha}")
        lido = ler_planilha_gestao(caminho_planilha)
    else:
        if not incluir_gestao:
            _log("[EXTRATO GESTÃO] Extrato da Gestão desmarcado — gerando apenas RJ e FL.")
        else:
            _log("[EXTRATO GESTÃO] Planilha da gestão em branco — gerando apenas com os módulos RJ e FL.")
        lido = {"itens": [], "qtd_encerrados_pulados": 0}
    itens = itens_rj_fl + lido["itens"]
    qtd_encerrados = lido["qtd_encerrados_pulados"]

    if filtros_sistemas:
        sistemas_ok = {str(s).strip().upper() for s in filtros_sistemas if str(s).strip()}
        itens = [it for it in itens if it["sistema"].upper() in sistemas_ok]
    if filtro_uf and str(filtro_uf).strip().upper() != "TODOS":
        uf_alvo = str(filtro_uf).strip().upper()
        itens = [it for it in itens if it["uf"] == uf_alvo]

    _log(
        f"[EXTRATO GESTÃO] {len(itens_rj_fl)} em 'RJ e FL' + {len(lido['itens'])} em 'RJ principal' "
        f"({len(itens)} após filtros | {qtd_encerrados} encerrado(s) pulado(s))."
    )

    hoje = datetime.now().date()
    data_corte = hoje - timedelta(days=max(1, int(dias_janela)))
    dias_rj_fl = 7
    data_corte_rj_fl = hoje - timedelta(days=dias_rj_fl)
    agora_ts = time.time()
    limite_idade_seg = horas_word_recente * 3600.0

    gravacoes_robo = {}
    arq_grav_robo = os.path.join(os.path.dirname(os.path.abspath(__file__)), "extrato_gravacoes_esteira.json")
    if os.path.exists(arq_grav_robo):
        try:
            with open(arq_grav_robo, "r", encoding="utf-8") as fg_robo:
                raw_grav = json.load(fg_robo) or {}
            limite_grav_seg = dias_rj_fl * 86400.0
            for k_g, v_g in raw_grav.items():
                if isinstance(v_g, dict) and (agora_ts - float(v_g.get("ts") or 0)) <= limite_grav_seg:
                    gravacoes_robo[k_g] = v_g
        except Exception:
            gravacoes_robo = {}

    clientes_alt_recentes = set()
    pasta_rel_exec = os.path.join(os.path.dirname(os.path.abspath(__file__)), "relatorios_execucao")
    if os.path.isdir(pasta_rel_exec):
        limite_rel_seg = dias_rj_fl * 86400.0
        for nome_rel in os.listdir(pasta_rel_exec):
            if not (nome_rel.startswith(("relatorio_RJ_", "relatorio_FL_")) and nome_rel.endswith(".txt")):
                continue
            cam_rel = os.path.join(pasta_rel_exec, nome_rel)
            try:
                if (agora_ts - os.path.getmtime(cam_rel)) > limite_rel_seg:
                    continue
                mod_rel = "FL" if nome_rel.startswith("relatorio_FL_") else "RJ"
                with open(cam_rel, "r", encoding="utf-8", errors="ignore") as f_rel:
                    em_sec = False
                    for ln_r in f_rel:
                        s_r = ln_r.strip()
                        if "CLIENTES COM ALTERACOES PERTINENTES" in s_r:
                            em_sec = True
                            continue
                        if em_sec and s_r.startswith("--- "):
                            break
                        if em_sec:
                            m_c = re.match(r"^\d+\.\s+(.+?)\s*\|\s*Manifestacoes Pertinentes:\s*(\d+)", s_r)
                            if m_c and int(m_c.group(2)) > 0:
                                clientes_alt_recentes.add((mod_rel, m_c.group(1).strip().upper()))
            except Exception:
                continue

    registros = []
    fila_portal = []
    cache_word_cliente = {}
    cache_doc_paragrafos = {}
    clientes_com_principal_visto = set()
    mapa_coleta_rj_fl = {}
    if not incluir_rj_fl:
        for _r_c in ((_carregar_cache_consolidado().get("rj_fl") or {}).get("registros") or []):
            if isinstance(_r_c, dict) and _r_c.get("digitos"):
                mapa_coleta_rj_fl[_r_c["digitos"]] = _r_c
    sucessos = 0
    erros = 0

    # Pré-carrega caminhos e parágrafos dos Words em paralelo (8 workers) para acelerar I/O de rede
    alvos_prefetch = {}
    for it_pf in itens:
        chave_pf = (
            str(it_pf.get("cliente") or "").strip().upper(),
            str(it_pf.get("modulo") or "RJ").strip().upper(),
        )
        if chave_pf not in alvos_prefetch:
            alvos_prefetch[chave_pf] = (
                it_pf.get("cliente") or "",
                it_pf.get("cnpj") or "",
                it_pf.get("modulo") or "RJ",
                str(it_pf.get("caminho_word_ref") or "").strip(),
            )

    def _worker_prefetch(chave_e_dados):
        chave_pf, (cli_pf, cnpj_pf, mod_pf, ref_pf) = chave_e_dados
        cw_pf = ref_pf if (ref_pf and os.path.exists(ref_pf)) else _localizar_word_cliente(cli_pf, cnpj_pf, mod_pf)
        parags_pf = None
        if cw_pf and os.path.exists(cw_pf):
            try:
                _d = Document(cw_pf)
                parags_pf = [(p.text or "").strip() for p in _d.paragraphs]
            except Exception:
                parags_pf = []
        return chave_pf, cw_pf, parags_pf

    if alvos_prefetch and not (stop_event and stop_event.is_set()):
        _log(f"[EXTRATO GESTÃO] Lendo {len(alvos_prefetch)} Word(s) em paralelo...")
        with ThreadPoolExecutor(max_workers=8) as _pool:
            for chave_pf, cw_pf, parags_pf in _pool.map(_worker_prefetch, alvos_prefetch.items()):
                cache_word_cliente[chave_pf] = cw_pf
                if cw_pf and parags_pf is not None and cw_pf not in cache_doc_paragrafos:
                    cache_doc_paragrafos[cw_pf] = parags_pf

    def _preparar_word_item(it_prep: dict) -> tuple:
        c_word = str(it_prep.get("caminho_word_ref") or "").strip()
        if not c_word or not os.path.exists(c_word):
            chave_w = (str(it_prep.get("cliente") or "").strip().upper(), str(it_prep.get("modulo") or "RJ").strip().upper())
            if chave_w not in cache_word_cliente:
                cache_word_cliente[chave_w] = _localizar_word_cliente(it_prep["cliente"], it_prep["cnpj"], it_prep["modulo"])
            c_word = cache_word_cliente[chave_w]
        if c_word and c_word not in cache_doc_paragrafos:
            try:
                _doc_tmp = Document(c_word)
                cache_doc_paragrafos[c_word] = [(p.text or "").strip() for p in _doc_tmp.paragraphs]
            except Exception:
                cache_doc_paragrafos[c_word] = []
        corte_it = data_corte_rj_fl if it_prep.get("grupo_aba") == "RJ e FL" else data_corte
        w_info = _extrair_movimentacoes_word(
            c_word,
            it_prep["digitos"],
            corte_it,
            paragrafos_cache=cache_doc_paragrafos.get(c_word),
        ) if c_word else {
            "movs_recentes": [], "ultima_mov": "", "ultima_data": "", "ultimo_id": "", "cabecalho_ctx": "", "pos_doc": 999999
        }
        return c_word, w_info

    # Pré-lê os itens de 'RJ e FL' e ordena pela posição REAL dentro do Word (não pela ordem do snapshot!)
    itens_rj_fl_prep = []
    itens_pr_prep = []
    clientes_rj_fl_ref = {}
    dig_p1_por_cli = {}
    for it_raw in itens:
        if it_raw.get("grupo_aba") == "RJ e FL":
            c_w, w_i = _preparar_word_item(it_raw)
            itens_rj_fl_prep.append((it_raw, c_w, w_i))
            chave_cli_ref = (
                str(it_raw.get("modulo") or "RJ").strip().upper(),
                str(it_raw.get("cliente") or "").strip().upper(),
            )
            if chave_cli_ref not in clientes_rj_fl_ref:
                clientes_rj_fl_ref[chave_cli_ref] = (it_raw, c_w)
                parag_c = cache_doc_paragrafos.get(c_w) if c_w else None
                dig_p1_por_cli[chave_cli_ref] = re.sub(r"\D", "", _encontrar_primeiro_principal_word(parag_c))
        else:
            itens_pr_prep.append(it_raw)

    def _prioridade_rj_fl(tup):
        it_p, _, w_p = tup
        eh_p, eh_a, eh_af = _classificar_cabecalho_rj_fl((w_p or {}).get("cabecalho_ctx") or "")
        prio_tipo = 0 if (eh_p and not eh_af and not eh_a) else (1 if (eh_p and not eh_af) else (2 if not eh_a else 3))
        return (
            str(it_p.get("modulo") or "RJ").strip().upper(),
            str(it_p.get("cliente") or "").strip().upper(),
            prio_tipo,
            int((w_p or {}).get("pos_doc") or 999999),
            1 if str(it_p.get("digitos") or "").endswith("0000") else 0,
        )

    itens_rj_fl_prep.sort(key=_prioridade_rj_fl)

    def _sanitizar_linhas_robo(linhas_raw: list, data_exec_str: str) -> list:
        out = []
        for lr in (linhas_raw or []):
            if not isinstance(lr, dict):
                continue
            dt_lr = _parse_data_br(lr.get("data"))
            dt_ok = lr.get("data") or ""
            if dt_lr is None or dt_lr > hoje:
                dt_ok = data_exec_str or hoje.strftime("%d/%m/%Y")
            out.append({"data": dt_ok, "texto": str(lr.get("texto") or "").strip()})
        return out

    def _resolver_movs_rj_fl(it_r: dict, w_r: dict) -> list:
        mod_it = str(it_r.get("modulo") or "RJ").strip().upper()
        chave_g = f"{mod_it}|{it_r['digitos']}"
        reg_g = gravacoes_robo.get(chave_g) or {}
        linhas_robo = _sanitizar_linhas_robo(reg_g.get("linhas") or [], reg_g.get("data_execucao") or "")
        if linhas_robo:
            return linhas_robo
        if w_r.get("movs_recentes"):
            return w_r["movs_recentes"]
        if (mod_it, str(it_r.get("cliente") or "").strip().upper()) in clientes_alt_recentes and w_r.get("ultima_mov"):
            return [{
                "data": w_r.get("ultima_data") or hoje.strftime("%d/%m/%Y"),
                "texto": w_r["ultima_mov"],
            }]
        return []

    def _processar_item_extrato(it: dict, caminho_word: str, word_info: dict, orig_custom: str = ""):
        nonlocal sucessos, erros
        if stop_event and stop_event.is_set():
            return
        if it.get("grupo_aba") == "RJ principal" and it["digitos"] in mapa_coleta_rj_fl:
            reg_base = mapa_coleta_rj_fl[it["digitos"]]
            movs_3d = []
            for m_b in (reg_base.get("movs_recentes") or []):
                dt_mb = _parse_data_br(m_b.get("data"))
                if dt_mb is not None and data_corte <= dt_mb <= hoje:
                    movs_3d.append(m_b)
            reg = dict(it)
            reg.update({
                "movs_recentes": movs_3d,
                "ultima_mov": reg_base.get("ultima_mov") or "",
                "ultima_data": reg_base.get("ultima_data") or "",
                "origem": "Coleta RJ/FL",
                "erro": reg_base.get("erro") or "",
            })
            registros.append(reg)
            sucessos += 1
            return

        # Guarda sempre o dado lido do Word (inclusive secundários) para que 'RJ principal' possa reaproveitar
        if it.get("grupo_aba") == "RJ e FL" and it.get("digitos") and (word_info.get("ultima_mov") or word_info.get("movs_recentes")):
            mapa_coleta_rj_fl.setdefault(it["digitos"], {
                "movs_recentes": list(word_info.get("movs_recentes") or []),
                "ultima_mov": word_info.get("ultima_mov") or "",
                "ultima_data": word_info.get("ultima_data") or "",
                "erro": "",
            })

        if it.get("grupo_aba") == "RJ e FL":
            eh_principal, eh_acessoria, eh_acessoria_forte = _classificar_cabecalho_rj_fl(
                word_info.get("cabecalho_ctx") or ""
            )
            chave_cli_mod = (
                str(it.get("modulo") or "RJ").strip().upper(),
                str(it.get("cliente") or "").strip().upper(),
            )
            # Recursos/agravos (.0000) nunca são o processo principal de RJ/FL
            if str(it.get("digitos") or "").endswith("0000"):
                return
            if eh_acessoria_forte:
                return
            if eh_acessoria and not eh_principal:
                return
            dig_p1_cli = dig_p1_por_cli.get(chave_cli_mod) or ""
            if (not orig_custom) and len(dig_p1_cli) == 20 and str(it.get("digitos") or "") != dig_p1_cli and not eh_principal:
                return
            if chave_cli_mod in clientes_com_principal_visto:
                return
            clientes_com_principal_visto.add(chave_cli_mod)

        if it.get("grupo_aba") == "RJ e FL":
            movs_para_aba = _resolver_movs_rj_fl(it, word_info)
        else:
            movs_para_aba = word_info["movs_recentes"]

        word_recente = False
        if caminho_word and os.path.exists(caminho_word):
            idade_seg = agora_ts - os.path.getmtime(caminho_word)
            word_recente = idade_seg <= limite_idade_seg

        usar_word = (fonte_modo == "word") or (fonte_modo == "auto" and word_recente)
        if usar_word:
            sem_word_msg = (
                "Word não localizado na rede (necessário consultar no Portal ou mapear pasta)"
                if (not caminho_word or not os.path.exists(caminho_word))
                else ""
            )
            orig_lbl = orig_custom or ("Sem Word" if sem_word_msg else ("Word (Recente)" if word_recente else "Word"))
            reg = dict(it)
            reg.update({
                "movs_recentes": movs_para_aba,
                "ultima_mov": word_info["ultima_mov"],
                "ultima_data": word_info["ultima_data"],
                "origem": orig_lbl,
                "erro": sem_word_msg,
            })
            registros.append(reg)
            if it.get("grupo_aba") == "RJ e FL" and it.get("digitos"):
                mapa_coleta_rj_fl[it["digitos"]] = reg
            if sem_word_msg:
                erros += 1
            else:
                sucessos += 1
        else:
            it_portal = dict(it)
            it_portal["word_info"] = word_info
            fila_portal.append(it_portal)

    # 1) Processa os itens de 'RJ e FL' vindos do snapshot
    for it, c_w_pre, w_i_pre in itens_rj_fl_prep:
        if stop_event and stop_event.is_set():
            break
        _processar_item_extrato(it, c_w_pre, w_i_pre)

    # 2) Fallback do 1º processo do Word (RJ / Falência) para clientes da esteira RJ/FL cujo snapshot só tinha acessórios
    for chave_cli_ref, (it_ref, c_w_ref) in clientes_rj_fl_ref.items():
        if stop_event and stop_event.is_set():
            break
        if chave_cli_ref in clientes_com_principal_visto:
            continue
        parag_cli = cache_doc_paragrafos.get(c_w_ref) if c_w_ref else None
        cnj_p1 = _encontrar_primeiro_principal_word(parag_cli)
        dig_p1 = re.sub(r"\D", "", cnj_p1)
        if len(dig_p1) != 20:
            continue
        w_p1 = _extrair_movimentacoes_word(c_w_ref, dig_p1, data_corte_rj_fl, paragrafos_cache=parag_cli)
        uf_p1 = _extrair_uf_cnj(cnj_p1) or it_ref.get("uf") or ""
        sist_p1 = svc.MAPA_SISTEMA_POR_UF.get(uf_p1, it_ref.get("sistema") or "pje").lower()
        it_p1 = {
            "numero_processo": cnj_p1,
            "digitos": dig_p1,
            "cliente": it_ref.get("cliente") or "",
            "cnpj": it_ref.get("cnpj") or "",
            "modulo": it_ref.get("modulo") or "RJ",
            "uf": uf_p1,
            "sistema": sist_p1,
            "fase": "ATIVO",
            "eh_arquivado": False,
            "comarca": it_ref.get("comarca") or "",
            "responsavel": it_ref.get("responsavel") or "",
            "aba": it_ref.get("aba") or f"Esteira {it_ref.get('modulo') or 'RJ'}",
            "grupo_aba": "RJ e FL",
            "caminho_word_ref": c_w_ref,
        }
        _processar_item_extrato(it_p1, c_w_ref, w_p1, orig_custom="Word (1º RJ/FL)")

    # 3) Processa 'RJ principal' (reaproveitando mapa_coleta_rj_fl já completo)
    for it_pr in itens_pr_prep:
        if stop_event and stop_event.is_set():
            break
        if it_pr["digitos"] in mapa_coleta_rj_fl:
            _processar_item_extrato(it_pr, "", {"movs_recentes": [], "ultima_mov": "", "ultima_data": "", "cabecalho_ctx": ""})
        else:
            c_w_pr, w_i_pr = _preparar_word_item(it_pr)
            _processar_item_extrato(it_pr, c_w_pr, w_i_pr)

    _log(
        f"[EXTRATO GESTÃO] Leitura inicial: {len(registros)} via Word | "
        f"{len(fila_portal)} pendente(s) de consulta no Portal."
    )

    modo_norm = str(modo_inicio or "zero").strip().lower()
    hoje_chk_str = hoje.strftime("%d/%m/%Y")
    chk_ext = _carregar_checkpoint_extrato(hoje_chk_str)
    if modo_norm in ("zero", "apagar_recomecar", "primeira_vez", "primeira_vez_hoje"):
        if incluir_rj_fl and incluir_gestao:
            chk_ext["itens"] = {}
        else:
            prefixos_limpar = []
            if incluir_rj_fl:
                prefixos_limpar.append("RJ e FL|")
            if incluir_gestao:
                prefixos_limpar.append("RJ principal|")
            if prefixos_limpar:
                chk_ext["itens"] = {
                    k_c: v_c for k_c, v_c in chk_ext["itens"].items()
                    if not any(k_c.startswith(pf) for pf in prefixos_limpar)
                }
        _salvar_checkpoint_extrato(chk_ext)
    elif modo_norm in ("checkpoint", "reprocessar_erros"):
        # Se ainda não houver checkpoint de hoje, semeia com o cache consolidado de hoje
        # (ex.: execução anterior de 201 processos com 11 erros -> reprocessa só os 11)
        if not chk_ext["itens"]:
            cache_seed = _carregar_cache_consolidado()
            blocos_seed = []
            if incluir_rj_fl:
                blocos_seed.append(cache_seed.get("rj_fl") or {})
            if incluir_gestao:
                blocos_seed.append(cache_seed.get("rj_principal") or {})
            qtd_seed_ok = 0
            qtd_seed_err = 0
            for blk_s in blocos_seed:
                if not str(blk_s.get("data") or "").startswith(hoje_chk_str):
                    continue
                for r_s in (blk_s.get("registros") or []):
                    if not isinstance(r_s, dict):
                        continue
                    k_s = _chave_checkpoint_extrato(r_s)
                    tem_err_s = bool(r_s.get("erro"))
                    chk_ext["itens"][k_s] = {
                        "status": "ERRO" if tem_err_s else "OK",
                        "movs_recentes": list(r_s.get("movs_recentes") or []),
                        "ultima_mov": r_s.get("ultima_mov") or "",
                        "ultima_data": r_s.get("ultima_data") or "",
                        "origem": r_s.get("origem") or "Portal",
                        "erro": r_s.get("erro") or "",
                        "ts": float(blk_s.get("ts") or time.time()),
                    }
                    if tem_err_s:
                        qtd_seed_err += 1
                    else:
                        qtd_seed_ok += 1
            if chk_ext["itens"]:
                _salvar_checkpoint_extrato(chk_ext)
                _log(f"[CHECKPOINT EXTRATO] Base recuperada de hoje: {qtd_seed_ok} OK | {qtd_seed_err} pendente(s)/erro(s).")

        if fila_portal:
            fila_pendente = []
            qtd_pulados_chk = 0
            for it_f in fila_portal:
                ch_f = _chave_checkpoint_extrato(it_f)
                item_chk = chk_ext["itens"].get(ch_f)
                if isinstance(item_chk, dict) and item_chk.get("status") == "OK" and not item_chk.get("erro"):
                    reg_rest = dict(it_f)
                    reg_rest.pop("word_info", None)
                    reg_rest.update({
                        "movs_recentes": list(item_chk.get("movs_recentes") or []),
                        "ultima_mov": item_chk.get("ultima_mov") or "",
                        "ultima_data": item_chk.get("ultima_data") or "",
                        "origem": item_chk.get("origem") or "Checkpoint Portal",
                        "erro": "",
                    })
                    registros.append(reg_rest)
                    sucessos += 1
                    qtd_pulados_chk += 1
                else:
                    fila_pendente.append(it_f)
            fila_portal = fila_pendente
            _log(
                f"[CHECKPOINT EXTRATO] Pulado(s) do checkpoint: {qtd_pulados_chk} | "
                f"Restam {len(fila_portal)} processo(s) para consultar no Portal."
            )

    if contadores_cb:
        contadores_cb(sucessos, erros)

    processos_travados_ext = []
    if fila_portal and not (stop_event and stop_event.is_set()):
        # Ordena por sistema e UF para reaproveitar abas autenticadas no Whom
        fila_portal.sort(key=lambda x: (svc.ORDEM_SISTEMAS_LOTE.get(x["sistema"].upper(), 99), x["uf"], x["cliente"]))
        if log_cb:
            sys.stdout = _TeeLogStdout(orig_stdout, log_cb)
        try:
          with sync_playwright() as p:
            browser = svc._conectar_edge_cdp(p)
            context = browser.contexts[0]
            cache_pje = {}
            cache_portal_proc = {}
            bloco_atual = None

            for idx_p, it in enumerate(fila_portal, 1):
                if stop_event and stop_event.is_set():
                    break
                while pause_event and pause_event.is_set():
                    if stop_event and stop_event.is_set():
                        break
                    time.sleep(0.3)

                if progresso_cb:
                    progresso_cb(idx_p, len(fila_portal), f"[EXTRATO {it['sistema'].upper()} {it['uf']}] {it['cliente']}")

                chave_cache_proc = (it["digitos"], it["uf"])
                if chave_cache_proc in cache_portal_proc:
                    res_prev = cache_portal_proc[chave_cache_proc]
                    reg = dict(it)
                    reg.pop("word_info", None)
                    reg.update({
                        "movs_recentes": list(res_prev["movs_recentes"]),
                        "ultima_mov": res_prev["ultima_mov"],
                        "ultima_data": res_prev["ultima_data"],
                        "origem": res_prev["origem"],
                        "erro": res_prev["erro"],
                    })
                    if reg.get("erro"):
                        erros += 1
                    else:
                        sucessos += 1
                    registros.append(reg)
                    if contadores_cb:
                        contadores_cb(sucessos, erros)
                    continue

                _log(f"[{idx_p}/{len(fila_portal)}] [EXTRATO {it['sistema'].upper()} {it['uf']}] {it['cliente']} | {it['numero_processo']}")

                try:
                    if not browser.is_connected():
                        cache_pje.clear()
                        browser = svc._conectar_edge_cdp(p)
                        context = browser.contexts[0]
                except Exception as _e_reconn_ext:
                    _log(f"  [EXTRATO WATCHDOG AVISO] Falha ao reconectar ao Edge: {_e_reconn_ext}")

                chave_bloco = (it["sistema"], it["uf"])
                if chave_bloco != bloco_atual:
                    for pg_c in list(cache_pje.values()):
                        try:
                            if pg_c and not pg_c.is_closed():
                                pg_c.close()
                        except Exception:
                            pass
                    cache_pje.clear()
                    bloco_atual = chave_bloco

                reg = dict(it)
                reg.pop("word_info", None)
                reg.update({
                    "movs_recentes": [],
                    "ultima_mov": it["word_info"].get("ultima_mov", ""),
                    "ultima_data": it["word_info"].get("ultima_data", ""),
                    "origem": "Portal",
                    "erro": "",
                })

                wd_ext = svc.WatchdogProcesso(
                    limite_seg=svc.TIMEOUT_MAX_PROCESSO_SEG,
                    stop_event=stop_event,
                    pause_event=pause_event,
                    info_proc={
                        "sistema": it["sistema"],
                        "uf": it["uf"],
                        "numero_processo": it["numero_processo"],
                        "cliente": it["cliente"],
                        "modulo": "EXTRATO",
                    },
                    ativo=(modo_norm != "reprocessar_erros"),
                )
                wd_ext.__enter__()
                try:
                    if it["sistema"] == "pje":
                        graus = svc._graus_disponiveis_sistema("pje", it["uf"], it["numero_processo"])
                        algum_grau_ok = False
                        ultimo_motivo_erro = ""
                        for grau in graus:
                            if hasattr(svc, "pulsar_watchdog_progresso"):
                                svc.pulsar_watchdog_progresso(f"Extrato PJe {it['uf']} {grau}G")
                            pg = cache_pje.get(("pje", it["uf"], grau))
                            if pg is None or pg.is_closed():
                                termo_w, filtro_w, cand_w = svc._obter_parametros_acesso_whom("pje", it["uf"], grau)
                                pg_res = svc.acessar_portal_whom(
                                    context, termo_w, filtro_extra=filtro_w,
                                    sistema="pje", uf=it["uf"], grau=grau,
                                    numero_processo=it["numero_processo"], cliente=it["cliente"],
                                    candidatos_adicionais=cand_w, preservar_paginas=list(cache_pje.values()),
                                    stop_event=stop_event,
                                )
                                if not pg_res or isinstance(pg_res, str):
                                    msg_whom_err = f"Falha ao abrir PJe {it['uf']} {grau}ºG no Whom ({pg_res or 'sem retorno'})"
                                    if not ultimo_motivo_erro or str(pg_res) != "STATUS_SEM_TRIBUNAL":
                                        ultimo_motivo_erro = msg_whom_err
                                    continue
                                pg = pg_res
                                cache_pje[("pje", it["uf"], grau)] = pg

                            erros_det = []
                            ultimo_id_consulta = (
                                it["word_info"].get("ultimo_id")
                                if it.get("grupo_aba") == "RJ e FL"
                                else None
                            )
                            movs, erro_pje = svc.consultar_processo_pje(
                                pg, it["numero_processo"], it["uf"], grau,
                                ultimo_id_consulta,
                                ultima_data_word=data_corte.strftime("%d/%m/%Y"),
                                cliente=it["cliente"],
                                stop_event=stop_event, retomar_event=retomar_event,
                                aguardar_retomada_cb=aguardar_retomada_cb,
                                erros_detalhados=erros_det,
                            )
                            if not erro_pje:
                                algum_grau_ok = True
                                if movs:
                                    for m in movs:
                                        dt_m = _parse_data_br(m.get("data"))
                                        txt_m = (m.get("conteudo_painel") or m.get("descricao") or "").strip()
                                        if dt_m and dt_m >= data_corte and txt_m:
                                            reg["movs_recentes"].append({"data": dt_m.strftime("%d/%m/%Y"), "texto": txt_m})
                                    reg["ultima_data"] = movs[0].get("data") or reg["ultima_data"]
                                    reg["ultima_mov"] = (movs[0].get("conteudo_painel") or movs[0].get("descricao") or reg["ultima_mov"])
                                break
                            else:
                                ultimo_motivo_erro = (erros_det[-1] if erros_det else f"Processo não localizado ou falha no PJe {it['uf']} {grau}ºG.")
                        if not algum_grau_ok and ultimo_motivo_erro:
                            reg["erro"] = str(ultimo_motivo_erro)
                    elif it["sistema"] == "projudi" and it["uf"] == "GO":
                        import acessai as _mod_acessai
                        res_ac = _mod_acessai.consultar_processo_acessai(
                            context=context, numero_processo=it["numero_processo"],
                            uf="GO", cliente=it["cliente"],
                            ultima_data_word=data_corte.strftime("%d/%m/%Y"),
                            pasta_pdfs=svc.PASTA_PDFS, modulo=it["modulo"],
                            resumir_fn=svc.resumir_texto_documento_pje,
                            stop_event=stop_event, retomar_event=retomar_event,
                            aguardar_retomada_cb=aguardar_retomada_cb,
                        )
                        for p_item in res_ac.get("pdfs") or []:
                            dt_m = _parse_data_br(p_item.get("data"))
                            txt_m = (p_item.get("texto_resumo") or "").strip()
                            if txt_m and (not dt_m or dt_m >= data_corte):
                                reg["movs_recentes"].append({"data": p_item.get("data") or hoje.strftime("%d/%m/%Y"), "texto": txt_m})
                        if reg["movs_recentes"]:
                            reg["ultima_data"] = reg["movs_recentes"][0]["data"]
                            reg["ultima_mov"] = reg["movs_recentes"][0]["texto"]
                        elif res_ac.get("erro_detalhe"):
                            reg["erro"] = res_ac["erro_detalhe"]
                    else:
                        sis_outro = str(it["sistema"] or "").strip().lower()
                        uf_outro = str(it["uf"] or "").strip().upper()
                        graus_rec = svc._graus_disponiveis_sistema(sis_outro, uf_outro, it["numero_processo"])
                        algum_grau_rec_ok = False
                        tem_receita_algum_grau = False
                        ultimo_erro_rec = ""
                        ultimo_resumo_antigo = ""
                        ultima_dt_antiga = ""
                        for grau_r in graus_rec:
                            reg_rec_cfg = svc.obter_registro_receita(sis_outro, uf_outro, grau_r)
                            passos_rec = (reg_rec_cfg or {}).get("passos") or []
                            if not passos_rec and not (reg_rec_cfg or {}).get("sem_mais_movimentacao"):
                                continue
                            tem_receita_algum_grau = True
                            if hasattr(svc, "pulsar_watchdog_progresso"):
                                svc.pulsar_watchdog_progresso(f"Extrato {sis_outro.upper()} {uf_outro} {grau_r}G")
                            pg_rec = cache_pje.get((sis_outro, uf_outro, grau_r))
                            if pg_rec is None or pg_rec.is_closed():
                                termo_w, filtro_w, cand_w = svc._obter_parametros_acesso_whom(sis_outro, uf_outro, grau_r)
                                pg_res = svc.acessar_portal_whom(
                                    context, termo_w, filtro_extra=filtro_w,
                                    sistema=sis_outro, uf=uf_outro, grau=grau_r,
                                    numero_processo=it["numero_processo"], cliente=it["cliente"],
                                    candidatos_adicionais=cand_w, preservar_paginas=list(cache_pje.values()),
                                    stop_event=stop_event,
                                )
                                if not pg_res or isinstance(pg_res, str):
                                    msg_w = f"Falha ao abrir {sis_outro.upper()} {uf_outro} {grau_r}ºG no Whom ({pg_res or 'sem retorno'})"
                                    if not ultimo_erro_rec or str(pg_res) != "STATUS_SEM_TRIBUNAL":
                                        ultimo_erro_rec = msg_w
                                    continue
                                pg_rec = pg_res
                                cache_pje[(sis_outro, uf_outro, grau_r)] = pg_rec

                            res_ext = {"ultima_data_word": data_corte.strftime("%d/%m/%Y")}
                            executou_rec = svc.tentar_consulta_por_receita(
                                pg_rec,
                                sis_outro,
                                uf_outro,
                                grau_r,
                                it["numero_processo"],
                                proc_info={"_sistema": sis_outro.upper(), "ultima_data": data_corte.strftime("%d/%m/%Y")},
                                cliente=it["cliente"],
                                gravar_se_ausente=False,
                                aguardar_2fa_cb=aguardar_retomada_cb,
                                retomar_event=retomar_event,
                                stop_event=stop_event,
                                resultado_extracao=res_ext,
                                xpath_download_pdf=svc.XPATH_DOWNLOAD_PDF_EPROC if sis_outro == "eproc" else None,
                                pasta_download_pdf=svc.PASTA_PDFS,
                            )
                            if not executou_rec or res_ext.get("sem_processo"):
                                continue

                            if res_ext.get("erro_detalhe") and not res_ext.get("pdfs"):
                                ultimo_erro_rec = str(res_ext["erro_detalhe"])
                                continue

                            algum_grau_rec_ok = True
                            for p_item in (res_ext.get("pdfs") or []):
                                dt_str_p = str(p_item.get("data") or "").strip()
                                dt_m = _parse_data_br(dt_str_p)
                                txt_m = str(p_item.get("texto_resumo") or "").strip()
                                if not txt_m and p_item.get("paginas_resumo"):
                                    txt_m = " | ".join(
                                        str(pg_inf.get("resumo") or "").strip()
                                        for pg_inf in (p_item.get("paginas_resumo") or [])
                                        if str(pg_inf.get("resumo") or "").strip()
                                    )
                                if not txt_m:
                                    continue
                                if not ultimo_resumo_antigo:
                                    ultimo_resumo_antigo = txt_m
                                    ultima_dt_antiga = dt_str_p
                                if it.get("grupo_aba") == "RJ e FL" or (dt_m is not None and dt_m >= data_corte):
                                    reg["movs_recentes"].append({
                                        "data": dt_str_p or hoje.strftime("%d/%m/%Y"),
                                        "texto": txt_m,
                                    })
                            if reg["movs_recentes"]:
                                reg["ultima_data"] = reg["movs_recentes"][0]["data"]
                                reg["ultima_mov"] = reg["movs_recentes"][0]["texto"]
                                break
                            if ultimo_resumo_antigo or res_ext.get("iguais") or res_ext.get("sem_novas_movimentacoes") or res_ext.get("sem_mais_movimentacao"):
                                if not reg["ultima_mov"]:
                                    reg["ultima_data"] = ultima_dt_antiga or reg["ultima_data"]
                                    reg["ultima_mov"] = ultimo_resumo_antigo or f"Consulta direta realizada ({sis_outro.upper()} {uf_outro} {grau_r}ºG)."
                                break

                        if algum_grau_rec_ok:
                            reg["erro"] = ""
                        elif not reg["ultima_mov"]:
                            if ultimo_erro_rec:
                                reg["erro"] = ultimo_erro_rec
                            elif not tem_receita_algum_grau:
                                reg["erro"] = f"Sistema {sis_outro.upper()} {uf_outro} sem receita configurada para consulta dos últimos {dias_janela} dias."
                            else:
                                reg["erro"] = f"Processo não localizado na consulta {sis_outro.upper()} {uf_outro}."
                except Exception as e_it:
                    if wd_ext.disparado:
                        reg["erro"] = (
                            f"Processo travou e excedeu o limite de {svc.TIMEOUT_MAX_PROCESSO_SEG:.0f}s "
                            "(pulado automaticamente pelo watchdog)."
                        )
                    else:
                        reg["erro"] = f"Falha na consulta: {e_it}"
                finally:
                    wd_ext.__exit__(None, None, None)

                if wd_ext.disparado:
                    cache_pje.clear()
                    diag_wd = getattr(wd_ext, "diagnostico", None) or {}
                    ev_wd = svc.registrar_timeout_processo_watchdog(
                        sistema=it["sistema"],
                        uf=it["uf"],
                        grau="1/2",
                        numero_processo=it["numero_processo"],
                        cliente=it["cliente"],
                        tempo_seg=wd_ext.tempo_ativo_disparo,
                        diag=diag_wd,
                        fluxo="EXTRATO",
                    )
                    reg["erro"] = (
                        f"Travamento (>60s) | URL: {ev_wd.get('url') or '-'} | "
                        f"Evidência: {ev_wd.get('txt') or '-'}"
                    )
                    processos_travados_ext.append({
                        "sistema": it["sistema"].upper(),
                        "uf": it["uf"].upper(),
                        "cliente": it["cliente"],
                        "numero_processo": it["numero_processo"],
                        "tempo_seg": round(float(wd_ext.tempo_ativo_disparo or svc.TIMEOUT_MAX_PROCESSO_SEG), 1),
                        "url": ev_wd.get("url") or "",
                        "titulo": diag_wd.get("titulo_principal") or "",
                        "texto_tela": ev_wd.get("texto_tela") or "",
                        "diagnostico_abas": diag_wd.get("diagnostico_abas") or [],
                        "evidencia_txt": ev_wd.get("txt") or "",
                        "evidencia_print": ev_wd.get("png") or "",
                    })
                    _log(
                        f"  [EXTRATO WATCHDOG 60s] {it['numero_processo']} ({it['sistema'].upper()} {it['uf']}) travou em "
                        f"{ev_wd.get('url') or '(sem URL)'}; avançando para o próximo. TXT={ev_wd.get('txt') or '-'}"
                    )

                if reg.get("erro"):
                    erros += 1
                    _log(f"  [EXTRATO ERRO] {it['numero_processo']}: {reg['erro']}")
                else:
                    sucessos += 1
                    _log(f"  [EXTRATO OK] {it['numero_processo']}: {len(reg['movs_recentes'])} mov(s) nos últimos {dias_janela} dias.")
                cache_portal_proc[chave_cache_proc] = {
                    "movs_recentes": list(reg.get("movs_recentes") or []),
                    "ultima_mov": reg.get("ultima_mov") or "",
                    "ultima_data": reg.get("ultima_data") or "",
                    "origem": reg.get("origem") or "Portal",
                    "erro": reg.get("erro") or "",
                }
                if not (stop_event and stop_event.is_set()):
                    ch_item = _chave_checkpoint_extrato(it)
                    chk_ext["itens"][ch_item] = {
                        "status": "ERRO" if reg.get("erro") else "OK",
                        "movs_recentes": list(reg.get("movs_recentes") or []),
                        "ultima_mov": reg.get("ultima_mov") or "",
                        "ultima_data": reg.get("ultima_data") or "",
                        "origem": reg.get("origem") or "Portal",
                        "erro": reg.get("erro") or "",
                        "ts": time.time(),
                    }
                    _salvar_checkpoint_extrato(chk_ext)
                registros.append(reg)
                if contadores_cb:
                    contadores_cb(sucessos, erros)
        finally:
            if sys.stdout is not orig_stdout:
                try:
                    sys.stdout.flush()
                except Exception:
                    pass
                sys.stdout = orig_stdout

    pasta_dest = svc.obter_pasta_relatorios_execucao(modulo="EXTRATO")
    agora_fmt = datetime.now().strftime("%d/%m/%Y %H:%M")

    # Cache consolidado: preserva a outra aba caso tenha sido gerada antes, mantendo o relatório sempre completo
    cache_cons = _carregar_cache_consolidado()
    regs_rj_fl_novos = [r for r in registros if (r.get("grupo_aba") or "RJ principal") == "RJ e FL"]
    regs_pr_novos = [r for r in registros if (r.get("grupo_aba") or "RJ principal") == "RJ principal"]

    if incluir_rj_fl:
        cache_cons["rj_fl"] = {
            "ts": time.time(),
            "data": agora_fmt,
            "registros": regs_rj_fl_novos,
        }
    else:
        bloco_rj_fl = cache_cons.get("rj_fl") or {}
        regs_rj_fl_novos = list(bloco_rj_fl.get("registros") or [])
        if regs_rj_fl_novos:
            _log(f"[RELATÓRIO ÚNICO] Aba 'RJ e FL' preservada do cache ({len(regs_rj_fl_novos)} processo(s), de {bloco_rj_fl.get('data') or '-'}).")

    if incluir_gestao:
        cache_cons["rj_principal"] = {
            "ts": time.time(),
            "data": agora_fmt,
            "planilha": caminho_planilha,
            "qtd_encerrados_pulados": qtd_encerrados,
            "registros": regs_pr_novos,
        }
    else:
        bloco_pr = cache_cons.get("rj_principal") or {}
        regs_pr_novos = list(bloco_pr.get("registros") or [])
        if regs_pr_novos:
            if not caminho_planilha:
                caminho_planilha = bloco_pr.get("planilha") or ""
            if not qtd_encerrados:
                qtd_encerrados = int(bloco_pr.get("qtd_encerrados_pulados") or 0)
            _log(f"[RELATÓRIO ÚNICO] Aba 'RJ principal' preservada do cache ({len(regs_pr_novos)} processo(s), de {bloco_pr.get('data') or '-'}).")

    _salvar_cache_consolidado(cache_cons)
    registros = regs_rj_fl_novos + regs_pr_novos

    resumo_meta = {
        "data_geracao": agora_fmt,
        "planilha": caminho_planilha,
        "qtd_encerrados_pulados": qtd_encerrados,
        "dias_janela": dias_janela,
    }
    caminho_html = gerar_html_extrato_gestao(registros, resumo_meta, pasta_dest)
    caminho_xlsx = ""
    try:
        caminho_xlsx = gerar_excel_extrato_unico(registros, resumo_meta, pasta_dest)
        _log(f"[RELATÓRIO ÚNICO] Excel (2 abas) salvo em: {caminho_xlsx}")
    except Exception as e_xlsx_ext:
        _log(f"[RELATÓRIO ÚNICO AVISO] Falha ao gerar Excel (2 abas): {e_xlsx_ext}")
    _log(f"[EXTRATO GESTÃO] Planilha web interativa salva em: {caminho_html}")

    if processos_travados_ext:
        _log("\n=== PROCESSOS QUE TRAVARAM NO EXTRATO (TIMEOUT 60s) ===")
        linhas_tr_ext = [
            f"RELATORIO DE TRAVAMENTOS DO EXTRATO (TIMEOUT {svc.TIMEOUT_MAX_PROCESSO_SEG:.0f}s) - {agora_fmt}",
            "=" * 78,
        ]
        for idx_tr, tr_it in enumerate(processos_travados_ext, 1):
            linha_h = (
                f"  {idx_tr:02d}. [{tr_it['sistema']}/{tr_it['uf']}] {tr_it['numero_processo']} | "
                f"{tr_it['cliente']} | {tr_it['tempo_seg']:.1f}s | URL: {tr_it['url'] or '-'}"
            )
            _log(linha_h)
            linhas_tr_ext.append(linha_h)
            if tr_it.get("titulo"):
                linhas_tr_ext.append(f"      Título: {tr_it['titulo']}")
            if tr_it.get("texto_tela"):
                linhas_tr_ext.append(f"      Tela: {tr_it['texto_tela'][:300]}")
            if tr_it.get("evidencia_txt"):
                linhas_tr_ext.append(f"      TXT: {tr_it['evidencia_txt']}")
            if tr_it.get("evidencia_print"):
                linhas_tr_ext.append(f"      PNG: {tr_it['evidencia_print']}")
        try:
            arq_trav = os.path.join(
                pasta_dest,
                f"extrato_travamentos_{datetime.now().strftime('%Y.%m.%d_%H.%M.%S')}.txt",
            )
            with open(arq_trav, "w", encoding="utf-8") as f_tr:
                f_tr.write("\n".join(linhas_tr_ext) + "\n")
            _log(f"[EXTRATO WATCHDOG] Relatório de travamentos salvo em: {arq_trav}")
        except Exception as _e_tr:
            _log(f"[EXTRATO WATCHDOG AVISO] Falha ao gravar arquivo de travamentos: {_e_tr}")

    rascunho_aberto = False
    if abrir_outlook and caminho_html:
        rascunho_aberto = abrir_rascunho_outlook(caminho_html, resumo_meta, registros)

    return {
        "interrompido": bool(stop_event and stop_event.is_set()),
        "total": len(registros),
        "sucessos": {"EXTRATO": sucessos} if sucessos else {},
        "caminho_html": caminho_html,
        "caminho_xlsx": caminho_xlsx,
        "rascunho_outlook": rascunho_aberto,
        "processos_travados": processos_travados_ext,
        "duracao_seg": time.time() - inicio,
    }


def atualizar_relatorio_unico_pos_esteira(modulo: str = "RJ", log_cb: Callable = None) -> dict:
    """Atualiza automaticamente 'RJ e FL' e 'RJ principal' do relatório único ao término da esteira (sem abrir navegador)."""
    try:
        base_dir = os.path.dirname(os.path.abspath(__file__))
        planilha_cfg = ""
        cfg_ui = os.path.join(base_dir, "config_ui.json")
        if os.path.exists(cfg_ui):
            try:
                with open(cfg_ui, "r", encoding="utf-8") as f_cfg:
                    planilha_cfg = str((json.load(f_cfg) or {}).get("caminho_planilha_extrato") or "").strip()
            except Exception:
                planilha_cfg = ""
        if not planilha_cfg or not os.path.exists(planilha_cfg):
            cache_c = _carregar_cache_consolidado()
            planilha_cfg = str((cache_c.get("rj_principal") or {}).get("planilha") or "").strip()

        tem_planilha = bool(planilha_cfg and os.path.exists(planilha_cfg))
        return executar_extrato_gestao(
            caminho_planilha=planilha_cfg if tem_planilha else "",
            fonte_modo="word",
            dias_janela=3,
            horas_word_recente=72.0,
            abrir_outlook=False,
            ambiente_teste=False,
            incluir_rj_fl=True,
            incluir_gestao=tem_planilha,
            log_cb=log_cb,
        )
    except Exception as e_pos:
        msg = f"[RELATÓRIO ÚNICO AVISO] Falha ao atualizar relatório único pós-esteira ({modulo}): {e_pos}"
        if log_cb:
            log_cb(msg)
        else:
            print(msg)
        return {}
