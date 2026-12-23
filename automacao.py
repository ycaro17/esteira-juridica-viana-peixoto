# -*- coding: utf-8 -*-
r"""
Esteira Completa de Relatorios Juridicos: Diário, Pastas, Word, PJe, e-SAJ e Receitas Dinâmicas
Rede: \\pandora\sharing\JURIDICO(WFS)\CLIENTES\SANTANDER\...
Edge: msedge.exe --remote-debugging-port=9222
"""

import base64
import hashlib
import io
import json
import logging
import os
import re
import socket
import struct
import subprocess
import sys
import threading
import time
import shutil
import tempfile
import traceback
import unicodedata
import urllib.parse
import urllib.request
import functools
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
import pandas as pd
import docx
from docx.oxml.ns import qn
from playwright.sync_api import (
    Error as PlaywrightError,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)
import pje as _modulo_pje
import captcha_compartilhado as _modulo_captcha

# =============================================================================
# CONFIGURAÇÃO DE LOGGING COMPLETO COM TIMESTAMP
# =============================================================================
logging.basicConfig(
    level=logging.INFO,
    format="[%(asctime)s] %(levelname)s - %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)

# Reduzir verbosidade de bibliotecas externas
for _lib in ("urllib3", "charset_normalizer", "idna", "playwright", "docx"):
    logging.getLogger(_lib).setLevel(logging.WARNING)


def _log_step(step_num: int, total: int, acao: str, detalhes: str = "") -> None:
    """Log formatado de etapa progresso com timestamp e contagem."""
    percent = (step_num / total * 100) if total > 0 else 0
    msg = f"Etapa {step_num:3d}/{total} ({percent:5.1f}%) - {acao}"
    if detalhes:
        msg += f" - {detalhes}"
    logger.info(msg)


_SISTEMAS_REUSO_ABA = ("pje", "esaj", "eproc", "projudi")
DIAS_CACHE_SEM_2GRAU = 15
_PASTA_BASE_AUTOMACAO = os.path.dirname(os.path.abspath(__file__))
ARQUIVO_CACHE_SEM_2GRAU = os.path.join(_PASTA_BASE_AUTOMACAO, "cache_sem_2grau.json")


def _carregar_cache_sem_2grau(arquivo: str = ARQUIVO_CACHE_SEM_2GRAU) -> dict:
    """Carrega o cache de processos confirmados sem 2º Grau nos últimos 15 dias."""
    if not os.path.exists(arquivo):
        return {}
    try:
        with open(arquivo, "r", encoding="utf-8") as f:
            dados = json.load(f)
        return dados if isinstance(dados, dict) else {}
    except Exception:
        return {}


def _salvar_cache_sem_2grau(cache: dict, arquivo: str = ARQUIVO_CACHE_SEM_2GRAU) -> None:
    """Persiste o cache de processos confirmados sem 2º Grau."""
    try:
        os.makedirs(os.path.dirname(os.path.abspath(arquivo)), exist_ok=True)
        with open(arquivo, "w", encoding="utf-8") as f:
            json.dump(cache or {}, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _chave_cache_sem_2grau(sistema: str, uf: str, numero_processo: str) -> str:
    dig = extrair_apenas_digitos(numero_processo) or str(numero_processo or "").strip()
    return f"{str(sistema or '').strip().lower()}|{str(uf or '').strip().upper()}|{dig}"


def _processo_tem_indicio_2grau(proc: dict, numero_processo: str) -> bool:
    """Retorna True se o número (.0000) ou o relatório Word indicar atuação em 2º Grau."""
    dig = extrair_apenas_digitos(numero_processo)
    if len(dig) == 20 and dig.endswith("0000"):
        return True
    if not isinstance(proc, dict):
        return False
    if str(proc.get("ultima_data_2g") or "").strip() or str(proc.get("ultimo_id_2g") or "").strip():
        return True
    texto_check = " ".join(
        str(proc.get(k) or "")
        for k in ("tipo", "classe", "comarca", "ultima_movimentacao", "ultima_mov_2g", "cabecalho")
    )
    texto_comp = normalizar_para_comparacao(texto_check)
    termos = (
        "2º GRAU",
        "2O GRAU",
        "2 GRAU",
        "SEGUNDO GRAU",
        "AGRAVO",
        "APELACAO",
        "RECURSO",
        "EMBARGOS DE DECLARACAO",
        "TURMA RECURSAL",
        "CAMARA",
        "DESEMBARGADOR",
    )
    if any(t in texto_comp for t in termos):
        return True
    return bool(re.search(r"\b2[ºO°]?\s*G\b", texto_comp))


def _cache_sem_2grau_ativo(
    cache: dict,
    sistema: str,
    uf: str,
    numero_processo: str,
    proc: dict = None,
    *,
    forcar_indisponiveis: bool = False,
    modo_inicio: str = "",
    dias_validade: int = DIAS_CACHE_SEM_2GRAU,
    agora=None,
) -> bool:
    """Retorna True apenas se o 2º Grau foi confirmado inexistente nos últimos 15 dias e não há indício de 2º Grau."""
    if forcar_indisponiveis or str(modo_inicio or "").strip().lower() == "reprocessar_erros":
        return False
    if _processo_tem_indicio_2grau(proc, numero_processo):
        return False
    chave = _chave_cache_sem_2grau(sistema, uf, numero_processo)
    reg = (cache or {}).get(chave)
    if not isinstance(reg, dict):
        return False
    data_str = str(reg.get("confirmado_em") or "").strip()
    if not data_str:
        return False
    try:
        dt_conf = datetime.strptime(data_str[:10], "%Y-%m-%d").date()
    except Exception:
        return False
    hoje = agora.date() if isinstance(agora, datetime) else (agora or datetime.now().date())
    idade = (hoje - dt_conf).days
    return 0 <= idade < int(dias_validade)


def _registrar_cache_sem_2grau(
    cache: dict,
    sistema: str,
    uf: str,
    numero_processo: str,
    confirmado: bool,
    agora=None,
) -> bool:
    """Atualiza em memória o registro de 2º Grau inexistente; retorna True se alterou."""
    if not isinstance(cache, dict):
        return False
    chave = _chave_cache_sem_2grau(sistema, uf, numero_processo)
    if confirmado:
        hoje_dt = agora.date() if isinstance(agora, datetime) else (agora or datetime.now().date())
        hoje_str = hoje_dt.strftime("%Y-%m-%d")
        atual = cache.get(chave)
        if isinstance(atual, dict) and atual.get("confirmado_em") == hoje_str:
            return False
        cache[chave] = {"confirmado_em": hoje_str}
        return True
    if chave in cache:
        cache.pop(chave, None)
        return True
    return False


def _url_parece_sessao_expirada(url: str) -> bool:
    u = str(url or "").strip().lower()
    if not u:
        return True
    indicadores = (
        "sso.cloud.pje",
        "/login.seam",
        "login.action",
        "acao=principal_sigilo",
        "erro_sessao",
        "sessaoexpirada",
        "sessao_expirada",
        "acesso-negado",
        "nao-autenticado",
        "whom.adv.br",
    )
    return any(ind in u for ind in indicadores) or u.rstrip("/").endswith("/login")


def _preparar_aba_reutilizada_portal(page, sistema: str, url_inicio: str = "") -> bool:
    """Reposiciona uma aba reaproveitada (Eproc/Projudi/e-SAJ/PJe) na tela inicial/pesquisa antes da próxima consulta."""
    if page is None or isinstance(page, str):
        return False
    try:
        if page.is_closed():
            return False
    except Exception:
        return False
    sis = str(sistema or "").strip().lower()
    if sis == "pje":
        return not _url_parece_sessao_expirada(getattr(page, "url", ""))
    try:
        url_atual = str(getattr(page, "url", "") or "")
        if _url_parece_sessao_expirada(url_atual):
            return False
        if url_inicio:
            url_norm_atual = url_atual.split("#")[0].rstrip("/")
            url_norm_ini = str(url_inicio).split("#")[0].rstrip("/")
            if url_norm_atual != url_norm_ini:
                page.goto(url_inicio, wait_until="domcontentloaded", timeout=20000)
                try:
                    page.wait_for_timeout(400)
                except Exception:
                    pass
        elif sis == "eproc":
            link_painel = page.locator("a[href*='acao=painel_adv_listar'][href*='hash=']").first
            if link_painel.count() > 0:
                link_painel.click(timeout=8000)
                page.wait_for_load_state("domcontentloaded", timeout=15000)
        url_final = str(getattr(page, "url", "") or "")
        return not _url_parece_sessao_expirada(url_final)
    except Exception:
        return False


def _log_detalhe(texto: str) -> None:
    """Log de detalhe informativo (útil para depuração)."""
    logger.info(f"  DETALHE: {texto}")

from filtro_movimentacoes import movimentacao_no_corte, parse_data_movimentacao
from gravador_receitas import (
    obter_receita_tribunal,
    obter_registro_receita,
    salvar_receita_tribunal,
    gravar_receita_interativa,
    executar_receita_tribunal,
)

try:
    import integracao_google as ia_google
except Exception:
    ia_google = None

try:
    import pypdf
except ImportError:
    pypdf = None

# =============================================================================
# CONTROLE DE SEGURANÇA, AMBIENTE E CLOUDFLARE / CAPTCHA
# =============================================================================
AMBIENTE_TESTE = False
MODO_TESTE = False
MODO_CLOUDFLARE = "PAUSAR"  # "PAUSAR" ou "PULAR"
MODO_GRAVACAO_RECEITAS = False
_MODULO_ATUAL = "RJ"

# Fonte única de verdade para o timeout padrão de CAPTCHA (definido em pje.py).
TIMEOUT_CAPTCHA_PADRAO_SEG = _modulo_pje.TIMEOUT_CAPTCHA_PADRAO_SEG

_NOMES_TOKENS_CAPTCHA = _modulo_captcha.TOKENS_CAPTCHA_PADRAO

CAMINHO_DIARIO = r"\\pandora\sharing\JURIDICO(WFS)\CLIENTES\SANTANDER\6. ESPECIALIZADO - NÚCLEO\PROJETO\DIARIO RJ.xlsx"
CAMINHO_PROCESSOS_BASE = r"\\pandora\sharing\JURIDICO(WFS)\CLIENTES\SANTANDER\PROCESSOS"
CAMINHO_RELATORIOS_ORGANIZADOS_BASE = r"\\pandora\sharing\JURIDICO(WFS)\CLIENTES\SANTANDER\6. ESPECIALIZADO - NÚCLEO\PROJETO\RELATORIO JURIDICO"

# Pasta dedicada para PDFs baixados durante a execução
PASTA_PDFS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "PDFs")

# Pasta dedicada para Word gerados em modo TESTE (não salva na rede)
PASTA_WORD_TESTE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "word_teste")

# XPath do botão de download de PDF do Eproc/TJMG
XPATH_DOWNLOAD_PDF_EPROC = "/html/body/div[1]/div[1]/div[1]/div/div/div/div[3]/div/div/div/div[4]/div/button/span/div/div"


def _conectar_edge_cdp(playwright):
    ultima_falha = None
    for tentativa in range(2):
        try:
            return playwright.chromium.connect_over_cdp(
                "http://127.0.0.1:9222",
                timeout=30000,
            )
        except PlaywrightTimeoutError as erro:
            ultima_falha = erro
            if tentativa == 0:
                time.sleep(1)

    raise RuntimeError(
        "O Edge respondeu na porta 9222, mas não concluiu o handshake CDP após "
        "duas tentativas. Feche outras automações que possam estar usando essa "
        "porta e reinicie o Edge de automação pelo botão da aplicação."
    ) from ultima_falha


def _obter_caminho_word_teste(empresa: str, modulo: str = "RJ") -> str:
    """Retorna o caminho para salvar o Word em modo TESTE (pasta local, não na rede)."""
    os.makedirs(PASTA_WORD_TESTE, exist_ok=True)
    nome_seguro = re.sub(r'[<>:"/\\|?*]', "_", str(empresa or "cliente").strip())
    return os.path.join(PASTA_WORD_TESTE, f"{nome_seguro}_{modulo}.docx")

UFS_PULADAS_TEMPORARIAMENTE = {}

# UFs em que a falha de um grau encerra as tentativas do processo (antes decidido pelo popup removido).
UFS_PULAR_PROCESSO_APOS_FALHA = {"SE", "BA"}
UFS_EXECUTAR_AO_FINAL = {"MT", "SE", "BA", "RR"}
MAX_TENTATIVAS_REPETICAO = 3

ORDEM_SISTEMAS_LOTE = {
    "PJE": 1,
    "PROJUDI": 2,
    "EPROC": 3,
    "ESAJ": 4,
    "TJSE": 5,
}

WHOM_EXTENSION_ID = "lnidijeaekolpfeckelhkomndglcglhh"
WHOM_URL = f"chrome-extension://{WHOM_EXTENSION_ID}/sidepanel.html"
PASTA_CONFIGURACAO_WHOM = os.path.join(
    os.environ.get("APPDATA") or os.path.expanduser("~"),
    "VianaEsteira",
)
WHOM_CONFIG_PATH = os.path.join(PASTA_CONFIGURACAO_WHOM, "whom_buscas.json")
_CALLBACK_CORRIGIR_BUSCA_WHOM = None
_CALLBACK_PORTAL_LENTO_WHOM = None
_CALLBACK_CONTADORES = None


class _StatusWhom(str):
    def __new__(cls, status: str, evidencia=None):
        resultado = super().__new__(cls, status)
        resultado.evidencia = evidencia
        return resultado


def configurar_callback_busca_whom(callback) -> None:
    global _CALLBACK_CORRIGIR_BUSCA_WHOM
    _CALLBACK_CORRIGIR_BUSCA_WHOM = callback


def configurar_callback_portal_lento_whom(callback) -> None:
    global _CALLBACK_PORTAL_LENTO_WHOM
    _CALLBACK_PORTAL_LENTO_WHOM = callback


def configurar_callback_contadores(callback) -> None:
    global _CALLBACK_CONTADORES
    _CALLBACK_CONTADORES = callback


def _notificar_contadores(sucessos: int, erros: int) -> None:
    cb = _CALLBACK_CONTADORES
    if cb is not None:
        try:
            cb(int(sucessos), int(erros))
        except Exception:
            pass


def configurar_callback_coletar_xpath(callback) -> None:
    global _CALLBACK_COLETAR_XPATH
    _CALLBACK_COLETAR_XPATH = callback


def _obter_callback_coletar_xpath():
    return globals().get("_CALLBACK_COLETAR_XPATH")


_CALLBACK_COLETAR_XPATH = None


def configurar_callback_pasta_cliente(callback) -> None:
    global _CALLBACK_PASTA_CLIENTE
    _CALLBACK_PASTA_CLIENTE = callback


def _obter_callback_pasta_cliente():
    return globals().get("_CALLBACK_PASTA_CLIENTE")


import threading

_LOCK_PASTAS_MAPEADAS = threading.Lock()
_CALLBACK_PASTA_CLIENTE = None
ARQUIVO_PASTAS_MAPEADAS = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "pastas_clientes_mapeadas.json",
)


def _ler_pastas_mapeadas_sem_lock() -> dict:
    try:
        if os.path.exists(ARQUIVO_PASTAS_MAPEADAS):
            with open(ARQUIVO_PASTAS_MAPEADAS, "r", encoding="utf-8") as f:
                dados = json.load(f)
                if isinstance(dados, dict):
                    return dados
    except Exception:
        pass
    return {}


def _carregar_pastas_mapeadas() -> dict:
    with _LOCK_PASTAS_MAPEADAS:
        return _ler_pastas_mapeadas_sem_lock()


def _chaves_pasta_mapeada(empresa: str, cnpj: str, modulo: str) -> list:
    mod = str(modulo or "RJ").strip().upper()
    chaves = []
    cnpj_dig = re.sub(r"\D", "", str(cnpj or ""))
    if cnpj_dig:
        chaves.append(f"{mod}|CNPJ:{cnpj_dig}")
        if len(cnpj_dig) >= 8:
            chaves.append(f"{mod}|RAIZ:{cnpj_dig[:8]}")
    nome_norm = re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9\s]", " ", str(empresa or "").upper())).strip()
    if nome_norm:
        chaves.append(f"{mod}|NOME:{nome_norm}")
    return chaves


def _salvar_pasta_mapeada(empresa: str, cnpj: str, modulo: str, caminho: str) -> None:
    if not caminho or not os.path.isdir(caminho):
        return
    with _LOCK_PASTAS_MAPEADAS:
        dados = _ler_pastas_mapeadas_sem_lock()
        for chave in _chaves_pasta_mapeada(empresa, cnpj, modulo):
            dados[chave] = caminho
        try:
            with open(ARQUIVO_PASTAS_MAPEADAS, "w", encoding="utf-8") as f:
                json.dump(dados, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"  [AVISO PASTA] Falha ao salvar mapeamento de pasta: {e}")


def _obter_pasta_mapeada(empresa: str, cnpj: str, modulo: str) -> str | None:
    dados = _carregar_pastas_mapeadas()
    for chave in _chaves_pasta_mapeada(empresa, cnpj, modulo):
        caminho = dados.get(chave)
        if caminho:
            cam_norm = os.path.normpath(caminho)
            if os.path.isdir(caminho) or os.path.isdir(cam_norm):
                return caminho
    if str(modulo or "").strip().upper() == "FL":
        for chave in _chaves_pasta_mapeada(empresa, cnpj, "RJ"):
            caminho = dados.get(chave)
            if caminho and any(k in caminho.upper() for k in ("FALÊNCIA", "FALENCIA", "- FL", " FL")):
                cam_norm = os.path.normpath(caminho)
                if os.path.isdir(caminho) or os.path.isdir(cam_norm):
                    return caminho
    return None


def _chave_configuracao_whom(sistema: str, uf: str, grau: str) -> str:
    graus = ",".join(re.findall(r"\d+", str(grau or ""))) or normalizar_texto(grau)
    return "|".join((
        str(sistema or "").strip().upper(),
        str(uf or "").strip().upper(),
        graus,
    ))


def _chave_ausencia_whom(sistema: str, uf: str) -> str:
    return "|".join((
        str(sistema or "").strip().upper(),
        str(uf or "").strip().upper(),
        "*",
    ))


def _carregar_configuracao_whom() -> dict:
    if not os.path.exists(WHOM_CONFIG_PATH):
        return {"versao": 1, "tribunais": {}}
    try:
        with open(WHOM_CONFIG_PATH, "r", encoding="utf-8") as arquivo:
            config = json.load(arquivo)
    except Exception as erro:
        raise RuntimeError(f"Não foi possível ler a configuração persistente do Whom: {erro}") from erro
    if not isinstance(config, dict) or not isinstance(config.get("tribunais"), dict):
        raise RuntimeError(f"Formato inválido na configuração persistente do Whom: {WHOM_CONFIG_PATH}")
    return config


def _salvar_configuracao_whom(config: dict) -> None:
    diretorio = os.path.dirname(WHOM_CONFIG_PATH)
    os.makedirs(diretorio, exist_ok=True)
    caminho_temporario = None
    try:
        descritor, caminho_temporario = tempfile.mkstemp(
            prefix="whom_buscas_",
            suffix=".tmp",
            dir=diretorio,
        )
        with os.fdopen(descritor, "w", encoding="utf-8") as arquivo:
            json.dump(config, arquivo, ensure_ascii=False, indent=2)
            arquivo.flush()
            os.fsync(arquivo.fileno())
        os.replace(caminho_temporario, WHOM_CONFIG_PATH)
    except Exception as erro:
        if caminho_temporario and os.path.exists(caminho_temporario):
            os.remove(caminho_temporario)
        raise RuntimeError(f"Não foi possível salvar a configuração persistente do Whom: {erro}") from erro


BASE_XPATH_NUM = _modulo_pje.BASE_XPATH_NUM
SEL_CAMPOS_NUM = _modulo_pje.SEL_CAMPOS_NUM
SEL_BTN_LIMPAR_PJE = _modulo_pje.SEL_BTN_LIMPAR_PJE

MSGS_NAO_ENCONTRADO = (
    "nenhum", "não encontrad", "nao encontrad",
    "não foi encontrado", "nenhum registro",
    "não há processos", "nada encontrado",
    "não existem informações",
)

PALAVRAS_PERTINENTES_COMUNS = [
    "decisão", "decisão monocrática", "despacho", "ato ordinatório", "intimação",
    "manifestação", "edital", "assembleia geral de credores",
    "conclusão para decisão", "sentença",
    "habilitação de crédito", "impugnação de crédito",
    "divergência de crédito", "quadro geral de credores",
    "relatório do administrador judicial",
    "manifestação do santander",
    "manifestação do administrador judicial", "ata da assembleia geral de credores",
    "leilão judicial", "edital de credores",
]

PALAVRAS_PERTINENTES_RJ = [
    "plano de recuperação judicial", "aditivo ao plano", "stay period",
    "essencialidade", "relatório mensal de atividades", "manifestação da recuperanda",
]

PALAVRAS_PERTINENTES_FL = [
    "manifestação da massa falida", "sentença de decretação da falência",
    "auto de arrecadação",
    "pedido de restituição", "plano de realização do ativo",
    "relatório de realização do ativo", "prestação de contas", "auto de arrematação",
]

PALAVRAS_PERTINENTES = (
    PALAVRAS_PERTINENTES_COMUNS
    + PALAVRAS_PERTINENTES_RJ
    + PALAVRAS_PERTINENTES_FL
)

MAPA_SISTEMA_POR_UF = {
    "SP": "esaj", "AC": "esaj", "MS": "esaj", "SC": "esaj", "AL": "esaj",
    "PR": "projudi", "AM": "projudi", "GO": "projudi", "RR": "projudi",
    "TO": "eproc", "MG": "eproc", "RS": "eproc",
    "RO": "pje", "AP": "pje", "RJ": "pje", "RN": "pje", "DF": "pje",
    "MA": "pje", "MT": "pje", "PA": "pje", "PB": "pje", "PE": "pje",
    "PI": "pje", "ES": "pje", "BA": "pje", "CE": "pje", "SE": "eproc",
}

SISTEMAS_POR_UF = {
    "BA": ("PJE",),
    "CE": ("ESAJ", "PJE"),
    "SP": ("EPROC", "ESAJ"),
    "AM": ("PROJUDI", "ESAJ"),
    "AL": ("ESAJ", "EPROC"),
    "AC": ("ESAJ", "EPROC"),
    "SC": ("ESAJ", "EPROC"),
    "MG": ("PJE", "EPROC"),
    "SE": ("EPROC", "TJSE"),
}

MAPA_CNJ_UF = {
    "01": "AC", "02": "AL", "03": "AP", "04": "AM", "05": "BA",
    "06": "CE", "07": "DF", "08": "ES", "09": "GO", "10": "MA",
    "11": "MT", "12": "MS", "13": "MG", "14": "PA", "15": "PB",
    "16": "PR", "17": "PE", "18": "PI", "19": "RJ", "20": "RN",
    "21": "RS", "22": "RO", "23": "RR", "24": "SC", "25": "SE",
    "26": "SP", "27": "TO",
}
UFS_BRASIL = tuple(sorted(set(MAPA_CNJ_UF.values())))

DIAS_SEMANA = {
    0: "SEGUNDA", 1: "TERÇA", 2: "QUARTA",
    3: "QUINTA", 4: "SEXTA", 5: "SÁBADO", 6: "DOMINGO",
}


# =============================================================================
# RASTREAMENTO CRUZADO DE PROCESSOS ENCONTRADOS (EVITA FALSO POSITIVO)
# Marca processos que foram localizados com sucesso em QUALQUER sistema,
# para que não gerem relatório de "não encontrados" quando ausentes em outro.
# =============================================================================
_PROCESSOS_ENCONTRADOS_CRUZADO = set()
_ERROS_DETALHADOS_EXEC_ATUAL = None
_ERROS_POR_TRIBUNAL_EXEC_ATUAL = None


def registrar_processo_encontrado_cruzado(numero_processo: str, uf: str, cliente: str) -> None:
    """Marca que um processo foi localizado com sucesso em algum sistema e remove falsos 01_nao_encontrado."""
    digitos = extrair_apenas_digitos(numero_processo)
    uf_up = str(uf or "").strip().upper()
    cli_up = str(cliente or "").strip().upper()
    if digitos:
        _PROCESSOS_ENCONTRADOS_CRUZADO.add((digitos, uf_up, cli_up))
        if isinstance(_ERROS_DETALHADOS_EXEC_ATUAL, list):
            restantes = []
            for item_err in _ERROS_DETALHADOS_EXEC_ATUAL:
                eh_mesmo_proc = (
                    item_err.get("tipo_erro") == "01_nao_encontrado"
                    and extrair_apenas_digitos(item_err.get("numero_processo", "")) == digitos
                    and str(item_err.get("uf") or "").strip().upper() == uf_up
                    and str(item_err.get("cliente") or "").strip().upper() == cli_up
                )
                if eh_mesmo_proc:
                    if isinstance(_ERROS_POR_TRIBUNAL_EXEC_ATUAL, dict):
                        chave_trib = f"{str(item_err.get('sistema') or '').upper()} {uf_up}".strip()
                        if _ERROS_POR_TRIBUNAL_EXEC_ATUAL.get(chave_trib, 0) > 0:
                            _ERROS_POR_TRIBUNAL_EXEC_ATUAL[chave_trib] -= 1
                            if _ERROS_POR_TRIBUNAL_EXEC_ATUAL[chave_trib] <= 0:
                                _ERROS_POR_TRIBUNAL_EXEC_ATUAL.pop(chave_trib, None)
                    continue
                restantes.append(item_err)
            if len(restantes) != len(_ERROS_DETALHADOS_EXEC_ATUAL):
                _ERROS_DETALHADOS_EXEC_ATUAL[:] = restantes


def processo_ja_encontrado_em_outro_sistema(numero_processo: str, uf: str, cliente: str) -> bool:
    """Retorna True se o processo já foi localizado com sucesso em outro sistema."""
    digitos = extrair_apenas_digitos(numero_processo)
    if not digitos:
        return False
    return (
        digitos,
        str(uf or "").strip().upper(),
        str(cliente or "").strip().upper(),
    ) in _PROCESSOS_ENCONTRADOS_CRUZADO


# =============================================================================
# FUNÇÕES DE NORMALIZAÇÃO
# =============================================================================
def normalizar_texto(texto: str) -> str:
    if not texto:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return t.replace("°", "º").replace(" ", "").upper()


def normalizar_para_comparacao(texto: str) -> str:
    if not texto:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    t = re.sub(r"^[\s_\-]+", "", t)
    return re.sub(r"\s+", " ", t).strip().upper()


def extrair_apenas_digitos(texto: str) -> str:
    return re.sub(r"\D", "", str(texto)) if texto else ""


def identificar_uf_por_processo(num_processo: str, texto_contexto: str = "") -> str:
    m_cnj = re.search(r"\.8\.(\d{2})\.", num_processo)
    if m_cnj:
        return MAPA_CNJ_UF.get(m_cnj.group(1), "N/I")
    if re.search(r"\b\d{4}/\d{7}-\d\b", num_processo) or "STJ" in texto_contexto.upper():
        return "STJ"
    return "N/I"


# =============================================================================
# PASSO 1 e 2: DIÁRIO E PASTAS
# =============================================================================
def encontrar_aba_correspondente(abas_existentes: list, nome_dia: str, numero_quinzena: str) -> str:
    dia_limpo = normalizar_texto(nome_dia)
    alvo_principal = normalizar_texto(f"{nome_dia}{numero_quinzena}º")
    for aba in abas_existentes:
        if normalizar_texto(aba) == alvo_principal:
            return aba
    for aba in abas_existentes:
        aba_norm = normalizar_texto(aba)
        if dia_limpo in aba_norm and numero_quinzena in aba_norm:
            return aba
    return None


def obter_clientes_do_diario(caminho_arquivo: str = CAMINHO_DIARIO, aba_forcada: str = None) -> list:
    if not os.path.exists(caminho_arquivo):
        raise FileNotFoundError(
            f"Diario nao encontrado: {caminho_arquivo}\n"
            f"Verifique se a VPN/rede corporativa '\\\\pandora' esta conectada."
        )
    with pd.ExcelFile(caminho_arquivo) as excel:
        abas_existentes = excel.sheet_names

        if aba_forcada:
            aba_alvo = aba_forcada
        else:
            data_hoje = datetime.now()
            nome_dia = DIAS_SEMANA.get(data_hoje.weekday(), "SEGUNDA")
            data_ref_semana_2 = datetime(2026, 11, 30).date()
            segunda_atual = data_hoje.date() - timedelta(days=data_hoje.weekday())
            semanas_desde_ref = (segunda_atual - data_ref_semana_2).days // 7
            num_quinzena = "2" if semanas_desde_ref % 2 == 0 else "1"
            aba_alvo = encontrar_aba_correspondente(abas_existentes, nome_dia, num_quinzena)
            if not aba_alvo:
                raise ValueError(f"Aba para {nome_dia} quinzena {num_quinzena} nao encontrada.")

        logger.info(f"Aba do diario: '{aba_alvo}'")
        df = pd.read_excel(excel, sheet_name=aba_alvo, dtype=str)
    col_empresa = next((c for c in df.columns if "EMPRESA" in str(c).upper()), None)
    col_cnpj = next((c for c in df.columns if "CNPJ" in str(c).upper()), None)
    col_processo = next((c for c in df.columns if "PROCESSO" in str(c).upper()), None)
    if col_empresa is None and col_cnpj is None and col_processo is None:
        cabecalhos = ", ".join(str(coluna) for coluna in df.columns) or "(nenhum)"
        raise ValueError(
            f"A aba '{aba_alvo}' não possui colunas reconhecíveis de EMPRESA, CNPJ ou PROCESSO. "
            f"Cabeçalhos encontrados: {cabecalhos}"
        )

    clientes = []
    for _, linha in df.iterrows():
        empresa = (
            str(linha[col_empresa]).strip()
            if col_empresa is not None and pd.notna(linha[col_empresa])
            else ""
        )
        cnpj = (
            str(linha[col_cnpj]).strip()
            if col_cnpj is not None and pd.notna(linha[col_cnpj])
            else ""
        )
        processo = (
            str(linha[col_processo]).strip()
            if col_processo is not None and pd.notna(linha[col_processo])
            else ""
        )
        if empresa.lower() == "nan":
            empresa = ""
        if cnpj.lower() == "nan":
            cnpj = ""
        if processo.lower() == "nan":
            processo = ""
        if not empresa:
            empresa = cnpj or processo
        if empresa and empresa.lower() != "nan":
            cliente = {"empresa": empresa, "cnpj": cnpj}
            if processo:
                cliente["processo"] = processo
            clientes.append(cliente)
    return clientes


def _limpar_chave_pasta(texto: str) -> str:
    if not texto:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    t = re.sub(r"[^A-Z0-9\s]", " ", t.upper())
    t = re.sub(r"\b\d{6,14}\b", " ", t)
    t = re.sub(r"\b(?:CPF|CNPJ)\b", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def _resolver_subpasta_relatorio(pasta_escolhida: str, modulo: str = "RJ") -> str:
    """Se o usuário escolheu a pasta raiz do cliente, tenta descer até RJ/FL -> RELATÓRIO; senão usa a própria pasta."""
    if not pasta_escolhida or not os.path.isdir(pasta_escolhida):
        return pasta_escolhida
    identificador_modulo = "FL" if str(modulo or "").strip().upper() == "FL" else "RJ"
    nome_atual = normalizar_texto(os.path.basename(pasta_escolhida))
    if "RELATORIO" in nome_atual:
        return pasta_escolhida
    try:
        itens = os.listdir(pasta_escolhida)
        if any(f.lower().endswith(".docx") and not f.startswith("~$") for f in itens):
            return pasta_escolhida
        subpastas = [sp for sp in itens if os.path.isdir(os.path.join(pasta_escolhida, sp))]
        for sr in subpastas:
            if "RELATORIO" in normalizar_texto(sr):
                return os.path.join(pasta_escolhida, sr)
        for sp in subpastas:
            sp_norm = _limpar_chave_pasta(sp)
            if (
                re.search(rf"\b{identificador_modulo}\b", sp_norm)
                or sp_norm.endswith(identificador_modulo)
                or (identificador_modulo == "RJ" and "RECUPERACAO JUDICIAL" in sp_norm)
            ):
                p_mod = os.path.join(pasta_escolhida, sp)
                for sr in os.listdir(p_mod):
                    cam_sr = os.path.join(p_mod, sr)
                    if os.path.isdir(cam_sr) and "RELATORIO" in normalizar_texto(sr):
                        return cam_sr
                return p_mod
    except Exception:
        pass
    return pasta_escolhida


def localizar_pasta_relatorio_juridico(
    nome_empresa: str, cnpj: str, modulo: str = "RJ", permitir_popup: bool = True
) -> str:
    pasta_salva = _obter_pasta_mapeada(nome_empresa, cnpj, modulo)
    if pasta_salva:
        return pasta_salva

    def _tentar_solicitar_pasta_manual() -> str | None:
        if not permitir_popup:
            return None
        cb = _obter_callback_pasta_cliente()
        if not callable(cb):
            return None
        try:
            escolhida = cb(nome_empresa, cnpj, modulo)
        except Exception as e_cb:
            print(f"  [AVISO PASTA] Falha no popup de localização de pasta: {e_cb}")
            return None
        if escolhida and os.path.isdir(escolhida):
            resolvida = _resolver_subpasta_relatorio(escolhida, modulo=modulo)
            _salvar_pasta_mapeada(nome_empresa, cnpj, modulo, resolvida)
            print(f"  [PASTA MAPEADA] {nome_empresa} -> {resolvida}")
            return resolvida
        return None

    if not os.path.exists(CAMINHO_PROCESSOS_BASE):
        return _tentar_solicitar_pasta_manual()

    nome_limpo_inicio = re.sub(r"^[^a-zA-Z0-9]+", "", nome_empresa.strip())
    letra_inicial = nome_limpo_inicio[0].upper() if nome_limpo_inicio else ""

    pastas_candidatas_busca = []
    if letra_inicial:
        cam_letra = os.path.join(CAMINHO_PROCESSOS_BASE, letra_inicial)
        if os.path.isdir(cam_letra):
            pastas_candidatas_busca.append(cam_letra)
    if CAMINHO_PROCESSOS_BASE not in pastas_candidatas_busca:
        pastas_candidatas_busca.append(CAMINHO_PROCESSOS_BASE)

    nome_emp_norm = _limpar_chave_pasta(nome_empresa)
    cnpj_digitos = extrair_apenas_digitos(cnpj)
    raiz_cnpj = cnpj_digitos[:8] if len(cnpj_digitos) >= 8 else ""

    termos_soc = {"LTDA", "EIRELI", "ME", "EPP", "SA", "S", "A", "CIA", "GRUPO"}
    palavras_busca = [w for w in nome_emp_norm.split() if w not in termos_soc and len(w) > 1] or nome_emp_norm.split()

    pasta_cliente_encontrada = None

    for pasta_busca in pastas_candidatas_busca:
        try:
            pastas_clientes = [
                p for p in os.listdir(pasta_busca)
                if os.path.isdir(os.path.join(pasta_busca, p)) and len(p.strip()) > 1
            ]
        except Exception:
            continue

        if raiz_cnpj:
            for p in pastas_clientes:
                dig_pasta = extrair_apenas_digitos(p)
                if (cnpj_digitos and cnpj_digitos in dig_pasta) or (raiz_cnpj in dig_pasta):
                    pasta_cliente_encontrada = os.path.join(pasta_busca, p)
                    break

        if not pasta_cliente_encontrada:
            for p in pastas_clientes:
                p_limpo = _limpar_chave_pasta(p)
                p_sem_num_ini = re.sub(r"^\d+(?=[A-Z])", "", p_limpo)
                if p_limpo == nome_emp_norm or p_sem_num_ini == nome_emp_norm:
                    pasta_cliente_encontrada = os.path.join(pasta_busca, p)
                    break

        if not pasta_cliente_encontrada:
            for p in pastas_clientes:
                p_limpo = re.sub(r"^\d+(?=[A-Z])", "", _limpar_chave_pasta(p))
                if len(p_limpo) >= 6 and (nome_emp_norm in p_limpo or p_limpo in nome_emp_norm):
                    pasta_cliente_encontrada = os.path.join(pasta_busca, p)
                    break

        if not pasta_cliente_encontrada and palavras_busca:
            for p in pastas_clientes:
                p_limpo = re.sub(r"^\d+(?=[A-Z])", "", _limpar_chave_pasta(p))
                palavras_pasta = p_limpo.split()
                if all(
                    any(wp == w or (len(wp) >= 4 and w.startswith(wp)) for wp in palavras_pasta)
                    for w in palavras_busca
                ):
                    pasta_cliente_encontrada = os.path.join(pasta_busca, p)
                    break

        if pasta_cliente_encontrada:
            break

    if not pasta_cliente_encontrada:
        return _tentar_solicitar_pasta_manual()

    try:
        subpastas_cliente = [
            sp for sp in os.listdir(pasta_cliente_encontrada)
            if os.path.isdir(os.path.join(pasta_cliente_encontrada, sp))
        ]
    except Exception:
        return _tentar_solicitar_pasta_manual()

    identificador_modulo = "FL" if str(modulo or "").strip().upper() == "FL" else "RJ"
    pasta_modulo = None
    for sp in subpastas_cliente:
        sp_norm = _limpar_chave_pasta(sp)
        if (
            re.search(rf"\b{identificador_modulo}\b", sp_norm)
            or sp_norm.endswith(identificador_modulo)
            or (identificador_modulo == "RJ" and "RECUPERACAO JUDICIAL" in sp_norm)
        ):
            pasta_modulo = os.path.join(pasta_cliente_encontrada, sp)
            break

    if not pasta_modulo:
        return _tentar_solicitar_pasta_manual()

    try:
        subpastas_modulo = [
            sr for sr in os.listdir(pasta_modulo)
            if os.path.isdir(os.path.join(pasta_modulo, sr))
        ]
    except Exception:
        return _tentar_solicitar_pasta_manual()

    for sr in subpastas_modulo:
        if "RELATORIO" in normalizar_texto(sr):
            return os.path.join(pasta_modulo, sr)

    return _tentar_solicitar_pasta_manual()


# =============================================================================
# PASSO 3 e 4: CÓPIA WORD E MAPEAMENTO (ID, FLS. MILHAR, AÇÃO AUTÔNOMA, TACHADOS)
# =============================================================================
def extrair_data_nome_arquivo(nome_arquivo: str) -> str:
    m = re.match(r"^(\d{4}\.\d{2}\.\d{2})", nome_arquivo.strip())
    return m.group(1) if m else "0000.00.00"


def localizar_ultimo_relatorio(
    pasta_relatorio: str, ignorar_hoje: bool = False, preferir_hoje: bool = False
) -> str | None:
    if not os.path.isdir(pasta_relatorio):
        return None

    arquivos_docx = [
        f for f in os.listdir(pasta_relatorio)
        if f.lower().endswith(".docx") and not f.startswith("~$") and not f.upper().startswith("TESTE -")
    ]
    if not arquivos_docx:
        return None

    data_hoje_prefixo = datetime.now().strftime("%Y.%m.%d")
    if preferir_hoje:
        arquivos_hoje = [f for f in arquivos_docx if f.startswith(data_hoje_prefixo)]
        arquivos_base = arquivos_hoje or arquivos_docx
    else:
        arquivos_base = [f for f in arquivos_docx if not f.startswith(data_hoje_prefixo)]
        if ignorar_hoje and not arquivos_base:
            print(
                f"  [AVISO WORD] Apenas arquivo de hoje encontrado em {pasta_relatorio}; "
                "sem relatório anterior para substituir."
            )
        arquivos_base = arquivos_base or arquivos_docx

    arquivos_ordenados = sorted(
        arquivos_base,
        key=lambda x: (extrair_data_nome_arquivo(x), os.path.getmtime(os.path.join(pasta_relatorio, x))),
        reverse=True,
    )

    return os.path.join(pasta_relatorio, arquivos_ordenados[0])


def obter_e_duplicar_ultimo_relatorio(
    pasta_relatorio: str, ignorar_hoje: bool = False
) -> tuple:
    caminho_original = localizar_ultimo_relatorio(
        pasta_relatorio, ignorar_hoje=ignorar_hoje
    )
    if not caminho_original:
        return None, None

    data_hoje_prefixo = datetime.now().strftime("%Y.%m.%d")
    ultimo_arquivo = os.path.basename(caminho_original)
    nome_sem_ext = os.path.splitext(ultimo_arquivo)[0]
    resto_nome = re.sub(r"^\d{4}\.\d{2}\.\d{2}\s*[\-_]?\s*", "", nome_sem_ext)
    resto_nome = re.sub(r"\s*[\-_]?\s*C[oó]pia(\s*\(\d+\))?$", "", resto_nome, flags=re.IGNORECASE).strip()

    nome_padrao = f"{data_hoje_prefixo} - {resto_nome}.docx"
    novo_nome = f"TESTE - {nome_padrao}" if AMBIENTE_TESTE else nome_padrao
    caminho_novo = os.path.join(pasta_relatorio, novo_nome)

    if os.path.abspath(caminho_original) != os.path.abspath(caminho_novo):
        shutil.copy2(caminho_original, caminho_novo)
    return caminho_novo, caminho_original


def _xml_tem_tachado(elemento_rpr) -> bool:
    if elemento_rpr is None:
        return False
    for tag in ("w:strike", "w:dstrike"):
        el = elemento_rpr.find(qn(tag))
        if el is not None:
            val = el.get(qn("w:val"))
            if val is None or val.lower() not in ("0", "false", "off"):
                return True
    return False


def paragrafo_esta_tachado(paragrafo) -> bool:
    pPr = paragrafo._p.pPr
    if pPr is not None and _xml_tem_tachado(pPr.find(qn("w:rPr"))):
        return True

    chars_total = 0
    chars_tachados = 0
    for r in paragrafo.runs:
        txt = r.text.strip()
        if not txt:
            continue
        chars_total += len(txt)
        if r.font.strike is True or r.font.double_strike is True or _xml_tem_tachado(r._r.rPr):
            chars_tachados += len(txt)

    return chars_total > 0 and (chars_tachados / chars_total) >= 0.5


def _escolher_data_mais_recente(data_atual: str | None, data_nova: str | None) -> str | None:
    if not data_nova:
        return data_atual
    if not data_atual:
        return data_nova
    dt_atual = parse_data_movimentacao(data_atual)
    dt_nova = parse_data_movimentacao(data_nova)
    if dt_nova and (dt_atual is None or dt_nova >= dt_atual):
        return data_nova
    return data_atual


def _aplicar_linha_ref_processo_word(processo: dict, reg: dict) -> None:
    data_mov = reg["data"]
    id_mov = reg["id"]
    fls_mov = reg["fls"]
    grau_ref = reg["grau"]
    sistema_ref = reg["sistema"]

    processo["ultima_data"] = _escolher_data_mais_recente(processo.get("ultima_data"), data_mov)
    if not grau_ref:
        processo["ultima_data_geral"] = _escolher_data_mais_recente(
            processo.get("ultima_data_geral"), data_mov
        )
    if id_mov:
        processo["ultimo_id"] = id_mov
        if grau_ref == "1":
            processo["ultimo_id_1g"] = id_mov
        elif grau_ref == "2":
            processo["ultimo_id_2g"] = id_mov
    if fls_mov:
        processo["ultima_fls"] = fls_mov
        if grau_ref == "1":
            processo["ultima_fls_1g"] = fls_mov
        elif grau_ref == "2":
            processo["ultima_fls_2g"] = fls_mov
    if grau_ref == "1":
        processo["ultima_data_1g"] = _escolher_data_mais_recente(
            processo.get("ultima_data_1g"), data_mov
        )
    elif grau_ref == "2":
        processo["ultima_data_2g"] = _escolher_data_mais_recente(
            processo.get("ultima_data_2g"), data_mov
        )

    if sistema_ref and grau_ref:
        referencias = processo.setdefault("referencias_sistemas", {})
        referencia_grau = referencias.setdefault(sistema_ref, {}).setdefault(grau_ref, {})
        referencia_grau["data"] = _escolher_data_mais_recente(
            referencia_grau.get("data"), data_mov
        )
        if id_mov:
            referencia_grau["id"] = id_mov
        if fls_mov:
            referencia_grau["fls"] = fls_mov


def _consolidar_referencias_processo_word(processo: dict) -> None:
    """Ignora datas digitadas fora de ordem cronológica/ID no histórico do Word."""
    regs = processo.pop("_linhas_mov_word", None) or []
    if len(regs) < 3:
        return
    dts = [parse_data_movimentacao(r["data"]) for r in regs]
    validos_dt = [d for d in dts if d is not None]
    if len(validos_dt) < 3 or validos_dt[-1] < validos_dt[0]:
        return

    ignorados = set()
    for idx_k, reg_k in enumerate(regs):
        dt_k = dts[idx_k]
        if dt_k is None:
            continue
        id_k = int(reg_k["id"]) if (reg_k.get("id") and str(reg_k["id"]).isdigit()) else None
        posteriores_menores = 0
        contradix_id = False
        for idx_j in range(idx_k + 1, len(regs)):
            dt_j = dts[idx_j]
            if dt_j is None or dt_j >= dt_k:
                continue
            posteriores_menores += 1
            reg_j = regs[idx_j]
            id_j = int(reg_j["id"]) if (reg_j.get("id") and str(reg_j["id"]).isdigit()) else None
            if (
                id_k is not None
                and id_j is not None
                and id_j > id_k
                and (reg_k.get("grau") or "") == (reg_j.get("grau") or "")
            ):
                contradix_id = True
                break
        if contradix_id or posteriores_menores >= 2:
            ignorados.add(idx_k)

    if not ignorados or len(ignorados) == len(regs):
        return

    for k_clr in (
        "ultima_data", "ultima_data_1g", "ultima_data_2g", "ultima_data_geral",
        "ultimo_id", "ultimo_id_1g", "ultimo_id_2g",
        "ultima_fls", "ultima_fls_1g", "ultima_fls_2g",
    ):
        processo[k_clr] = None
    processo["referencias_sistemas"] = {}
    for idx_r, reg_r in enumerate(regs):
        if idx_r not in ignorados:
            _aplicar_linha_ref_processo_word(processo, reg_r)


def _atualizar_referencias_processo_word(processo: dict, texto: str) -> None:
    texto = str(texto or "").strip()
    texto_upper = texto.upper()
    m_data = re.match(r"^(\d{2}/\d{2}/\d{4})", texto)
    if not m_data:
        return

    data_mov = m_data.group(1)
    m_id = re.search(r"(?:ID|mov)[\.\s:\(]*(\d+)", texto, re.IGNORECASE)
    m_fls = re.search(
        r"(?:fls?|folhas?)\.?\s*:?\s*(?:[\d\.]+\s*[-–aà]\s*(?!\d+[º°]))?(\d+(?:\.\d{3})*)(?![º°])",
        texto,
        re.IGNORECASE,
    )
    id_mov = m_id.group(1) if m_id else None
    fls_mov = m_fls.group(1).replace(".", "") if m_fls else None
    grau_ref = (
        "1"
        if "1º GRAU" in texto_upper or "1° GRAU" in texto_upper
        else "2"
        if "2º GRAU" in texto_upper or "2° GRAU" in texto_upper
        else ""
    )

    sistema_ref_match = re.search(
        r"(?:^|;)\s*(PJE|EPROC|PROJUDI|E[\s-]?SAJ)\s+(?:ID|FLS?\.?)",
        texto_upper,
    )
    sistema_ref = (
        sistema_ref_match.group(1).replace("-", "").replace(" ", "")
        if sistema_ref_match
        else ""
    )
    reg = {
        "data": data_mov,
        "id": id_mov,
        "fls": fls_mov,
        "grau": grau_ref,
        "sistema": sistema_ref,
    }
    processo.setdefault("_linhas_mov_word", []).append(reg)
    _aplicar_linha_ref_processo_word(processo, reg)


def extrair_processos_do_relatorio(caminho_docx: str, modulo: str = "RJ") -> list:
    if not os.path.exists(caminho_docx):
        return []

    doc = docx.Document(caminho_docx)
    paragrafos = doc.paragraphs
    natureza = "FALÊNCIA" if str(modulo or "").strip().upper() == "FL" else "RECUPERAÇÃO JUDICIAL"

    idx_inicio = -1
    for i, p in enumerate(paragrafos):
        if "PARECER PROCESSUAL" in p.text.strip().upper():
            idx_inicio = i
            break

    if idx_inicio == -1:
        return []

    processos_encontrados = []
    processo_atual = None
    ignorar_bloco_atual = False
    cabecalho_anterior_tachado = False
    ultimo_tipo_cabecalho = None
    dentro_secao_negocial = False

    for i in range(idx_inicio, len(paragrafos)):
        p = paragrafos[i]
        texto = p.text.strip()
        if not texto:
            continue

        texto_upper = texto.upper()
        texto_norm = normalizar_texto(texto_upper)
        esta_tachado = paragrafo_esta_tachado(p)

        if re.match(r"^(?:NEGOCIAL|NEGOCIA[ÇC][ÃA]O)\s*:", texto, re.IGNORECASE):
            dentro_secao_negocial = True
            continue

        m_data = re.match(r"^(\d{2}/\d{2}/\d{4})", texto)
        if m_data:
            if not ignorar_bloco_atual and processo_atual and not dentro_secao_negocial:
                _atualizar_referencias_processo_word(processo_atual, texto)
                processo_atual["ultimo_texto_mov"] = texto
                processo_atual["idx_paragrafo_insercao"] = i
                t_norm_mov = normalizar_texto(texto.upper())
                if "DESARQUIVAMENT" in t_norm_mov or "REATIVAC" in t_norm_mov:
                    processo_atual["possivel_encerramento"] = None
                else:
                    motivo_enc = _detectar_possiveis_encerramentos(texto)
                    if motivo_enc:
                        processo_atual["possivel_encerramento"] = {
                            "motivo": motivo_enc,
                            "data": m_data.group(1),
                            "trecho": texto,
                        }
                if (
                    not any(m in t_norm_mov for m in _MARCADORES_SEM_MOVIMENTACAO)
                    and re.search(r"\b(?:PJE\s+ID|ESAJ\s+(?:fls\.|ID|PDF)|EPROC\s+(?:ID|fls\.)|PROJUDI\s+(?:ID|fls\.))\b", texto, re.IGNORECASE)
                ):
                    processo_atual.setdefault("movimentos_robo_pertinentes", []).append(texto)
            continue

        tipo_detectado = None
        if "RECUPERACAOJUDICIAL" in texto_norm:
            tipo_detectado = "RECUPERAÇÃO JUDICIAL"
        elif any(t_fl in texto_norm for t_fl in ("CONVOLACAOEMFALENCIA", "ACAODEFALENCIA", "AUTOFALENCIA", "FALENCIA", "INSOLVENCIACIVIL")):
            tipo_detectado = "FALÊNCIA"
        elif "ACAOAUTONOMA" in texto_norm:
            tipo_detectado = "AÇÃO AUTÔNOMA"
        elif "RECURSO" in texto_upper or "AGRAVO DE INSTRUMENTO" in texto_upper:
            tipo_detectado = "RECURSO"

        match_proc = re.match(
            r"^[\W_]*PROCESSO\s*(?:N[º°o]?\.?|NUMERO)?\s*:?\s*([0-9\.\-\/\s]+)",
            texto,
            re.IGNORECASE,
        )
        if not match_proc and tipo_detectado in ("RECUPERAÇÃO JUDICIAL", "FALÊNCIA") and texto_norm.startswith((
            "RECUPERACAOJUDICIAL", "CONVOLACAOEMFALENCIA", "ACAODEFALENCIA",
            "FALENCIA", "AUTOFALENCIA", "INSOLVENCIACIVIL", "PARECERPROCESSUAL",
        )) and not any(
            ref_t in texto_norm for ref_t in ("ORIGEM", "ORIGINARIO", "PRINCIP", "SUSPENS", "EMRAZAO")
        ):
            match_proc = re.search(
                r"(?:PROCESSO\s*(?:N[º°o]?\.?|NUMERO)?\s*:?\s*|[-–]\s*)(\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4})\b",
                texto,
                re.IGNORECASE,
            )
        num_candidato = None
        if match_proc:
            raw_num = match_proc.group(1).strip()
            m_cnj = re.search(r"\b\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}\b", raw_num)
            m_stj = re.search(r"\b\d{4}/\d{7}-\d\b", raw_num)
            if m_cnj:
                num_candidato = m_cnj.group(0)
            elif m_stj:
                num_candidato = m_stj.group(0)

        if tipo_detectado and not num_candidato:
            cabecalho_anterior_tachado = esta_tachado
            ultimo_tipo_cabecalho = tipo_detectado
            if esta_tachado:
                if processo_atual:
                    _consolidar_referencias_processo_word(processo_atual)
                    processos_encontrados.append(processo_atual)
                    processo_atual = None
                ignorar_bloco_atual = True
            continue

        if num_candidato:
            if processo_atual and processo_atual.get("processo") == num_candidato and not processo_atual.get("_linhas_mov_word"):
                continue
            if processo_atual:
                _consolidar_referencias_processo_word(processo_atual)
                processos_encontrados.append(processo_atual)
                processo_atual = None

            if esta_tachado or cabecalho_anterior_tachado:
                logger.info(f"  [DOCX] Processo {num_candidato} esta TACHADO. Ignorando...")
                ignorar_bloco_atual = True
                cabecalho_anterior_tachado = False
                ultimo_tipo_cabecalho = None
                continue

            ignorar_bloco_atual = False
            cabecalho_anterior_tachado = False
            dentro_secao_negocial = False
            uf = identificar_uf_por_processo(num_candidato, texto)
            tipo_final_proc = tipo_detectado or ultimo_tipo_cabecalho or natureza
            ultimo_tipo_cabecalho = None
            processo_atual = {
                "processo": num_candidato,
                "tipo": tipo_final_proc,
                "natureza": natureza,
                "estado": uf,
                "ultimo_id": None,
                "ultimo_id_1g": None,
                "ultimo_id_2g": None,
                "ultima_fls": None,
                "ultima_fls_1g": None,
                "ultima_fls_2g": None,
                "ultima_data": None,
                "ultima_data_1g": None,
                "ultima_data_2g": None,
                "referencias_sistemas": {},
                "ultimo_texto_mov": None,
                "movimentos_robo_pertinentes": [],
                "idx_paragrafo_insercao": i,
            }
            continue

    if processo_atual:
        _consolidar_referencias_processo_word(processo_atual)
        processos_encontrados.append(processo_atual)

    return processos_encontrados


# =============================================================================
# EXTRATO RJ/FL — GERADO A PARTIR DO RELATORIO EXISTENTE
# =============================================================================
_MARCADORES_SEM_MOVIMENTACAO = (
    "SEMMANIFESTACOESPERTINENTES",
    "SEMMOVIMENTACOESPERTINENTES",
    "SEMMOVIENTACOESPERTINENTES",
    "SEMMANIFESTACAOPERTINENTE",
    "SEMMANIFESTACAO",
    "SEMMOVIMENTACAO",
    "SEMNOVASMOVIMENTACOES",
    "NAOHAMOVIMENTACAO",
    "SEMMOVIMENTACAOPERTINENTE",
    "SEMMOVIMENTACOESPERTINETES",
    "SEMMOVIMENTACOESPROCESSUAIS",
)


def _processo_tem_movimentacao(proc_info: dict) -> bool:
    """Indica se o processo do relatório registrou ao menos uma movimentação."""
    if not proc_info:
        return False
    flag_sem = str(proc_info.get("sem_mais_movimentacao") or "").strip().lower()
    if flag_sem in ("true", "1", "sim"):
        return False
    mov_texto = re.sub(r"\s+", " ", str(proc_info.get("ultimo_texto_mov") or "")).strip().upper()
    if mov_texto:
        mov_normalizado = normalizar_texto(mov_texto)
        if any(marker in mov_normalizado for marker in _MARCADORES_SEM_MOVIMENTACAO):
            return False
        return True
    return any(
        str(proc_info.get(campo) or "").strip()
        for campo in (
            "ultima_fls",
            "ultima_fls_1g",
            "ultima_fls_2g",
            "ultima_data",
            "ultima_data_1g",
            "ultima_data_2g",
            "ultima_data_geral",
        )
    )


def _movimento_resumo_processo(proc_info: dict) -> dict:
    """Extrai data/FLS/movimento e ID do processo conforme registrado no relatório."""
    mov_texto = re.sub(r"\s+", " ", str(proc_info.get("ultimo_texto_mov") or "")).strip()
    data_mov = ""
    m_mov = re.match(r"^(\d{2}/\d{2}/\d{4})", mov_texto)
    if m_mov:
        data_mov = m_mov.group(1)
    if not data_mov:
        data_mov = str(
            proc_info.get("ultima_data")
            or proc_info.get("ultima_data_1g")
            or proc_info.get("ultima_data_2g")
            or proc_info.get("ultima_data_geral")
            or ""
        ).strip()
    return {
        "movimento": mov_texto or data_mov or "-",
        "data": data_mov or "-",
        "fls": str(
            proc_info.get("ultima_fls")
            or proc_info.get("ultima_fls_1g")
            or proc_info.get("ultima_fls_2g")
            or ""
        ).strip()
        or "-",
        "id": str(
            proc_info.get("ultimo_id")
            or proc_info.get("ultimo_id_1g")
            or proc_info.get("ultimo_id_2g")
            or ""
        ).strip()
        or "-",
    }


def _detectar_possiveis_encerramentos(texto: str) -> str:
    """Identifica sinais fortes de encerramento definitivo (evitando arquivamento provisório/suspensão)."""
    norm = normalizar_texto(str(texto or "").upper())
    if not norm:
        return ""
    if any(
        ex in norm
        for ex in (
            "ARQUIVAMENTO PROVISORIO",
            "ARQUIVADO PROVISORIAMENTE",
            "SUSPENSO",
            "SUSPENSAO",
            "SOBRESTADO",
            "DESARQUIVAMENTO",
            "REATIVACAO",
        )
    ):
        return ""
    if any(k in norm for k in ("BAIXA DEFINITIVA", "BAIXADO DEFINITIVAMENTE", "PROCESSO BAIXADO", "BAIXA E ARQUIVAMENTO")):
        return "Baixa definitiva"
    if any(k in norm for k in ("ARQUIVAMENTO DEFINITIVO", "ARQUIVADO DEFINITIVAMENTE", "ARQUIVO DEFINITIVO")):
        return "Arquivamento definitivo"
    tem_transito = "TRANSITO EM JULGADO" in norm or "TRANSITADO EM JULGADO" in norm
    tem_extincao = any(k in norm for k in ("EXTINCAO DO PROCESSO", "EXTINCAO DO FEITO", "JULGO EXTINTO", "SENTENCA EXTINTIVA"))
    tem_baixa = any(k in norm for k in ("BAIXA", "ARQUIVAD", "FINDO"))
    if tem_transito and (tem_extincao or tem_baixa):
        return "Extinção/Baixa com trânsito em julgado"
    if tem_extincao and tem_baixa:
        return "Extinção com baixa/arquivamento"
    return ""


def _eh_acao_autonoma(proc_info: dict) -> bool:
    """Indica se o processo do relatório é uma Ação Autônoma (fora do escopo do extrato)."""
    tipo = normalizar_texto(str(proc_info.get("tipo") or ""))
    return "ACAOAUTONOMA" in tipo


def gerar_extrato_rj_e_fl(
    caminho_docx: str = None,
    modulos: list = None,
    clientes: list = None,
) -> str:
    """
    Gera o extrato (RJ e FL) com base no relatório existente.

    - Base: relatório (DOCX) informado ou o mais recente em 'relatorios_execucao'.
    - Inclui somente processos que registraram movimentação.
    - Cada processo traz a movimentação (data/FLS/movimento) e o ID correspondente.

    clientes: lista opcional de dicionários com os dados de clientes
        (cliente/empresa, endereco_pasta, arquivo_gerado, processos) para
        enriquecer o extrato com nome e endereço de pasta.
    """
    modulos_alvo = []
    for m in (modulos or ["RJ", "FL"]):
        mm = str(m or "").strip().upper()
        if mm and mm not in modulos_alvo:
            modulos_alvo.append(mm)

    linhas = []
    for mod in modulos_alvo:
        linhas.append("=" * 84)
        linhas.append(
            f"EXTRATO {mod} - PROCESSOS COM MOVIMENTACAO - {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"
        )
        linhas.append("=" * 84)

        if clientes:
            for cli in clientes:
                nome_cli = str(cli.get("cliente") or cli.get("empresa") or "").strip()
                endereco_pasta = str(cli.get("endereco_pasta") or "").strip()
                arquivo_gerado = str(cli.get("arquivo_gerado") or cli.get("arquivo") or "").strip()
                processos_cli = cli.get("processos") or []
                if not isinstance(processos_cli, list):
                    processos_cli = []
                movimentos = []
                for proc_info in processos_cli:
                    if not isinstance(proc_info, dict):
                        continue
                    if not _processo_tem_movimentacao(proc_info) or _eh_acao_autonoma(proc_info):
                        continue
                    movimentos.append((proc_info, _movimento_resumo_processo(proc_info)))
                if not movimentos:
                    continue
                linhas.append(
                    f"CLIENTE: {nome_cli} | PASTA: {endereco_pasta or '-'} | ARQUIVO: {arquivo_gerado or '-'}"
                )
                for proc_info, mov in movimentos:
                    linhas.append(
                        f"  Processo: {proc_info.get('processo') or '-'} | Tipo: {proc_info.get('tipo') or '-'} | "
                        f"UF: {proc_info.get('estado') or '-'} | Movimento: {mov.get('movimento') or '-'} | "
                        f"Data: {mov.get('data') or '-'} | FLS: {mov.get('fls') or '-'} | ID: {mov.get('id') or '-'}"
                    )
                linhas.append("")
            continue

        pasta_base = obter_pasta_relatorios_execucao(modulo=mod)
        caminho = caminho_docx or localizar_ultimo_relatorio(pasta_base, preferir_hoje=True)
        if not caminho:
            linhas.append(f"  Nenhum relatorio encontrado para o modulo {mod} em: {pasta_base}")
            continue
        processos = extrair_processos_do_relatorio(caminho, modulo=mod)
        com_mov = [p for p in processos if _processo_tem_movimentacao(p) and not _eh_acao_autonoma(p)]
        linhas.append(f"  Processos com movimentacao encontrados: {len(com_mov)} de {len(processos)}")
        for proc_info in com_mov:
            mov = _movimento_resumo_processo(proc_info)
            linhas.append(
                f"  Processo: {proc_info.get('processo') or '-'} | Tipo: {proc_info.get('tipo') or '-'} | "
                f"UF: {proc_info.get('estado') or '-'} | Movimento: {mov.get('movimento') or '-'} | "
                f"Data: {mov.get('data') or '-'} | FLS: {mov.get('fls') or '-'} | ID: {mov.get('id') or '-'}"
            )
        linhas.append("")

    return "\n".join(linhas)


def _montar_clientes_para_extrato(modulo: str, log_cb=None) -> list:
    """Monta nome, pasta e processos de cada cliente do Diário para o extrato."""
    def _log(msg: str):
        logger.info(msg)
        if log_cb:
            try:
                log_cb(msg)
            except Exception:
                pass

    clientes_extrato = []
    vistos = set()
    try:
        caminho_diario = _resolver_caminho_diario_modulo(modulo)
        abas = listar_abas_diario(modulo=modulo)
    except Exception as e:
        _log(f"[EXTRATO] Não foi possível abrir o Diário {modulo}: {e}")
        return clientes_extrato

    for aba in abas:
        try:
            clientes = obter_clientes_do_diario(caminho_diario, aba_forcada=aba)
        except Exception as e:
            _log(f"[EXTRATO] Falha ao ler a aba '{aba}' ({modulo}): {e}")
            continue

        for cli in clientes:
            empresa = str(cli.get("empresa") or "").strip()
            cnpj = str(cli.get("cnpj") or "").strip()
            chave = (empresa.upper(), re.sub(r"\D", "", cnpj))
            if chave in vistos:
                continue
            vistos.add(chave)

            try:
                pasta = localizar_pasta_relatorio_juridico(empresa, cnpj, modulo=modulo)
            except Exception as e:
                _log(f"[EXTRATO] Falha ao localizar pasta de {empresa}: {e}")
                continue
            if not pasta or not os.path.exists(pasta):
                _log(f"[EXTRATO] Pasta não encontrada para {empresa}.")
                continue

            relatorio = localizar_ultimo_relatorio(pasta, preferir_hoje=True)
            if not relatorio or not os.path.exists(relatorio):
                _log(f"[EXTRATO] Relatório não encontrado para {empresa}.")
                continue

            try:
                processos = extrair_processos_do_relatorio(relatorio, modulo=modulo)
            except Exception as e:
                _log(f"[EXTRATO] Falha ao extrair processos de {empresa}: {e}")
                continue
            if not processos:
                continue

            clientes_extrato.append({
                "cliente": empresa,
                "endereco_pasta": pasta,
                "arquivo_gerado": os.path.basename(relatorio),
                "processos": processos,
            })

    return clientes_extrato


def gerar_extrato_rj_e_fl_do_diario(
    modulos=None, log_cb=None, salvar=True, ambiente_teste=None
) -> dict:
    """
    Gera o extrato RJ/FL a partir do Diário, trazendo nome, endereço de pasta
    e as movimentações de cada processo. Ações autônomas ficam fora do extrato.
    """
    modulos_alvo = []
    for m in (modulos or ["RJ", "FL"]):
        mm = str(m or "").strip().upper()
        if mm and mm not in modulos_alvo:
            modulos_alvo.append(mm)

    blocos = []
    for modulo in modulos_alvo:
        clientes_modulo = _montar_clientes_para_extrato(modulo, log_cb=log_cb)
        if not clientes_modulo:
            blocos.append(
                f"{'=' * 84}\n"
                f"EXTRATO {modulo} - Nenhum cliente com processo/movimentação encontrado.\n"
            )
            continue
        blocos.append(gerar_extrato_rj_e_fl(modulos=[modulo], clientes=clientes_modulo))

    texto = "\n".join(blocos)
    caminho_saida = ""
    if salvar:
        modo_teste = AMBIENTE_TESTE if ambiente_teste is None else bool(ambiente_teste)
        pasta_rel = obter_pasta_relatorios_execucao(
            modulo=modulos_alvo[0] if modulos_alvo else "RJ",
            ambiente_teste=modo_teste,
        )
        prefixo = "TESTE - " if modo_teste else ""
        nome = (
            f"{prefixo}extrato_rj_fl_"
            f"{datetime.now().strftime('%Y.%m.%d_%H.%M.%S')}.txt"
        )
        caminho_saida = os.path.join(pasta_rel, nome)
        with open(caminho_saida, "w", encoding="utf-8") as arquivo:
            arquivo.write(texto)

    return {
        "texto": texto,
        "caminho": caminho_saida,
        "modulos": modulos_alvo,
    }


def gerar_extrato_rj_fl_da_execucao(
    modulos=None, log_cb=None, salvar=True, ambiente_teste=None
) -> dict:
    """
    Gera o extrato RJ/FL a partir dos relatórios de execução DE HOJE.
    
    - Lê os arquivos relatorio_RJ_YYYY.MM.DD_*.txt e relatorio_FL_YYYY.MM.DD_*.txt de hoje
    - Extrai clientes, processos, pastas e erros desses relatórios
    - Para cada cliente, localiza o Word na rede e extrai as movimentações
    - Inclui: qtde movimentações pertinentes, quais clientes, quais movimentações, 
      quais erros, quais erros por tribunal/estado
    - Ignora "sem movimentações pertinentes" do Word
    """
    modulos_alvo = []
    for m in (modulos or ["RJ", "FL"]):
        mm = str(m or "").strip().upper()
        if mm and mm not in modulos_alvo:
            modulos_alvo.append(mm)

    hoje = datetime.now().strftime("%Y.%m.%d")
    hoje_br = datetime.now().strftime("%d/%m/%Y")
    pasta_execucao = obter_pasta_relatorios_execucao(modulo="RJ", ambiente_teste=ambiente_teste)
    
    def _log(msg: str):
        logger.info(msg)
        if log_cb:
            try:
                log_cb(msg)
            except Exception:
                pass

    todos_clientes = []
    todos_erros = []
    resumo_erros_por_tribunal = {}

    for modulo in modulos_alvo:
        _log(f"[EXTRATO EXECUÇÃO] Processando módulo {modulo}...")

        arquivos_modulo = [
            f for f in os.listdir(pasta_execucao)
            if f.startswith(f"relatorio_{modulo}_{hoje}_") and f.endswith(".txt")
        ]
        arquivos_modulo.sort(reverse=True)

        if not arquivos_modulo:
            _log(f"[EXTRATO EXECUÇÃO] Nenhum relatório de execução de hoje encontrado para {modulo}")
            continue

        for arq_rel in arquivos_modulo:
            caminho_rel = os.path.join(pasta_execucao, arq_rel)
            _log(f"[EXTRATO EXECUÇÃO] Lendo: {arq_rel}")
            
            clientes_arq, erros_arq, resumo_erros = _parsear_relatorio_execucao(caminho_rel, modulo)
            todos_clientes.extend(clientes_arq)
            todos_erros.extend(erros_arq)
            
            for chave, qtd in resumo_erros.items():
                resumo_erros_por_tribunal[chave] = resumo_erros_por_tribunal.get(chave, 0) + qtd

    if not todos_clientes:
        texto = f"{'=' * 84}\nEXTRATO RJ/FL DA EXECUÇÃO - {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n{'=' * 84}\n\nNenhum cliente encontrado nos relatórios de execução de hoje."
        return _salvar_extrato(texto, salvar, ambiente_teste, modulos_alvo)

    clientes_unicos = {}
    for cli in todos_clientes:
        chave = (cli["empresa"].upper(), cli.get("pasta", "").upper())
        if chave not in clientes_unicos:
            clientes_unicos[chave] = cli
        else:
            clientes_unicos[chave]["processos"].extend(cli["processos"])

    _log(f"[EXTRATO EXECUÇÃO] {len(clientes_unicos)} cliente(s) único(s) encontrado(s).")

    for cli in clientes_unicos.values():
        pasta = cli.get("pasta", "")
        if not pasta or not os.path.exists(pasta):
            _log(f"[EXTRATO EXECUÇÃO] Pasta não encontrada: {pasta}")
            cli["movimentacoes"] = []
            continue

        relatorio_word = localizar_ultimo_relatorio(pasta, preferir_hoje=True)
        if not relatorio_word:
            _log(f"[EXTRATO EXECUÇÃO] Word não encontrado em: {pasta}")
            cli["movimentacoes"] = []
            continue

        try:
            processos_word = extrair_processos_do_relatorio(relatorio_word, modulo=cli.get("modulo", "RJ"))
            cli["movimentacoes"] = _filtrar_movimentacoes_pertinentes(
                processos_word, cli["processos"], data_alvo=hoje_br
            )
            cli["movimentacoes_nao_pertinentes"] = _filtrar_movimentacoes_nao_pertinentes(
                processos_word, cli["processos"], data_alvo=hoje_br
            )
            cli["possiveis_encerramentos"] = _filtrar_possiveis_encerramentos(
                processos_word, cli["processos"]
            )
        except Exception as e:
            _log(f"[EXTRATO EXECUÇÃO] Erro ao extrair Word de {cli['empresa']}: {e}")
            cli["movimentacoes"] = []
            cli["movimentacoes_nao_pertinentes"] = []
            cli["possiveis_encerramentos"] = []

    texto = _montar_texto_extrato_execucao(
        clientes=list(clientes_unicos.values()),
        erros=todos_erros,
        resumo_erros_por_tribunal=resumo_erros_por_tribunal,
        data_hoje=hoje
    )

    return _salvar_extrato(texto, salvar, ambiente_teste, modulos_alvo)


def _parsear_relatorio_execucao(caminho_relatorio: str, modulo: str) -> tuple:
    """Parseia o relatório de execução e retorna (clientes, erros_detalhados, resumo_erros_por_tribunal)."""
    with open(caminho_relatorio, "r", encoding="utf-8") as f:
        conteudo = f.read()

    clientes = []
    erros_detalhados = []
    resumo_erros = {}

    linhas = conteudo.split("\n")
    secao = None
    cliente_atual = None

    for linha in linhas:
        linha_strip = linha.strip()

        if "CLIENTES COM ALTERACOES PERTINENTES" in linha_strip:
            secao = "clientes_pertinentes"
            continue
        elif "TODOS OS CLIENTES ANALISADOS" in linha_strip:
            secao = "todos_clientes"
            continue
        elif "ERROS / OCORRENCIAS POR SISTEMA E ESTADO" in linha_strip:
            secao = "erros_resumo"
            continue
        elif "DETALHAMENTO DE ERROS" in linha_strip:
            secao = "erros_detalhes"
            continue
        elif "---" in linha_strip and secao:
            continue

        if secao in ("clientes_pertinentes", "todos_clientes") and linha_strip:
            if linha_strip[0].isdigit() and ". " in linha_strip[:5]:
                partes = linha_strip.split(" | ")
                if len(partes) >= 3:
                    nome_status = partes[0].split(". ", 1)[1] if ". " in partes[0] else partes[0]
                    status = ""
                    if "Status: " in nome_status:
                        nome_status, status = nome_status.split("Status: ", 1)
                        status = status.split(" | ")[0]
                    
                    processos_str = ""
                    for p in partes:
                        if p.startswith("Processos: "):
                            processos_str = p.replace("Processos: ", "")
                    
                    empresa = nome_status.strip()
                    processos = [p.strip() for p in processos_str.split(",") if p.strip()]
                    
                    cliente_atual = {
                        "empresa": empresa,
                        "modulo": modulo,
                        "pasta": "",
                        "status": status,
                        "processos": processos,
                    }
                    clientes.append(cliente_atual)
                    cliente_atual_idx = len(clientes) - 1
                    continue
            
            if clientes and re.match(r"^Pasta\s*:", linha_strip, re.IGNORECASE):
                clientes[-1]["pasta"] = linha_strip.split(":", 1)[1].strip()

        elif secao == "erros_resumo" and linha_strip and ":" in linha_strip:
            partes = linha_strip.split(": ")
            if len(partes) == 2:
                tribunal = partes[0].strip()
                qtd_str = partes[1].replace("erro(s)", "").strip()
                try:
                    qtd = int(qtd_str)
                    resumo_erros[tribunal] = qtd
                except:
                    pass

        elif secao == "erros_detalhes" and re.match(r"^\s*\d+\.\s*\[", linha_strip):
            erro_info = _parsear_erro_detalhado(linha_strip, linhas, linhas.index(linha))
            if erro_info:
                erros_detalhados.append(erro_info)

    return clientes, erros_detalhados, resumo_erros


def _parsear_erro_detalhado(linha_erro: str, todas_linhas: list, idx_inicio: int) -> dict:
    """Parseia um bloco de erro detalhado."""
    erro = {}
    linha_atual = linha_erro
    
    m = re.search(r"\d+\.\s*\[(.*?)\]\s*Cliente:\s*(.*?)\s*\|\s*Processo:\s*(.*)", linha_atual)
    if m:
        erro["tribunal_grau"] = m.group(1).strip()
        erro["cliente"] = m.group(2).strip()
        erro["processo"] = m.group(3).strip()
    
    for i in range(idx_inicio + 1, min(idx_inicio + 10, len(todas_linhas))):
        l = todas_linhas[i].strip()
        if l.startswith("Fluxo:"):
            erro["fluxo"] = l.replace("Fluxo:", "").strip()
        elif l.startswith("Motivo:"):
            erro["motivo"] = l.replace("Motivo:", "").strip()
        elif l.startswith("Evid") and "TXT" in l:
            erro["arquivo_txt"] = l.split(":", 1)[1].strip()
        elif l.startswith("Evid") and "PRINT" in l:
            erro["arquivo_print"] = l.split(":", 1)[1].strip()
        elif l.startswith("Acao Operador:"):
            erro["acao_operador"] = l.replace("Acao Operador:", "").strip()
        elif re.match(r"^\s*\d+\.\s*\[", l) or l.startswith("==="):
            break
    
    if "tribunal_grau" in erro:
        partes_tg = erro["tribunal_grau"].split("/")
        if len(partes_tg) == 2:
            erro["tipo"] = partes_tg[0].strip()
    
    return erro if erro else None


def _filtrar_movimentacoes_pertinentes(processos_word: list, processos_execucao: list, data_alvo: str = None) -> list:
    """Filtra apenas processos do Word que têm movimentação pertinente inserida na data alvo (não 'sem movimentações')."""
    processos_exec_set = set(extrair_apenas_digitos(p) for p in processos_execucao)
    movimentacoes = []
    
    for proc in processos_word:
        num_proc = proc.get("processo", "")
        digitos = extrair_apenas_digitos(num_proc)
        
        if digitos not in processos_exec_set:
            continue
        
        if proc.get("sem_mais_movimentacao"):
            continue

        datas_proc = {
            str(proc.get(c) or "").strip()
            for c in ("ultima_data", "ultima_data_1g", "ultima_data_2g")
        }
        ultimo_txt = str(proc.get("ultimo_texto_mov") or "").strip()
        m_ult_dt = re.match(r"^(\d{2}/\d{2}/\d{4})", ultimo_txt)
        if m_ult_dt:
            datas_proc.add(m_ult_dt.group(1))

        movs_robo = list(proc.get("movimentos_robo_pertinentes") or [])
        if movs_robo:
            if data_alvo and data_alvo not in datas_proc:
                continue
            for linha_robo in movs_robo:
                m_dt_l = re.match(r"^(\d{2}/\d{2}/\d{4})", linha_robo)
                dt_l = m_dt_l.group(1) if m_dt_l else (data_alvo or "-")
                m_fls_l = re.search(r"\bfls?\.\s*([\d\-]+)", linha_robo, re.IGNORECASE)
                m_id_l = re.search(r"\bID[\s\.\(]*(\d+)", linha_robo, re.IGNORECASE)
                movimentacoes.append({
                    "processo": num_proc,
                    "tipo": proc.get("tipo"),
                    "uf": proc.get("estado"),
                    "movimento": linha_robo,
                    "data": dt_l,
                    "fls": m_fls_l.group(1) if m_fls_l else "-",
                    "id": m_id_l.group(1) if m_id_l else "-",
                })
            continue
        
        mov_texto = ultimo_txt.upper()
        mov_norm = normalizar_texto(mov_texto)
        if any(m in mov_norm for m in _MARCADORES_SEM_MOVIMENTACAO):
            continue

        mov = _movimento_resumo_processo(proc)
        mov_resumo_norm = normalizar_texto(str(mov.get("movimento") or "").upper())
        if any(m in mov_resumo_norm for m in _MARCADORES_SEM_MOVIMENTACAO):
            continue
        if data_alvo:
            data_mov = str(mov.get("data") or "").strip()
            m_data_txt = re.match(r"^(\d{2}/\d{2}/\d{4})", mov_texto)
            data_linha = m_data_txt.group(1) if m_data_txt else ""
            eh_linha_robo = bool(
                re.search(r"\b(?:PJE\s+ID|ESAJ|EPROC|PROJUDI)\b|\b(?:ID\.|fls\.|\[Fl\.)", mov_texto, re.IGNORECASE)
            )
            if not (data_alvo in (data_mov, data_linha) or (eh_linha_robo and data_alvo in datas_proc)):
                continue
        
        tem_dados = any(
            str(proc.get(c) or "").strip()
            for c in ("ultima_fls", "ultima_fls_1g", "ultima_fls_2g", "ultima_data", "ultima_data_1g", "ultima_data_2g", "ultimo_id", "ultimo_id_1g", "ultimo_id_2g")
        )
        
        if tem_dados or mov_texto:
            movimentacoes.append({
                "processo": num_proc,
                "tipo": proc.get("tipo"),
                "uf": proc.get("estado"),
                "movimento": mov["movimento"],
                "data": mov["data"],
                "fls": mov["fls"],
                "id": mov["id"],
            })
    
    return movimentacoes


def _filtrar_movimentacoes_nao_pertinentes(processos_word: list, processos_execucao: list, data_alvo: str = None) -> list:
    """Filtra processos do Word que tiveram nova movimentação na data alvo, porém marcada como não pertinente."""
    processos_exec_set = set(extrair_apenas_digitos(p) for p in processos_execucao)
    nao_pertinentes = []

    for proc in processos_word:
        num_proc = proc.get("processo", "")
        digitos = extrair_apenas_digitos(num_proc)
        if digitos not in processos_exec_set:
            continue

        mov_texto = str(proc.get("ultimo_texto_mov") or "").strip().upper()
        mov_norm = normalizar_texto(mov_texto)
        mov = _movimento_resumo_processo(proc)
        mov_resumo_norm = normalizar_texto(str(mov.get("movimento") or "").upper())
        eh_nao_pertinente = (
            bool(proc.get("sem_mais_movimentacao"))
            or any(m in mov_norm for m in _MARCADORES_SEM_MOVIMENTACAO)
            or any(m in mov_resumo_norm for m in _MARCADORES_SEM_MOVIMENTACAO)
        )
        if not eh_nao_pertinente:
            continue

        if data_alvo:
            data_mov = str(mov.get("data") or "").strip()
            m_data_txt = re.match(r"^(\d{2}/\d{2}/\d{4})", mov_texto)
            data_linha = m_data_txt.group(1) if m_data_txt else ""
            datas_proc = {
                str(proc.get(c) or "").strip()
                for c in ("ultima_data", "ultima_data_1g", "ultima_data_2g")
            }
            eh_linha_robo = bool(
                re.search(r"\b(?:PJE\s+ID|ESAJ|EPROC|PROJUDI)\b|\b(?:ID\.|fls\.|\[Fl\.)", mov_texto, re.IGNORECASE)
            )
            if not (data_alvo in (data_mov, data_linha) or (eh_linha_robo and data_alvo in datas_proc)):
                continue

        nao_pertinentes.append({
            "processo": num_proc,
            "tipo": proc.get("tipo"),
            "uf": proc.get("estado"),
            "movimento": mov["movimento"],
            "data": mov["data"],
            "fls": mov["fls"],
            "id": mov["id"],
        })

    return nao_pertinentes


def _filtrar_possiveis_encerramentos(processos_word: list, processos_execucao: list) -> list:
    """Coleta processos do Word que apresentam sinal forte de encerramento definitivo."""
    processos_exec_set = set(extrair_apenas_digitos(p) for p in processos_execucao)
    encerramentos = []
    for proc in processos_word:
        num_proc = proc.get("processo", "")
        if extrair_apenas_digitos(num_proc) not in processos_exec_set:
            continue
        enc = proc.get("possivel_encerramento")
        if enc:
            encerramentos.append({
                "processo": num_proc,
                "uf": proc.get("estado") or "-",
                "motivo": enc.get("motivo") or "Possível encerramento",
                "data": enc.get("data") or "-",
                "trecho": enc.get("trecho") or "",
            })
    return encerramentos


def _montar_texto_extrato_execucao(clientes: list, erros: list, resumo_erros_por_tribunal: dict, data_hoje: str) -> str:
    """Monta o texto final do extrato."""
    linhas = []
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    
    linhas.append("=" * 100)
    linhas.append(f"EXTRATO RJ/FL - CONSOLIDADO DA EXECUÇÃO DE {data_hoje} - {agora}")
    linhas.append("=" * 100)
    linhas.append("")

    total_mov = sum(len(c.get("movimentacoes", [])) for c in clientes)
    clientes_com_mov = sum(1 for c in clientes if c.get("movimentacoes"))
    clientes_nao_pert = sum(1 for c in clientes if c.get("movimentacoes_nao_pertinentes"))
    total_encerramentos = sum(len(c.get("possiveis_encerramentos", [])) for c in clientes)
    erros_leitura_inc = [
        e for e in (erros or [])
        if any(
            termo in str(e.get("motivo") or "").lower()
            for termo in ("leitura incompleta", "segredo de justiça", "segredo de justica", "tratamento manual")
        )
    ]
    
    linhas.append(f"RESUMO GERAL:")
    linhas.append(f"  Total de clientes processados: {len(clientes)}")
    linhas.append(f"  Clientes com movimentações pertinentes: {clientes_com_mov}")
    linhas.append(f"  Clientes com movimentações NÃO pertinentes: {clientes_nao_pert}")
    linhas.append(f"  Total de movimentações pertinentes: {total_mov}")
    linhas.append(f"  Possíveis processos encerrados (validação): {total_encerramentos}")
    linhas.append(f"  Tratamento manual (leitura incompleta / segredo): {len(erros_leitura_inc)}")
    linhas.append(f"  Total de erros registrados: {len(erros)}")
    linhas.append("")

    linhas.append("=" * 100)
    linhas.append("MOVIMENTAÇÕES PERTINENTES POR CLIENTE")
    linhas.append("=" * 100)
    linhas.append("")

    for cli in clientes:
        empresa = cli["empresa"]
        pasta = cli.get("pasta", "-")
        movs = cli.get("movimentacoes", [])
        
        if not movs:
            continue
        
        linhas.append(f"CLIENTE: {empresa}")
        linhas.append(f"  PASTA: {pasta}")
        linhas.append(f"  STATUS: {cli.get('status', '-')}")
        linhas.append(f"  QTD MOVIMENTAÇÕES: {len(movs)}")
        linhas.append("")
        
        for mov in movs:
            linhas.append(f"  Processo: {mov['processo']}")
            linhas.append(f"    Tipo: {mov['tipo'] or '-'} | UF: {mov['uf'] or '-'}")
            linhas.append(f"    Movimento: {mov['movimento']}")
            linhas.append(f"    Data: {mov['data']} | FLS: {mov['fls']} | ID: {mov['id']}")
            linhas.append("")
        
        linhas.append("-" * 100)
        linhas.append("")

    if clientes_nao_pert > 0:
        linhas.append("=" * 100)
        linhas.append("CLIENTES COM NOVAS MOVIMENTAÇÕES NÃO PERTINENTES")
        linhas.append("=" * 100)
        linhas.append("")
        for cli in clientes:
            movs_np = cli.get("movimentacoes_nao_pertinentes", [])
            if not movs_np:
                continue
            linhas.append(f"CLIENTE: {cli['empresa']}")
            linhas.append(f"  PASTA: {cli.get('pasta', '-')}")
            for mov in movs_np:
                linhas.append(f"  Processo: {mov['processo']} | UF: {mov['uf'] or '-'} | {mov['movimento']}")
            linhas.append("-" * 100)
            linhas.append("")

    if total_encerramentos > 0:
        linhas.append("=" * 100)
        linhas.append("POSSÍVEIS PROCESSOS ENCERRADOS (VALIDAÇÃO)")
        linhas.append("=" * 100)
        linhas.append("")
        for cli in clientes:
            encs = cli.get("possiveis_encerramentos", [])
            if not encs:
                continue
            linhas.append(f"CLIENTE: {cli['empresa']}")
            linhas.append(f"  PASTA: {cli.get('pasta', '-')}")
            for enc in encs:
                linhas.append(
                    f"  Processo: {enc['processo']} | UF: {enc['uf']} | "
                    f"Sinal: {enc['motivo']} ({enc['data']}) | {enc['trecho']}"
                )
            linhas.append("-" * 100)
            linhas.append("")

    if erros_leitura_inc:
        linhas.append("=" * 100)
        linhas.append("LEITURA INCOMPLETA - TRATAMENTO MANUAL")
        linhas.append("=" * 100)
        linhas.append("")
        for erro in erros_leitura_inc:
            linhas.append(f"[{erro.get('tribunal_grau', '-')}] Cliente: {erro.get('cliente', '-')} | Processo: {erro.get('processo', '-')}")
            linhas.append(f"  Motivo: {erro.get('motivo', '-')}")
            if erro.get("arquivo_txt"):
                linhas.append(f"  Evidência: {erro['arquivo_txt']}")
            linhas.append("")

    if erros:
        linhas.append("=" * 100)
        linhas.append("ERROS OCORRIDOS - DETALHAMENTO")
        linhas.append("=" * 100)
        linhas.append("")
        
        for erro in erros:
            linhas.append(f"[{erro.get('tipo', '-')}] {erro.get('tribunal_grau', '-')}")
            linhas.append(f"  Cliente: {erro.get('cliente', '-')} | Processo: {erro.get('processo', '-')}")
            linhas.append(f"  Motivo: {erro.get('motivo', '-')}")
            if erro.get("arquivo_txt"):
                linhas.append(f"  Evidência: {erro['arquivo_txt']}")
            linhas.append("")

    if resumo_erros_por_tribunal:
        linhas.append("=" * 100)
        linhas.append("RESUMO DE ERROS POR TRIBUNAL / UF / GRAU")
        linhas.append("=" * 100)
        linhas.append("")
        
        for tribunal, qtd in sorted(resumo_erros_por_tribunal.items(), key=lambda x: -x[1]):
            linhas.append(f"  {tribunal}: {qtd} erro(s)")
        
        linhas.append("")

    linhas.append("=" * 100)
    linhas.append(f"FIM DO EXTRATO - Gerado em {agora}")
    linhas.append("=" * 100)
    
    return "\n".join(linhas)


def _salvar_extrato(texto: str, salvar: bool, ambiente_teste: bool, modulos: list) -> dict:
    """Salva o extrato em arquivo se solicitado."""
    caminho_saida = ""
    if salvar:
        modo_teste = AMBIENTE_TESTE if ambiente_teste is None else bool(ambiente_teste)
        pasta_rel = obter_pasta_relatorios_execucao(
            modulo=modulos[0] if modulos else "RJ",
            ambiente_teste=modo_teste,
        )
        prefixo = "TESTE - " if modo_teste else ""
        nome = f"{prefixo}extrato_rj_fl_execucao_{datetime.now().strftime('%Y.%m.%d_%H.%M.%S')}.txt"
        caminho_saida = os.path.join(pasta_rel, nome)
        with open(caminho_saida, "w", encoding="utf-8") as arquivo:
            arquivo.write(texto)
    
    return {
        "texto": texto,
        "caminho": caminho_saida,
        "modulos": modulos,
    }


# =============================================================================
# EXTRAÇÃO DE PROCESSOS POR ESTADO / TRIBUNAL / GRAU
# =============================================================================
def extrair_processos_por_tribunal_grau(
    modulo: str = "RJ",
    aba_diario: str = None,
    filtro_uf: str = None,
    filtro_sistema: str = None,
    log_cb=None,
) -> dict:
    """
    Extrai todos os processos do Diário e os agrupa por Estado/Tribunal/Grau.
    
    Retorna um dict com:
      - dados: lista de dicts com estado, sistema, grau, processo, cliente
      - caminho_relatorio: caminho do arquivo TXT gerado
    """
    from automacao import (
        obter_clientes_do_diario,
        listar_abas_diario,
        localizar_pasta_relatorio_juridico,
        extrair_processos_do_relatorio,
        identificar_uf_por_processo,
        MAPA_SISTEMA_POR_UF,
        AMBIENTE_TESTE,
    )

    def _log(msg: str):
        logger.info(msg)
        if log_cb:
            try:
                log_cb(msg)
            except Exception:
                pass

    try:
        # 1. Obter clientes de TODAS as abas (todos os dias) do Diário
        abas = listar_abas_diario(modulo=modulo)
        clientes = []
        for aba in abas:
            try:
                clientes_aba = obter_clientes_do_diario(aba_forcada=aba)
                clientes.extend(clientes_aba)
            except Exception as e:
                _log(f"  [AVISO] Falha ao ler aba '{aba}': {e}")
                continue

        if not clientes:
            _log("[EXTRAÇÃO] Nenhum cliente encontrado no Diário (nenhuma aba).")
            return {"dados": [], "caminho_relatorio": ""}

        _log(f"[EXTRAÇÃO] {len(clientes)} cliente(s) encontrado(s) em {len(abas)} aba(s) do Diário.")

        resultados = []
        processos_vistos = set()  # Para evitar duplicatas

        for idx, cliente in enumerate(clientes, 1):
            empresa = cliente.get("empresa", "")
            cnpj = cliente.get("cnpj", "")

            _log(f"[EXTRAÇÃO {idx}/{len(clientes)}] Processando: {empresa} (CNPJ: {cnpj})")

            # 2. Localizar pasta do relatório Word
            try:
                caminho_rel = localizar_pasta_relatorio_juridico(empresa, cnpj, modulo=modulo)
            except Exception as e:
                _log(f"  [AVISO] Falha ao localizar pasta: {e}")
                continue

            if not caminho_rel or not os.path.exists(caminho_rel):
                _log(f"  [AVISO] Pasta não encontrada para {empresa}.")
                continue

            # 3. Obter e duplicar o último relatório Word
            try:
                arq_novo, _ = obter_e_duplicar_ultimo_relatorio(caminho_rel)
            except Exception as e:
                _log(f"  [AVISO] Falha ao duplicar relatório: {e}")
                continue

            if not arq_novo or not os.path.exists(arq_novo):
                _log(f"  [AVISO] Arquivo Word não encontrado para {empresa}.")
                continue

            # 4. Extrair processos do Word
            try:
                processos = extrair_processos_do_relatorio(arq_novo, modulo=modulo)
            except Exception as e:
                _log(f"  [AVISO] Falha ao extrair processos: {e}")
                continue

            if not processos:
                _log(f"  [INFO] Nenhum processo encontrado para {empresa}.")
                continue

            # 5. Para cada processo, identificar estado, sistema e grau
            for proc in processos:
                num_proc = proc.get("processo", "")
                if not num_proc:
                    continue

                digitos = extrair_apenas_digitos(num_proc)
                if not digitos or len(digitos) < 10:
                    continue

                # Evitar duplicatas
                chave_proc = f"{digitos}|{empresa}"
                if chave_proc in processos_vistos:
                    continue
                processos_vistos.add(chave_proc)

                # Identificar UF via CNJ
                uf = proc.get("estado") or identificar_uf_por_processo(num_proc, "")
                if not uf or uf == "N/I":
                    uf = "N/I"

                # Identificar sistema (tribunal) baseado na UF
                sistema = MAPA_SISTEMA_POR_UF.get(uf, "PJE").upper()

                # Aplicar filtros
                if filtro_uf and filtro_uf != "TODOS" and uf != filtro_uf:
                    continue
                if filtro_sistema and filtro_sistema != "TODOS" and sistema != filtro_sistema:
                    continue

                # Determinar grau (1º ou 2º) - se não houver informação específica, listar ambos
                # Como o Word não separa claramente por grau, listamos como "1º e 2º"
                grau = "1º e 2º"

                resultados.append({
                    "estado": uf,
                    "sistema": sistema,
                    "grau": grau,
                    "processo": num_proc,
                    "cliente": empresa,
                })

        _log(f"[EXTRAÇÃO] Total de {len(resultados)} processo(s) único(s) encontrado(s).")

        # 6. Gerar relatório TXT
        agora = datetime.now()
        prefixo = "TESTE - " if AMBIENTE_TESTE else ""
        nome_arquivo = f"{prefixo}extracao_processos_por_tribunal_grau_{agora.strftime('%Y.%m.%d_%H.%M.%S')}.txt"
        
        pasta_rel = "relatorios_execucao (TESTE)" if AMBIENTE_TESTE else "relatorios_execucao"
        pasta_rel = os.path.join(os.path.dirname(os.path.abspath(__file__)), pasta_rel)
        os.makedirs(pasta_rel, exist_ok=True)
        caminho_relatorio = os.path.join(pasta_rel, nome_arquivo)

        # Agrupar para exibição
        agrupado = {}
        for r in resultados:
            chave = (r["estado"], r["sistema"], r["grau"])
            if chave not in agrupado:
                agrupado[chave] = []
            agrupado[chave].append(r)

        linhas = []
        linhas.append("=" * 100)
        linhas.append("RELATÓRIO DE EXTRAÇÃO DE PROCESSOS POR ESTADO / TRIBUNAL / GRAU")
        linhas.append("=" * 100)
        linhas.append("")
        linhas.append(f"Data/Hora: {agora.strftime('%d/%m/%Y %H:%M:%S')}")
        linhas.append(f"Módulo: {modulo}")
        linhas.append(f"Total de processos: {len(resultados)}")
        linhas.append("")
        linhas.append("RESUMO POR ESTADO / TRIBUNAL / GRAU:")
        linhas.append("-" * 100)

        for chave in sorted(agrupado.keys()):
            estado, sistema, grau = chave
            procs = agrupado[chave]
            linhas.append(f"\n[{estado}] [{sistema}] [{grau}] - {len(procs)} processo(s):")
            for p in procs:
                linhas.append(f"  {p['processo']} | {p['cliente']}")

        linhas.append("")
        linhas.append("=" * 100)
        linhas.append("DETALHE COMPLETO:")
        linhas.append("-" * 100)

        for r in resultados:
            linhas.append(f"{r['estado']} | {r['sistema']} | {r['grau']} | {r['processo']} | {r['cliente']}")

        linhas.append("")
        linhas.append("=" * 100)

        with open(caminho_relatorio, "w", encoding="utf-8") as f:
            f.write("\n".join(linhas))

        _log(f"[EXTRAÇÃO] Relatório salvo em: {caminho_relatorio}")

        return {
            "dados": resultados,
            "caminho_relatorio": caminho_relatorio,
        }

    except Exception as e:
        _log(f"[ERRO EXTRAÇÃO] {e}")
        import traceback
        traceback.print_exc()
        return {"dados": [], "caminho_relatorio": ""}


# =============================================================================
# PASSO 5: AUXILIARES DE NAVEGAÇÃO, CLOUDFLARE, CAPTCHA, DIAGNOSTICO E PDF
# =============================================================================
def _obter_parametros_acesso_whom(sistema: str, uf: str, grau: str) -> tuple:
    sis = str(sistema).strip().lower()
    uf_up = str(uf).strip().upper()
    g = "2" if str(grau).strip() == "2" else "1"
    prefixo_tj = f"TJ{uf_up}"

    if sis == "pje":
        if uf_up in ("PE", "RO"):
            return (
                f"TJ{uf_up} Pje - {g}º grau",
                rf"TJ{re.escape(uf_up)}\s*[-]?\s*PJe\s*[-]?\s*{g}[º°]\s*grau",
                [f"TJ{uf_up} PJe - {g}º Grau"],
            )
        if uf_up == "MG" and g == "2":
            # TJMG 2º Grau no Whom é "TJMG Pje Recursal - 2º Grau"
            return (
                f"TJMG Pje Recursal - 2º Grau",
                rf"TJMG\s+Pje\s+Recursal\s*-\s*2[º°]\s*Grau",
                [f"TJMG PJe - 2º Grau", f"TJMG Pje - 2º Grau"],
            )
        return f"{prefixo_tj} PJe - {g}º Grau", rf"TJ{re.escape(uf_up)}\s+PJe\s*-\s*{g}[º°]\s*Grau", []
    if sis == "esaj":
        if uf_up in {"AC", "CE", "MS"}:
            return (
                f"TJ{uf_up} Esaj - 1º e 2º Grau",
                rf"TJ{re.escape(uf_up)}\s+Esaj\s*-\s*1[º°]\s*e\s*2[º°]\s*Grau",
                [],
            )
        return f"{prefixo_tj} e-SAJ - 1º e 2º Grau", rf"TJ{re.escape(uf_up)}\s+e-?SAJ\s*-\s*1[º°]\s*e\s*2[º°]\s*Grau", []
    if sis == "eproc":
        if uf_up == "AL":
            return "TJAL EPROC - 1º grau", r"TJAL\s+EPROC\s*-\s*1[º°]\s*grau", []
        if uf_up == "AC":
            return (
                f"TJAC - Eproc {g}",
                rf"TJAC\s*-\s*Eproc\s+{g}\b",
                [],
            )
        if uf_up == "TO":
            return f"TJTO Eproc Alternativo - {g}º Grau", rf"TJTO\s+Eproc\s+Alternativo\s*-\s*{g}[º°]\s*Grau", []
        # Variações para Eproc MG e outros estados: tenta múltiplos formatos de nome no Whom
        candidatos = [
            f"{prefixo_tj} EPROC - {g}º Grau",
            f"{prefixo_tj} - EPROC - {g}º Grau",
            f"{prefixo_tj} Eproc - {g}º Grau",
            f"{prefixo_tj} - Eproc - {g}º Grau",
            f"Eproc {prefixo_tj} - {g}º Grau",
        ]
        filtro_regex = rf"TJ{re.escape(uf_up)}\s*[-]?\s*EPROC\s*-\s*{g}[º°]\s*Grau"
        return candidatos[0], filtro_regex, candidatos[1:]
    if sis == "projudi":
        # Projudi usa sempre "1º e 2º Grau" (não separa por grau individual)
        if uf_up == "AM":
            return (
                "TJAM Projudi - 1º e 2º Grau",
                r"TJAM\s+Projudi\s*-\s*1[º°]\s*e\s*2[º°]\s*Grau",
                [],
            )
        # Em outros estados, o Whom pode listar Projudi como PJD.
        return f"{prefixo_tj} PJD - 1º e 2º Grau", rf"TJ{re.escape(uf_up)}\s+PJD\s*-\s*1[º°]\s*e\s*2[º°]\s*Grau", []

    return f"{prefixo_tj} {sistema.upper()} - {g}º Grau", None, []


def _graus_disponiveis_sistema(
    sistema: str,
    uf: str,
    numero_processo: str = "",
) -> tuple:
    """Filtra os graus suportados pelo sistema e pela unidade CNJ do processo."""
    sistema_lower = str(sistema or "").strip().lower()
    uf_upper = str(uf or "").strip().upper()
    if sistema_lower == "eproc" and uf_upper == "AL":
        graus = ("1",)
    elif sistema_lower == "projudi" and uf_upper == "BA":
        graus = ("1",)
    elif sistema_lower == "pje" and uf_upper == "MG":
        graus = ("1",)
    else:
        graus = ("1", "2")

    digitos = re.sub(r"\D", "", str(numero_processo or ""))
    if len(digitos) == 20 and digitos.endswith("0000"):
        return tuple(grau for grau in graus if grau == "2")
    return graus


def _delegar_ao_pje(nome_funcao: str, **argumentos):
    """Encaminha chamadas públicas antigas ao módulo PJe extraído."""
    import pje as modulo_pje
    modulo_pje.configurar_servicos(sys.modules[__name__])
    return getattr(modulo_pje, nome_funcao)(**argumentos)


def obter_url_consulta_direta_pje(url_atual: str) -> str:
    return _delegar_ao_pje('obter_url_consulta_direta_pje', **locals())




XPATHS_CAMPOS_NUM_ABSOLUTOS = _modulo_pje.XPATHS_CAMPOS_NUM_ABSOLUTOS
TIMEOUT_RESULTADOS_PJE_SEG = _modulo_pje.TIMEOUT_RESULTADOS_PJE_SEG
TIMEOUT_RESULTADOS_PJE_2G_SEG = _modulo_pje.TIMEOUT_RESULTADOS_PJE_2G_SEG


def localizar_campos_numero_pje(page):
    return _delegar_ao_pje('localizar_campos_numero_pje', **locals())


def preencher_campos_numero_pje(
    page,
    campos,
    digitos: str,
    stop_event=None,
) -> bool:
    return _delegar_ao_pje(
        "preencher_campos_numero_pje",
        page=page,
        campos=campos,
        digitos=digitos,
        stop_event=stop_event,
    )




def instalar_aceite_dialogo(pagina):
    if getattr(pagina, "_dialogo_instalado", False):
        return

    def _aceitar(dialog):
        try:
            print(f"  [PJE] Pop-up nativo detectado ({dialog.message[:45]}...). Confirmando OK...")
            dialog.accept()
        except Exception:
            pass

    pagina.on("dialog", _aceitar)
    pagina._dialogo_instalado = True


def fechar_modal_certificado_pje(page, timeout_seg: float=2.0) -> None:
    return _delegar_ao_pje('fechar_modal_certificado_pje', **locals())




def _esta_em_cloudflare(page) -> bool:
    return _delegar_ao_pje('_esta_em_cloudflare', **locals())




def _token_captcha_ja_resolvido(page) -> bool:
    return _delegar_ao_pje('_token_captcha_ja_resolvido', **locals())




def _ha_captcha_formulario_pje(page) -> bool:
    return _delegar_ao_pje('_ha_captcha_formulario_pje', **locals())




def tratar_cloudflare_se_presente(page, uf: str, grau: str='1', numero_processo: str='', cliente: str='', stop_event=None, retomar_event=None, aguardar_retomada_cb=None, timeout_espera: float=TIMEOUT_CAPTCHA_PADRAO_SEG) -> str:
    return _delegar_ao_pje('tratar_cloudflare_se_presente', **locals())




def tratar_captcha_formulario_pje(page, uf: str, grau: str='1', stop_event=None, retomar_event=None, aguardar_retomada_cb=None, timeout_espera: float=TIMEOUT_CAPTCHA_PADRAO_SEG):
    return _delegar_ao_pje('tratar_captcha_formulario_pje', **locals())




def _registrar_falha_captcha_ou_cf(sistema: str, uf: str, grau: str, numero_processo: str, cliente: str, status_str: str, page=None, erros_detalhados: list=None) -> str:
    return _delegar_ao_pje('_registrar_falha_captcha_ou_cf', **locals())




def _tratar_limite_acesso_simultaneo_whom(page_whom) -> bool:
    try:
        btn = page_whom.locator("button:has-text('Prosseguir'), button:has-text('Continuar')").locator("visible=true").first
        if btn.count() > 0:
            print("  [WHOM] Tela de limite simultaneo detectada. Clicando em 'Prosseguir'...")
            btn.click(force=True)
            page_whom.wait_for_timeout(800)
            return True
    except Exception:
        pass
    return False


def _sanitizar_nome_arquivo(texto: str) -> str:
    nome = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(texto or ""))
    return nome.rstrip(" .") or "relatorio"


def _classificar_tipo_erro(motivo: str, sistema: str = "") -> str:
    txt = normalizar_texto(motivo).lower()
    sis = str(sistema or "").strip().upper()
    if any(k in txt for k in ("captcha", "cloudflare", "turnstile", "recaptcha", "hcaptcha")):
        return "03_captcha_ou_cloudflare"
    if any(k in txt for k in ("autenticacao", "whom", "bolinha", "simult", "2fa", "portal", "naoficoupronto")):
        return "04_autenticacao_ou_whom"
    if any(k in txt for k in ("seletor", "xpath", "campocnj", "botaopesquisar", "receita", "tabelademovimentacoesnaocarregou")):
        return "02_seletor_ou_xpath"
    if any(k in txt for k in ("naoencontrad", "naolocalizad", "ausencia", "inconclusiv", "nenhumprocesso", "semprocesso")):
        return "01_nao_encontrado"
    if any(k in txt for k in ("timeline", "painel", "pdf", "zip", "frame.evaluate", "extracao", "resumo")):
        return "05_extracao_ou_pdf"
    if sis == "WORD" or any(k in txt for k in ("word", "docx", "pasta", "rede", "permission")):
        return "06_rede_ou_word"
    if any(k in txt for k in ("errointerno", "traceback", "excecao", "fatal")):
        return "07_erro_interno"
    return "05_extracao_ou_pdf"


def _ajustar_tela_antes_do_print(page) -> None:
    """
    Rola a página para o elemento relevante antes do print de evidência
    (modal/caixa, mensagem de erro/CAPTCHA/limite/ausência ou tabela de
    resultados), em vez de fotografar o início da tela. Falha silenciosa.
    """
    try:
        if page is None or page.is_closed():
            return
    except Exception:
        return
    try:
        page.evaluate(
            r"""() => {
                const visivel = (el) => {
                    if (!el) return false;
                    const cs = getComputedStyle(el);
                    if (cs.display === 'none' || cs.visibility === 'hidden') return false;
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                };
                const modal = Array.from(document.querySelectorAll("[role='dialog'], .modal, .ui-dialog, div[class*='modal']"))
                    .find(el => visivel(el) && (el.innerText || '').trim().length > 0);
                if (modal) { modal.scrollIntoView({block: 'center'}); return; }
                const chaves = ['limite diário', 'limite diario', 'quebra-cabeça', 'quebra cabeca', 'captcha', 'verificação', 'verificacao', 'nenhum processo', 'não encontrado', 'nao encontrado', 'falha', 'erro'];
                const cand = Array.from(document.querySelectorAll('div, span, p, td, li, h1, h2, h3, h4, label'))
                    .filter(el => {
                        const t = (el.innerText || '').trim().toLowerCase();
                        return visivel(el) && t.length > 3 && t.length < 500 && chaves.some(c => t.includes(c));
                    })
                    .sort((a, b) => (a.innerText || '').length - (b.innerText || '').length)[0];
                if (cand) { cand.scrollIntoView({block: 'center'}); return; }
                const tab = document.querySelector("table[id*='processosTable'], table[id*='processo' i], table.tabela-resultados, .rich-table");
                if (tab && visivel(tab) && (tab.innerText || '').trim().length > 0) {
                    tab.scrollIntoView({block: 'center'});
                    return;
                }
                const campoProc = Array.from(document.querySelectorAll("input[id*='numeroSequencial' i], input[name*='numeroSequencial' i], #numNrProcesso, input[id*='NumeroProcesso' i], input[id*='nuProcesso' i]"))
                    .find(el => visivel(el));
                if (campoProc) {
                    let pai = campoProc.parentElement;
                    while (pai && pai !== document.body) {
                        if (pai.scrollTop > 0) pai.scrollTop = 0;
                        pai = pai.parentElement;
                    }
                    window.scrollTo(0, 0);
                    campoProc.scrollIntoView({block: 'start'});
                    return;
                }
                window.scrollTo(0, 0);
            }"""
        )
        page.wait_for_timeout(350)
    except Exception:
        pass


TIMEOUT_MAX_PROCESSO_SEG = 60.0
TIMEOUT_TETO_ABSOLUTO_PROCESSO_SEG = 900.0
_WATCHDOG_LOCK = threading.Lock()
_WATCHDOG_ATUAL = None
_CONTADOR_PAUSA_HUMANA = 0


def definir_pausa_humana_watchdog(ativo: bool):
    """Pausa ou retoma o cronômetro do watchdog enquanto houver intervenção humana."""
    global _CONTADOR_PAUSA_HUMANA
    with _WATCHDOG_LOCK:
        if ativo:
            _CONTADOR_PAUSA_HUMANA += 1
        else:
            _CONTADOR_PAUSA_HUMANA = max(0, _CONTADOR_PAUSA_HUMANA - 1)


class _PausaWatchdogContext:
    def __enter__(self):
        definir_pausa_humana_watchdog(True)
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        definir_pausa_humana_watchdog(False)
        return False


def pausar_watchdog_humano():
    """Context manager para suspender o watchdog de 60s durante popups/esperas humanas."""
    return _PausaWatchdogContext()


def watchdog_ativo_expirou() -> bool:
    """Retorna True se o watchdog do processo em execução já tiver estourado o limite."""
    wd = _WATCHDOG_ATUAL
    return bool(wd is not None and getattr(wd, "disparado", False))


def estender_limite_watchdog_atual(segundos_extras: float):
    """Concede tempo extra ao processo atual quando o operador opta por aguardar tribunal lento."""
    wd = _WATCHDOG_ATUAL
    if wd is not None and not getattr(wd, "disparado", False):
        try:
            wd.estender_limite(segundos_extras)
        except Exception:
            pass


def pulsar_watchdog_progresso(etapa: str = ""):
    """Zera o contador de inatividade (60s) quando a automação avança para outro arquivo/etapa."""
    wd = _WATCHDOG_ATUAL
    if wd is not None and not getattr(wd, "disparado", False):
        try:
            wd.pulsar_progresso(etapa)
        except Exception:
            pass


def _cdp_ws_call(ws_url: str, method: str, params: dict = None, timeout_seg: float = 2.0) -> dict:
    """Executa comando CDP via WebSocket em stdlib pura com timeout curto (nunca trava o watchdog)."""
    if not ws_url:
        return {"_erro_cdp": "ws_url vazia"}
    sock = None
    try:
        u = urllib.parse.urlparse(ws_url)
        host = u.hostname or "127.0.0.1"
        port = u.port or 9222
        path = u.path or "/"
        if u.query:
            path = f"{path}?{u.query}"

        sock = socket.create_connection((host, port), timeout=timeout_seg)
        sock.settimeout(timeout_seg)

        ws_key = base64.b64encode(os.urandom(16)).decode("ascii")
        handshake = (
            f"GET {path} HTTP/1.1\r\n"
            f"Host: {host}:{port}\r\n"
            f"Upgrade: websocket\r\n"
            f"Connection: Upgrade\r\n"
            f"Sec-WebSocket-Key: {ws_key}\r\n"
            f"Sec-WebSocket-Version: 13\r\n\r\n"
        )
        sock.sendall(handshake.encode("ascii"))

        buf = b""
        while b"\r\n\r\n" not in buf:
            chunk = sock.recv(4096)
            if not chunk:
                return {"_erro_cdp": "handshake EOF"}
            buf += chunk
        hdr_end = buf.index(b"\r\n\r\n") + 4
        if b"101" not in buf[:hdr_end].split(b"\r\n")[0]:
            return {"_erro_cdp": "handshake recusado"}
        rest = buf[hdr_end:]

        payload = json.dumps({"id": 1, "method": method, "params": params or {}}).encode("utf-8")
        mask = os.urandom(4)
        hdr = bytearray([0x81])
        plen = len(payload)
        if plen < 126:
            hdr.append(0x80 | plen)
        elif plen < 65536:
            hdr.append(0x80 | 126)
            hdr.extend(struct.pack("!H", plen))
        else:
            hdr.append(0x80 | 127)
            hdr.extend(struct.pack("!Q", plen))
        hdr.extend(mask)
        masked = bytes(b ^ mask[i % 4] for i, b in enumerate(payload))
        sock.sendall(bytes(hdr) + masked)

        def _recv_exact(n: int) -> bytes:
            nonlocal rest
            while len(rest) < n:
                more = sock.recv(max(4096, n - len(rest)))
                if not more:
                    raise EOFError("WebSocket EOF")
                rest += more
            out = rest[:n]
            rest = rest[n:]
            return out

        msg_buf = bytearray()
        while True:
            b1, b2 = _recv_exact(2)
            fin = (b1 & 0x80) != 0
            opcode = b1 & 0x0F
            length = b2 & 0x7F
            if length == 126:
                length = struct.unpack("!H", _recv_exact(2))[0]
            elif length == 127:
                length = struct.unpack("!Q", _recv_exact(8))[0]
            if b2 & 0x80:
                _ = _recv_exact(4)
            data = _recv_exact(length) if length else b""
            if opcode == 0x8:
                return {"_erro_cdp": "websocket closed"}
            if opcode in (0x9, 0xA):
                continue
            msg_buf.extend(data)
            if fin:
                try:
                    msg = json.loads(msg_buf.decode("utf-8", errors="ignore"))
                except Exception:
                    msg_buf.clear()
                    continue
                msg_buf.clear()
                if msg.get("id") == 1:
                    if msg.get("error"):
                        return {"_erro_cdp": str(msg["error"])}
                    return msg.get("result") or {}
    except Exception as e_ws:
        return {"_erro_cdp": str(e_ws)}
    finally:
        if sock is not None:
            try:
                sock.close()
            except Exception:
                pass


def _coletar_diagnostico_e_destravar_edge(
    porta_cdp: int = 9222,
    info_proc: dict = None,
    timeout_cdp: float = 2.0,
) -> dict:
    """
    Coleta estado completo das abas do Edge via CDP (URL, título, texto, iframes, modais e print PNG)
    ANTES de fechar as abas judiciais para destravar o Playwright imediatamente.
    """
    diag = {
        "abas_abertas": [],
        "diagnostico_abas": [],
        "prints_bytes": {},
        "abas_fechadas": [],
        "url_principal": "",
        "titulo_principal": "",
        "texto_tela_principal": "",
        "resumo_texto": "",
        "erro_coleta": "",
    }
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{porta_cdp}/json/list", timeout=timeout_cdp) as resp:
            targets = json.loads(resp.read().decode("utf-8", errors="ignore")) or []
    except Exception as e_list:
        diag["erro_coleta"] = f"Falha ao listar abas CDP ({porta_cdp}): {e_list}"
        diag["resumo_texto"] = diag["erro_coleta"]
        return diag

    abas_page = []
    abas_sistema = []
    abas_em_branco = []
    abas_judiciais = []

    for tgt in targets:
        url_t = str(tgt.get("url") or "")
        tipo_t = str(tgt.get("type") or "")
        titulo_t = str(tgt.get("title") or "")
        diag["abas_abertas"].append({
            "id": tgt.get("id") or "",
            "type": tipo_t,
            "title": titulo_t[:120],
            "url": url_t[:260],
        })
        if tipo_t != "page":
            continue
        abas_page.append(tgt)
        low_u = url_t.strip().lower()
        eh_sistema = (
            low_u.startswith("edge://")
            or low_u.startswith("chrome://")
            or low_u.startswith("chrome-extension://")
            or low_u.startswith("devtools://")
        )
        if eh_sistema:
            abas_sistema.append(tgt)
        elif low_u in ("", "about:blank"):
            abas_em_branco.append(tgt)
        else:
            abas_judiciais.append(tgt)

    abas_para_diagnosticar = abas_judiciais if abas_judiciais else abas_em_branco
    js_probe = r"""(() => {
        try {
            const iframes = Array.from(document.querySelectorAll('iframe, embed, object')).slice(0, 15).map(el => ({
                tag: el.tagName,
                id: el.id || '',
                name: el.name || '',
                src: (el.getAttribute('src') || el.getAttribute('data') || '').slice(0, 180),
            }));
            const modais = Array.from(document.querySelectorAll('[role="dialog"], .modal.in, .modal.show, .ui-dialog, .rich-modalpanel, .swal2-container'))
                .filter(el => {
                    const st = window.getComputedStyle(el);
                    return st && st.display !== 'none' && st.visibility !== 'hidden' && el.offsetWidth > 0 && el.offsetHeight > 0;
                })
                .slice(0, 8)
                .map(el => (el.innerText || '').replace(/\s+/g, ' ').trim().slice(0, 220));
            const txt = document.body ? (document.body.innerText || '').replace(/\s+/g, ' ').trim().slice(0, 2000) : '';
            return {
                url: location.href || '',
                title: document.title || '',
                readyState: document.readyState || '',
                texto: txt,
                iframes: iframes,
                modais: modais,
                htmlLen: document.documentElement ? document.documentElement.innerHTML.length : 0,
            };
        } catch (err) {
            return {erroJs: String(err), url: String(location.href || ''), title: String(document.title || '')};
        }
    })()"""

    for idx_aba, tgt in enumerate(abas_para_diagnosticar[:6], 1):
        ws_url = tgt.get("webSocketDebuggerUrl") or ""
        info_aba = {
            "id": tgt.get("id") or "",
            "url": str(tgt.get("url") or ""),
            "titulo": str(tgt.get("title") or ""),
            "readyState": "",
            "texto": "",
            "iframes": [],
            "modais": [],
            "erro_cdp": "",
        }
        if ws_url:
            res_ev = _cdp_ws_call(
                ws_url,
                "Runtime.evaluate",
                {"expression": js_probe, "returnByValue": True},
                timeout_seg=timeout_cdp,
            )
            if res_ev.get("_erro_cdp"):
                info_aba["erro_cdp"] = res_ev["_erro_cdp"]
            else:
                val = ((res_ev.get("result") or {}).get("value")) or {}
                if isinstance(val, dict):
                    info_aba["url"] = str(val.get("url") or info_aba["url"])
                    info_aba["titulo"] = str(val.get("title") or info_aba["titulo"])
                    info_aba["readyState"] = str(val.get("readyState") or "")
                    info_aba["texto"] = str(val.get("texto") or "")
                    info_aba["iframes"] = val.get("iframes") or []
                    info_aba["modais"] = val.get("modais") or []

            res_shot = _cdp_ws_call(
                ws_url,
                "Page.captureScreenshot",
                {"format": "png"},
                timeout_seg=timeout_cdp,
            )
            b64_png = res_shot.get("data") if isinstance(res_shot, dict) else None
            if b64_png:
                try:
                    diag["prints_bytes"][f"aba{idx_aba}"] = {
                        "url": info_aba["url"],
                        "bytes": base64.b64decode(b64_png),
                    }
                except Exception:
                    pass

        diag["diagnostico_abas"].append(info_aba)
        if not diag["url_principal"] and info_aba["url"]:
            diag["url_principal"] = info_aba["url"]
            diag["titulo_principal"] = info_aba["titulo"]
            diag["texto_tela_principal"] = info_aba["texto"]

    if not diag["url_principal"] and abas_para_diagnosticar:
        diag["url_principal"] = str(abas_para_diagnosticar[0].get("url") or "")
        diag["titulo_principal"] = str(abas_para_diagnosticar[0].get("title") or "")

    # Garante pelo menos uma aba segura aberta (nova guia/about:blank) para o Edge 9222 nunca fechar sozinho
    tem_newtab_ou_sistema_visivel = any(
        "newtab" in str(t.get("url") or "").lower() for t in abas_sistema
    )
    alvos_fechar = abas_judiciais if abas_judiciais else abas_em_branco
    if alvos_fechar and (not tem_newtab_ou_sistema_visivel and (abas_judiciais or not abas_em_branco or len(alvos_fechar) == len(abas_em_branco))):
        try:
            req_new = urllib.request.Request(
                f"http://127.0.0.1:{porta_cdp}/json/new?about:blank",
                method="PUT",
            )
            with urllib.request.urlopen(req_new, timeout=timeout_cdp):
                pass
        except Exception:
            try:
                with urllib.request.urlopen(f"http://127.0.0.1:{porta_cdp}/json/new?about:blank", timeout=timeout_cdp):
                    pass
            except Exception:
                pass

    # Fecha abas judiciais (ou em branco presas, nunca chrome-extension/edge://) via CDP para desbloquear o Playwright
    for tgt in alvos_fechar:
        tid = tgt.get("id")
        if not tid:
            continue
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{porta_cdp}/json/close/{tid}", timeout=timeout_cdp):
                diag["abas_fechadas"].append({"id": tid, "url": str(tgt.get("url") or "")[:200]})
        except Exception:
            pass

    linhas_resumo = [
        f"Total de targets no Edge: {len(diag['abas_abertas'])} | Abas judiciais diagnosticadas: {len(diag['diagnostico_abas'])} | Fechadas para destravar: {len(diag['abas_fechadas'])}"
    ]
    for i_ab, ab in enumerate(diag["diagnostico_abas"], 1):
        linhas_resumo.append(
            f"[Aba {i_ab}] URL={ab['url']} | Título={ab['titulo']!r} | readyState={ab['readyState'] or '?'}"
        )
        if ab["erro_cdp"]:
            linhas_resumo.append(f"  CDP Aviso: {ab['erro_cdp']}")
        if ab["modais"]:
            linhas_resumo.append(f"  Modais visíveis: {ab['modais']}")
        if ab["iframes"]:
            linhas_resumo.append(f"  Iframes/Embeds ({len(ab['iframes'])}): {ab['iframes'][:5]}")
        if ab["texto"]:
            linhas_resumo.append(f"  Texto tela: {ab['texto'][:500]}")
    diag["resumo_texto"] = "\n".join(linhas_resumo)
    return diag


class WatchdogProcesso:
    """
    Monitora em segundo plano o tempo sem progresso de cada processo (padrão 60s).
    A cada documento lido, resumo concluído ou troca de etapa, pulsar_progresso() zera
    os 60s para não interromper processos grandes; se ficar 60s travado sem avanço
    (ou exceder o teto máximo de segurança), coleta diagnóstico via CDP e avança.
    """

    def __init__(
        self,
        limite_seg: float = TIMEOUT_MAX_PROCESSO_SEG,
        stop_event=None,
        pause_event=None,
        porta_cdp: int = 9222,
        info_proc: dict = None,
        teto_absoluto_seg: float = TIMEOUT_TETO_ABSOLUTO_PROCESSO_SEG,
        ativo: bool = True,
    ):
        self.ativo = bool(ativo)
        self.limite_seg = float(limite_seg)
        self.teto_absoluto_seg = float(teto_absoluto_seg or 0.0)
        self.stop_event = stop_event
        self.pause_event = pause_event
        self.porta_cdp = int(porta_cdp)
        self.info_proc = dict(info_proc or {})
        self.disparado = False
        self.tempo_ativo_disparo = 0.0
        self.tempo_sem_progresso_disparo = 0.0
        self.motivo_disparo = ""
        self.ultima_etapa = ""
        self._qtd_pulsos = 0
        self.diagnostico = {}
        self._tempo_ativo = 0.0
        self._tempo_sem_progresso = 0.0
        self._stop_wd = threading.Event()
        self._thread = None
        self._lock = threading.Lock()
        self._anterior_watchdog = None

    def estender_limite(self, segundos_extras: float):
        with self._lock:
            self.limite_seg += float(segundos_extras or 0.0)

    def pulsar_progresso(self, etapa: str = ""):
        with self._lock:
            self._tempo_sem_progresso = 0.0
            self._qtd_pulsos += 1
            if etapa:
                self.ultima_etapa = str(etapa)[:180]

    def _esta_pausado(self) -> bool:
        if self.pause_event is not None and self.pause_event.is_set():
            return True
        with _WATCHDOG_LOCK:
            return _CONTADOR_PAUSA_HUMANA > 0

    def _monitorar(self):
        ultimo = time.monotonic()
        while not self._stop_wd.wait(0.25):
            if self.stop_event is not None and self.stop_event.is_set():
                return
            agora = time.monotonic()
            dt = max(0.0, agora - ultimo)
            ultimo = agora
            if self._esta_pausado():
                continue
            with self._lock:
                self._tempo_ativo += dt
                self._tempo_sem_progresso += dt
                expirou_inatividade = self._tempo_sem_progresso >= self.limite_seg
                expirou_teto = (
                    self.teto_absoluto_seg > 0
                    and self._tempo_ativo >= self.teto_absoluto_seg
                )
                expirou = expirou_inatividade or expirou_teto
                tempo_atual = self._tempo_ativo
                tempo_parado = self._tempo_sem_progresso
                limite_atual = self.limite_seg
                etapa_atual = self.ultima_etapa
            if expirou:
                self.disparado = True
                self.tempo_ativo_disparo = tempo_atual
                self.tempo_sem_progresso_disparo = tempo_parado
                self.motivo_disparo = (
                    "TETO_ABSOLUTO"
                    if (expirou_teto and not expirou_inatividade)
                    else "SEM_PROGRESSO"
                )
                sis = str(self.info_proc.get("sistema") or "-").upper()
                uf = str(self.info_proc.get("uf") or "-").upper()
                num = str(self.info_proc.get("numero_processo") or "-")
                info_etapa = f" | etapa={etapa_atual}" if etapa_atual else ""
                print(
                    f"\n  [WATCHDOG {limite_atual:.0f}s] Processo travado "
                    f"({tempo_parado:.1f}s sem progresso / {tempo_atual:.1f}s totais) "
                    f"em {sis} {uf} | {num}{info_etapa}. Coletando dados do navegador e pulando para o próximo..."
                )
                self.diagnostico = _coletar_diagnostico_e_destravar_edge(
                    porta_cdp=self.porta_cdp,
                    info_proc=self.info_proc,
                )
                return

    def __enter__(self):
        global _WATCHDOG_ATUAL
        if not self.ativo:
            return self
        with _WATCHDOG_LOCK:
            self._anterior_watchdog = _WATCHDOG_ATUAL
            _WATCHDOG_ATUAL = self
        self._thread = threading.Thread(
            target=self._monitorar,
            name="WatchdogProcesso60s",
            daemon=True,
        )
        self._thread.start()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        global _WATCHDOG_ATUAL
        if not self.ativo:
            return False
        self._stop_wd.set()
        if self._thread is not None and self._thread.is_alive():
            try:
                self._thread.join(timeout=1.5)
            except Exception:
                pass
        with _WATCHDOG_LOCK:
            if _WATCHDOG_ATUAL is self:
                _WATCHDOG_ATUAL = self._anterior_watchdog
        return False


def registrar_timeout_processo_watchdog(
    sistema: str,
    uf: str,
    grau: str,
    numero_processo: str,
    cliente: str,
    tempo_seg: float,
    diag: dict,
    fluxo: str = None,
) -> dict:
    """Salva txt + prints PNG em relatorios_erros/08_timeout_travamento/ com todo o diagnóstico CDP."""
    diag = diag or {}
    url_p = str(diag.get("url_principal") or "(indisponível)")
    tit_p = str(diag.get("titulo_principal") or "(indisponível)")
    txt_p = str(diag.get("texto_tela_principal") or "")
    motivo = (
        f"Processo travou e excedeu o limite de {TIMEOUT_MAX_PROCESSO_SEG:.0f}s "
        f"(ativo por {float(tempo_seg or TIMEOUT_MAX_PROCESSO_SEG):.1f}s). "
        f"URL: {url_p}"
    )
    detalhes = [
        f"Tempo ativo até disparo: {float(tempo_seg or 0.0):.1f}s",
        f"URL principal: {url_p}",
        f"Título principal: {tit_p}",
    ]
    if diag.get("erro_coleta"):
        detalhes.append(f"Aviso coleta CDP: {diag['erro_coleta']}")
    for t_ab in (diag.get("abas_abertas") or []):
        detalhes.append(
            f"Target aberto [{t_ab.get('type')}]: {t_ab.get('url')} | {t_ab.get('title')}"
        )
    for i_ab, info_ab in enumerate(diag.get("diagnostico_abas") or [], 1):
        detalhes.append(
            f"Aba judicial {i_ab}: URL={info_ab.get('url')} | Título={info_ab.get('titulo')!r} | readyState={info_ab.get('readyState')}"
        )
        if info_ab.get("modais"):
            detalhes.append(f"  Modais visíveis: {info_ab.get('modais')}")
        if info_ab.get("iframes"):
            detalhes.append(f"  Iframes/Embeds: {info_ab.get('iframes')}")
        if info_ab.get("texto"):
            detalhes.append(f"  Texto visível na tela:\n{info_ab.get('texto')}")
    for ab_f in (diag.get("abas_fechadas") or []):
        detalhes.append(f"Aba fechada p/ destravar: {ab_f.get('url')} (id={ab_f.get('id')})")

    ev = registrar_falha_localizacao_extracao(
        sistema=sistema,
        estado=uf,
        grau=grau or "1/2",
        numero_processo=numero_processo,
        cliente=cliente,
        motivo=motivo,
        page=None,
        fluxo=fluxo,
        detalhes=detalhes,
        tipo_erro="08_timeout_travamento",
        prints_por_grau=diag.get("prints_bytes") or None,
    )
    ev["url"] = url_p
    ev["texto_tela"] = txt_p[:400]
    ev["motivo"] = motivo
    return ev


def registrar_falha_localizacao_extracao(
    sistema: str, estado: str, grau: str, numero_processo: str, cliente: str, motivo: str, page=None,
    fluxo: str = None, detalhes: list = None, tipo_erro: str = None, prints_por_grau: dict = None,
) -> dict:
    nome_pasta_diag = "diagnostico_extracao (TESTE)" if AMBIENTE_TESTE else "diagnostico_extracao"
    pasta_diagnostico = os.path.join(os.path.dirname(os.path.abspath(__file__)), nome_pasta_diag)
    os.makedirs(pasta_diagnostico, exist_ok=True)

    tipo_classificado = tipo_erro or _classificar_tipo_erro(motivo, sistema)
    pasta_erro_tipo = os.path.join(obter_pasta_relatorios_erros(), tipo_classificado)
    os.makedirs(pasta_erro_tipo, exist_ok=True)

    agora = datetime.now()
    prefixo_teste = "TESTE - " if AMBIENTE_TESTE else ""
    fluxo_atual = str(fluxo or _MODULO_ATUAL or "RJ").strip().upper()
    digitos_processo = extrair_apenas_digitos(numero_processo)
    nome_base = _sanitizar_nome_arquivo(
        f"{prefixo_teste}falha_{estado.upper()}_{sistema.upper()}_{grau}G_"
        f"{digitos_processo}_{agora.strftime('%Y.%m.%d_%H.%M.%S.%f')}"
    )
    caminho_txt = os.path.join(pasta_erro_tipo, f"{nome_base}.txt")
    caminho_png = os.path.join(pasta_erro_tipo, f"{nome_base}.png")
    caminho_diag_txt = os.path.join(pasta_diagnostico, f"{nome_base}.txt")

    url_atual = "(indisponível)"
    titulo_pagina = "(indisponível)"
    texto_tela = ""
    if page is not None:
        try:
            if not page.is_closed():
                url_atual = str(getattr(page, "url", "") or "(indisponível)")
                try:
                    titulo_pagina = str(page.title() or "(sem título)")
                except Exception:
                    pass
                try:
                    texto_tela = " ".join(
                        (page.locator("body").inner_text(timeout=1200) or "").split()
                    )[:2000]
                except Exception:
                    pass
        except Exception:
            pass

    conteudo = (
        f"Tipo de Erro: {tipo_classificado}\n"
        f"Fluxo: {fluxo_atual}\nSistema: {sistema.upper()}\nEstado: {estado.upper()}\nGrau: {grau}º\n"
        f"Número do processo: {numero_processo}\nCliente: {cliente}\n"
        f"Data: {agora.strftime('%d/%m/%Y')}\nHorário: {agora.strftime('%H:%M:%S')}\n"
        f"URL: {url_atual}\nTítulo da página: {titulo_pagina}\n"
        f"Motivo: {motivo}\n"
    )
    if detalhes:
        conteudo += "\nEtapas registradas:\n" + "\n".join(str(item) for item in detalhes) + "\n"
    if prints_por_grau:
        urls_g = [f"  - {g}ºG: {info.get('url') or '(indisponível)'}" for g, info in sorted(prints_por_grau.items())]
        conteudo += "\nURLs consultadas por grau:\n" + "\n".join(urls_g) + "\n"
    if texto_tela:
        conteudo += f"\nTexto visível na tela (prévia):\n{texto_tela}\n"

    for destino_txt in (caminho_txt, caminho_diag_txt):
        with open(destino_txt, "w", encoding="utf-8") as arquivo:
            arquivo.write(conteudo)

    caminho_png_salvo = None
    if prints_por_grau:
        salvos_g = []
        for g_k, info_g in sorted(prints_por_grau.items()):
            b_png = info_g.get("bytes")
            if not b_png:
                continue
            try:
                p_g = os.path.join(pasta_erro_tipo, f"{nome_base}_{g_k}G.png")
                with open(p_g, "wb") as f_png:
                    f_png.write(b_png)
                salvos_g.append(p_g)
            except Exception:
                pass
        if salvos_g:
            caminho_png_salvo = salvos_g[-1]
            print(f"  [ERRO {tipo_classificado}] Evidências salvas em: {tipo_classificado}/{nome_base}.txt / " + ", ".join(os.path.basename(x) for x in salvos_g))
    if caminho_png_salvo is None and page is not None:
        try:
            if not page.is_closed():
                _ajustar_tela_antes_do_print(page)
                page.screenshot(path=caminho_png, timeout=5000)
                caminho_png_salvo = caminho_png
                print(f"  [ERRO {tipo_classificado}] Evidências salvas em: {tipo_classificado}/{nome_base}.txt / .png")
        except Exception as e_shot:
            print(f"  [AVISO] Falha ao capturar print ({e_shot}).")

    if caminho_png_salvo is None:
        print(f"  [ERRO {tipo_classificado}] Evidência salva em: {tipo_classificado}/{nome_base}.txt")
    return {
        "txt": caminho_txt,
        "png": caminho_png_salvo,
        "tipo_erro": tipo_classificado,
        "url": url_atual,
        "texto_tela": texto_tela[:400],
    }


def registrar_relatorio_nao_encontrado(
    sistema: str,
    estado: str,
    grau: str,
    numero_processo: str,
    cliente: str,
    classificacao: str,
    motivo: str,
    evidencia: str = "",
    page=None,
    detalhes: list = None,
) -> dict:
    pasta = obter_pasta_relatorios_nao_encontrados()
    agora = datetime.now()
    prefixo_teste = "TESTE - " if AMBIENTE_TESTE else ""
    digitos_processo = extrair_apenas_digitos(numero_processo)
    nome_base = _sanitizar_nome_arquivo(
        f"{prefixo_teste}nao_encontrado_{sistema.upper()}_{estado.upper()}_{grau}G_"
        f"{digitos_processo}_{agora.strftime('%Y.%m.%d_%H.%M.%S.%f')}"
    )
    caminho_txt = os.path.join(pasta, f"{nome_base}.txt")
    caminho_png = os.path.join(pasta, f"{nome_base}.png")
    fluxo_atual = str(_MODULO_ATUAL or "RJ").strip().upper()
    conteudo = (
        f"Fluxo: {fluxo_atual}\nSistema: {sistema.upper()}\nEstado: {estado.upper()}\n"
        f"Grau: {grau}º\nNúmero do processo: {numero_processo}\nCliente: {cliente}\n"
        f"Data: {agora.strftime('%d/%m/%Y')}\nHorário: {agora.strftime('%H:%M:%S')}\n"
        f"Classificação: {classificacao}\nMotivo: {motivo}\n"
        f"Evidência do portal: {evidencia or 'Nenhuma mensagem explícita capturada.'}\n"
    )
    if detalhes:
        conteudo += "\nEtapas registradas:\n" + "\n".join(str(item) for item in detalhes) + "\n"
    with open(caminho_txt, "w", encoding="utf-8") as arquivo:
        arquivo.write(conteudo)

    caminho_png_salvo = None
    if page is not None:
        try:
            if not page.is_closed():
                _ajustar_tela_antes_do_print(page)
                page.screenshot(path=caminho_png, timeout=5000)
                caminho_png_salvo = caminho_png
        except Exception as e_shot:
            print(f"  [AVISO] Falha ao capturar print do não encontrado ({e_shot}).")

    print(
        f"  [NAO ENCONTRADO] Relatório salvo: {nome_base}.txt"
        f"{' / .png' if caminho_png_salvo else ''}"
    )
    return {"txt": caminho_txt, "png": caminho_png_salvo}


def registrar_log_consulta_pje(
    estado: str,
    grau: str,
    numero_processo: str,
    cliente: str,
    resultado: str,
    etapas: list,
    page=None,
) -> dict:
    pasta = obter_pasta_diagnostico()
    agora = datetime.now()
    prefixo_teste = "TESTE - " if AMBIENTE_TESTE else ""
    digitos_processo = extrair_apenas_digitos(numero_processo)
    nome_base = _sanitizar_nome_arquivo(
        f"{prefixo_teste}consulta_PJE_{estado.upper()}_{grau}G_"
        f"{digitos_processo}_{agora.strftime('%Y.%m.%d_%H.%M.%S.%f')}"
    )
    caminho_txt = os.path.join(pasta, f"{nome_base}.txt")
    caminho_png = os.path.join(pasta, f"{nome_base}.png")
    conteudo = (
        f"Fluxo: {str(_MODULO_ATUAL or 'RJ').strip().upper()}\nSistema: PJE\n"
        f"Estado: {estado.upper()}\nGrau: {grau}º\nNúmero do processo: {numero_processo}\n"
        f"Cliente: {cliente}\nData: {agora.strftime('%d/%m/%Y')}\n"
        f"Horário: {agora.strftime('%H:%M:%S')}\nResultado: {resultado}\n\n"
        "Etapas registradas:\n" + "\n".join(str(item) for item in etapas) + "\n"
    )
    with open(caminho_txt, "w", encoding="utf-8") as arquivo:
        arquivo.write(conteudo)

    caminho_png_salvo = None
    if page is not None:
        try:
            if not page.is_closed():
                _ajustar_tela_antes_do_print(page)
                page.screenshot(path=caminho_png, timeout=5000)
                caminho_png_salvo = caminho_png
        except Exception as e_shot:
            print(f"  [AVISO] Falha ao capturar print do diagnóstico PJe ({e_shot}).")

    print(f"  [PJE DIAGNOSTICO] TXT salvo em: {caminho_txt}")
    if caminho_png_salvo:
        print(f"  [PJE DIAGNOSTICO] Print salvo em: {caminho_png_salvo}")
    return {"txt": caminho_txt, "png": caminho_png_salvo}


def _detectar_cor_status_opcao_whom(opcao_locator) -> str:
    try:
        return opcao_locator.evaluate(r"""(el) => {
            const nos = [el, ...el.querySelectorAll('*')];
            for (const n of nos) {
                const hint = (
                    (n.getAttribute('aria-label') || '') + ' ' +
                    (n.getAttribute('title') || '') + ' ' +
                    (n.getAttribute('data-status') || '') + ' ' +
                    (n.getAttribute('data-testid') || '') + ' ' +
                    (typeof n.className === 'string' ? n.className : '')
                ).toLowerCase();
                if (hint.includes('indisp') || hint.includes('unavail') || hint.includes('offline') || hint.includes('vermelh') || hint.includes('danger') || hint.includes('error')) {
                    return 'VERMELHO';
                }
                if (hint.includes('instab') || hint.includes('warn') || hint.includes('amarel') || hint.includes('laranj')) {
                    return 'AMARELO';
                }

                const estilos = [
                    window.getComputedStyle(n),
                    window.getComputedStyle(n, '::before'),
                    window.getComputedStyle(n, '::after'),
                ];
                for (const st of estilos) {
                    const cores = [st.backgroundColor, st.color, st.fill, st.borderColor];
                    for (const c of cores) {
                        if (!c || c === 'transparent' || c === 'rgba(0, 0, 0, 0)') continue;
                        const m = c.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d\.]+))?\s*\)/i);
                        if (!m) continue;
                        const r = parseInt(m[1], 10);
                        const g = parseInt(m[2], 10);
                        const b = parseInt(m[3], 10);
                        const a = m[4] !== undefined ? parseFloat(m[4]) : 1.0;
                        if (a < 0.2) continue;
                        if (Math.max(r, g, b) - Math.min(r, g, b) < 45) continue;

                        if (r >= 170 && g <= 95 && b <= 95) return 'VERMELHO';
                        if (r >= 180 && g >= 100 && g <= 235 && b <= 95) return 'AMARELO';
                        if (g >= 130 && g > r + 30 && g > b + 30) return 'VERDE';
                    }
                }
            }
            return 'DESCONHECIDO';
        }""") or "DESCONHECIDO"
    except Exception:
        return "DESCONHECIDO"


def _selecionar_opcao_whom(opcoes, termo_busca: str, filtro_extra: str = None):
    correspondentes = []
    termo_normalizado = normalizar_texto(termo_busca)

    for opcao in opcoes:
        texto = " ".join(opcao.inner_text().split())
        texto_normalizado = normalizar_texto(texto)
        corresponde = (
            re.search(filtro_extra, texto, re.IGNORECASE) is not None
            if filtro_extra
            else texto_normalizado.startswith(termo_normalizado)
        )
        if not corresponde:
            continue

        if "USUARIOESENHA" not in texto_normalizado:
            correspondentes.append(opcao)

    if len(correspondentes) == 1:
        return correspondentes[0], None
    if len(correspondentes) > 1:
        # Desempata pela opção mais curta/exata em relação ao termo buscado (evita travar por sub-opções)
        correspondentes.sort(key=lambda op: len(" ".join((op.inner_text() or "").split())))
        return correspondentes[0], None
    return None, (
        f"Nenhuma opção utilizável corresponde a '{termo_busca}'; opções identificadas "
        "como Usuário e Senha são ignoradas."
    )


def acessar_portal_whom(
    context,
    termo_busca: str,
    filtro_extra: str = None,
    forcar_indisponiveis: bool = False,
    sistema: str = "",
    uf: str = "",
    grau: str = "",
    numero_processo: str = "",
    cliente: str = "",
    fluxo: str = "",
    candidatos_adicionais: list = None,
    preservar_paginas: list = None,
    stop_event=None,
):
    inicio_tentativa = time.monotonic()
    page_whom = None
    ids_paginas_preservadas = {
        id(pagina) for pagina in (preservar_paginas or []) if pagina is not None
    }

    def _log_etapa_whom(mensagem: str):
        horario = datetime.now().strftime("%H:%M:%S")
        decorrido = time.monotonic() - inicio_tentativa
        print(f"[{horario} +{decorrido:.1f}s] {mensagem}")

    termo_busca_original = termo_busca
    if (
        not forcar_indisponiveis
        and sistema
        and uf
        and (str(sistema).strip().upper(), str(uf).strip().upper()) in UFS_PULADAS_TEMPORARIAMENTE
    ):
        _log_etapa_whom(
            f"[WHOM] {sistema.upper()} {uf.upper()} já foi pulado pelo usuário nesta execução; avançando."
        )
        return _StatusWhom("STATUS_PULAR_TRIBUNAL")
    chave_config_whom = _chave_configuracao_whom(sistema, uf, grau) if sistema and uf else None
    registro_config_whom = {}
    if chave_config_whom:
        configuracoes_whom = _carregar_configuracao_whom()["tribunais"]
        registro_config_whom = configuracoes_whom.get(chave_config_whom, {})
        registro_ausencia_whom = configuracoes_whom.get(_chave_ausencia_whom(sistema, uf), {})
        termo_especifico = str(registro_config_whom.get("termo") or "").strip()
        if (
            registro_config_whom.get("status") == "ausente"
            or (
                not termo_especifico
                and registro_config_whom.get("status") not in ("aprendido", "corrigido")
                and registro_ausencia_whom.get("status") == "ausente"
            )
        ):
            _log_etapa_whom(
                f"[WHOM] {sistema.upper()} {uf.upper()} ({grau}ºG) marcado como tribunal inexistente; pulando."
            )
            return _StatusWhom("STATUS_SEM_TRIBUNAL")
        termo_salvo_whom = str(registro_config_whom.get("termo") or "").strip()
        if termo_salvo_whom:
            termo_busca = termo_salvo_whom
            filtro_extra = None
            candidatos_adicionais = None

    _log_etapa_whom(f"[WHOM] Solicitando acesso para: '{termo_busca}'...")
    if termo_busca != termo_busca_original:
        _log_etapa_whom(f"[WHOM] Usando grafia salva para este sistema/UF/grau: '{termo_busca}'.")

    def _registrar_falha_whom(motivo: str, page=None):
        if sistema and uf:
            return registrar_falha_localizacao_extracao(
                sistema, uf, grau or "-", numero_processo or "-", cliente or "-",
                motivo, page=page, fluxo=fluxo or None,
            )
        return None

    def _fechar_tentativa_acesso(pagina):
        if pagina is None or pagina is page_whom:
            return
        try:
            if not pagina.is_closed():
                pagina.close()
                print("  [WHOM] Aba da tentativa encerrada para evitar acesso pendente em segundo plano.")
        except Exception as e_fechamento:
            print(f"  [WHOM AVISO] Não foi possível encerrar a aba da tentativa: {e_fechamento}")

    for pagina_antiga in list(context.pages):
        if id(pagina_antiga) in ids_paginas_preservadas:
            continue
        try:
            url_antiga = pagina_antiga.url.lower()
            if (
                f"chrome-extension://{WHOM_EXTENSION_ID}/progress.html" in url_antiga
                and not pagina_antiga.is_closed()
            ):
                _log_etapa_whom("[WHOM] Encerrando progresso antigo antes de iniciar nova tentativa.")
                pagina_antiga.close()
                continue
            dominios = ("jus.br", "redirect", "projudi", "eproc", "esaj", "pje")
            if WHOM_EXTENSION_ID not in url_antiga and any(d in url_antiga for d in dominios):
                if not pagina_antiga.is_closed():
                    pagina_antiga.close()
        except Exception as e_limpeza:
            print(f"  [WHOM AVISO] Não foi possível limpar aba anterior: {e_limpeza}")

    for page in context.pages:
        if (
            WHOM_EXTENSION_ID in page.url
            and "sidepanel.html" in page.url.lower()
        ):
            page_whom = page
            break

    if not page_whom:
        page_whom = context.new_page()
        page_whom.goto(WHOM_URL)
    else:
        page_whom.bring_to_front()

    page_whom.wait_for_load_state("domcontentloaded")
    page_whom.wait_for_timeout(400)
    _tratar_limite_acesso_simultaneo_whom(page_whom)

    input_busca = page_whom.locator("input#access-form-system, input[placeholder='Busque ou selecione um sistema']").locator("visible=true").first
    input_busca.wait_for(state="visible", timeout=10000)

    fim_hab = time.time() + 8
    while time.time() < fim_hab:
        if input_busca.is_enabled() and input_busca.is_editable():
            break
        page_whom.wait_for_timeout(200)

    try:
        page_whom.bring_to_front()
        page_whom.evaluate("window.scrollTo(0, 0)")
    except Exception:
        pass

    try:
        input_busca.evaluate("el => el.scrollIntoView({block: 'center', inline: 'center'})")
        input_busca.click(force=True, timeout=4000)
    except Exception:
        try:
            box = input_busca.bounding_box()
            vp = page_whom.viewport_size
            if (
                box
                and box["width"] > 0
                and box["height"] > 0
                and vp
                and 0 <= box["x"] + box["width"] * 0.5 <= vp["width"]
                and 0 <= box["y"] + box["height"] * 0.5 <= vp["height"]
            ):
                page_whom.mouse.click(box["x"] + box["width"] * 0.5, box["y"] + box["height"] * 0.5)
            else:
                input_busca.evaluate("el => { el.focus(); el.click(); }")
        except Exception:
            input_busca.evaluate("el => { el.focus(); el.click(); }")

    seletor_listbox = "#access-form-system-listbox li, [id^='access-form-system-option'], [role='listbox'] li, [role='option']"

    candidatos_busca = [termo_busca]
    if termo_busca_original and termo_busca_original not in candidatos_busca:
        candidatos_busca.append(termo_busca_original)
    if "º" in termo_busca:
        candidatos_busca.append(termo_busca.replace("º", "°"))
    if "°" in termo_busca:
        candidatos_busca.append(termo_busca.replace("°", "º"))
    if "e-SAJ" in termo_busca:
        for base_esaj in list(candidatos_busca):
            candidatos_busca.append(base_esaj.replace("e-SAJ", "ESAJ"))
    if candidatos_adicionais:
        for cand in candidatos_adicionais:
            if cand not in candidatos_busca:
                candidatos_busca.append(cand)
            if "º" in cand:
                cand_alt = cand.replace("º", "°")
                if cand_alt not in candidatos_busca:
                    candidatos_busca.append(cand_alt)
            if "°" in cand:
                cand_alt = cand.replace("°", "º")
                if cand_alt not in candidatos_busca:
                    candidatos_busca.append(cand_alt)
    if uf:
        sigla_tj_busca = f"TJ{str(uf).strip().upper()}"
        if sigla_tj_busca not in candidatos_busca:
            candidatos_busca.append(sigla_tj_busca)

    opcao_escolhida = None
    termo_escolhido = None
    erro_selecao = None
    candidatos_busca = list(dict.fromkeys(candidatos_busca))
    for tentativa_whom in range(6):
        termo_tentativa = candidatos_busca[tentativa_whom % len(candidatos_busca)]
        _log_etapa_whom(
            f"[WHOM] Tentativa de busca {tentativa_whom + 1}/6: '{termo_tentativa}'."
        )
        try:
            input_busca.click(force=True, timeout=2000)
        except Exception:
            pass
        input_busca.fill("")
        input_busca.fill(termo_tentativa)
        page_whom.wait_for_timeout(350)

        if page_whom.locator(seletor_listbox).locator("visible=true").count() == 0:
            try:
                input_busca.click(force=True, timeout=2000)
            except Exception:
                pass
            input_busca.fill("")
            input_busca.press_sequentially(termo_tentativa, delay=20)
            page_whom.wait_for_timeout(450)

        opcoes_visiveis = page_whom.locator(seletor_listbox).locator("visible=true")
        opcoes = [
            opcoes_visiveis.nth(idx_opcao)
            for idx_opcao in range(opcoes_visiveis.count())
        ]
        if opcoes:
            opcao_tentativa, erro_selecao = _selecionar_opcao_whom(
                opcoes,
                termo_tentativa,
                filtro_extra,
            )
            if opcao_tentativa is not None:
                opcao_escolhida = opcao_tentativa
                termo_escolhido = termo_tentativa
                break
            else:
                try:
                    _prev_ops = [" ".join(op.inner_text().split()) for op in opcoes[:4]]
                except Exception:
                    _prev_ops = []
                _log_etapa_whom(f"[WHOM] Sem match exato ({erro_selecao}); opções={_prev_ops}")
        else:
            _log_etapa_whom(f"[WHOM] Nenhuma opção visível no listbox para '{termo_tentativa}'.")

    if opcao_escolhida is None:
        # Captura print de evidência da tela do Whom quando o sistema não é encontrado
        try:
            if page_whom and not page_whom.is_closed():
                pasta_diag = "diagnostico_extracao (TESTE)" if AMBIENTE_TESTE else "diagnostico_extracao"
                pasta_diagnostico = os.path.join(os.path.dirname(os.path.abspath(__file__)), pasta_diag)
                os.makedirs(pasta_diagnostico, exist_ok=True)
                agora = datetime.now()
                prefixo_teste = "TESTE - " if AMBIENTE_TESTE else ""
                digitos_proc = extrair_apenas_digitos(numero_processo) or "sem_processo"
                nome_base = _sanitizar_nome_arquivo(
                    f"{prefixo_teste}falha_whom_{sistema.upper()}_{uf.upper()}_{grau}G_"
                    f"{digitos_proc}_{agora.strftime('%Y.%m.%d_%H.%M.%S.%f')}"
                )
                caminho_png = os.path.join(pasta_diagnostico, f"{nome_base}.png")
                _ajustar_tela_antes_do_print(page_whom)
                page_whom.screenshot(path=caminho_png, timeout=5000)
                print(f"  [WHOM EVIDENCIA] Print salvo em: {nome_base}.png")
        except Exception as e_shot:
            print(f"  [AVISO] Falha ao capturar print do Whom ({e_shot}).")

        motivo_busca = erro_selecao or f"Nenhuma opção utilizável corresponde a '{termo_busca}'."
        _registrar_falha_whom(motivo_busca, page=page_whom)
        print(f"  [WHOM] {motivo_busca} Evitando escolher uma opção ambígua.")
        if chave_config_whom and not registro_config_whom.get("termo") and _CALLBACK_CORRIGIR_BUSCA_WHOM:
            resposta_whom = _CALLBACK_CORRIGIR_BUSCA_WHOM({
                "sistema": sistema,
                "uf": uf,
                "grau": grau,
                "termo_busca": termo_busca_original,
                "termos_testados": candidatos_busca,
                "tentativas": 6,
            })
            if not isinstance(resposta_whom, dict):
                raise TypeError("O popup de correção do Whom deve retornar um dicionário.")
            acao_whom = str(resposta_whom.get("acao") or "pular").strip().lower()
            if acao_whom == "salvar":
                termo_corrigido = str(resposta_whom.get("termo") or "").strip()
                if not termo_corrigido:
                    print("  [WHOM] Grafia vazia recebida; não foi salva.")
                    return None
                config_whom = _carregar_configuracao_whom()
                config_whom["tribunais"][chave_config_whom] = {
                    "status": "corrigido",
                    "termo": termo_corrigido,
                }
                _salvar_configuracao_whom(config_whom)
                _log_etapa_whom(
                    f"[WHOM] Grafia salva para próximas execuções: '{termo_corrigido}'. Refazendo a busca."
                )
                return acessar_portal_whom(
                    context,
                    termo_busca_original,
                    filtro_extra=filtro_extra,
                    forcar_indisponiveis=forcar_indisponiveis,
                    sistema=sistema,
                    uf=uf,
                    grau=grau,
                    numero_processo=numero_processo,
                    cliente=cliente,
                    fluxo=fluxo,
                    candidatos_adicionais=candidatos_adicionais,
                    preservar_paginas=preservar_paginas,
                )
            if acao_whom == "ausente":
                config_whom = _carregar_configuracao_whom()
                chave_ausencia = chave_config_whom or _chave_ausencia_whom(sistema, uf)
                config_whom["tribunais"][chave_ausencia] = {"status": "ausente"}
                _salvar_configuracao_whom(config_whom)
                _log_etapa_whom(f"[WHOM] Tribunal {sistema.upper()} {uf.upper()} ({grau}ºG) marcado como inexistente e salvo.")
                return _StatusWhom("STATUS_SEM_TRIBUNAL")
            if acao_whom != "pular":
                raise ValueError(f"Ação desconhecida no popup de busca Whom: {acao_whom}")
            _log_etapa_whom("[WHOM] Busca pulada sem salvar alteração.")
        return None

    # Item 8: aprende e persiste a combinação de acesso que funcionou,
    # para que as próximas execuções não repitam todas as tentativas.
    if chave_config_whom and termo_escolhido:
        termo_salvo_atual = str(registro_config_whom.get("termo") or "").strip()
        if termo_salvo_atual != termo_escolhido:
            try:
                config_whom = _carregar_configuracao_whom()
                config_whom["tribunais"][chave_config_whom] = {
                    "status": "aprendido",
                    "termo": termo_escolhido,
                }
                _salvar_configuracao_whom(config_whom)
                _log_etapa_whom(
                    f"[WHOM] Combinação de acesso salva para as próximas execuções: '{termo_escolhido}'."
                )
            except Exception as e_salvar_whom:
                _log_etapa_whom(
                    f"[WHOM AVISO] Não foi possível salvar a combinação de acesso: {e_salvar_whom}"
                )

    status_bolinha = _detectar_cor_status_opcao_whom(opcao_escolhida)
    if status_bolinha in ("AMARELO", "VERMELHO", "DESCONHECIDO") and not (
        forcar_indisponiveis and status_bolinha in ("AMARELO", "VERMELHO")
    ):
        evidencia = _registrar_falha_whom(
            f"Status Whom {status_bolinha} para '{termo_busca}'; consulta não iniciada.",
            page=page_whom,
        )
        try:
            page_whom.keyboard.press("Escape")
        except Exception:
            pass
        if status_bolinha == "AMARELO":
            print(f"  [WHOM - BOLINHA AMARELA] '{termo_busca}' com instabilidade. Pulando e guardando no checkpoint...")
            return _StatusWhom("STATUS_AMARELO", evidencia)
        if status_bolinha == "DESCONHECIDO":
            print(f"  [WHOM - STATUS DESCONHECIDO] '{termo_busca}' não foi classificado com segurança; pulando para evitar consulta em sistema possivelmente indisponível.")
            return _StatusWhom("STATUS_DESCONHECIDO", evidencia)
        print(f"  [WHOM - BOLINHA VERMELHA] '{termo_busca}' indisponivel. Registrando relatorio nao pesquisado...")
        return _StatusWhom("STATUS_VERMELHO", evidencia)
    if forcar_indisponiveis and status_bolinha in ("AMARELO", "VERMELHO"):
        print(f"  [WHOM] Forçando tentativa em '{termo_busca}' apesar do status {status_bolinha}.")

    try:
        opcao_escolhida.evaluate("el => el.scrollIntoView({block: 'nearest', inline: 'nearest'})")
        opcao_escolhida.click(timeout=4000)
    except Exception:
        opcao_escolhida.evaluate("el => el.click()")
    page_whom.wait_for_timeout(300)

    def _clicar_btn_acessar_whom():
        btn_atual = page_whom.locator("button[data-testid='AccessForm-submit'], button:has-text('Acessar')").locator("visible=true").first
        try:
            btn_atual.evaluate("el => el.scrollIntoView({block: 'center', inline: 'nearest'})")
            btn_atual.click(timeout=4000)
        except Exception:
            btn_atual.evaluate("el => el.click()")

    termo_whom_lower = str(termo_busca or "").lower()
    eh_projudi_am = "projudi" in termo_whom_lower and ("tjam" in termo_whom_lower or re.search(r"\bAM\b", termo_whom_lower, re.IGNORECASE) is not None)
    pagina_tribunal = None
    portal_pronto = False

    for tentativa_auth in range(3):
        try:
            page_whom.bring_to_front()
        except Exception:
            pass
        if tentativa_auth > 0:
            try:
                _btn_chk = page_whom.locator("button[data-testid='AccessForm-submit'], button:has-text('Acessar')").locator("visible=true").first
                _precisa_reselecionar = (_btn_chk.count() == 0 or _btn_chk.is_disabled())
            except Exception:
                _precisa_reselecionar = True
            if _precisa_reselecionar and termo_escolhido:
                try:
                    input_busca.click(force=True, timeout=3000)
                    input_busca.fill("")
                    input_busca.fill(termo_escolhido)
                    page_whom.wait_for_timeout(350)
                    if page_whom.locator(seletor_listbox).locator("visible=true").count() == 0:
                        input_busca.fill("")
                        input_busca.press_sequentially(termo_escolhido, delay=20)
                        page_whom.wait_for_timeout(450)
                    _ops_vis = page_whom.locator(seletor_listbox).locator("visible=true")
                    _ops = [_ops_vis.nth(i) for i in range(_ops_vis.count())]
                    _op_nova, _ = _selecionar_opcao_whom(_ops, termo_escolhido, filtro_extra)
                    if _op_nova is not None:
                        try:
                            _op_nova.evaluate("el => el.scrollIntoView({block: 'nearest', inline: 'nearest'})")
                            _op_nova.click(timeout=4000)
                        except Exception:
                            _op_nova.evaluate("el => el.click()")
                        page_whom.wait_for_timeout(300)
                except Exception:
                    pass
        paginas_antes = set(context.pages)
        pagina_tribunal = None
        try:
            with context.expect_page(timeout=12000) as nova_aba_info:
                _clicar_btn_acessar_whom()
                page_whom.wait_for_timeout(500)
                _tratar_limite_acesso_simultaneo_whom(page_whom)
            pagina_tribunal = nova_aba_info.value
        except Exception:
            _tratar_limite_acesso_simultaneo_whom(page_whom)
            page_whom.wait_for_timeout(1500)
            paginas_novas = set(context.pages) - paginas_antes
            if paginas_novas:
                pagina_tribunal = list(paginas_novas)[0]
            else:
                for pagina_existente in context.pages:
                    try:
                        url_ex = pagina_existente.url.lower()
                        if pagina_existente != page_whom and ("jus.br" in url_ex or "redirect" in url_ex):
                            pagina_tribunal = pagina_existente
                            break
                    except Exception:
                        continue
            if pagina_tribunal is None:
                if tentativa_auth < 2:
                    _log_etapa_whom(
                        f"[WHOM RETRY] O acesso de '{termo_busca}' não abriu nova aba na tentativa "
                        f"{tentativa_auth + 1}/3; tentando acessar novamente..."
                    )
                    page_whom.wait_for_timeout(1500)
                    continue
                _registrar_falha_whom(
                    f"O acesso de '{termo_busca}' não abriu uma aba judicial.",
                    page=page_whom,
                )
                print("  [WHOM] O acesso nao abriu nova aba nem reutilizou aba judicial.")
                return None

        instalar_aceite_dialogo(pagina_tribunal)

        _log_etapa_whom("[WHOM] Aguardando autenticacao Doc9 e carregamento do tribunal...")
        fim_redirect = time.time() + (180 if eh_projudi_am else 120)
        inicio_espera_portal = time.monotonic()
        perguntou_lento = False
        portal_pronto = False
        inicio_falha_auth = None
        inicio_destino_confirmado = None
        trouxe_frente_destino = False
        tentar_novamente_auth = False
        while time.time() < fim_redirect:
            if stop_event and stop_event.is_set():
                _fechar_tentativa_acesso(pagina_tribunal)
                return None
            _tratar_limite_acesso_simultaneo_whom(page_whom)
            if eh_projudi_am:
                for pagina_candidata in context.pages:
                    try:
                        if pagina_candidata != page_whom and "projudi" in pagina_candidata.url.lower():
                            pagina_tribunal = pagina_candidata
                            break
                    except Exception:
                        continue
            url_atual = pagina_tribunal.url.lower()

            dominios_judiciais = ("jus.br", "projudi", "eproc", "pje", "esaj")
            destino_confirmado = "projudi" in url_atual if eh_projudi_am else any(d in url_atual for d in dominios_judiciais)
            if "chrome-extension://" not in url_atual and destino_confirmado:
                if inicio_destino_confirmado is None:
                    inicio_destino_confirmado = time.monotonic()
                if not trouxe_frente_destino:
                    trouxe_frente_destino = True
                    try:
                        pagina_tribunal.bring_to_front()
                    except Exception:
                        pass
                try:
                    txt_pg = (pagina_tribunal.locator("body").inner_text(timeout=800) or "").lower()
                except Exception:
                    txt_pg = ""
                try:
                    estado_documento = pagina_tribunal.evaluate("document.readyState")
                    tem_interface = pagina_tribunal.locator(
                        "input, button, form, main, table, iframe, [role='main']"
                    ).count() > 0
                except Exception:
                    estado_documento = ""
                    tem_interface = False
                ainda_gateway = (
                    "aguarde enquanto conectamos" in txt_pg
                    or "acessando com certificado digital" in txt_pg
                    or "verificando permissões de acesso" in txt_pg
                    or "criando conexão segura" in txt_pg
                    or ("eproc" in url_atual and "externo_controlador.php" in url_atual)
                )
                tela_interna_pronta = (
                    (time.monotonic() - inicio_destino_confirmado) >= 6.0
                    and any(k in url_atual for k in ("quadroaviso", "listview", "painel", "consultaprocesso"))
                )
                if (
                    not ainda_gateway
                    and (estado_documento in ("interactive", "complete") or tela_interna_pronta)
                    and (len(txt_pg.strip()) >= 20 or tem_interface)
                ):
                    portal_pronto = True
                    break

            try:
                partes_gw = [pagina_tribunal.locator("body").inner_text(timeout=800) or ""]
                for _fr_gw in pagina_tribunal.frames:
                    if _fr_gw != pagina_tribunal.main_frame:
                        try:
                            if _fr_gw.is_detached():
                                continue
                            _u_gw = str(getattr(_fr_gw, "url", "") or "").strip().lower()
                            if not _u_gw or _u_gw.startswith(("about:", "chrome-extension:", "javascript:", "data:")):
                                continue
                            if any(k in _u_gw for k in ("recaptcha", "google.com", "gstatic.com", "hcaptcha.com", "cloudflare.com")):
                                continue
                            partes_gw.append(_fr_gw.locator("body").inner_text(timeout=400) or "")
                        except Exception:
                            pass
                txt_gateway = "\n".join(p for p in partes_gw if p)
            except Exception:
                txt_gateway = ""
            txt_gw_norm = normalizar_texto(txt_gateway)
            falha_auth_visivel = False
            if (
                not destino_confirmado
                and "FALHANAAUTENTICACAO" in txt_gw_norm
                and (
                    "SUPORTETECNICOESPECIALIZADO" in txt_gw_norm
                    or "ENTRAREMCONTATO" in txt_gw_norm
                    or "PROBLEMAPERSISTIR" in txt_gw_norm
                )
            ):
                try:
                    status_dom_auth = pagina_tribunal.evaluate(
                        """() => {
                            const vis = (el) => {
                                if (!el) return false;
                                if (el.closest('[aria-hidden="true"]')) return false;
                                const cs = getComputedStyle(el);
                                if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') <= 0.05) return false;
                                const r = el.getBoundingClientRect();
                                return r.width > 0 && r.height > 0;
                            };
                            const cands = Array.from(document.querySelectorAll('h1,h2,h3,h4,p,span,div,button'));
                            const falhaVis = cands.some(el => {
                                if (!vis(el)) return false;
                                const t = (el.innerText || '').trim().toLowerCase();
                                return t.includes('falha na autenticação') || t.includes('falha na autenticacao');
                            });
                            const emProgresso = cands.some(el => {
                                if (!vis(el) || el.children.length > 2) return false;
                                const t = (el.innerText || '').toLowerCase();
                                return t.includes('aguarde enquanto conectamos') || t.includes('criando conexão segura');
                            });
                            return { falhaVis, emProgresso };
                        }"""
                    ) or {}
                    falha_auth_visivel = bool(status_dom_auth.get("falhaVis")) and not bool(status_dom_auth.get("emProgresso"))
                except Exception:
                    falha_auth_visivel = True
            limite_falha_auth = 6.0
            if falha_auth_visivel:
                if inicio_falha_auth is None:
                    inicio_falha_auth = time.monotonic()
                elif (time.monotonic() - inicio_falha_auth) >= limite_falha_auth:
                    if tentativa_auth < 1:
                        _log_etapa_whom(
                            f"[WHOM RETRY] 'Falha na Autenticação' na {tentativa_auth + 1}ª tentativa para '{termo_busca}'; "
                            "fechando aba e tentando novamente..."
                        )
                        _fechar_tentativa_acesso(pagina_tribunal)
                        try:
                            page_whom.bring_to_front()
                        except Exception:
                            pass
                        page_whom.wait_for_timeout(1500)
                        tentar_novamente_auth = True
                        break
                    _log_etapa_whom(
                        f"[WHOM ERRO] Tela 'Falha na Autenticação' confirmada após {int(limite_falha_auth)}s para '{termo_busca}'."
                    )
                    evidencia_auth = _registrar_falha_whom(
                        f"Falha na Autenticação exibida pelo Whom/Doc9 ao abrir '{termo_busca}'.",
                        page=pagina_tribunal,
                    )
                    _fechar_tentativa_acesso(pagina_tribunal)
                    if str(fluxo or "").strip().upper() == "AGRO":
                        return None
                    return _StatusWhom("STATUS_FALHA_AUTENTICACAO", evidencia_auth)
            else:
                inicio_falha_auth = None

            if (
                not perguntou_lento
                and not falha_auth_visivel
                and "FALHANAAUTENTICACAO" not in txt_gw_norm
                and (time.monotonic() - inicio_espera_portal) >= 60.0
                and _CALLBACK_PORTAL_LENTO_WHOM is not None
                and sistema
                and uf
            ):
                perguntou_lento = True
                try:
                    continuar_esperando = bool(
                        _CALLBACK_PORTAL_LENTO_WHOM({
                            "sistema": sistema,
                            "uf": uf,
                            "grau": grau,
                            "termo_busca": termo_busca,
                            "decorrido": int(time.monotonic() - inicio_espera_portal),
                            "url": url_atual,
                        })
                    )
                except Exception:
                    continuar_esperando = True
                if continuar_esperando:
                    _log_etapa_whom(
                        f"[WHOM] Usuário escolheu continuar aguardando '{termo_busca}' (+90s)."
                    )
                    fim_redirect = max(fim_redirect, time.time() + 90)
                else:
                    UFS_PULADAS_TEMPORARIAMENTE[(str(sistema).strip().upper(), str(uf).strip().upper())] = True
                    _fechar_tentativa_acesso(pagina_tribunal)
                    _log_etapa_whom(
                        f"[WHOM] Usuário optou por pular {sistema.upper()} {uf.upper()} para o próximo tribunal nesta execução."
                    )
                    return _StatusWhom("STATUS_PULAR_TRIBUNAL")

            if watchdog_ativo_expirou():
                raise RuntimeError("TIMEOUT_PROCESSO_60S")
            time.sleep(0.5)

        if tentar_novamente_auth:
            continue
        break

    if not portal_pronto:
        _registrar_falha_whom(
            f"O portal de '{termo_busca}' não ficou pronto dentro do prazo; consulta não iniciada.",
            page=pagina_tribunal,
        )
        _fechar_tentativa_acesso(pagina_tribunal)
        _log_etapa_whom(
            f"[WHOM ERRO] O portal de '{termo_busca}' não ficou pronto em "
            f"{180 if eh_projudi_am else 120}s; consulta não iniciada."
        )
        return None

    pagina_tribunal.bring_to_front()
    try:
        pagina_tribunal.wait_for_load_state("domcontentloaded", timeout=12000)
    except Exception:
        pass

    try:
        btn_sessao_tab = pagina_tribunal.locator(
            "button:has-text('Prosseguir'), button:has-text('Continuar'), input[value*='Prosseguir'], input[value*='Continuar']"
        ).locator("visible=true").first
        if btn_sessao_tab.count() > 0:
            texto_pg = (pagina_tribunal.locator("body").inner_text() or "").lower()
            if "simult" in texto_pg or "sess" in texto_pg or "acesso" in texto_pg:
                print("  [PJE] Confirmando aviso de sessao simultanea na aba do tribunal...")
                btn_sessao_tab.click(force=True)
                pagina_tribunal.wait_for_load_state("domcontentloaded", timeout=8000)
    except Exception:
        pass

    _log_etapa_whom(f"[OK] Tribunal pronto: {pagina_tribunal.url}")
    return pagina_tribunal


def _limpar_texto_documento_para_resumo(texto_bruto: str) -> str:
    if not texto_bruto:
        return ""

    texto = re.sub(r"Ícone de [^\n.;,]+", " ", texto_bruto, flags=re.IGNORECASE)
    texto = re.sub(r"\b\d+\s+de\s+\d+\b", " ", texto, flags=re.IGNORECASE)
    texto = re.sub(r"Zoom autom[aá]tico", " ", texto, flags=re.IGNORECASE)
    texto = re.sub(r"Juntado por [^\n]+?\d{2}:\d{2}:\d{2}", " ", texto, flags=re.IGNORECASE)
    texto = re.sub(
        r"(?:Este documento [ée] c[óo]pia do original[^\n.]*[.\n]?|"
        r"Para conferir o original,?\s*acesse o site[^\n.]*[.\n]?|"
        r"Este documento est[áa] assinado digitalmente[^\n.]*[.\n]?|"
        r"N[ãa]o foi poss[íi]vel verificar algumas assinaturas[^\n.]*[.\n]?|"
        r"Exibir assinaturas[^\n.]*[.\n]?|"
        r"Assinatura v[áa]lida[^\n]*|Protocolado em[^\n]*|"
        r"Assinado digitalmente por[^\n]*|Documento assinado digitalmente[^\n]*|"
        r"ICP-Brasil[^\n]*|C[óo]digo de verifica[çc][ãa]o[^\n]*|N[úu]mero do documento[:\s]*\d{10,}[^\n]*)",
        " ",
        texto,
        flags=re.IGNORECASE,
    )
    texto = re.split(
        r"(?:Assinado eletronicamente por|Documento assinado eletronicamente|Este documento foi assinado|Este documento est[áa] assinado|Confer[êe]ncia de documento)",
        texto, maxsplit=1, flags=re.IGNORECASE,
    )[0]

    linhas_brutas = [re.sub(r"\s+", " ", raw_linha).strip() for raw_linha in texto.split("\n")]
    linhas_nao_vazias = [l for l in linhas_brutas if l]
    # PDFs diagramados podem vir com 1-2 palavras por linha; não descartar preposições/artigos curtos.
    pdf_quebrado_por_palavra = (
        len(linhas_nao_vazias) >= 6
        and sum(1 for l in linhas_nao_vazias if len(l.split()) <= 2) >= len(linhas_nao_vazias) * 0.5
    )

    linhas_limpas = []
    for l in linhas_nao_vazias:
        if not pdf_quebrado_por_palavra and len(l) <= 2 and not re.search(r"[a-zA-ZÀ-ÿ0-9§ºª°%]", l):
            continue
        # Remove mensagens de conexão/internet do portal
        if _eh_mensagem_conexao(l):
            continue
        # Remove linhas de juntada (não são informações relevantes)
        if re.search(r"^JUNTADA\s+", l, re.IGNORECASE):
            continue
        # Remove títulos escritos letra por letra (ex.: "C E R T I D Ã O").
        tokens_l = l.split()
        if len(tokens_l) >= 4 and all(len(t) == 1 and t.isalpha() for t in tokens_l):
            continue
        if re.search(
            r"^(PODER JUDICI[ÁA]RIO|CONSELHO NACIONAL DE JUSTI[ÇC]A|TRIBUNAL DE JUSTI[ÇC]A|"
            r"TJ[A-Z]{2}\b|\d+[ªºa]\s*VARA|COMARCA DE|CEP[:\s]|Telefone[:\s]|Fone[:\s]|"
            r"Site[:\s]|E-?mail[:\s]|www\.|https?://|Rua\s+|Av\.\s+|Avenida\s+|"
            r"N[ÚU]MERO DO PROCESSO|PROCESSO\s*N|Autos[:\s]|CLASSE(?:\s+JUDICIAL)?[:\s]|A[ÇC][ÃA]O(?:\s+DE)?[:\s]|"
            r"POLO\s+(?:ATIVO|PASSIVO)|AUTOR(?:A|ES)?[:\s]|R[ÉE]U(?:S)?[:\s]|"
            r"EXEQUENTE[:\s]|EXECUTAD[OA][:\s]|REQUERENTE[:\s]|REQUERID[OA][:\s]|"
            r"P[áa]gina \d+|Num\.\s*\d+|fls\.\s*[\d\.]+|PJe\s*-|SISBAJUD$|CNJ$|"
            r"UNIDADE[:\s]|"
            r"AUTOS\s*(?:N[ºº]\s*\d+|DO\s+PROCESSO)?|PROCESSO\s*:?\s*(?:N[ºº]\s*)?\d|"
            r"DISTRIBU[AÇÃO]?|DISTRIBU[AÇÃO]?\s+AUTOM[AÁTICO]?|"
            r"RELAT[ÓO]RIO|DECIS[AÃO]|DESPACHO|DESPACHO\s+DE\s+MER[OÔ]?\s*EXPEDIENTE|"
            r"INTIMA[AÇÃO]?|CITA[AÇÃO]?|MANIFESTA[AÇÃO]?|CONTRA[AÇÃO]?|"
            r"RECURSO|APELA[AÇÃO]?|AGRAVO|EMBARG[AO]|RECLAMA[AÇÃO]?|"
            r"EXCE[AÇÃO]?|REPLICA|TR[ÊÊS]\s*DIAS|PRAZO|SEGUNDO|TERCEIRO|QUARTO|QUINTO|"
            r"SEXTO|SÉTIMO|OITAVO|NONO|D[ÉE]CIMO|PRIMEIRO|SEGUNDO\s+GRAU|"
            r"JU[ÍI]Z|DESEMBARG[AO]|PROMOTOR|PROCURADOR|ADVOGADO|DEFENSOR|"
            r"SUBCE[AÇÃO]?|INTERESSADO|TERCEIRO\s+INTERESSADO|"
            r"SUCESS[AO]|HABILITA[AÇÃO]?|INTERVEN[AÇÃO]?|ASSIST[AÊNCIA]?|"
            # "CE\b" (e não "CE") para não apagar linhas como CERTIDÃO/CERTIFICO.
            r"CE\b|"
            r"LIMINAR|TUTELA|ANTECIPA[AÇÃO]?|SEGURAN[AÇA]|MANDADO|SEQUESTRO|"
            r"INDISPONIBIL[AÇÃO]?|BLOQUEIO|PENHORA|ARREMATA[AÇÃO]?|LEIL[AO]|"
            r"ADMINISTRADOR[AO]?|SÍNDICO|MASSA|FAL[AÊNCIA]|RECUPERA[AÇÃO]?|"
            r"FALÊNCIA|EXTIN[AÇÃO]?|JULG[AO]|PROCEDENTE|IMPROCEDENTE|"
            r"EXTINTO|ACOLH[AO]|REJEIT[AO]|CONCED[AO]|INDEFER[AO]|DEFER[AO]|"
            r"HOMOLOG[AO]|DECIS[AO]|DESPACHO|DECIS[AO]\s+INTERLOC[ÓO]RIA|"
            r"SENTEN[AÇA]|AC[ÓO]RD[AO]|DECIS[AO]\s+MONOCR[AÁTICO]|COLEGIADO|"
            r"TURMA|CÂMARA|SEÇ[AO]|PLEN[AO]|ÓRGÃO\s+ESPECIAL|"
            r"CORTE\s+ESPECIAL|PRESID[ÊE]NCIA|VICE-PRESID[ÊE]NCIA|"
            r"CORREGEDOR[AO]?|AUDITOR[AO]?|MINIST[AO]|PROCURADOR[AO]\s+GERAL|"
            r"ATO\s+NORMATIVO|RESOLU[AÇÃO]?|PORTARIA|EDITAL|AVISO|COMUNIC[AÃO]?|"
            r"NOTIFIC[AÃO]?|CIENT[AI]?|CIENTIFIC[AO]?|DISPONIBILIZ[AO]|"
            r"DISPONIBILIZADO|NO\s+DJ|NO\s+DIÁRIO|ELETRÔNICO|ELETRÔNICA|"
            r"DISPONIBILIZADO\s+NO|DISPONIBILIZADA\s+NO|PUBLIC[AÇÃO]?|"
            r"PUBLICADO|PUBLICADA|EM\s+\d{2}/\d{2}/\d{4}|EM\s+\d{1,2}\s+de\s+[A-ZÇa-zç]+\s+de\s+\d{4})",
            l, re.IGNORECASE,
        ):
            continue
        linhas_limpas.append(l)

    texto_unificado = re.sub(r"\s+", " ", " ".join(linhas_limpas)).strip()
    if not texto_unificado:
        texto_unificado = re.sub(r"\s+", " ", texto).strip()

    m_inline_cab = re.search(
        r"(?:E-?mail:\s*\S+|CEP:\s*[\d\.\-]+|PROCESSO\s+N[\.\º°:]?\s*[\d\.\-\/]+.*?(?:R[ÉE]U|EXECUTAD[OA]|REQUERID[OA]):\s*[^.\n]{3,60})",
        texto_unificado[:550], re.IGNORECASE,
    )
    if m_inline_cab and len(texto_unificado) > m_inline_cab.end() + 40:
        texto_unificado = texto_unificado[m_inline_cab.end():].strip(" -–:.")

    return texto_unificado


def _limpar_e_resumir_texto_documento(texto_bruto: str, tipo_doc: str = "") -> str:
    texto_unificado = _limpar_texto_documento_para_resumo(texto_bruto)
    if not texto_unificado:
        return ""

    texto_upper = texto_unificado.upper()
    tipo_upper = (tipo_doc or "").upper()

    if "RECIBO DE PROTOCOLAMENTO" in texto_upper or "VALOR A BLOQUEAR" in texto_upper or "DADOS DO BLOQUEIO" in texto_upper:
        partes_sis = []
        m_sit = re.search(r"Situa[çc][ãa]o da solicita[çc][ãa]o:\s*(.+?)(?=N[úu]mero do protocolo|Data/hora|Valor|$)", texto_unificado, re.IGNORECASE)
        m_val = re.search(r"Valor a Bloquear:\s*(R\$\s*[\d\.,]+(?:\s*\([^\)]+\))?)", texto_unificado, re.IGNORECASE)
        m_prot = re.search(r"N[úu]mero do protocolo:\s*(\d+)", texto_unificado, re.IGNORECASE)
        if m_sit:
            partes_sis.append(f"Situação: {m_sit.group(1).strip()[:120]}")
        if m_val:
            partes_sis.append(f"Valor a Bloquear: {m_val.group(1).strip()}")
        if m_prot:
            partes_sis.append(f"Protocolo: {m_prot.group(1).strip()}")
        if partes_sis:
            return "Recibo SISBAJUD - " + " | ".join(partes_sis)

    if "CERTID" in tipo_upper or "CERTIFICO" in texto_upper or "CERTIFICA-SE" in texto_upper:
        m_cert = re.search(
            r"\b(Certific[oa](?:-se)?(?:\s+e\s+dou\s+f[ée])?\b.*)",
            texto_unificado, re.IGNORECASE,
        )
        if m_cert:
            return m_cert.group(1).strip()[:350]

    marcadores_conclusao = list(re.finditer(
        r"\b(ANTE O EXPOSTO|DIANTE DO EXPOSTO|ISSO POSTO|POSTO ISSO|PELO EXPOSTO|EM FACE DO EXPOSTO|DO EXPOSTO|ISTO POSTO)\b",
        texto_unificado, re.IGNORECASE,
    ))
    if marcadores_conclusao:
        return texto_unificado[marcadores_conclusao[-1].start():].strip()[:380]

    marcadores_decisao = list(re.finditer(
        r"\b(DECIDO|JULGO\s+(?:PROCEDENTE|IMPROCEDENTE|PARCIALMENTE|EXTINTO)|DEFIRO|INDEFIRO|HOMOLOGO|CONCEDO|DETERMINO|ACOLHO|REJEITO|INTIME-SE)\b",
        texto_unificado, re.IGNORECASE,
    ))
    if marcadores_decisao:
        trecho_dec = texto_unificado[marcadores_decisao[-1].start():].strip()
        if len(trecho_dec) >= 40:
            return trecho_dec[:380]
        return texto_unificado[marcadores_decisao[0].start():].strip()[:380]

    m_ped = re.search(r"\b(DOS PEDIDOS|DO PEDIDO|REQUER(?:-SE)?\s+A\s+V\.?\s*EXA|DIANTE DO EXPOSTO|ANTE O EXPOSTO)\b", texto_unificado, re.IGNORECASE)
    if m_ped:
        return texto_unificado[m_ped.start():].strip()[:350]

    m_corpo = re.search(r"\b(Vistos(?:,?\s*etc\.?)?|Trata-se|Cuida-se|Em face do)\b", texto_unificado, re.IGNORECASE)
    if m_corpo:
        return texto_unificado[m_corpo.start():].strip()[:350]

    return texto_unificado[:350]


def _formatar_resultado_scan_ia(dados_scan: dict) -> str:
    if not isinstance(dados_scan, dict):
        return ""
    resumo = str(dados_scan.get("resumo_andamento") or "").strip()
    if not resumo:
        return ""

    tipo_doc = str(dados_scan.get("tipo_documento") or "").strip()
    dt_def = str(dados_scan.get("data_deferimento_ou_decretacao") or "").strip()
    aj = str(dados_scan.get("administrador_judicial") or "").strip()
    cita_santander = bool(dados_scan.get("menciona_santander"))

    partes = []
    if tipo_doc and tipo_doc.lower() not in ("outros", "despacho de mero expediente"):
        partes.append(f"[{tipo_doc}]")
    partes.append(resumo)
    if dt_def and dt_def.lower() not in ("não consta", "nao consta"):
        partes.append(f"(Deferimento/Decretação: {dt_def})")
    if aj and aj.lower() not in ("não consta", "nao consta"):
        partes.append(f"(AJ: {aj})")
    if cita_santander:
        partes.append("[Menciona Santander]")

    return " ".join(partes).strip()


def _resumir_documento_local(texto: str, tipo_processo: str = "") -> str:
    modulo = str(tipo_processo or _MODULO_ATUAL or "").strip().upper()
    palavras_pertinentes = []
    if modulo == "RJ":
        palavras_pertinentes = PALAVRAS_PERTINENTES_COMUNS + PALAVRAS_PERTINENTES_RJ
    elif modulo == "FL":
        palavras_pertinentes = PALAVRAS_PERTINENTES_COMUNS + PALAVRAS_PERTINENTES_FL

    texto_limpo = _limpar_texto_documento_para_resumo(texto)
    if not texto_limpo:
        return ""

    from resumidor_local import resumir_texto

    resumo = resumir_texto(
        texto_limpo,
        palavras_pertinentes=palavras_pertinentes,
        normalizador=normalizar_texto,
    )
    if not resumo:
        return ""

    # Remove mensagem de conexão que possa ter escapado dos filtros anteriores
    if _eh_mensagem_conexao(resumo):
        return ""

    # Adiciona as palavras-chave encontradas ao final do resumo para evidência
    texto_norm = normalizar_texto(texto_limpo)
    palavras_encontradas = []
    for p in palavras_pertinentes:
        p_norm = normalizar_texto(p)
        if p_norm and p_norm in texto_norm:
            palavras_encontradas.append(p)

    if palavras_encontradas:
        chaves = ", ".join(dict.fromkeys(palavras_encontradas))
        resumo = f"{resumo} [Palavras-chave: {chaves}]"

    return resumo


def _texto_parece_corrompido(texto: str = "", resumo: str = "") -> bool:
    """Detecta texto extraído por pypdf com codificação/fonte quebrada."""
    res_l = str(resumo or "").lower()
    if any(
        t in res_l
        for t in (
            "ilegível", "ilegivel", "falha na codificação", "falha na codificacao",
            "caracteres corrompidos", "texto corrompido", "não é possível ler",
            "nao e possivel ler",
        )
    ):
        return True
    amostra = str(texto or "")[:2000]
    if len(amostra) >= 80:
        estranhos = sum(
            1 for ch in amostra
            if ch == "\ufffd" or (ord(ch) < 32 and ch not in "\n\r\t") or ord(ch) > 0x024F
        )
        if (estranhos / len(amostra)) > 0.18:
            return True
    return False


def analisar_scan_pdf_com_ia(
    pdf_bytes: bytes = b"",
    caminho_pdf: str = "",
    tipo_doc: str = "",
    modulo: str = "",
    nome_empresa: str = "",
) -> tuple[str, str]:
    """Lê PDF escaneado via Gemini quando a marcação 'Usar IA Gemini' está ativa.

    Retorna (resumo_andamento, data_ato). Retorna ('', '') se a IA estiver
    desabilitada ou se houver falha, preservando o fallback manual.
    """
    if ia_google is None or not ia_google.ia_disponivel():
        return "", ""
    dados_pdf = bytes(pdf_bytes or b"")
    if not dados_pdf and caminho_pdf and os.path.exists(caminho_pdf):
        try:
            with open(caminho_pdf, "rb") as f:
                dados_pdf = f.read()
        except Exception as e_read:
            print(f"  [AVISO GEMINI SCAN] Falha ao ler PDF em disco ({caminho_pdf}): {e_read}")
            return "", ""
    if not dados_pdf:
        return "", ""
    mod = str(modulo or _MODULO_ATUAL or "").strip().upper()
    try:
        res = ia_google.analisar_pdf_scan_rj_fl(
            dados_pdf,
            tipo_processo=mod,
            nome_empresa=nome_empresa,
        ) or {}
        resumo = str(res.get("resumo_andamento") or "").strip()
        data_ato = str(res.get("data_ato") or "").strip()
        if resumo:
            print(f"  [SCAN GEMINI] {tipo_doc or 'Documento'} -> {resumo[:140]!r}")
            return resumo, data_ato
    except Exception as e_scan:
        msg_scan = str(e_scan or "")
        if "INVALID_ARGUMENT" in msg_scan or "400" in msg_scan:
            print(f"  [AVISO GEMINI SCAN] PDF rejeitado pela API (400 INVALID_ARGUMENT); mantendo IA ativa para os próximos: {msg_scan[:140]}")
        else:
            ia_google.confirmar_fallback_sem_api("leitura de scan", e_scan)
    return "", ""


def _frames_seguros_portal(pagina, permitir_viewer: bool = False, apenas_mesma_origem: bool = True) -> list:
    """Retorna apenas frames seguros da página, ignorando frames vazios, about:blank e CAPTCHAs terceiros."""
    if pagina is None:
        return []
    try:
        if pagina.is_closed():
            return []
        main_fr = pagina.main_frame
    except Exception:
        return []
    url_base = str(getattr(pagina, "url", "") or "").strip()
    host_base = ""
    try:
        host_base = urllib.parse.urlparse(url_base).netloc.lower()
    except Exception:
        host_base = ""
    terceiros_ignorar = ("recaptcha", "google.com", "gstatic.com", "hcaptcha.com", "cloudflare.com", "ntp.msn.com")
    seguros = []
    vistos = set()
    candidatos = [main_fr]
    try:
        for fr in pagina.frames:
            if fr is not main_fr and fr != main_fr:
                candidatos.append(fr)
    except Exception:
        pass
    for fr in candidatos:
        if fr is None or id(fr) in vistos:
            continue
        vistos.add(id(fr))
        if fr is not main_fr and fr != main_fr:
            try:
                if fr.is_detached():
                    continue
            except Exception:
                continue
            u = str(getattr(fr, "url", "") or "").strip().lower()
            if not u or u.startswith(("about:", "chrome-extension:", "javascript:", "data:", "blob:")):
                continue
            if any(t in u for t in terceiros_ignorar):
                continue
            if not permitir_viewer and ("viewer.html" in u or "/pdfjs/" in u):
                continue
            if apenas_mesma_origem and host_base:
                try:
                    host_fr = urllib.parse.urlparse(u).netloc.lower()
                    if host_fr and host_fr != host_base:
                        continue
                except Exception:
                    continue
        seguros.append(fr)
    return seguros


def analisar_documento_tela_com_ia(
    aba_detalhes,
    tipo_doc: str = "",
    modulo: str = "",
    nome_empresa: str = "",
) -> tuple[str, str]:
    """Fallback exclusivo com IA Gemini quando o download binário do PDF falha no navegador.

    1) Tenta extrair texto direto do PDF.js (getTextContent) nos frames.
    2) Tenta extrair texto do iframe/painel do documento (a própria IA filtra lixo de interface).
    3) Captura screenshot focado no visualizador e envia para o Gemini Vision.
    """
    if aba_detalhes is None or ia_google is None or not ia_google.ia_disponivel():
        return "", ""
    mod = str(modulo or _MODULO_ATUAL or "").strip().upper()
    try:
        aba_detalhes.bring_to_front()
    except Exception:
        pass
    print(f"  [DOC IA TELA] Extraindo conteúdo de '{tipo_doc or 'Documento'}' na tela...")
    frames = _frames_seguros_portal(aba_detalhes, permitir_viewer=True, apenas_mesma_origem=True)

    # 1. Tenta extrair o texto real do PDF direto do PDFViewerApplication (PDF.js)
    texto_pdfjs = ""
    for fr in frames:
        try:
            txt_js = fr.evaluate(r"""async () => {
                const app = window.PDFViewerApplication;
                const pdf = app && app.pdfDocument;
                if (!pdf || !pdf.numPages) return '';
                const startPag = (app && app.page && app.page >= 1 && app.page <= pdf.numPages) ? app.page : 1;
                const endPag = Math.min(pdf.numPages, startPag + 4);
                const deadline = Date.now() + 6000;
                const partes = [];
                for (let i = startPag; i <= endPag; i++) {
                    if (Date.now() > deadline) break;
                    const page = await pdf.getPage(i);
                    const content = await page.getTextContent();
                    const str = (content.items || []).map(it => it.str || '').join(' ').trim();
                    if (str) partes.push(str);
                }
                return partes.join('\n');
            }""")
            if txt_js and len(txt_js.strip()) >= 40:
                texto_pdfjs = txt_js.strip()
                break
        except Exception:
            continue

    if texto_pdfjs:
        resumo_pdfjs = resumir_texto_documento_pje(
            texto_pdfjs,
            tipo_doc=tipo_doc,
            modulo=mod,
            nome_empresa=nome_empresa,
        )
        if resumo_pdfjs:
            print(f"  [DOC PDF.JS GEMINI] {tipo_doc or 'Documento'} -> {resumo_pdfjs[:140]!r}")
            return resumo_pdfjs, ""

    # 2. Tenta extrair texto do iframe / container do documento (Gemini filtra lixo de interface)
    texto_html = ""
    for fr in frames:
        for sel in ("#detalheDocumento", "#conteudoDocumento", "body"):
            try:
                if sel == "body" and fr == aba_detalhes.main_frame:
                    continue
                loc = fr.locator(sel).first
                if loc.count() == 0:
                    continue
                txt = (loc.inner_text(timeout=800) or "").strip()
                if len(txt) >= 80:
                    texto_html = txt
                    break
            except Exception:
                continue
        if texto_html:
            break

    if texto_html:
        resumo_html = resumir_texto_documento_pje(
            texto_html,
            tipo_doc=tipo_doc,
            modulo=mod,
            nome_empresa=nome_empresa,
        )
        if resumo_html:
            print(f"  [DOC HTML GEMINI] {tipo_doc or 'Documento'} -> {resumo_html[:140]!r}")
            return resumo_html, ""

    # 3. Captura screenshot focado no visualizador do documento (ou da aba) e envia para o Gemini Vision
    print(f"  [DOC IA TELA] Capturando imagem do visualizador para Gemini Vision...")
    png_bytes = b""
    for sel_vis in ("#detalheDocumento", "iframe[src*='pdf'], iframe[src*='documento'], embed, object", "canvas"):
        try:
            alvo = aba_detalhes.locator(sel_vis).first
            if alvo.count() > 0 and alvo.is_visible():
                png_bytes = alvo.screenshot(type="png", timeout=4000, animations="disabled")
                if png_bytes:
                    break
        except Exception:
            continue
    if not png_bytes:
        try:
            png_bytes = aba_detalhes.screenshot(type="png", timeout=4000, animations="disabled")
        except Exception as e_shot:
            print(f"  [AVISO GEMINI TELA] Falha ao capturar tela do documento: {e_shot}")
            return "", ""

    if not png_bytes:
        return "", ""

    try:
        res = ia_google.analisar_imagem_documento_ia(
            png_bytes,
            tipo_doc=tipo_doc,
            modulo=mod,
            nome_empresa=nome_empresa,
        ) or {}
        resumo = str(res.get("resumo_andamento") or "").strip()
        data_ato = str(res.get("data_ato") or "").strip()
        if resumo:
            print(f"  [DOC TELA GEMINI] {tipo_doc or 'Documento'} -> {resumo[:140]!r}")
            return resumo, data_ato
    except Exception as e_vis:
        ia_google.confirmar_fallback_sem_api("leitura visual de documento na tela", e_vis)
    return "", ""


def resumir_texto_documento_pje(
    texto_extraido: str, tipo_doc: str = "", modulo: str = "", nome_empresa: str = ""
) -> str:
    """Resume o texto do PDF do PJe com a mesma regra do painel lateral.

    Quando a opção 'Usar IA Gemini' está marcada, usa o Gemini 3.5 Flash Lite
    calibrado no padrão do escritório, com fallback automático para a regra local.
    """
    texto_extraido = str(texto_extraido or "").strip()
    if not texto_extraido:
        return ""
    pulsar_watchdog_progresso(f"Resumindo documento: {tipo_doc or 'Documento'}")
    mod = str(modulo or _MODULO_ATUAL or "").strip().upper()
    if len(texto_extraido) >= 40 and ia_google is not None and ia_google.ia_disponivel():
        try:
            resumo_ia = ia_google.resumir_texto_juridico_ia(
                texto_extraido,
                tipo_doc=tipo_doc,
                modulo=mod,
                nome_empresa=nome_empresa,
            )
            if resumo_ia:
                pulsar_watchdog_progresso(f"Resumo IA concluído: {tipo_doc or 'Documento'}")
                print(f"  [RESUMO GEMINI] {tipo_doc or 'Documento'} ({len(texto_extraido)} chars) -> {resumo_ia[:140]!r}")
                return resumo_ia
        except Exception as e_ia:
            ia_google.confirmar_fallback_sem_api("resumo de documento", e_ia)
    resumo_existente = _limpar_e_resumir_texto_documento(texto_extraido, tipo_doc)
    if len(texto_extraido) >= 40 and mod in ("RJ", "FL"):
        if re.match(
            r"^(?:Recibo SISBAJUD|Certific[ao]\b|Ante o Exposto\b|Diante do Exposto\b|"
            r"Isso Posto\b|Posto Isso\b|Pelo Exposto\b|Em Face do Exposto\b|"
            r"Do Exposto\b|Isto Posto\b|Decido\b|Julgo\b|Defiro\b|Indefiro\b|"
            r"Homologo\b|Concedo\b|Determino\b|Acolho\b|Rejeito\b|Intime-se\b)",
            resumo_existente,
            re.IGNORECASE,
        ):
            print(f"  [RESUMO AUDITORIA] {tipo_doc or 'Documento'} ({len(texto_extraido)} chars) -> {resumo_existente[:140]!r}")
            return resumo_existente
        texto_limpo_local = _limpar_texto_documento_para_resumo(texto_extraido) or texto_extraido
        resumo_local = _resumir_documento_local(texto_limpo_local, mod)
        resumo_final = resumo_local or resumo_existente
        print(f"  [RESUMO AUDITORIA] {tipo_doc or 'Documento'} ({len(texto_extraido)} chars) -> {resumo_final[:140]!r}")
        return resumo_final
    print(f"  [RESUMO AUDITORIA] {tipo_doc or 'Documento'} ({len(texto_extraido)} chars) -> {resumo_existente[:140]!r}")
    return resumo_existente


def _extrair_texto_pdf_temporario(pdf_bytes: bytes, timeout_seg: float = 8.0) -> str:
    if not pdf_bytes or pypdf is None:
        return ""
    if len(pdf_bytes) > 20 * 1024 * 1024:
        print("  [AVISO PDF LOCAL] PDF excede o limite de 20 MB; usando fallback de texto do navegador.")
        return ""

    caminho_pdf = ""
    script_leitura = (
        "import sys, pypdf\n"
        "leitor = pypdf.PdfReader(sys.argv[1])\n"
        "total = len(leitor.pages)\n"
        "indices = list(range(total)) if total <= 25 else sorted(set([0, 1, 2, 3, 4, total // 2 - 1, total // 2, total // 2 + 1, total - 5, total - 4, total - 3, total - 2, total - 1]))\n"
        "texto = '\\n'.join(leitor.pages[i].extract_text() or '' for i in indices if 0 <= i < total)\n"
        "sys.stdout.buffer.write(texto.encode('utf-8', errors='replace'))\n"
    )
    try:
        with tempfile.NamedTemporaryFile(prefix="pje_pdf_", suffix=".pdf", delete=False) as arquivo:
            arquivo.write(pdf_bytes)
            caminho_pdf = arquivo.name

        print(
            f"  [PDF LOCAL] Arquivo temporario baixado ({len(pdf_bytes) // 1024} KB); "
            "extraindo texto do arquivo."
        )
        resultado = subprocess.run(
            [sys.executable, "-c", script_leitura, caminho_pdf],
            capture_output=True,
            timeout=timeout_seg,
            check=False,
        )
        if resultado.returncode != 0:
            detalhe = resultado.stderr.decode("utf-8", errors="replace").strip()
            print(f"  [AVISO PDF LOCAL] pypdf falhou ao ler o arquivo: {detalhe[:300] or 'sem detalhe'}.")
            return ""

        texto = resultado.stdout.decode("utf-8", errors="replace").strip()
        print(f"  [PDF LOCAL OK] {len(texto)} caractere(s) extraido(s) do arquivo.")
        return texto
    except subprocess.TimeoutExpired:
        print(
            f"  [AVISO PDF LOCAL] pypdf excedeu {timeout_seg:.0f}s; "
            "tentando o texto do navegador."
        )
        return ""
    except OSError as erro:
        print(f"  [AVISO PDF LOCAL] Falha ao criar ou ler o arquivo temporario: {erro}.")
        return ""
    finally:
        if caminho_pdf:
            try:
                os.remove(caminho_pdf)
            except FileNotFoundError:
                pass
            except OSError as erro:
                print(f"  [AVISO PDF LOCAL] Nao foi possivel remover o arquivo temporario: {erro}.")


# =============================================================================
# SISTEMA DE APRENDIZADO DE XPATHS PARA DOWNLOAD DE PDF
# =============================================================================
_XPATH_PDF_ARQUIVO = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "xpaths_pdf_aprendidos.json",
)
_PDF_XPATH_LEARNED = {}  # Chave: (sistema, uf, grau) -> xpath


def _carregar_xpaths_pdf_aprendidos() -> None:
    """Carrega XPaths de download de PDF salvos em disco."""
    if not os.path.exists(_XPATH_PDF_ARQUIVO):
        return
    try:
        with open(_XPATH_PDF_ARQUIVO, "r", encoding="utf-8") as arq:
            dados = json.load(arq)
        if isinstance(dados, dict):
            for chave_str, xp in dados.items():
                partes = str(chave_str).split("|")
                if len(partes) == 3 and xp:
                    _PDF_XPATH_LEARNED[(partes[0].lower(), partes[1].upper(), partes[2])] = str(xp)
    except Exception as e:
        print(f"  [AVISO XPATH PDF] Falha ao carregar {_XPATH_PDF_ARQUIVO}: {e}")


def _salvar_xpaths_pdf_aprendidos() -> None:
    """Persiste os XPaths aprendidos em disco para reutilização nas próximas execuções."""
    try:
        dados = {
            f"{sis}|{uf_up}|{g}": xp
            for (sis, uf_up, g), xp in sorted(_PDF_XPATH_LEARNED.items())
            if xp
        }
        with open(_XPATH_PDF_ARQUIVO, "w", encoding="utf-8") as arq:
            json.dump(dados, arq, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"  [AVISO XPATH PDF] Falha ao salvar {_XPATH_PDF_ARQUIVO}: {e}")


_carregar_xpaths_pdf_aprendidos()


def _normalizar_xpath_ou_html(valor: str) -> str:
    """Aceita XPath puro ou outerHTML colado pelo usuário e converte em seletor Playwright."""
    txt = str(valor or "").strip()
    if not txt:
        return ""
    if txt.startswith("<"):
        m_tag = re.match(r"<\s*([a-zA-Z0-9_-]+)", txt)
        tag = m_tag.group(1) if m_tag else "*"
        m_id = re.search(r"""\bid\s*=\s*(['"])(.*?)\1""", txt, re.IGNORECASE)
        if m_id and m_id.group(2).strip():
            val_id = m_id.group(2).strip().replace("'", "\\'")
            return f"xpath=//{tag}[@id='{val_id}']"
        m_name = re.search(r"""\bname\s*=\s*(['"])(.*?)\1""", txt, re.IGNORECASE)
        if m_name and m_name.group(2).strip():
            val_name = m_name.group(2).strip().replace("'", "\\'")
            return f"xpath=//{tag}[@name='{val_name}']"
        m_title = re.search(r"""\btitle\s*=\s*(['"])(.*?)\1""", txt, re.IGNORECASE)
        if m_title and m_title.group(2).strip():
            val_title = m_title.group(2).strip().replace("'", "\\'")
            return f"xpath=//{tag}[@title='{val_title}']"
        m_href = re.search(r"""\bhref\s*=\s*(['"])(.*?)\1""", txt, re.IGNORECASE)
        if m_href and m_href.group(2).strip() and m_href.group(2).strip() != "#":
            val_href = m_href.group(2).strip().replace("'", "\\'")
            return f"xpath=//{tag}[contains(@href, '{val_href}')]"
    if txt.startswith("xpath="):
        return txt
    if txt.startswith("/") or txt.startswith("("):
        return f"xpath={txt}"
    return txt


def _obter_xpath_pdf_padrao(sistema: str, uf: str, grau: str) -> str | None:
    """Retorna o XPath genérico de download de PDF para cada tribunal."""
    sis = str(sistema).strip().lower()
    uf_up = str(uf).strip().upper()
    g = str(grau).strip()
    
    chave = (sis, uf_up, g)
    if chave in _PDF_XPATH_LEARNED:
        return _PDF_XPATH_LEARNED[chave]
    
    # XPaths genéricos por tribunal
    if sis == "pje":
        # PJe padrão - botão "Download" no painel lateral (inclui detalheDocumento:download de MA/PI)
        return "xpath=//a[@id='detalheDocumento:download' or contains(text(), 'Download') or contains(@title, 'Download') or contains(@alt, 'Download')]"
    elif sis == "eproc":
        # eProc - botão de download no visualizador
        return "xpath=//button[contains(@class, 'download') or contains(@title, 'Download')]//span[contains(text(), 'Download')]/.."
    elif sis == "esaj":
        # ESAJ - não tem botão, usa URL do iframe/embed/object
        return None
    elif sis == "projudi":
        # Projudi - abre em nova aba, intercepta response
        return None
    
    return None


def _registrar_xpath_pdf_aprendido(sistema: str, uf: str, grau: str, xpath: str) -> None:
    """Registra e persiste em disco o XPath/outerHTML aprendido para download de PDF."""
    sis = str(sistema).strip().lower()
    uf_up = str(uf).strip().upper()
    g = str(grau).strip()
    xpath_norm = _normalizar_xpath_ou_html(xpath)
    if not xpath_norm:
        return
    _PDF_XPATH_LEARNED[(sis, uf_up, g)] = xpath_norm
    _salvar_xpaths_pdf_aprendidos()
    print(f"  [XPATH PDF APRENDIDO] {sis.upper()} {uf_up} {g}ºG: {xpath_norm}")


def _coletar_xpath_download_pdf(
    aba_detalhes,
    sistema: str,
    uf: str,
    grau: str,
    cliente: str,
    numero_processo: str,
    callback_coletar=None,
) -> str | None:
    """
    Tenta coletar XPath ou outerHTML do botão de download via callback interativo.
    Se callback_coletar for fornecido, chama ele para abrir dialogo de coleta.
    """
    if callback_coletar:
        try:
            info = {
                "sistema": sistema,
                "uf": uf,
                "grau": grau,
                "cliente": cliente,
                "numero_processo": numero_processo,
                "tipo_ref": "PDF_DOWNLOAD",
                "passos_existentes": [],
            }
            resultado = callback_coletar(info)
            if resultado and resultado.get("xpath"):
                xpath_norm = _normalizar_xpath_ou_html(resultado["xpath"])
                if xpath_norm:
                    _registrar_xpath_pdf_aprendido(sistema, uf, grau, xpath_norm)
                    return xpath_norm
        except Exception as e:
            print(f"  [AVISO XPATH] Falha ao coletar XPath: {e}")
    return None


def _baixar_e_ler_pdf_obrigatorio(
    aba_detalhes,
    frames: list,
    fim_limite: float,
    xpath_download: str = None,
    pdf_url: str = None,
    cliente: str = "",
    numero_processo: str = "",
    id_mov: str = "",
    pasta_download_pdf: str = None,
    sistema: str = "",
    uf: str = "",
    grau: str = "",
    callback_coletar_xpath=None,
    permitir_popup_xpath: bool = True,
    pular_download: bool = False,
) -> tuple:
    """
    Baixa PDF obrigatoriamente e le localmente com pypdf.
    
    Nao ha fallback para leitura no navegador (PDF.js/textLayer).
    
    Retorna: (texto_extraido, is_scanned, caminho_pdf_salvo, erro)
    - texto_extraido: texto extraido (vazio se scan)
    - is_scanned: True se PDF nao tem texto extraivel (scan/imagem)
    - caminho_pdf_salvo: caminho do PDF salvo para revisao manual (se scan)
    - erro: mensagem de erro se falhou no download
    """
    if pypdf is None:
        return "", False, None, "pypdf nao disponivel"
    
    tamanho_maximo = 20 * 1024 * 1024
    pasta_pdf = pasta_download_pdf or PASTA_PDFS
    
    try:
        os.makedirs(pasta_pdf, exist_ok=True)
    except Exception:
        pass
    
    pdf_bytes = b""
    erro_download = None
    xpath_encontrado_na_tela = False

    def _tentar_baixar_por_xpath(xpath_alvo: str, etiqueta: str) -> bytes:
        nonlocal erro_download, xpath_encontrado_na_tela
        if not xpath_alvo:
            return b""
        xpath_norm = _normalizar_xpath_ou_html(xpath_alvo)
        ctx = aba_detalhes.context
        for frame in frames:
            restante_ms = int(max(0, (fim_limite - time.time()) * 1000))
            if restante_ms <= 0:
                erro_download = "Timeout aguardando download"
                return b""

            download_capturado = {"dl": None}
            paginas_abertas = []
            respostas_pdf = []

            def _aceitar_dlg(dlg):
                try:
                    dlg.accept()
                except Exception:
                    pass

            def _on_dl(dl):
                if download_capturado["dl"] is None:
                    download_capturado["dl"] = dl

            def _on_resp(resp):
                try:
                    ct = (resp.headers.get("content-type") or "").lower()
                    if "pdf" in ct or "octet-stream" in ct:
                        respostas_pdf.append(resp)
                except Exception:
                    pass

            def _on_pg(pg):
                try:
                    paginas_abertas.append(pg)
                    pg.on("dialog", _aceitar_dlg)
                    pg.on("download", _on_dl)
                    pg.on("response", _on_resp)
                except Exception:
                    pass

            try:
                botao = frame.locator(xpath_norm).first
                if botao.count() == 0 or not botao.is_visible():
                    continue
                xpath_encontrado_na_tela = True

                aba_detalhes.on("dialog", _aceitar_dlg)
                aba_detalhes.on("download", _on_dl)
                aba_detalhes.on("response", _on_resp)
                ctx.on("page", _on_pg)

                botao.click(timeout=min(5000, restante_ms))

                espera_fim = min(time.time() + 12.0, fim_limite)
                while time.time() < espera_fim:
                    if download_capturado["dl"] is not None:
                        break
                    resp_pronta = False
                    for r_cand in list(respostas_pdf):
                        try:
                            cd = (r_cand.headers.get("content-disposition") or "").lower()
                            if "attachment" in cd:
                                continue
                            corpo_cand = r_cand.body() or b""
                            if corpo_cand and b"%PDF" in corpo_cand[:1024]:
                                resp_pronta = True
                                break
                        except Exception:
                            continue
                    if resp_pronta:
                        break
                    aba_detalhes.wait_for_timeout(200)

                dl = download_capturado["dl"]
                if dl is not None:
                    try:
                        caminho = dl.path()
                        if caminho and os.path.getsize(caminho) <= tamanho_maximo:
                            with open(caminho, "rb") as f:
                                dados = f.read()
                            if b"%PDF" in dados[:1024]:
                                return dados
                    finally:
                        try:
                            dl.delete()
                        except Exception:
                            pass

                for resp in reversed(respostas_pdf):
                    try:
                        corpo = resp.body() or b""
                        if corpo and len(corpo) <= tamanho_maximo and b"%PDF" in corpo[:1024]:
                            return corpo
                    except Exception:
                        continue
            except Exception as e:
                erro_download = f"Falha no download via {etiqueta}: {e}"
            finally:
                for fn_off, ev_nome, alvo in (
                    (_aceitar_dlg, "dialog", aba_detalhes),
                    (_on_dl, "download", aba_detalhes),
                    (_on_resp, "response", aba_detalhes),
                    (_on_pg, "page", ctx),
                ):
                    try:
                        alvo.remove_listener(ev_nome, fn_off)
                    except Exception:
                        pass
                for pg_extra in paginas_abertas:
                    try:
                        if not pg_extra.is_closed():
                            pg_extra.close()
                    except Exception:
                        pass
        return b""

    # 1. Tentar download via XPath (se fornecido ou usar padrao)
    xpath_usar = xpath_download or _obter_xpath_pdf_padrao(sistema, uf, grau)
    if xpath_usar:
        pdf_bytes = _tentar_baixar_por_xpath(xpath_usar, "XPath")

    # 2. Tentar URL direta (iframe/embed/object) ANTES de abrir popup de XPath (ex.: ESAJ)
    if not pdf_bytes and pdf_url:
        if pdf_url.startswith("/"):
            try:
                u_base = urllib.parse.urlparse(aba_detalhes.url)
                pdf_url = f"{u_base.scheme}://{u_base.netloc}{pdf_url}"
            except Exception:
                pass
        
        if pdf_url.startswith("http"):
            for frame in frames:
                try:
                    resp = frame.context.request.get(pdf_url, timeout=10000)
                    if resp.ok and b"%PDF" in resp.body()[:2048]:
                        pdf_bytes = resp.body()
                        break
                except Exception:
                    continue

    # 3. Se ainda falhou e o botão NÃO foi encontrado na tela, tentar coletar XPath/outerHTML
    callback_usar = (callback_coletar_xpath or _obter_callback_coletar_xpath()) if permitir_popup_xpath else None
    if not pdf_bytes and not xpath_encontrado_na_tela and callback_usar and sistema and uf and grau:
        xpath_aprendido = _coletar_xpath_download_pdf(
            aba_detalhes, sistema, uf, grau, cliente, numero_processo, callback_usar
        )
        if xpath_aprendido:
            pdf_bytes = _tentar_baixar_por_xpath(xpath_aprendido, "XPath aprendido")
    
    if not pdf_bytes:
        return "", False, None, erro_download or "Nao foi possivel baixar o PDF"
    
    if len(pdf_bytes) > tamanho_maximo:
        return "", False, None, f"PDF excede {tamanho_maximo // (1024*1024)} MB"
    
    # 3. Extrair texto LOCALMENTE com pypdf (obrigatorio)
    texto_extraido = ""
    is_scanned = False
    caminho_pdf_salvo = None
    
    # Salvar PDF em arquivo temporario para leitura
    caminho_pdf = ""
    try:
        with tempfile.NamedTemporaryFile(prefix=f"{cliente}_{id_mov}_", suffix=".pdf", delete=False) as arquivo:
            arquivo.write(pdf_bytes)
            caminho_pdf = arquivo.name
        
        script_leitura = (
            "import sys, pypdf\n"
            "leitor = pypdf.PdfReader(sys.argv[1])\n"
            "total = len(leitor.pages)\n"
            "indices = list(range(total)) if total <= 25 else sorted(set([0, 1, 2, 3, 4, total // 2 - 1, total // 2, total // 2 + 1, total - 5, total - 4, total - 3, total - 2, total - 1]))\n"
            "texto = '\\n'.join(leitor.pages[i].extract_text() or '' for i in indices if 0 <= i < total)\n"
            "sys.stdout.buffer.write(texto.encode('utf-8', errors='replace'))\n"
        )
        
        resultado = subprocess.run(
            [sys.executable, "-c", script_leitura, caminho_pdf],
            capture_output=True,
            timeout=10.0,
            check=False,
        )
        
        if resultado.returncode == 0:
            texto_extraido = resultado.stdout.decode("utf-8", errors="replace").strip()
            print(f"  [PDF LOCAL OK] {len(texto_extraido)} caractere(s) extraido(s) do arquivo local.")
        else:
            print(f"  [AVISO PDF LOCAL] pypdf falhou: {resultado.stderr.decode('utf-8', errors='replace')[:300]}")
    
    except subprocess.TimeoutExpired:
        print(f"  [AVISO PDF LOCAL] pypdf excedeu timeout; PDF pode ser complexo.")
    except Exception as e:
        print(f"  [AVISO PDF LOCAL] Falha na leitura local: {e}")
    finally:
        if caminho_pdf:
            try:
                os.remove(caminho_pdf)
            except Exception:
                pass
    
    # 4. Detectar se PDF eh scan (sem texto extraivel)
    if not texto_extraido or len(texto_extraido.strip()) < 50:
        is_scanned = True
        print(f"  [SCAN DETECTADO] PDF sem texto extraivel ou texto muito curto ({len(texto_extraido)} chars).")
        
        # Salvar PDF na pasta de revisao para analise manual posterior
        try:
            pasta_revisao = os.path.join(pasta_pdf, "revisao_scans")
            os.makedirs(pasta_revisao, exist_ok=True)
            
            from datetime import datetime
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            nome_safe = re.sub(r"[^A-Za-z0-9_\-]", "_", (cliente or "CLIENTE")[:30])
            proc_safe = re.sub(r"[^A-Za-z0-9_\-]", "_", (numero_processo or "PROC")[:20])
            nome_arquivo = f"SCAN_{timestamp}_{nome_safe}_{proc_safe}_{id_mov}.pdf"
            caminho_pdf_salvo = os.path.join(pasta_revisao, nome_arquivo)
            
            with open(caminho_pdf_salvo, "wb") as f:
                f.write(pdf_bytes)
            
            print(f"  [SCAN SALVO] PDF salvo para revisao manual: {caminho_pdf_salvo}")
        except Exception as e:
            print(f"  [AVISO] Falha ao salvar PDF para revisao: {e}")
            caminho_pdf_salvo = None
    
    return texto_extraido, is_scanned, caminho_pdf_salvo, None


# =============================================================================
# FILA DE REVISAO DE PDFs ESCANEADOS
# =============================================================================
_SCAN_REVIEW_QUEUE = []


def adicionar_scan_para_revisao(
    cliente: str,
    numero_processo: str,
    id_mov: str,
    descricao: str,
    caminho_pdf: str,
    tribunal: str = "",
    uf: str = "",
    grau: str = "",
    modulo: str = "RJ",
) -> None:
    """Adiciona PDF escaneado na fila de revisao manual."""
    item = {
        "cliente": cliente,
        "numero_processo": numero_processo,
        "id_mov": id_mov,
        "descricao": descricao,
        "caminho_pdf": caminho_pdf,
        "tribunal": tribunal,
        "uf": uf,
        "grau": grau,
        "modulo": modulo,
        "timestamp": datetime.now().isoformat(),
    }
    _SCAN_REVIEW_QUEUE.append(item)
    print(f"  [FILA REVISAO] Adicionado: {cliente} - {numero_processo} - ID {id_mov}")


def obter_fila_revisao_scans() -> list:
    """Retorna a fila de PDFs escaneados para revisao manual."""
    return list(_SCAN_REVIEW_QUEUE)


def limpar_fila_revisao_scans() -> None:
    """Limpa a fila de revisao."""
    _SCAN_REVIEW_QUEUE.clear()


def _formatar_fila_revisao_scans_para_exibicao() -> str:
    """Formata a fila de revisao para exibicao no log/interface."""
    if not _SCAN_REVIEW_QUEUE:
        return "Nenhum PDF escaneado pendente de revisao."
    
    linhas = [f"=== FILA DE REVISAO - {len(_SCAN_REVIEW_QUEUE)} PDFs ESCANEADOS ==="]
    for i, item in enumerate(_SCAN_REVIEW_QUEUE, 1):
        linhas.append(f"\n{i}. Cliente: {item['cliente']}")
        linhas.append(f"   Processo: {item['numero_processo']}")
        linhas.append(f"   ID Mov: {item['id_mov']}")
        linhas.append(f"   Descricao: {item['descricao']}")
        linhas.append(f"   Tribunal: {item['tribunal']} {item['uf']} {item['grau']}G")
        linhas.append(f"   PDF: {item['caminho_pdf']}")
    linhas.append("\n" + "=" * 60)
    return "\n".join(linhas)


def _baixar_pdf_do_painel(
    aba_detalhes,
    frames: list,
    fim_limite: float,
    usar_xpath_download_pje: bool = False,
    xpath_download_personalizado: str = None,
    pasta_download_pdf: str = None,
) -> tuple:
    tamanho_maximo = 20 * 1024 * 1024

    # Garante que a pasta de PDFs existe
    pasta_pdf = pasta_download_pdf or PASTA_PDFS
    try:
        os.makedirs(pasta_pdf, exist_ok=True)
    except Exception:
        pass

    if usar_xpath_download_pje or xpath_download_personalizado:
        xpath_download = xpath_download_personalizado or "xpath=/html/body/div[1]/div[2]/div[2]/table/tbody/tr[2]/td/table/tbody/tr/td/form[2]/div[3]/div[2]/div[3]/ul/li[3]/a"
        for frame in frames:
            restante_ms = int(max(0, (fim_limite - time.time()) * 1000))
            if restante_ms <= 0:
                return b"", True

            download = None
            try:
                botao = frame.locator(xpath_download).first
                if botao.count() == 0 or not botao.is_visible():
                    continue

                with aba_detalhes.expect_download(timeout=min(5000, restante_ms)) as download_info:
                    botao.click(timeout=min(3000, restante_ms))
                download = download_info.value
                caminho = download.path()
                if not caminho:
                    print("  [AVISO DOWNLOAD PJe] O navegador nao disponibilizou o arquivo baixado; usando fallback.")
                    continue

                tamanho = os.path.getsize(caminho)
                if tamanho > tamanho_maximo:
                    print("  [AVISO DOWNLOAD PJe] PDF excede o limite de 20 MB; usando fallback.")
                    continue

                # Salva o PDF na pasta dedicada
                nome_arquivo = os.path.basename(caminho) or f"pdf_download_{int(time.time()*1000)}.pdf"
                caminho_final = os.path.join(pasta_pdf, nome_arquivo)
                try:
                    import shutil
                    shutil.copy2(caminho, caminho_final)
                except Exception:
                    # Se nao conseguir copiar, tenta ler diretamente
                    with open(caminho, "rb") as arquivo_pdf:
                        corpo = arquivo_pdf.read()
                    if b"%PDF" in corpo[:1024]:
                        print(f"  [DOWNLOAD PJe] PDF lido temporariamente ({len(corpo) // 1024} KB).")
                        return corpo, False
                    continue

                if b"%PDF" in open(caminho_final, "rb").read(1024):
                    print(f"  [DOWNLOAD PJe] PDF salvo em: {caminho_final}")
                    with open(caminho_final, "rb") as f:
                        return f.read(), False

                print("  [AVISO DOWNLOAD PJe] O botao nao retornou um PDF valido; usando fallback.")
            except PlaywrightTimeoutError:
                print("  [AVISO DOWNLOAD PJe] O XPath nao iniciou um download no tempo limite; usando fallback.")
            except (PlaywrightError, OSError) as erro:
                print(f"  [AVISO DOWNLOAD PJe] Falha ao baixar pelo XPath: {erro}; usando fallback.")
            finally:
                if download is not None:
                    try:
                        download.delete()
                    except (PlaywrightError, OSError) as erro:
                        print(f"  [AVISO DOWNLOAD PJe] Nao foi possivel remover o arquivo temporario: {erro}.")

    for frame in frames:
        restante_ms = int(max(0, (fim_limite - time.time()) * 1000))
        if restante_ms <= 0:
            return b"", True
        try:
            pdf_url = frame.evaluate(r"""() => {
                const els = document.querySelectorAll('iframe[src], embed[src], object[data]');
                for (const el of els) {
                    let u = el.getAttribute('src') || el.getAttribute('data') || '';
                    if (!u || u.startsWith('about:')) continue;
                    if (u.includes('file=')) {
                        const m = u.match(/[?&]file=([^&]+)/);
                        if (m) return decodeURIComponent(m[1]);
                    }
                    if (u.toLowerCase().includes('pdf') || u.toLowerCase().includes('documento') || u.toLowerCase().includes('binario')) {
                        return el.src || el.data || u;
                    }
                }
                return '';
            }""")
            if not pdf_url:
                continue
            if pdf_url.startswith("/"):
                base = urllib.parse.urlparse(aba_detalhes.url)
                pdf_url = f"{base.scheme}://{base.netloc}{pdf_url}"
            if not pdf_url.startswith("http"):
                continue

            restante_ms = int(max(0, (fim_limite - time.time()) * 1000))
            if restante_ms <= 0:
                return b"", True
            resposta = aba_detalhes.context.request.get(
                pdf_url,
                timeout=min(5000, restante_ms),
            )
            corpo = resposta.body() if resposta.ok else b""
            if b"%PDF" in corpo[:1024] and len(corpo) <= tamanho_maximo:
                return corpo, False
        except Exception:
            continue

    for frame in frames:
        restante_ms = int(max(0, (fim_limite - time.time()) * 1000))
        if restante_ms <= 0:
            return b"", True
        try:
            resultado = frame.evaluate(r"""async (timeoutMs) => {
                const expirou = {};
                const tarefa = (async () => {
                    const pdf = window.PDFViewerApplication && window.PDFViewerApplication.pdfDocument;
                    if (!pdf || !pdf.getData) return '';
                    const data = await pdf.getData();
                    if (!data || data.length === 0 || data.length > 20 * 1024 * 1024) return '';
                    let binary = '';
                    const chunk = 0x8000;
                    for (let i = 0; i < data.length; i += chunk) {
                        binary += String.fromCharCode.apply(null, data.subarray(i, i + chunk));
                    }
                    return btoa(binary);
                })();
                const dados = await Promise.race([
                    tarefa,
                    new Promise(resolve => setTimeout(() => resolve(expirou), timeoutMs))
                ]);
                return dados === expirou
                    ? { timeout: true, dados: '' }
                    : { timeout: false, dados };
            }""", restante_ms)
            if resultado.get("timeout"):
                return b"", True
            dados_b64 = resultado.get("dados") or ""
            if dados_b64:
                corpo = base64.b64decode(dados_b64)
                if b"%PDF" in corpo[:1024] and len(corpo) <= tamanho_maximo:
                    return corpo, False
        except Exception:
            continue

    return b"", False


def _salvar_pdf_painel_em_disco(
    pdf_bytes: bytes, nome_empresa: str = "", tipo_doc: str = ""
) -> str:
    if not pdf_bytes or b"%PDF" not in pdf_bytes[:2048]:
        return ""
    try:
        os.makedirs(PASTA_PDFS, exist_ok=True)
        emp_limpo = _sanitizar_nome_arquivo(nome_empresa or "cliente")[:35]
        doc_limpo = _sanitizar_nome_arquivo(tipo_doc or "documento")[:30]
        nome_arq = f"{emp_limpo}_{doc_limpo}_{int(time.time() * 1000)}.pdf"
        caminho_pdf = os.path.join(PASTA_PDFS, nome_arq)
        with open(caminho_pdf, "wb") as f_pdf:
            f_pdf.write(pdf_bytes)
        print(f"  [PDF SALVO] {caminho_pdf}")
        return caminho_pdf
    except Exception as e_pdf:
        print(f"  [AVISO PDF SALVO] Falha ao gravar PDF em disco: {e_pdf}")
        return ""


def capturar_print_revisao(
    page, sistema: str, uf: str, grau: str, numero_processo: str, cliente: str = ""
) -> str:
    if page is None:
        return ""
    try:
        if page.is_closed():
            return ""
        nome_pasta = "prints_revisao (TESTE)" if AMBIENTE_TESTE else "prints_revisao"
        pasta = os.path.join(os.path.dirname(os.path.abspath(__file__)), nome_pasta)
        os.makedirs(pasta, exist_ok=True)
        agora = datetime.now().strftime("%Y.%m.%d_%H.%M.%S.%f")
        digitos = extrair_apenas_digitos(numero_processo) or "sem_num"
        nome_base = _sanitizar_nome_arquivo(
            f"{sistema.upper()}_{uf.upper()}_{grau}G_{digitos}_{_sanitizar_nome_arquivo(cliente)[:25]}_{agora}"
        )
        caminho_png = os.path.join(pasta, f"{nome_base}.png")
        page.screenshot(path=caminho_png, timeout=5000)
        print(f"  [PRINT REVISAO] Salvo em: {caminho_png}")
        return caminho_png
    except Exception as e_print:
        print(f"  [AVISO PRINT REVISAO] Falha ao capturar print: {e_print}")
        return ""


def ler_conteudo_painel_lateral(
    aba_detalhes,
    tipo_doc: str = "",
    tipo_processo: str = "",
    nome_empresa: str = "",
    usar_xpath_download_pje: bool = False,
    info_extra: dict = None,
    cliente: str = "",
    numero_processo: str = "",
    id_mov: str = "",
    tribunal: str = "",
    uf: str = "",
    grau: str = "",
    sistema: str = "",
    callback_coletar_xpath=None,
    permitir_popup_xpath: bool = True,
    pular_download: bool = False,
) -> tuple:
    """
    Baixa PDF OBRIGATORIAMENTE e le LOCALMENTE com pypdf.
    
    NAO ha fallback para leitura no navegador (PDF.js, textLayer, etc).
    Se PDF for scan (sem texto extraivel), salva para revisao manual posterior.
    
    Retorna: (resumo_ou_texto, data_subtitulo)
    """
    data_subtitulo = ""
    texto_extraido = ""
    is_scanned = False
    pulsar_watchdog_progresso(f"Painel lateral {sistema or ''} {uf or ''} ID {id_mov or '-'}")
    caminho_pdf_salvo = ""
    
    try:
        cab_texto = aba_detalhes.locator("body").inner_text(timeout=1000)
        m_junt = re.search(r"(?:Juntado\s+por|liberado\s+nos\s+autos|Protocolado).*?\bem\s+(\d{2}/\d{2}/\d{4})", cab_texto, re.IGNORECASE)
        if m_junt:
            data_subtitulo = m_junt.group(1)
    except Exception:
        pass
    
    if not pular_download:
        # XPath do botao de download (PJe padrao MG)
        xpath_download = "xpath=/html/body/div[1]/div[2]/div[2]/table/tbody/tr[2]/td/table/tbody/tr/td/form[2]/div[3]/div[2]/div[3]/ul/li[3]/a" if usar_xpath_download_pje else None
        
        # Tentar obter URL do PDF via iframe/embed/object
        pdf_url = None
        frames_seguros = _frames_seguros_portal(aba_detalhes, permitir_viewer=False, apenas_mesma_origem=True)
        try:
            for f in frames_seguros:
                url = f.evaluate(r"""() => {
                    const els = document.querySelectorAll('iframe[src], embed[src], object[data]');
                    for (const el of els) {
                        let u = el.getAttribute('src') || el.getAttribute('data') || '';
                        if (!u || u.startsWith('about:')) continue;
                        if (u.toLowerCase().includes('pdf') || u.toLowerCase().includes('documento') || u.toLowerCase().includes('binario')) {
                            return el.src || el.data || u;
                        }
                    }
                    return '';
                }""")
                if url:
                    if "viewer.html" in url.lower() or "/pdfjs/" in url.lower():
                        try:
                            qs = urllib.parse.parse_qs(urllib.parse.urlparse(url).query)
                            for kq in ("file", "url", "src"):
                                vals = qs.get(kq) or []
                                if vals:
                                    url = urllib.parse.urljoin(str(getattr(aba_detalhes, "url", "") or ""), vals[0])
                                    break
                        except Exception:
                            pass
                    pdf_url = url
                    break
        except Exception:
            pass
        
        fim_painel = time.time() + 20.0
        
        # DOWNLOAD OBRIGATORIO + LEITURA LOCAL
        texto_extraido, is_scanned, caminho_pdf_salvo, erro = _baixar_e_ler_pdf_obrigatorio(
            aba_detalhes=aba_detalhes,
            frames=frames_seguros,
            fim_limite=fim_painel,
            xpath_download=xpath_download,
            pdf_url=pdf_url,
            cliente=nome_empresa,
            numero_processo=numero_processo,
            id_mov=id_mov,
            sistema=sistema,
            uf=uf,
            grau=grau,
            callback_coletar_xpath=callback_coletar_xpath,
            permitir_popup_xpath=permitir_popup_xpath,
        )
        
        if erro:
            print(f"  [ERRO PDF OBRIGATORIO] {erro}")
        
        # Salvar PDF no info_extra se disponivel
        if caminho_pdf_salvo and isinstance(info_extra, dict):
            info_extra["caminho_pdf"] = caminho_pdf_salvo

        # Se for scan e Gemini estiver ativo, tenta ler via IA antes de mandar para revisao manual
        if is_scanned and caminho_pdf_salvo:
            resumo_scan, data_ato_scan = analisar_scan_pdf_com_ia(
                caminho_pdf=caminho_pdf_salvo,
                tipo_doc=tipo_doc,
                modulo=tipo_processo,
                nome_empresa=nome_empresa,
            )
            if resumo_scan:
                return resumo_scan, (data_subtitulo or data_ato_scan)

        # Se for scan sem leitura pela IA, adicionar na fila de revisao manual
        if is_scanned and caminho_pdf_salvo:
            adicionar_scan_para_revisao(
                cliente=nome_empresa,
                numero_processo=numero_processo,
                id_mov=id_mov,
                descricao=tipo_doc,
                caminho_pdf=caminho_pdf_salvo,
                tribunal=tribunal,
                uf=uf,
                grau=grau,
                modulo=tipo_processo,
            )

        # Resumir texto extraido (mesma regra usada no PDF baixado pelo card)
        if texto_extraido:
            resumo = resumir_texto_documento_pje(
                texto_extraido, tipo_doc, tipo_processo, nome_empresa=nome_empresa
            )
            return resumo, data_subtitulo

    # Fallback via Gemini (HTML ou screenshot do documento na tela) quando download falha
    if ia_google is not None and ia_google.ia_disponivel():
        resumo_tela, data_tela = analisar_documento_tela_com_ia(
            aba_detalhes,
            tipo_doc=tipo_doc,
            modulo=tipo_processo,
            nome_empresa=nome_empresa,
        )
        if resumo_tela:
            return resumo_tela, (data_subtitulo or data_tela)

    # PDF scan sem IA disponivel - retorna aviso
    if is_scanned:
        return "[PDF ESCANEADO - AGUARDANDO REVISAO MANUAL] " + (tipo_doc or "Documento"), data_subtitulo
    
    return "", data_subtitulo


# =============================================================================
# FLUXO PJe
# =============================================================================
def preparar_tela_consulta_pje(page, uf: str, grau: str='1', numero_processo: str='', cliente: str='', stop_event=None, retomar_event=None, aguardar_retomada_cb=None, timeout_captcha: float=TIMEOUT_CAPTCHA_PADRAO_SEG, erros_detalhados: list=None):
    return _delegar_ao_pje('preparar_tela_consulta_pje', **locals())




def consultar_processo_pje(
    page,
    numero_processo: str,
    uf: str,
    grau: str = "1",
    ultimo_id_word: str = None,
    cliente: str = "Não informado",
    stop_event=None,
    retomar_event=None,
    aguardar_retomada_cb=None,
    timeout_captcha: float = TIMEOUT_CAPTCHA_PADRAO_SEG,
    erros_detalhados: list = None,
    somente_validar: bool = False,
    resultado_validacao: dict | None = None,
    ultima_data_word: str = None,
    ids_checkpoint: list = None,
) -> tuple:
    return _delegar_ao_pje('consultar_processo_pje', **locals())




# =============================================================================
# FLUXO e-SAJ MS (MENU 3 TRAÇOS, DIGITAÇÃO COM MÁSCARA, PASTA DIGITAL FLS.)
# =============================================================================
def _navegar_menu_esaj_para_grau(page, uf: str, grau: str) -> bool:
    """Wrapper compatível; implementação específica no módulo esaj."""
    import esaj
    return esaj._navegar_menu_esaj_para_grau(page, uf, grau)


def _preencher_processo_unificado_esaj(page, digitos: str) -> None:
    """Wrapper compatível; implementação específica no módulo esaj."""
    import esaj
    return esaj._preencher_processo_unificado_esaj(page, digitos)


def consultar_processo_esaj_ms(
    page, numero_processo: str, grau: str = "1", ultima_fls_word: str = None,
    cliente: str = "Não informado",
) -> tuple:
    """Wrapper compatível; consulta especializada implementada em esaj.py."""
    import esaj
    return esaj.consultar_processo_esaj_ms(
        page, numero_processo, grau, ultima_fls_word, cliente,
        extrair_apenas_digitos=extrair_apenas_digitos,
        registrar_falha_localizacao_extracao=registrar_falha_localizacao_extracao,
        MSGS_NAO_ENCONTRADO=MSGS_NAO_ENCONTRADO,
        normalizar_para_comparacao=normalizar_para_comparacao,
        ler_conteudo_painel_lateral=ler_conteudo_painel_lateral,
        verificar_palavras_pertinentes=verificar_palavras_pertinentes,
        _MODULO_ATUAL=_MODULO_ATUAL,
    )


# =============================================================================
# MOTOR DE RECEITAS DINÂMICAS E FALLBACK OUTROS SISTEMAS
# =============================================================================
def _criar_captcha_cb_receita(
    uf: str,
    grau: str,
    numero_processo: str,
    cliente: str,
    stop_event=None,
    retomar_event=None,
    aguardar_2fa_cb=None,
    timeout_captcha: float = TIMEOUT_CAPTCHA_PADRAO_SEG,
    erros_detalhados: list = None,
):
    """Seção B7: callback executado antes de cada passo/clique da receita."""
    def _captcha_cb(pagina_receita):
        st_cf = tratar_cloudflare_se_presente(
            pagina_receita,
            uf,
            grau,
            numero_processo,
            cliente,
            stop_event=stop_event,
            retomar_event=retomar_event,
            aguardar_retomada_cb=aguardar_2fa_cb,
            timeout_espera=timeout_captcha,
        )
        if st_cf in ("TIMEOUT", "PULADO"):
            _registrar_falha_captcha_ou_cf(
                "receita", uf, grau, numero_processo, cliente, st_cf, page=pagina_receita, erros_detalhados=erros_detalhados
            )
            return st_cf

        st_cap = tratar_captcha_formulario_pje(
            pagina_receita,
            uf,
            grau,
            stop_event=stop_event,
            retomar_event=retomar_event,
            aguardar_retomada_cb=aguardar_2fa_cb,
            timeout_espera=timeout_captcha,
        )
        if st_cap == "TIMEOUT":
            _registrar_falha_captcha_ou_cf(
                "receita", uf, grau, numero_processo, cliente, "TIMEOUT", page=pagina_receita, erros_detalhados=erros_detalhados
            )
            return "TIMEOUT"
        if not st_cap:
            return "PARADO"
        return True

    return _captcha_cb


def _normalizar_sistema_word(sistema: str) -> str:
    return re.sub(r"[\s-]+", "", str(sistema or "").strip().upper())


def _obter_referencia_word_por_sistema(
    proc_info: dict, sistema: str, grau: str
) -> dict:
    referencias = proc_info.get("referencias_sistemas") or {}
    sistema_ref = _normalizar_sistema_word(sistema)
    referencia_sistema = referencias.get(sistema_ref) or {}
    referencia_grau = referencia_sistema.get(str(grau).strip()) or {}
    return referencia_grau if isinstance(referencia_grau, dict) else {}


def _obter_id_word_por_grau(
    proc_info: dict, grau: str, sistema: str = None
) -> str | None:
    referencias = proc_info.get("referencias_sistemas") or {}
    if sistema and referencias:
        return _obter_referencia_word_por_sistema(proc_info, sistema, grau).get("id")

    grau_str = str(grau).strip()
    if grau_str == "1":
        if proc_info.get("ultimo_id_1g"):
            return proc_info.get("ultimo_id_1g")
        if not proc_info.get("ultimo_id_2g") and proc_info.get("tipo") != "RECURSO":
            return proc_info.get("ultimo_id")
        return None
    if proc_info.get("ultimo_id_2g"):
        return proc_info.get("ultimo_id_2g")
    if not proc_info.get("ultimo_id_1g") and proc_info.get("tipo") == "RECURSO":
        return proc_info.get("ultimo_id")
    return None


def _obter_fls_word_por_grau(
    proc_info: dict, grau: str, sistema: str = None
) -> str | None:
    referencias = proc_info.get("referencias_sistemas") or {}
    if sistema and referencias:
        return _obter_referencia_word_por_sistema(proc_info, sistema, grau).get("fls")

    return (
        proc_info.get("ultima_fls_1g") if str(grau).strip() == "1"
        else proc_info.get("ultima_fls_2g")
    ) or proc_info.get("ultima_fls")


def _obter_data_word_por_grau(
    proc_info: dict, grau: str, sistema: str = None
) -> str | None:
    data_cand = None
    if sistema:
        data_cand = _obter_referencia_word_por_sistema(
            proc_info, sistema, grau
        ).get("data")

    if not data_cand:
        grau_str = str(grau).strip()
        if grau_str == "1":
            if proc_info.get("ultima_data_1g"):
                data_cand = proc_info.get("ultima_data_1g")
            elif not proc_info.get("ultima_data_2g") and proc_info.get("tipo") != "RECURSO":
                data_cand = proc_info.get("ultima_data")
        else:
            if proc_info.get("ultima_data_2g"):
                data_cand = proc_info.get("ultima_data_2g")
            elif not proc_info.get("ultima_data_1g") and proc_info.get("tipo") == "RECURSO":
                data_cand = proc_info.get("ultima_data")

    return _escolher_data_mais_recente(data_cand, proc_info.get("ultima_data_geral"))


def tentar_consulta_por_receita(
    page,
    sistema: str,
    uf: str,
    grau: str,
    numero_processo: str,
    proc_info: dict = None,
    cliente: str = "",
    gravar_se_ausente: bool = False,
    aguardar_2fa_cb=None,
    retomar_event=None,
    stop_event=None,
    finalizar_gravacao_event=None,
    status_gravacao_cb=None,
    solicitar_receita_cb=None,
    resultado_extracao: dict = None,
    timeout_captcha: float = TIMEOUT_CAPTCHA_PADRAO_SEG,
    erros_detalhados: list = None,
    xpath_download_pdf: str = None,
    pasta_download_pdf: str = None,
) -> bool:
    if resultado_extracao is None:
        resultado_extracao = {}
    proc_info = proc_info or {}

    reg = obter_registro_receita(sistema, uf, grau)
    passos = reg.get("passos") or []
    incompleta = bool(reg.get("incompleta", False))

    if reg.get("sem_mais_movimentacao"):
        resultado_extracao["sem_mais_movimentacao"] = True
        print(f"  [{sistema.upper()} {uf} {grau}ºG] Receita marcada sem mais movimentações para percorrer.")
        return True

    if not passos and gravar_se_ausente:
        if solicitar_receita_cb is not None:
            resp = solicitar_receita_cb({
                "sistema": sistema,
                "uf": uf,
                "grau": grau,
                "cliente": cliente,
                "numero_processo": numero_processo,
                "passos_existentes": [],
                "tipo_ref": "ID",
            })
            modo_resp = resp.get("modo", "pular")
            if modo_resp == "sem_mais_movimentacao":
                passos_fim = [{"acao": "SEM_MAIS_MOVIMENTACAO", "descricao": "Sem mais movimentações", "xpath": "", "frame_path": [], "fallback": {}}]
                salvar_receita_tribunal(sistema, uf, grau, passos_fim, incompleta=False, sem_mais_movimentacao=True)
                resultado_extracao["sem_mais_movimentacao"] = True
                return True
            elif modo_resp == "manual":
                passos = resp.get("passos") or []
                salvar_receita_tribunal(sistema, uf, grau, passos, incompleta=False, tipo_ref_word=resp.get("tipo_ref", "ID"))
            elif modo_resp == "gravar_visual":
                passos = gravar_receita_interativa(
                    page=page,
                    sistema=sistema,
                    uf=uf,
                    grau=grau,
                    stop_event=stop_event,
                    finalizar_event=finalizar_gravacao_event,
                    status_gravacao_cb=status_gravacao_cb,
                )
        else:
            passos = gravar_receita_interativa(
                page=page,
                sistema=sistema,
                uf=uf,
                grau=grau,
                stop_event=stop_event,
                finalizar_event=finalizar_gravacao_event,
                status_gravacao_cb=status_gravacao_cb,
            )

    if not passos:
        return False

    ultimo_id_word = _obter_id_word_por_grau(proc_info, grau, sistema)
    ultima_fls_word = _obter_fls_word_por_grau(proc_info, grau, sistema)
    ultima_data_word = _obter_data_word_por_grau(proc_info, grau, sistema)
    resultado_extracao.setdefault("cliente", cliente or "")
    resultado_extracao.setdefault("numero_processo", numero_processo or "")
    resultado_extracao.setdefault("uf", uf or "")
    resultado_extracao.setdefault("grau", str(grau or ""))

    captcha_cb = _criar_captcha_cb_receita(
        uf=uf,
        grau=grau,
        numero_processo=numero_processo,
        cliente=cliente,
        stop_event=stop_event,
        retomar_event=retomar_event,
        aguardar_2fa_cb=aguardar_2fa_cb,
        timeout_captcha=timeout_captcha,
        erros_detalhados=erros_detalhados,
    )

    ok = executar_receita_tribunal(
        page=page,
        passos=passos,
        numero_processo=numero_processo,
        ultimo_id_word=ultimo_id_word,
        ultima_fls_word=ultima_fls_word,
        aguardar_2fa_cb=aguardar_2fa_cb,
        retomar_event=retomar_event,
        stop_event=stop_event,
        captcha_cb=captcha_cb,
        resultado_extracao=resultado_extracao,
        sistema=sistema,
        grau=grau,
        xpath_download_pdf=xpath_download_pdf,
        pasta_download_pdf=pasta_download_pdf,
        uf=uf,
    )
    if not ok:
        return False

    if str(sistema or "").strip().lower() == "esaj" and not resultado_extracao.get("sem_processo"):
        if not resultado_extracao.get("sem_mais_movimentacao"):
            if not _extrair_autos_esaj(
                page,
                numero_processo,
                uf,
                grau,
                proc_info,
                cliente,
                resultado_extracao,
                stop_event=stop_event,
            ):
                return False

    if (
        incompleta
        and gravar_se_ausente
        and not resultado_extracao.get("sem_processo")
        and not resultado_extracao.get("sem_mais_movimentacao")
        and not resultado_extracao.get("esaj_autos_extraidos")
    ):
        print(f"  [RECEITA INCOMPLETA] Processo localizado no {grau}º Grau! Solicitando passos restantes...")
        passos_completos = []
        if solicitar_receita_cb is not None:
            resp = solicitar_receita_cb({
                "sistema": sistema,
                "uf": uf,
                "grau": grau,
                "cliente": cliente,
                "numero_processo": numero_processo,
                "passos_existentes": passos,
                "tipo_ref": reg.get("tipo_ref_word", "ID"),
            })
            modo_resp = resp.get("modo", "pular")
            if modo_resp == "sem_mais_movimentacao":
                passos_fim = list(passos) + [{"acao": "SEM_MAIS_MOVIMENTACAO", "descricao": "Não há mais para onde ir", "xpath": "", "frame_path": [], "fallback": {}}]
                salvar_receita_tribunal(sistema, uf, grau, passos_fim, incompleta=False, sem_mais_movimentacao=True)
                resultado_extracao["sem_mais_movimentacao"] = True
                return True
            elif modo_resp == "manual":
                passos_completos = resp.get("passos") or []
                salvar_receita_tribunal(sistema, uf, grau, passos_completos, incompleta=False, tipo_ref_word=resp.get("tipo_ref", "ID"))
            elif modo_resp == "gravar_visual":
                passos_completos = gravar_receita_interativa(
                    page=page,
                    sistema=sistema,
                    uf=uf,
                    grau=grau,
                    passos_iniciais=passos,
                    stop_event=stop_event,
                    finalizar_event=finalizar_gravacao_event,
                    status_gravacao_cb=status_gravacao_cb,
                )
        else:
            passos_completos = gravar_receita_interativa(
                page=page,
                sistema=sistema,
                uf=uf,
                grau=grau,
                passos_iniciais=passos,
                stop_event=stop_event,
                finalizar_event=finalizar_gravacao_event,
                status_gravacao_cb=status_gravacao_cb,
            )

        if any(str(passo.get("acao") or "").upper() == "PROCESSO_NAO_ENCONTRADO" for passo in passos_completos):
            resultado_extracao["sem_processo"] = True
            resultado_extracao["processo_nao_encontrado_manual"] = True
            return True

        if len(passos_completos) > len(passos):
            executar_receita_tribunal(
                page=page,
                passos=passos_completos[len(passos):],
                numero_processo=numero_processo,
                ultimo_id_word=ultimo_id_word,
                ultima_fls_word=ultima_fls_word,
                aguardar_2fa_cb=aguardar_2fa_cb,
                retomar_event=retomar_event,
                stop_event=stop_event,
                captcha_cb=captcha_cb,
                resultado_extracao=resultado_extracao,
                sistema=sistema,
                grau=grau,
                uf=uf,
            )

    return True


def _sanitizar_data_mov_nao_futura(data_str: str, fallback_hoje: str = "", contexto: str = "") -> str:
    """Garante que a data de movimentação gravada nunca seja posterior à data de hoje."""
    hoje_dt = datetime.now().date()
    hoje_ok = str(fallback_hoje or "").strip() or hoje_dt.strftime("%d/%m/%Y")
    dt_raw = str(data_str or "").strip()
    if not dt_raw:
        return hoje_ok
    dt_val = parse_data_movimentacao(dt_raw)
    if dt_val is None:
        return hoje_ok
    if dt_val <= hoje_dt:
        return dt_val.strftime("%d/%m/%Y")
    if contexto and ia_google is not None and ia_google.ia_disponivel():
        try:
            cand_ia = ia_google.corrigir_data_futura_ia(dt_raw, contexto, hoje_dt.strftime("%d/%m/%Y"))
            dt_ia = parse_data_movimentacao(cand_ia)
            if dt_ia is not None and dt_ia <= hoje_dt:
                return dt_ia.strftime("%d/%m/%Y")
        except Exception:
            pass
    return hoje_ok


def _montar_linhas_word_receita(resultado_extracao: dict, proc: dict, grau: str, data_hoje: str) -> tuple:
    if not resultado_extracao or resultado_extracao.get("sem_processo"):
        return [], 0

    grau_txt = f"{grau}º Grau"
    sistema_txt = str(proc.get("_sistema") or "").upper()
    id_cap = resultado_extracao.get("id_capturado")
    fls_cap = resultado_extracao.get("fls_capturada")
    sistema = str(proc.get("_sistema") or "").upper()
    id_word = _obter_id_word_por_grau(proc, grau, sistema)
    fls_word = _obter_fls_word_por_grau(proc, grau, sistema)

    if id_cap:
        ref_str = f"ID({id_cap})"
    elif fls_cap:
        ref_str = f"fls. {fls_cap}"
    elif id_word:
        ref_str = f"ID({id_word})"
    elif fls_word:
        ref_str = f"fls. {fls_word}"
    else:
        ref_str = "PDF"

    if resultado_extracao.get("iguais") or resultado_extracao.get("sem_novas_movimentacoes") or resultado_extracao.get("sem_mais_movimentacao"):
        origem = f"{sistema_txt} " if sistema_txt else ""
        return [f"\t{data_hoje} – Sem manifestações pertinentes; {origem}{ref_str} - {grau_txt}"], 0

    ultima_data_word = (
        resultado_extracao.get("ultima_data_word")
        or _obter_data_word_por_grau(proc, grau, sistema)
    )
    pdfs = resultado_extracao.get("pdfs") or []
    linhas = []
    qtd_pert = 0

    for item_pdf in pdfs:
        data_bruta_pdf = str(item_pdf.get("data") or "").strip()
        if (
            ultima_data_word
            and parse_data_movimentacao(ultima_data_word) is not None
            and data_bruta_pdf
            and parse_data_movimentacao(data_bruta_pdf) is not None
            and not movimentacao_no_corte(data_bruta_pdf, ultima_data_word)
        ):
            continue
        paginas_resumo = item_pdf.get("paginas_resumo") or []
        ctx_dt_pdf = (item_pdf.get("texto_resumo") or "").strip() or (
            str((paginas_resumo[0] or {}).get("resumo") or "").strip() if paginas_resumo else ""
        )
        dt_mov = _sanitizar_data_mov_nao_futura(data_bruta_pdf, data_hoje, ctx_dt_pdf)
        id_item_mov = item_pdf.get("id_mov") or id_cap
        ref_item = f"ID({id_item_mov})" if id_item_mov else (item_pdf.get("ref_doc") or ref_str)
        origem = f"{sistema_txt} " if sistema_txt else ""

        if paginas_resumo:
            for pg_info in paginas_resumo:
                res_pg = (pg_info.get("resumo") or "").strip()
                if not res_pg:
                    continue
                if verificar_palavras_pertinentes(res_pg):
                    qtd_pert += 1
                    linhas.append(f"\t{dt_mov} – [Fl. {pg_info.get('folha', 1)}] {res_pg}; {origem}{ref_item} - {grau_txt}")
        else:
            resumo = (item_pdf.get("texto_resumo") or "").strip()
            if resumo and verificar_palavras_pertinentes(resumo):
                qtd_pert += 1
                linhas.append(f"\t{dt_mov} – {resumo}; {origem}{ref_item} - {grau_txt}")

    origem = f"{sistema_txt} " if sistema_txt else ""
    linhas.append(f"\t{data_hoje} – Sem manifestações pertinentes; {origem}{ref_str} - {grau_txt}")

    return linhas, qtd_pert


def _cursor_pendente_receita(
    resultado_extracao: dict, sistema: str, uf: str, processo: str, grau: str
) -> dict:
    ids_vistos = list(resultado_extracao.get("ids_vistos") or [])
    ids_vistos.extend(
        str(item.get("id_mov") or "").strip()
        for item in resultado_extracao.get("pdfs") or []
        if isinstance(item, dict) and item.get("id_mov")
    )
    id_capturado = str(resultado_extracao.get("id_capturado") or "").strip()
    if id_capturado:
        ids_vistos.append(id_capturado)

    refs_vistas = list(resultado_extracao.get("refs_vistas") or [])
    fls_capturada = str(resultado_extracao.get("fls_capturada") or "").strip()
    if fls_capturada:
        refs_vistas.append(f"FLS:{fls_capturada}")

    return {
        "sistema": sistema,
        "uf": uf,
        "processo": processo,
        "grau": grau,
        "ids_vistos": list(dict.fromkeys(str(item).strip() for item in ids_vistos if item)),
        "refs_vistas": list(dict.fromkeys(str(item).strip() for item in refs_vistas if item)),
    }


def _extrair_autos_esaj(
    page,
    numero_processo: str,
    uf: str,
    grau: str,
    proc_info: dict,
    cliente: str,
    resultado_extracao: dict,
    stop_event=None,
) -> bool:
    import esaj
    from functools import partial

    ultima_fls_word = _obter_fls_word_por_grau(proc_info, grau, "ESAJ")
    ultima_data_word = _obter_data_word_por_grau(proc_info, grau, "ESAJ")
    ok = esaj.extrair_pasta_digital_esaj(
        page=page,
        uf=uf,
        grau=grau,
        numero_processo=numero_processo,
        ultima_fls_word=ultima_fls_word,
        cliente=cliente,
        resultado_extracao=resultado_extracao,
        ler_conteudo_painel_lateral=partial(ler_conteudo_painel_lateral, sistema="esaj", uf=uf, grau=grau),
        tipo_processo=_MODULO_ATUAL,
        stop_event=stop_event,
        ultima_data_word=ultima_data_word,
        pasta_download_pdf=PASTA_PDFS,
    )
    if ok:
        resultado_extracao["esaj_autos_extraidos"] = True
    return ok


def _criar_revisao_sem_manifestacao(
    proc: dict,
    sistema: str,
    uf: str,
    grau: str,
    cliente: str,
    cnpj: str,
    linha: str,
    caminho_print: str = "",
    caminho_pdf: str = "",
) -> dict:
    texto = re.sub(r"\s+", " ", str(linha or "").lstrip("\t")).strip()
    id_match = re.search(r"\bID\(([^)]+)\)", texto, re.IGNORECASE)
    fls_match = re.search(r"\bfls?\.\s*([^\s;]+)", texto, re.IGNORECASE)
    return {
        "cliente": cliente,
        "cnpj": cnpj or "",
        "numero_processo": str(proc.get("processo") or ""),
        "sistema": str(sistema or "").upper(),
        "uf": str(uf or "").upper(),
        "grau": str(grau or "1"),
        "id_registrado": (id_match.group(1) if id_match else (fls_match.group(1) if fls_match else "")),
        "anotacao_original": texto,
        "idx_paragrafo_insercao": proc.get("idx_paragrafo_insercao"),
        "caminho_word": "",
        "caminho_print": str(caminho_print or ""),
        "caminho_pdf": str(caminho_pdf or ""),
        "anotacao_nova": "",
        "status_revisao": "Pendente",
    }


def _deve_enviar_para_revisao_manual(
    proc: dict,
    sistema: str,
    grau: str,
    id_trib: str = "",
    fls_trib: str = "",
    iguais: bool = False,
) -> bool:
    """Envia para revisão manual apenas quando o último ID/fls. do tribunal difere do Word."""
    id_word = str(_obter_id_word_por_grau(proc, grau, sistema) or "").strip()
    fls_word = str(_obter_fls_word_por_grau(proc, grau, sistema) or "").strip()
    id_trib = str(id_trib or "").strip()
    fls_trib = str(fls_trib or "").strip()

    if id_trib and id_word:
        return id_trib != id_word
    if fls_trib and fls_word:
        return fls_trib != fls_word
    if iguais:
        return False
    return True


def _registrar_revisao_sem_manifestacao_se_aplicavel(
    ctrl_cli: dict,
    proc: dict,
    sistema: str,
    uf: str,
    grau: str,
    empresa: str,
    cnpj: str,
    linhas_rec: list,
    res_ext: dict = None,
    page=None,
    id_trib: str = "",
    fls_trib: str = "",
    iguais: bool = False,
    caminho_print_direto: str = "",
    caminho_pdf_direto: str = "",
) -> bool:
    res_ext = res_ext or {}
    if ia_google is not None and ia_google.ia_disponivel():
        return False
    id_ref_trib = str(id_trib or res_ext.get("id_capturado") or "").strip()
    fls_ref_trib = str(fls_trib or res_ext.get("fls_capturada") or "").strip()
    if not _deve_enviar_para_revisao_manual(
        proc,
        sistema,
        grau,
        id_trib=id_ref_trib,
        fls_trib=fls_ref_trib,
        iguais=iguais or bool(res_ext.get("iguais")),
    ):
        return False

    linhas_sem_manif = [
        linha for linha in (linhas_rec or [])
        if "SEMMANIFESTACOESPERTINENTES" in normalizar_texto(linha)
    ]
    if not linhas_sem_manif:
        return False

    c_print = str(caminho_print_direto or res_ext.get("caminho_print_revisao") or "").strip()
    if not c_print and page is not None:
        c_print = capturar_print_revisao(page, sistema, uf, grau, proc["processo"], empresa)

    c_pdf = str(caminho_pdf_direto or "").strip()
    if not c_pdf:
        c_pdf = next(
            (it.get("caminho_pdf", "") for it in (res_ext.get("pdfs") or []) if it.get("caminho_pdf")),
            "",
        )

    for linha in linhas_sem_manif:
        ctrl_cli["revisoes_sem_manifestacao"].append(
            _criar_revisao_sem_manifestacao(
                proc,
                sistema,
                uf,
                grau,
                empresa,
                cnpj,
                linha,
                caminho_print=c_print,
                caminho_pdf=c_pdf,
            )
        )
    return True


def pesquisar_sistema_sem_extracao(
    page,
    sistema: str,
    numero_processo: str,
    uf: str,
    grau: str,
    cliente: str = "Não informado",
    abrir_movimentacoes: bool = False,
) -> tuple:
    """Retorna (movs, teve_erro_real, motivo_erro) para manter paridade de tratamento de erro entre sistemas."""
    if sistema == "esaj":
        import esaj
        return esaj.pesquisar_sem_extracao(
            page,
            numero_processo,
            uf,
            grau,
            cliente,
            sistema_nome=sistema,
            registrar_falha_localizacao_extracao=registrar_falha_localizacao_extracao,
            extrair_apenas_digitos=extrair_apenas_digitos,
            MSGS_NAO_ENCONTRADO=MSGS_NAO_ENCONTRADO,
        )

    if sistema == "eproc":
        import eproc
        resultado = eproc.pesquisar_sem_extracao(
            page,
            numero_processo,
            uf,
            grau,
            cliente,
            registrar_falha=registrar_falha_localizacao_extracao,
            mensagens_nao_encontrado=MSGS_NAO_ENCONTRADO,
        )
        if isinstance(resultado, tuple) and len(resultado) == 3:
            return resultado
        return resultado[0], resultado[1], None

    if sistema == "projudi":
        import projudi
        resultado = projudi.pesquisar_sem_extracao(
            page,
            sistema,
            uf,
            grau,
            numero_processo,
            cliente,
            registrar_falha=registrar_falha_localizacao_extracao,
            mensagens_nao_encontrado=MSGS_NAO_ENCONTRADO,
            abrir_movimentacoes=abrir_movimentacoes,
        )
        if isinstance(resultado, tuple) and len(resultado) == 3:
            return resultado
        return resultado[0], resultado[1], None
    return [], True, None


_MENSAGENS_CONEXAO = (
    "conexão instável", "conexao instavel", "internet está oscilando",
    "internet esta oscilando", "sua internet", "lentidão", "lentidao",
    "desconexões", "desconexoes", "desconectado", "desconectada",
    "rede instável", "rede instavel", "estabilidade da conexão",
    "estabilidade da conexao", "verifique a conexão", "verifique a conexao",
    "acesso ao tribunal", "acesso ao sistema", "sistema indisponível",
    "sistema indisponivel", "tempo esgotado", "timeout", "erro de conexão",
    "erro de conexao", "falha de conexão", "falha de conexao",
)

def _eh_mensagem_conexao(texto: str) -> bool:
    """Retorna True se o texto for apenas uma mensagem de conexão/internet do portal."""
    if not texto:
        return False
    t = normalizar_texto(texto).lower()
    for m in _MENSAGENS_CONEXAO:
        if m in t:
            return True
    return False


def corresponde_lista_pertinente_local(texto: str) -> bool:
    """Verifica sem chamar API se o texto/descrição contém algum termo da lista de pertinentes."""
    if not texto or _eh_mensagem_conexao(texto):
        return False
    modulo = str(_MODULO_ATUAL or "").strip().upper()
    texto_norm = normalizar_texto(texto).lower()
    if modulo == "FL":
        palavras = PALAVRAS_PERTINENTES_COMUNS + PALAVRAS_PERTINENTES_FL
    elif modulo == "RJ":
        palavras = PALAVRAS_PERTINENTES_COMUNS + PALAVRAS_PERTINENTES_RJ
    else:
        palavras = PALAVRAS_PERTINENTES
    return any(normalizar_texto(p).lower() in texto_norm for p in palavras)


def verificar_palavras_pertinentes(texto: str) -> bool:
    if not texto:
        return False
    # Nunca considera mensagem de conexão como pertinente
    if _eh_mensagem_conexao(texto):
        return False
    modulo = str(_MODULO_ATUAL or "").strip().upper()
    if ia_google is not None and ia_google.ia_disponivel():
        try:
            res_ia = ia_google.classificar_pertinencia_ia(texto, modulo=modulo)
            pert_ia = bool(res_ia.get("pertinente", False))
            motivo_ia = str(res_ia.get("motivo") or "").strip()
            print(
                f"  [TRIAGEM GEMINI] {'PERTINENTE' if pert_ia else 'NAO PERTINENTE'}"
                f"{f' ({motivo_ia[:120]})' if motivo_ia else ''}"
            )
            return pert_ia
        except Exception as e_tri_ia:
            ia_google.confirmar_fallback_sem_api("triagem de pertinência", e_tri_ia)
    return corresponde_lista_pertinente_local(texto)


# =============================================================================
# PASSO 6: GRAVAÇÃO NO WORD COM ALINHAMENTO FIEL AO PARÁGRAFO ANTERIOR
# =============================================================================
def _data_linha_andamento(linha: str) -> datetime:
    texto = str(linha or "")
    formatos = (
        (r"\b(\d{2}/\d{2}/\d{4})\b", "%d/%m/%Y"),
        (r"\b(\d{2}-\d{2}-\d{4})\b", "%d-%m-%Y"),
        (r"\b(\d{4}-\d{2}-\d{2})\b", "%Y-%m-%d"),
    )
    for padrao, formato in formatos:
        encontrado = re.search(padrao, texto)
        if encontrado:
            try:
                return datetime.strptime(encontrado.group(1), formato)
            except ValueError:
                continue
    return datetime.min


def _agrupar_atualizacoes_por_processo(atualizacoes: list) -> list:
    grupos = {}
    for item in atualizacoes:
        indice = item["idx_paragrafo_insercao"]
        grupo = grupos.setdefault(indice, {"movimentos": [], "observacoes": []})
        for linha in item.get("linhas_novas") or []:
            if "SEMMANIFESTACOESPERTINENTES" in normalizar_texto(linha):
                grupo["observacoes"].append(linha)
            else:
                grupo["movimentos"].append((_data_linha_andamento(linha), linha))

    resultado = []
    for indice, grupo in grupos.items():
        movimentos = sorted(grupo["movimentos"], key=lambda item: item[0], reverse=True)
        linhas = [linha for _, linha in movimentos] + grupo["observacoes"]
        resultado.append({
            "idx_paragrafo_insercao": indice,
            "linhas_novas": linhas,
        })
    return resultado


def _atualizar_snapshot_processos_cliente(
    cliente_snapshot: dict,
    atualizacoes: list,
    ajustar_indices: bool,
    mapa_insercoes: dict = None,
) -> None:
    processos = cliente_snapshot.get("processos") or []
    por_indice = {}
    for item in atualizacoes:
        indice = item.get("idx_paragrafo_insercao")
        por_indice.setdefault(indice, []).extend(item.get("linhas_novas") or [])

    grupos = _agrupar_atualizacoes_por_processo(atualizacoes)
    for processo in processos:
        indice = processo.get("idx_paragrafo_insercao")
        if indice in por_indice:
            for linha in por_indice[indice]:
                _atualizar_referencias_processo_word(processo, linha)
                processo["ultimo_texto_mov"] = str(linha or "").strip()

        if ajustar_indices and isinstance(indice, int):
            deslocamento = sum(
                (
                    mapa_insercoes[grupo["idx_paragrafo_insercao"]]
                    if mapa_insercoes is not None
                    and grupo["idx_paragrafo_insercao"] in mapa_insercoes
                    else len(grupo["linhas_novas"])
                )
                for grupo in grupos
                if grupo["idx_paragrafo_insercao"] < indice
            )
            processo["idx_paragrafo_insercao"] = indice + deslocamento


def _eh_linha_sem_manifestacao(texto: str) -> bool:
    norm = normalizar_texto(texto)
    return ("SEMMANIFESTACOESPERTINENTES" in norm) or ("SEMMOVIMENTACOESPERTINENTES" in norm)


def _extrair_grau_linha_word(texto: str) -> str:
    up = str(texto or "").upper()
    if "1º GRAU" in up or "1° GRAU" in up:
        return "1"
    if "2º GRAU" in up or "2° GRAU" in up:
        return "2"
    return ""


def _mesclar_linha_sem_manifestacao(texto_existente: str, linha_nova: str) -> str:
    existente = re.sub(r"\s+", " ", str(texto_existente or "").lstrip("\t")).strip()
    nova = re.sub(r"\s+", " ", str(linha_nova or "").lstrip("\t")).strip()
    if not existente:
        return nova

    resultado = existente
    m_nova_data = re.match(r"^(\d{2}/\d{2}/\d{4})", nova)
    if m_nova_data:
        nova_data = m_nova_data.group(1)
        if re.match(r"^\d{2}/\d{2}/\d{4}", resultado):
            resultado = re.sub(r"^\d{2}/\d{2}/\d{4}", nova_data, resultado, count=1)
        else:
            resultado = f"{nova_data} – {resultado}"

    m_novo_id = re.search(r"(?:(?:PJE|PROJUDI|EPROC|ESAJ)\s+)?ID\s*\(\s*\d+\s*\)", nova, re.IGNORECASE)
    m_novo_id_num = re.search(r"\bID\s*\(\s*(\d+)\s*\)", nova, re.IGNORECASE)
    m_nova_fls = re.search(r"\bfls?\.?\s*(\d+(?:\.\d{3})*)", nova, re.IGNORECASE)
    if m_novo_id_num:
        novo_id = m_novo_id_num.group(1)
        novo_bloco_id = m_novo_id.group(0).strip() if m_novo_id else f"ID({novo_id})"
        padrao_id_existente = r"(?:(?:PJE|PROJUDI|EPROC|ESAJ)\s+)?ID(?:\s*\(\s*\d+\s*\)|\s*\.?\s*\d+)"
        if re.search(padrao_id_existente, resultado, re.IGNORECASE):
            # Remove todos os blocos de ID antigos (ex.: "ID. 262235957; PJE ID(266095674) - 1º Grau")
            # e preserva/atualiza apenas com a referência nova mais recente do processo.
            resultado_sem_ids = re.sub(
                r";\s*" + padrao_id_existente + r"(?:\s*-\s*\d+º\s*Grau)?",
                "",
                resultado,
                flags=re.IGNORECASE,
            ).strip(" ;")
            m_sis_ref = re.search(r";\s*(.+)$", nova)
            if m_sis_ref and resultado_sem_ids != resultado.strip(" ;"):
                resultado = f"{resultado_sem_ids}; {m_sis_ref.group(1).strip()}"
            else:
                resultado = re.sub(
                    padrao_id_existente,
                    novo_bloco_id,
                    resultado,
                    count=1,
                    flags=re.IGNORECASE,
                )
        elif re.search(r"\bfls?\.?\s*\d+(?:\.\d{3})*", resultado, re.IGNORECASE):
            resultado = re.sub(
                r"\bfls?\.?\s*\d+(?:\.\d{3})*",
                novo_bloco_id,
                resultado,
                count=1,
                flags=re.IGNORECASE,
            )
        else:
            m_sis_ref = re.search(r";\s*(.+)$", nova)
            if m_sis_ref:
                resultado = f"{resultado.rstrip(' ;')}; {m_sis_ref.group(1).strip()}"
    elif m_nova_fls:
        nova_fls = m_nova_fls.group(1)
        if re.search(r"\b(fls?\.?\s*)\d+(?:\.\d{3})*", resultado, re.IGNORECASE):
            resultado = re.sub(
                r"\b(fls?\.?\s*)\d+(?:\.\d{3})*",
                lambda m: f"{m.group(1)}{nova_fls}",
                resultado,
                count=1,
                flags=re.IGNORECASE,
            )
        else:
            m_sis_ref = re.search(r";\s*(.+)$", nova)
            if m_sis_ref:
                resultado = f"{resultado.rstrip(' ;')}; {m_sis_ref.group(1).strip()}"

    return resultado.strip()


def _localizar_paragrafo_sem_manifestacao_bloco(paragrafos: list, idx_alvo: int, linha_nova: str):
    grau_novo = _extrair_grau_linha_word(linha_nova)
    limite_inf = min(idx_alvo, len(paragrafos) - 1)
    for j in range(limite_inf, -1, -1):
        txt_j = (paragrafos[j].text or "").strip()
        if not txt_j:
            continue
        if "PARECER PROCESSUAL" in txt_j.upper() or re.match(
            r"^[\W_]*PROCESSO\s*(?:N[º°o]?\.?|NUMERO)?\s*:?",
            txt_j,
            re.IGNORECASE,
        ):
            break
        if not re.match(r"^\d{2}/\d{2}/\d{4}", txt_j):
            continue
        grau_j = _extrair_grau_linha_word(txt_j)
        if _eh_linha_sem_manifestacao(txt_j):
            if not grau_novo or not grau_j or grau_j == grau_novo:
                return j
            continue
        if not grau_novo or not grau_j or grau_j == grau_novo:
            break
    return None


def _sanitizar_nome_pasta_relatorio(nome: str) -> str:
    limpo = re.sub(r'[\\/:*?"<>|]+', " ", str(nome or ""))
    limpo = re.sub(r"\s+", " ", limpo).strip(" .")
    return limpo or "SEM_NOME"


def _obter_caminho_word_organizado(
    empresa: str,
    modulo: str,
    base_destino: str = CAMINHO_RELATORIOS_ORGANIZADOS_BASE,
) -> str:
    mod_up = str(modulo or "").strip().upper()
    if mod_up not in ("RJ", "FL"):
        return ""
    nome_emp = _sanitizar_nome_pasta_relatorio(empresa)
    pasta_cliente = os.path.join(base_destino, mod_up, nome_emp)
    return os.path.join(pasta_cliente, f"{nome_emp} - {mod_up}.docx")


def _espelhar_word_pasta_organizada(
    caminho_origem: str,
    empresa: str,
    modulo: str,
    base_destino: str = CAMINHO_RELATORIOS_ORGANIZADOS_BASE,
) -> str:
    """Copia o Word atualizado para a pasta organizada (RJ/FL/<EMPRESA>/<EMPRESA> - <MODULO>.docx), sobrescrevendo o anterior."""
    mod_up = str(modulo or "").strip().upper()
    if mod_up not in ("RJ", "FL"):
        return ""
    if not caminho_origem or not os.path.exists(caminho_origem):
        return ""
    caminho_fixo = _obter_caminho_word_organizado(
        empresa or os.path.splitext(os.path.basename(caminho_origem))[0],
        mod_up,
        base_destino=base_destino,
    )
    if os.path.abspath(caminho_origem) == os.path.abspath(caminho_fixo):
        return caminho_fixo
    pasta_cliente = os.path.dirname(caminho_fixo)
    try:
        os.makedirs(pasta_cliente, exist_ok=True)
        shutil.copy2(caminho_origem, caminho_fixo)
        print(f"  [WORD ESPELHADO] Salvo/sobrescrito em: {caminho_fixo}")
        return caminho_fixo
    except Exception as e_esp:
        print(f"  [AVISO WORD ESPELHO] Falha ao copiar para pasta organizada ({caminho_fixo}): {e_esp}")
        return ""


def migrar_ultimo_word_clientes_para_pasta_organizada(
    modulos: tuple = ("RJ", "FL"),
    sobrescrever_existente: bool = False,
    log_cb=None,
    stop_event=None,
) -> dict:
    """Copia (somente leitura na origem) o último Word oficial de cada cliente do Diário para a pasta organizada."""
    def _log(msg: str):
        print(msg)
        if callable(log_cb):
            try:
                log_cb(msg)
            except Exception:
                pass

    resumo = {
        "total_clientes": 0,
        "copiados": 0,
        "ja_existentes": 0,
        "sem_pasta": 0,
        "sem_word": 0,
        "erros": 0,
    }

    for mod in modulos:
        mod_up = str(mod or "").strip().upper()
        if mod_up not in ("RJ", "FL"):
            continue
        try:
            caminho_diario = _resolver_caminho_diario_modulo(mod_up)
            abas = listar_abas_diario(modulo=mod_up)
        except Exception as e_diario:
            _log(f"[CARGA INICIAL {mod_up}] Erro ao abrir Diário: {e_diario}")
            resumo["erros"] += 1
            continue

        vistos = set()
        for aba in abas:
            if stop_event and stop_event.is_set():
                break
            try:
                clientes = obter_clientes_do_diario(caminho_diario, aba_forcada=aba)
            except Exception as e_aba:
                _log(f"[CARGA INICIAL {mod_up}] Falha na aba '{aba}': {e_aba}")
                continue

            for cli in clientes:
                if stop_event and stop_event.is_set():
                    break
                empresa = str(cli.get("empresa") or "").strip()
                cnpj = str(cli.get("cnpj") or "").strip()
                if not empresa:
                    continue
                chave = (mod_up, empresa.upper(), re.sub(r"\D", "", cnpj))
                if chave in vistos:
                    continue
                vistos.add(chave)
                resumo["total_clientes"] += 1

                caminho_destino = _obter_caminho_word_organizado(empresa, mod_up)
                if not sobrescrever_existente and caminho_destino and os.path.exists(caminho_destino):
                    resumo["ja_existentes"] += 1
                    continue

                pasta_orig = localizar_pasta_relatorio_juridico(
                    empresa, cnpj, modulo=mod_up, permitir_popup=False
                )
                if not pasta_orig or not os.path.exists(pasta_orig):
                    resumo["sem_pasta"] += 1
                    continue

                arq_ultimo = localizar_ultimo_relatorio(pasta_orig, ignorar_hoje=False)
                if not arq_ultimo or not os.path.exists(arq_ultimo):
                    resumo["sem_word"] += 1
                    continue

                copiado = _espelhar_word_pasta_organizada(arq_ultimo, empresa, mod_up)
                if copiado:
                    resumo["copiados"] += 1
                    _log(f"[CARGA INICIAL {mod_up}] Copiado: {empresa} -> {os.path.basename(copiado)}")
                else:
                    resumo["erros"] += 1

    _log(
        f"[CARGA INICIAL CONCLUÍDA] Clientes={resumo['total_clientes']} | "
        f"Copiados={resumo['copiados']} | Já existentes={resumo['ja_existentes']} | "
        f"Sem pasta={resumo['sem_pasta']} | Sem Word={resumo['sem_word']}"
    )
    return resumo


def gravar_andamentos_no_relatorio_docx(
    caminho_docx: str,
    atualizacoes_por_processo: list,
    perguntar_pular_cb=None,
    empresa: str = "",
    modo_teste: bool = False,
    modulo: str = "RJ",
    mapa_linhas_atualizadas: dict = None,
    mapa_insercoes: dict = None,
) -> bool:
    if not atualizacoes_por_processo:
        return False

    # Em modo TESTE, não precisa do arquivo original na rede; cria um novo documento vazio
    if modo_teste:
        doc = docx.Document()
    else:
        if not os.path.exists(caminho_docx):
            return False
        doc = docx.Document(caminho_docx)

    paragrafos = doc.paragraphs
    total_paragrafos = len(paragrafos)

    atualizacoes_ordenadas = sorted(
        _agrupar_atualizacoes_por_processo(atualizacoes_por_processo),
        key=lambda x: x["idx_paragrafo_insercao"],
        reverse=True,
    )

    for item in atualizacoes_ordenadas:
        idx_alvo = item["idx_paragrafo_insercao"]
        linhas_para_inserir = item["linhas_novas"]
        if not linhas_para_inserir:
            continue

        if total_paragrafos == 0:
            p_alvo = doc.add_paragraph()
            p_seguinte = None
            pf_alvo = p_alvo.paragraph_format
        else:
            p_alvo = paragrafos[idx_alvo] if idx_alvo < total_paragrafos else paragrafos[-1]
            p_seguinte = paragrafos[idx_alvo + 1] if (idx_alvo + 1) < total_paragrafos else None
            pf_alvo = p_alvo.paragraph_format

        from docx.shared import Cm
        _recuo_base = int(pf_alvo.left_indent or 0)
        _recuo_pri = int(pf_alvo.first_line_indent or 0)
        if _recuo_pri > 0:
            _recuo_base += _recuo_pri
        if p_alvo.text.startswith("\t"):
            _tab_pos = None
            try:
                if pf_alvo.tab_stops and len(pf_alvo.tab_stops) > 0:
                    _tab_pos = int(pf_alvo.tab_stops[0].position)
            except Exception:
                _tab_pos = None
            _recuo_base += (_tab_pos if _tab_pos and _tab_pos > 0 else int(Cm(1.25)))
        recuo_bloco_emu = _recuo_base if _recuo_base > 0 else pf_alvo.left_indent
        qtd_inserida_item = 0

        movimentos_novos = [l for l in linhas_para_inserir if not _eh_linha_sem_manifestacao(l)]
        observacoes_novas = [l for l in linhas_para_inserir if _eh_linha_sem_manifestacao(l)]

        p_ancora_obs = None
        obs_restantes = []
        for linha_obs in observacoes_novas:
            linha_limpa = re.sub(r"\s+", " ", str(linha_obs or "").lstrip("\t")).strip()
            idx_existente = (
                _localizar_paragrafo_sem_manifestacao_bloco(paragrafos, idx_alvo, linha_limpa)
                if total_paragrafos > 0 else None
            )
            if idx_existente is not None:
                p_exist = paragrafos[idx_existente]
                texto_mesclado = _mesclar_linha_sem_manifestacao(p_exist.text, linha_limpa)
                texto_final = texto_mesclado
                print(f"  [WORD ATUALIZA LINHA -> {os.path.basename(caminho_docx)}] {texto_mesclado}")
                if p_exist.runs:
                    p_exist.runs[0].text = texto_final
                    for r_extra in p_exist.runs[1:]:
                        r_extra.text = ""
                else:
                    p_exist.text = texto_final
                try:
                    pf_exist = p_exist.paragraph_format
                    if recuo_bloco_emu is not None:
                        pf_exist.left_indent = recuo_bloco_emu
                    pf_exist.first_line_indent = 0
                except Exception:
                    pass
                if isinstance(mapa_linhas_atualizadas, dict):
                    mapa_linhas_atualizadas[(idx_alvo, _normalizar_anotacao_word(linha_limpa))] = texto_mesclado
                if p_ancora_obs is None:
                    p_ancora_obs = p_exist
            else:
                obs_restantes.append(linha_obs)

        ponto_insercao_mov = p_ancora_obs if p_ancora_obs is not None else p_seguinte
        for linha in movimentos_novos + obs_restantes:
            linha_limpa = re.sub(r"\s+", " ", str(linha or "").lstrip("\t")).strip()
            texto_final = linha_limpa
            print(f"  [WORD -> {os.path.basename(caminho_docx)}] {texto_final.strip()}")
            novo_p = (
                ponto_insercao_mov.insert_paragraph_before(texto_final)
                if ponto_insercao_mov else doc.add_paragraph(texto_final)
            )
            qtd_inserida_item += 1
            try:
                pf_novo = novo_p.paragraph_format
                pf_novo.left_indent = recuo_bloco_emu
                pf_novo.first_line_indent = 0
                pf_novo.space_before = pf_alvo.space_before
                pf_novo.space_after = pf_alvo.space_after
                if p_alvo.style:
                    novo_p.style = p_alvo.style
            except Exception:
                pass

            if p_alvo.runs and novo_p.runs:
                try:
                    novo_p.runs[0].font.name = p_alvo.runs[0].font.name
                    novo_p.runs[0].font.size = p_alvo.runs[0].font.size
                except Exception:
                    pass

        if isinstance(mapa_insercoes, dict):
            mapa_insercoes[idx_alvo] = qtd_inserida_item

    # Define o caminho de destino: em modo TESTE salva na pasta local, senão salva no caminho original
    caminho_destino = caminho_docx
    if modo_teste:
        caminho_destino = _obter_caminho_word_teste(empresa, modulo)

    while True:
        try:
            doc.save(caminho_destino)
            print(f"  [WORD SALVO] Documento atualizado com sucesso: {os.path.basename(caminho_destino)}")
            if not modo_teste:
                _espelhar_word_pasta_organizada(caminho_destino, empresa, modulo)
            return True
        except PermissionError:
            if perguntar_pular_cb and perguntar_pular_cb(empresa, caminho_destino):
                continue
            print(f"  [WORD BLOQUEADO] Arquivo aberto por outro usuário: {os.path.basename(caminho_destino)}")
            return False
        except Exception as e_save:
            print(f"  [WORD ERRO] Falha ao salvar: {e_save}")
            return False


def _normalizar_anotacao_word(texto: str) -> str:
    return " ".join(str(texto or "").replace("\xa0", " ").split())


def gravar_revisoes_sem_manifestacao(revisoes: list) -> int:
    """Aplica em lote as anotações revisadas, revertendo os arquivos se algum save falhar."""
    revisoes_pendentes = [
        item for item in (revisoes or [])
        if str(item.get("anotacao_nova") or "").strip()
    ]
    if not revisoes_pendentes:
        return 0

    por_arquivo = {}
    for item in revisoes_pendentes:
        caminho = os.path.abspath(str(item.get("caminho_word") or ""))
        anotacao_original = _normalizar_anotacao_word(item.get("anotacao_original"))
        anotacao_nova = str(item.get("anotacao_nova") or "").strip()
        if not caminho or not anotacao_original or not anotacao_nova:
            raise ValueError("Revisão sem arquivo Word, anotação original ou anotação nova.")
        por_arquivo.setdefault(caminho, {}).setdefault(anotacao_original, []).append(anotacao_nova)

    temporarios = {}
    backups = {}
    arquivos_substituidos = []
    try:
        for caminho, anotacoes in por_arquivo.items():
            if not os.path.isfile(caminho):
                raise FileNotFoundError(f"Arquivo Word da revisão não existe: {caminho}")
            documento = docx.Document(caminho)
            paragrafos = documento.paragraphs
            for original, substituicoes in anotacoes.items():
                correspondentes = [
                    paragrafo for paragrafo in paragrafos
                    if _normalizar_anotacao_word(paragrafo.text) == original
                ]
                if len(correspondentes) != len(substituicoes):
                    raise ValueError(
                        f"Esperava {len(substituicoes)} ocorrência(s) da anotação no Word, "
                        f"mas encontrei {len(correspondentes)} em {os.path.basename(caminho)}: {original}"
                    )
                if len(correspondentes) > 1 and len(set(substituicoes)) > 1:
                    raise ValueError(
                        f"A anotação aparece mais de uma vez em {os.path.basename(caminho)} "
                        "com correções diferentes; não é seguro escolher qual ocorrência substituir."
                    )
                for paragrafo, nova_anotacao in zip(correspondentes, substituicoes):
                    prefixo_tab = "\t" if paragrafo.text.startswith("\t") else ""
                    if paragrafo.runs:
                        paragrafo.runs[0].text = prefixo_tab + nova_anotacao
                        for run in paragrafo.runs[1:]:
                            run.text = ""
                    else:
                        paragrafo.add_run(prefixo_tab + nova_anotacao)

            descritor, temporario = tempfile.mkstemp(
                prefix=".revisao-",
                suffix=".docx",
                dir=os.path.dirname(caminho),
            )
            os.close(descritor)
            temporarios[caminho] = temporario
            documento.save(temporario)

        for caminho in por_arquivo:
            descritor, backup = tempfile.mkstemp(
                prefix=".revisao-backup-",
                suffix=".docx",
                dir=os.path.dirname(caminho),
            )
            os.close(descritor)
            backups[caminho] = backup
            shutil.copy2(caminho, backup)

        for caminho, temporario in temporarios.items():
            os.replace(temporario, caminho)
            arquivos_substituidos.append(caminho)

    except Exception as erro:
        erros_reversao = []
        for caminho in reversed(arquivos_substituidos):
            try:
                os.replace(backups[caminho], caminho)
                backups.pop(caminho, None)
            except Exception as erro_reversao:
                backup_preservado = backups.pop(caminho, "")
                erros_reversao.append(
                    f"{caminho} (backup preservado em {backup_preservado}): {erro_reversao}"
                )
        detalhe_reversao = (
            f" Falha ao restaurar: {'; '.join(erros_reversao)}."
            if erros_reversao else ""
        )
        raise RuntimeError(f"Não foi possível gravar as revisões em lote: {erro}.{detalhe_reversao}") from erro
    finally:
        for caminho in list(temporarios.values()) + list(backups.values()):
            try:
                if os.path.exists(caminho):
                    os.remove(caminho)
            except OSError as erro_limpeza:
                print(f"[AVISO REVISÃO] Não foi possível remover temporário {caminho}: {erro_limpeza}")

    return len(revisoes_pendentes)


# =============================================================================
# CHECKPOINT, MANIFESTO DE GERADOS E RELATÓRIO DIÁRIO (RJ E FL)
# =============================================================================
def _obter_pasta_controle() -> str:
    nome_pasta_chk = "checkpoints (TESTE)" if AMBIENTE_TESTE else "checkpoints"
    pasta_chk = os.path.join(os.path.dirname(os.path.abspath(__file__)), nome_pasta_chk)
    os.makedirs(pasta_chk, exist_ok=True)
    return pasta_chk


def _prefixo_modulo_controle() -> str:
    modulo = str(_MODULO_ATUAL or "").strip().upper()
    return f"{modulo.lower()}_" if modulo in ("RJ", "FL") else ""


def _obter_caminho_checkpoint(data_hoje: str) -> str:
    prefixo = "TESTE - " if AMBIENTE_TESTE else ""
    modulo = _prefixo_modulo_controle()
    return os.path.join(
        _obter_pasta_controle(),
        f"{prefixo}{modulo}checkpoint_{data_hoje.replace('/', '-')}.txt",
    )


def _obter_caminho_manifesto(data_hoje: str) -> str:
    prefixo = "TESTE - " if AMBIENTE_TESTE else ""
    modulo = _prefixo_modulo_controle()
    return os.path.join(
        _obter_pasta_controle(),
        f"{prefixo}{modulo}gerados_{data_hoje.replace('/', '-')}.txt",
    )


def _obter_caminho_pastas_faltantes(data_hoje: str) -> str:
    prefixo = "TESTE - " if AMBIENTE_TESTE else ""
    modulo = _prefixo_modulo_controle()
    return os.path.join(
        _obter_pasta_controle(),
        f"{prefixo}{modulo}pastas_nao_encontradas_{data_hoje.replace('/', '-')}.txt",
    )


def _obter_chave_aba_snapshot(aba_diario: str, rodar_todos_dias: bool) -> str:
    if rodar_todos_dias:
        return "TODOS"
    chave = normalizar_texto(str(aba_diario or "AUTOMATICO").upper())
    return re.sub(r"[^A-Z0-9_-]+", "_", chave).strip("_") or "AUTOMATICO"


def _obter_caminho_snapshot_diario(
    data_hoje: str, modulo: str, aba_diario: str, rodar_todos_dias: bool
) -> str:
    prefixo = "TESTE - " if AMBIENTE_TESTE else ""
    modulo_seguro = re.sub(r"[^A-Za-z0-9_-]", "_", str(modulo or "RJ").upper())
    aba_segura = _obter_chave_aba_snapshot(aba_diario, rodar_todos_dias)
    return os.path.join(
        _obter_pasta_controle(),
        f"{prefixo}snapshot_{modulo_seguro}_{data_hoje.replace('/', '-')}_{aba_segura}.json",
    )


def _carregar_snapshot_diario(
    data_hoje: str, modulo: str, aba_diario: str, rodar_todos_dias: bool
) -> tuple:
    caminho = _obter_caminho_snapshot_diario(
        data_hoje, modulo, aba_diario, rodar_todos_dias
    )
    if not os.path.exists(caminho):
        return caminho, None
    try:
        with open(caminho, "r", encoding="utf-8") as arquivo:
            snapshot = json.load(arquivo)
    except (OSError, json.JSONDecodeError) as erro:
        raise RuntimeError(f"Falha ao carregar o snapshot diário {caminho}: {erro}") from erro

    esperado = {
        "versao": 2,
        "data": data_hoje,
        "modulo": str(modulo or "RJ").upper(),
        "aba": _obter_chave_aba_snapshot(aba_diario, rodar_todos_dias),
    }
    if not isinstance(snapshot, dict) or any(
        snapshot.get(chave) != valor for chave, valor in esperado.items()
    ):
        raise ValueError(f"Snapshot diário incompatível com a execução atual: {caminho}")
    if not isinstance(snapshot.get("clientes"), list):
        raise ValueError(f"Snapshot diário sem lista de clientes válida: {caminho}")
    if not isinstance(snapshot.get("lista_clientes"), list):
        raise ValueError(f"Snapshot diário sem lista de clientes do Diário válida: {caminho}")
    return caminho, snapshot


def _salvar_snapshot_diario(caminho: str, snapshot: dict) -> None:
    pasta = os.path.dirname(caminho)
    os.makedirs(pasta, exist_ok=True)
    caminho_temporario = None
    try:
        with tempfile.NamedTemporaryFile(
            "w",
            encoding="utf-8",
            newline="\n",
            dir=pasta,
            prefix="snapshot_",
            suffix=".tmp",
            delete=False,
        ) as arquivo:
            caminho_temporario = arquivo.name
            json.dump(snapshot, arquivo, ensure_ascii=False, sort_keys=True)
            arquivo.write("\n")
        os.replace(caminho_temporario, caminho)
    finally:
        if caminho_temporario and os.path.exists(caminho_temporario):
            os.remove(caminho_temporario)


def _chave_cursor_snapshot(sistema: str, uf: str, processo: str, grau: str) -> str:
    return "|".join((
        str(sistema or "").strip().upper(),
        str(uf or "").strip().upper(),
        str(processo or "").strip(),
        str(grau or "").strip(),
    ))


def _chave_cliente_snapshot(empresa: str, cnpj: str) -> tuple:
    return (
        normalizar_texto(str(empresa or "").strip()).upper(),
        extrair_apenas_digitos(str(cnpj or "")),
    )


def _obter_cliente_snapshot(snapshot: dict, empresa: str, cnpj: str) -> dict | None:
    chave = _chave_cliente_snapshot(empresa, cnpj)
    return next(
        (
            cliente
            for cliente in snapshot.get("clientes", [])
            if _chave_cliente_snapshot(cliente.get("empresa"), cliente.get("cnpj")) == chave
        ),
        None,
    )


def _obter_cursor_snapshot(
    cliente_snapshot: dict, sistema: str, uf: str, processo: str, grau: str
) -> dict:
    cursores = cliente_snapshot.get("cursores") or {}
    cursor = cursores.get(_chave_cursor_snapshot(sistema, uf, processo, grau)) or {}
    return {
        "ids_vistos": list(cursor.get("ids_vistos") or []),
        "refs_vistas": list(cursor.get("refs_vistas") or []),
    }


def _salvar_cursores_snapshot(
    cliente_snapshot: dict, cursores_pendentes: list
) -> None:
    cursores = cliente_snapshot.setdefault("cursores", {})
    for pendente in cursores_pendentes:
        chave = _chave_cursor_snapshot(
            pendente["sistema"],
            pendente["uf"],
            pendente["processo"],
            pendente["grau"],
        )
        cursor = cursores.setdefault(chave, {"ids_vistos": [], "refs_vistas": []})
        ids = list(cursor.get("ids_vistos") or [])
        ids.extend(str(item) for item in pendente.get("ids_vistos", []) if item)
        refs = list(cursor.get("refs_vistas") or [])
        refs.extend(str(item) for item in pendente.get("refs_vistas", []) if item)
        cursor["ids_vistos"] = list(dict.fromkeys(ids))
        cursor["refs_vistas"] = list(dict.fromkeys(refs))


def carregar_checkpoint(data_hoje: str) -> set:
    arq = _obter_caminho_checkpoint(data_hoje)
    if not os.path.exists(arq):
        return set()
    with open(arq, "r", encoding="utf-8") as f:
        return set(linha.strip() for linha in f if linha.strip())


def carregar_checkpoint_semanal(data_hoje: str, dias_validade: int = 7) -> set:
    """Carrega checkpoints válidos dentro da janela de `dias_validade` dias (padrão: 7 dias).

    Entradas CONCLUIDO dentro da janela são mantidas; entradas INDISPONIVEL que já
    tenham um CONCLUIDO correspondente dentro da janela são ignoradas.
    """
    try:
        dt_base = datetime.strptime(str(data_hoje or "").strip(), "%d/%m/%Y")
    except ValueError:
        return carregar_checkpoint(data_hoje)

    chaves_concluidas = set()
    tuplas_concluidas = set()
    chaves_indisp = []
    chaves_outras = set()

    for delta in range(max(1, int(dias_validade))):
        dt_dia = (dt_base - timedelta(days=delta)).strftime("%d/%m/%Y")
        for linha in carregar_checkpoint(dt_dia):
            if linha.startswith("CONCLUIDO|"):
                chaves_concluidas.add(linha)
                reg = _checkpoint_registro(linha)
                if reg:
                    tuplas_concluidas.add((
                        reg.get("cliente", ""),
                        reg.get("sistema", ""),
                        reg.get("uf", ""),
                        reg.get("processo", ""),
                    ))
            elif linha.startswith("INDISPONIVEL|"):
                chaves_indisp.append(linha)
            elif delta == 0:
                chaves_outras.add(linha)

    resultado = set(chaves_concluidas) | chaves_outras
    for linha_ind in chaves_indisp:
        reg = _checkpoint_registro(linha_ind)
        tupla = (
            reg.get("cliente", ""),
            reg.get("sistema", ""),
            reg.get("uf", ""),
            reg.get("processo", ""),
        ) if reg else None
        if tupla and tupla in tuplas_concluidas:
            continue
        resultado.add(linha_ind)
    return resultado


def _checkpoint_processo(
    tipo: str,
    cliente: str,
    sistema: str,
    uf: str,
    processo: str,
    status: str = "",
    grau: str = "",
) -> str:
    registro = {
        "cliente": str(cliente or ""),
        "sistema": str(sistema or "").upper(),
        "uf": str(uf or "").upper(),
        "processo": str(processo or ""),
    }
    if status:
        registro["status"] = str(status)
    if grau:
        registro["grau"] = str(grau)
    return f"{tipo}|{json.dumps(registro, ensure_ascii=False, sort_keys=True)}"


def _checkpoint_registro(chave: str) -> dict:
    try:
        tipo, conteudo = chave.split("|", 1)
        if tipo not in ("CONCLUIDO", "INDISPONIVEL", "PJE_CURSOR"):
            return {}
        registro = json.loads(conteudo)
        return registro if isinstance(registro, dict) else {}
    except (ValueError, json.JSONDecodeError):
        return {}


def _checkpoint_corresponde(
    chave: str, tipo: str, cliente: str, sistema: str, uf: str, processo: str
) -> bool:
    registro = _checkpoint_registro(chave)
    return bool(
        registro
        and chave.startswith(f"{tipo}|")
        and registro.get("cliente") == str(cliente or "")
        and registro.get("sistema") == str(sistema or "").upper()
        and registro.get("uf") == str(uf or "").upper()
        and registro.get("processo") == str(processo or "")
    )


def _checkpoint_concluido_outro_sistema(
    chaves: set, cliente: str, uf: str, processo: str
) -> bool:
    cli_str = str(cliente or "")
    uf_up = str(uf or "").upper()
    proc_str = str(processo or "")
    for chave in chaves:
        if not chave.startswith("CONCLUIDO|"):
            continue
        reg = _checkpoint_registro(chave)
        if (
            reg
            and reg.get("cliente") == cli_str
            and reg.get("uf") == uf_up
            and reg.get("processo") == proc_str
        ):
            return True
    return False


def _registrar_gravacoes_extrato(
    modulo: str,
    cliente: str,
    processos_snap: list,
    atualizacoes: list,
) -> None:
    """Registra em JSON as linhas pertinentes gravadas no Word pelo robô para uso do Extrato RJ/FL."""
    if not atualizacoes:
        return
    arq_json = os.path.join(os.path.dirname(os.path.abspath(__file__)), "extrato_gravacoes_esteira.json")
    mapa_idx_proc = {}
    for p in (processos_snap or []):
        try:
            idx_p = int(p.get("idx_paragrafo_insercao", -1))
        except Exception:
            continue
        if idx_p >= 0:
            mapa_idx_proc[idx_p] = str(p.get("processo") or "").strip()

    novos_por_proc = {}
    for at in atualizacoes:
        try:
            idx_at = int(at.get("idx_paragrafo_insercao", -1))
        except Exception:
            continue
        num_proc = mapa_idx_proc.get(idx_at, "")
        dig = extrair_apenas_digitos(num_proc)
        if len(dig) != 20:
            continue
        for ln in (at.get("linhas_novas") or []):
            ln_txt = str(ln or "").strip()
            low = ln_txt.lower()
            if not ln_txt:
                continue
            if (
                ("sem movimenta" in low and "pertinent" in low)
                or ("sem manifesta" in low and "pertinent" in low)
                or ("sem altera" in low and "pertinent" in low)
            ):
                continue
            m_dt = re.match(r"^\s*(\d{2}/\d{2}/\d{4})\b", ln_txt)
            dt_str = _sanitizar_data_mov_nao_futura(m_dt.group(1) if m_dt else "", datetime.now().strftime("%d/%m/%Y"), ln_txt)
            novos_por_proc.setdefault(dig, []).append({"data": dt_str, "texto": ln_txt})

    if not novos_por_proc:
        return

    try:
        dados = {}
        if os.path.exists(arq_json):
            with open(arq_json, "r", encoding="utf-8") as f:
                dados = json.load(f) or {}
    except Exception:
        dados = {}

    agora_ts = time.time()
    limite_ts = agora_ts - (7 * 86400)
    dados = {
        k: v for k, v in dados.items()
        if isinstance(v, dict) and float(v.get("ts") or 0) >= limite_ts
    }
    mod_up = str(modulo or "RJ").strip().upper()
    hoje_str = datetime.now().strftime("%d/%m/%Y")

    for dig, linhas in novos_por_proc.items():
        chave = f"{mod_up}|{dig}"
        reg_ex = dados.get(chave)
        existentes = []
        if isinstance(reg_ex, dict) and reg_ex.get("data_execucao") == hoje_str:
            existentes = list(reg_ex.get("linhas") or [])
        vistos_txt = {x.get("texto") for x in existentes if isinstance(x, dict)}
        for item_ln in linhas:
            if item_ln["texto"] not in vistos_txt:
                existentes.append(item_ln)
                vistos_txt.add(item_ln["texto"])
        dados[chave] = {
            "modulo": mod_up,
            "digitos": dig,
            "cliente": str(cliente or "").strip(),
            "data_execucao": hoje_str,
            "ts": agora_ts,
            "linhas": existentes,
        }

    try:
        with open(arq_json, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _corrigir_datas_futuras_processo_word(
    proc_info: dict,
    caminho_word: str = "",
    modulo: str = "RJ",
    empresa: str = "",
) -> None:
    """Corrige automaticamente datas futuras de corte no Word usando IA Gemini (com fallback local)."""
    if not isinstance(proc_info, dict):
        return
    hoje_dt = datetime.now().date()
    hoje_str = hoje_dt.strftime("%d/%m/%Y")
    campos = ("ultima_data", "ultima_data_1g", "ultima_data_2g")
    substituicoes = {}

    for campo in campos:
        dt_str = str(proc_info.get(campo) or "").strip()
        if not dt_str:
            continue
        dt_val = parse_data_movimentacao(dt_str)
        if dt_val is None or dt_val <= hoje_dt:
            continue

        nova_str = ""
        if ia_google is not None and ia_google.ia_disponivel():
            try:
                ctx_w = str(proc_info.get("ultimo_texto_mov") or "")
                cand_ia = ia_google.corrigir_data_futura_ia(dt_str, ctx_w, hoje_str)
                dt_ia = parse_data_movimentacao(cand_ia)
                if dt_ia is not None and dt_ia <= hoje_dt:
                    nova_str = dt_ia.strftime("%d/%m/%Y")
            except Exception:
                nova_str = ""

        if not nova_str:
            try:
                dt_local = dt_val.replace(year=hoje_dt.year)
            except ValueError:
                dt_local = hoje_dt
            if dt_local > hoje_dt:
                dt_local = hoje_dt
            nova_str = dt_local.strftime("%d/%m/%Y")

        proc_info[campo] = nova_str
        substituicoes[dt_str] = nova_str
        print(
            f"  [WORD DATA CORRIGIDA] {proc_info.get('processo') or '-'} ({campo}): "
            f"{dt_str} -> {nova_str}"
        )

    if substituicoes and caminho_word and os.path.exists(caminho_word) and not AMBIENTE_TESTE:
        try:
            doc_corr = docx.Document(caminho_word)
            alterou_docx = False
            idx_alvo = proc_info.get("idx_paragrafo_insercao")
            if isinstance(idx_alvo, int) and 0 <= idx_alvo < len(doc_corr.paragraphs):
                p_corr = doc_corr.paragraphs[idx_alvo]
                for d_ant, d_nov in substituicoes.items():
                    if d_ant in p_corr.text:
                        for run in p_corr.runs:
                            if d_ant in run.text:
                                run.text = run.text.replace(d_ant, d_nov)
                                alterou_docx = True
                        if not alterou_docx:
                            p_corr.text = p_corr.text.replace(d_ant, d_nov)
                            alterou_docx = True
            if alterou_docx:
                doc_corr.save(caminho_word)
                _espelhar_word_pasta_organizada(caminho_word, empresa, modulo)
                print(f"  [WORD SALVO] Data futura corrigida no Word: {os.path.basename(caminho_word)}")
        except Exception as e_corr_w:
            print(f"  [AVISO WORD DATA] Não foi possível salvar data corrigida no Word ({e_corr_w}); usando em memória.")


def _uf_executar_ao_final(uf: str) -> bool:
    return str(uf or "").strip().upper() in UFS_EXECUTAR_AO_FINAL


def _prioridade_uf_fila(uf: str) -> int:
    """0 = UFs normais, 1 = MT (no final, antes de BA/SE), 2 = BA/RR/SE."""
    uf_up = str(uf or "").strip().upper()
    if uf_up == "MT":
        return 1
    if uf_up in UFS_EXECUTAR_AO_FINAL:
        return 2
    return 0


def salvar_checkpoint(chave_checkpoint: str, data_hoje: str) -> None:
    arq = _obter_caminho_checkpoint(data_hoje)
    existentes = carregar_checkpoint(data_hoje)
    if chave_checkpoint in existentes:
        return
    with open(arq, "a", encoding="utf-8") as f:
        f.write(f"{chave_checkpoint}\n")


def _checkpoint_pje_corresponde(
    chave: str, cliente: str, uf: str, processo: str, grau: str
) -> bool:
    registro = _checkpoint_registro(chave)
    return bool(
        registro
        and chave.startswith("PJE_CURSOR|")
        and registro.get("cliente") == str(cliente or "")
        and registro.get("sistema") == "PJE"
        and registro.get("uf") == str(uf or "").upper()
        and registro.get("processo") == str(processo or "")
        and registro.get("grau") == str(grau or "")
    )


def _obter_ids_checkpoint_pje(
    data_hoje: str, cliente: str, uf: str, processo: str, grau: str
) -> list:
    ids_vistos = []
    for chave in carregar_checkpoint(data_hoje):
        if not _checkpoint_pje_corresponde(chave, cliente, uf, processo, grau):
            continue
        registro = _checkpoint_registro(chave)
        ids_vistos.extend(str(item) for item in registro.get("ids_vistos", []) if item)
    return list(dict.fromkeys(ids_vistos))


def _salvar_checkpoint_pje_cursor(
    data_hoje: str,
    cliente: str,
    uf: str,
    processo: str,
    grau: str,
    ultima_data_word: str,
    ultimo_id_word: str,
    ids_encontrados: list,
) -> None:
    ids_vistos = _obter_ids_checkpoint_pje(data_hoje, cliente, uf, processo, grau)
    ids_vistos.extend(str(item) for item in ids_encontrados if item)
    ids_vistos = list(dict.fromkeys(ids_vistos))

    for chave in carregar_checkpoint(data_hoje):
        if _checkpoint_pje_corresponde(chave, cliente, uf, processo, grau):
            remover_checkpoint(chave, data_hoje)

    registro = {
        "cliente": str(cliente or ""),
        "sistema": "PJE",
        "uf": str(uf or "").upper(),
        "processo": str(processo or ""),
        "grau": str(grau or ""),
        "ultima_data_word": str(ultima_data_word or ""),
        "ultimo_id_word": str(ultimo_id_word or ""),
        "ids_vistos": ids_vistos,
    }
    chave = f"PJE_CURSOR|{json.dumps(registro, ensure_ascii=False, sort_keys=True)}"
    salvar_checkpoint(chave, data_hoje)


def registrar_etapa_checkpoint(
    fase: str,
    atual: int,
    total: int,
    detalhe: str,
    data_hoje: str,
) -> None:
    for chave in carregar_checkpoint(data_hoje):
        if chave.startswith("ETAPA|"):
            remover_checkpoint(chave, data_hoje)

    registro = {
        "fase": str(fase or ""),
        "atual": int(atual),
        "total": int(total),
        "detalhe": str(detalhe or ""),
    }
    salvar_checkpoint(
        f"ETAPA|{json.dumps(registro, ensure_ascii=False, sort_keys=True)}",
        data_hoje,
    )


def limpar_etapas_checkpoint(data_hoje: str) -> None:
    for chave in carregar_checkpoint(data_hoje):
        if chave.startswith("ETAPA|"):
            remover_checkpoint(chave, data_hoje)


def remover_checkpoint(chave_checkpoint: str, data_hoje: str) -> None:
    arq = _obter_caminho_checkpoint(data_hoje)
    if not os.path.exists(arq):
        return
    with open(arq, "r", encoding="utf-8") as f:
        linhas = [linha for linha in f if linha.strip() != chave_checkpoint]
    with open(arq, "w", encoding="utf-8") as f:
        f.writelines(linhas)


def registrar_pasta_nao_encontrada(empresa: str, cnpj: str, data_hoje: str) -> None:
    arq = _obter_caminho_pastas_faltantes(data_hoje)
    registro = f"{empresa} | CNPJ: {cnpj or 'N/I'}"
    existentes = set()
    if os.path.exists(arq):
        with open(arq, "r", encoding="utf-8") as f:
            existentes = set(l.strip() for l in f if l.strip())
    if registro not in existentes:
        with open(arq, "a", encoding="utf-8") as f:
            f.write(f"{registro}\n")


def carregar_pastas_nao_encontradas_hoje(data_hoje: str) -> list:
    arq = _obter_caminho_pastas_faltantes(data_hoje)
    if not os.path.exists(arq):
        return []
    with open(arq, "r", encoding="utf-8") as f:
        return [l.strip() for l in f if l.strip()]


def registrar_documento_gerado(caminho_docx: str, data_hoje: str) -> None:
    with open(_obter_caminho_manifesto(data_hoje), "a", encoding="utf-8") as f:
        f.write(f"{caminho_docx}\n")


def _limpar_snapshots_e_words_teste_hoje(data_hoje: str, modulo: str) -> None:
    """Remove snapshots diários e Words de teste do dia para rodar como a 1ª execução de hoje."""
    pasta_ctrl = _obter_pasta_controle()
    prefixo = "TESTE - " if AMBIENTE_TESTE else ""
    modulo_up = re.sub(r"[^A-Za-z0-9_-]", "_", str(modulo or "RJ").upper())
    data_arq = data_hoje.replace("/", "-")
    padrao_snap = f"{prefixo}snapshot_{modulo_up}_{data_arq}_"

    if os.path.isdir(pasta_ctrl):
        for nome_arq in os.listdir(pasta_ctrl):
            if nome_arq.startswith(padrao_snap) and nome_arq.endswith(".json"):
                caminho_snap = os.path.join(pasta_ctrl, nome_arq)
                try:
                    os.remove(caminho_snap)
                    print(f"  [LIMPO {modulo_up}] Snapshot diário removido: {nome_arq}")
                except OSError as erro:
                    print(f"  [ALERTA {modulo_up}] Falha ao remover snapshot {nome_arq}: {erro}")

    if AMBIENTE_TESTE and os.path.isdir(PASTA_WORD_TESTE):
        sufixo_word = f"_{modulo_up}.docx".upper()
        for nome_word in os.listdir(PASTA_WORD_TESTE):
            if nome_word.upper().endswith(sufixo_word):
                caminho_word = os.path.join(PASTA_WORD_TESTE, nome_word)
                try:
                    os.remove(caminho_word)
                    print(f"  [LIMPO {modulo_up}] Word de teste removido: {nome_word}")
                except OSError as erro:
                    print(f"  [ALERTA {modulo_up}] Falha ao remover Word de teste {nome_word}: {erro}")


def apagar_documentos_gerados_hoje(
    data_hoje: str, preservar_relatorios: bool = False
) -> None:
    arq_man = _obter_caminho_manifesto(data_hoje)
    arq_chk = _obter_caminho_checkpoint(data_hoje)
    arq_pf = _obter_caminho_pastas_faltantes(data_hoje)
    modulo = str(_MODULO_ATUAL or "").strip().upper()
    removidos = 0

    if preservar_relatorios:
        if os.path.exists(arq_chk):
            try:
                os.remove(arq_chk)
            except OSError as erro:
                raise RuntimeError(
                    f"Falha ao apagar o checkpoint do módulo {modulo}: {erro}"
                ) from erro
        print(
            f"[LIMPEZA {modulo}] Checkpoint de execução zerado; "
            "relatórios e snapshot diário preservados."
        )
        return

    def apagar_documentos_manifestados(caminhos, selecionar_para_apagar=None):
        nonlocal removidos
        restantes = []
        for caminho in caminhos:
            caminho = caminho.strip()
            if not caminho:
                continue
            if selecionar_para_apagar and not selecionar_para_apagar(caminho):
                restantes.append(caminho)
                continue
            try:
                if os.path.exists(caminho):
                    os.remove(caminho)
                    print(f"  [LIMPO {modulo}] Documento anterior removido: {os.path.basename(caminho)}")
                    removidos += 1
            except OSError as erro:
                print(f"  [ALERTA {modulo}] Falha ao remover {os.path.basename(caminho)}: {erro}")
                restantes.append(caminho)
        return restantes

    if os.path.exists(arq_man):
        with open(arq_man, "r", encoding="utf-8") as f:
            caminhos = f.readlines()
        restantes = apagar_documentos_manifestados(set(caminhos))
        try:
            if restantes:
                with open(arq_man, "w", encoding="utf-8") as f:
                    f.writelines(f"{caminho}\n" for caminho in restantes)
            else:
                os.remove(arq_man)
        except OSError as erro:
            print(f"  [ALERTA {modulo}] Falha ao atualizar manifesto: {erro}")

    if modulo in ("RJ", "FL"):
        prefixo = "TESTE - " if AMBIENTE_TESTE else ""
        manifesto_legado = os.path.join(
            _obter_pasta_controle(),
            f"{prefixo}gerados_{data_hoje.replace('/', '-')}.txt",
        )
        if os.path.exists(manifesto_legado):
            with open(manifesto_legado, "r", encoding="utf-8") as f:
                caminhos_legados = f.readlines()

            def pertence_ao_modulo(caminho):
                pasta_relatorio = os.path.dirname(caminho.strip())
                pasta_modulo = os.path.basename(os.path.dirname(pasta_relatorio))
                pasta_norm = _limpar_chave_pasta(pasta_modulo)
                return bool(
                    re.search(rf"\b{modulo}\b", pasta_norm)
                    or pasta_norm.endswith(modulo)
                    or (modulo == "RJ" and "RECUPERACAO JUDICIAL" in pasta_norm)
                )

            restantes_legados = apagar_documentos_manifestados(
                caminhos_legados,
                selecionar_para_apagar=pertence_ao_modulo,
            )
            try:
                if restantes_legados:
                    with open(manifesto_legado, "w", encoding="utf-8") as f:
                        f.writelines(f"{caminho}\n" for caminho in restantes_legados)
                else:
                    os.remove(manifesto_legado)
            except OSError as erro:
                print(f"  [ALERTA {modulo}] Falha ao atualizar manifesto legado: {erro}")

    for arq_ctrl in (arq_chk, arq_pf):
        if os.path.exists(arq_ctrl):
            try:
                os.remove(arq_ctrl)
            except OSError as erro:
                print(f"  [ALERTA {modulo}] Falha ao remover controle {os.path.basename(arq_ctrl)}: {erro}")
    print(f"[LIMPEZA {modulo}] {removidos} documento(s) removidos. Checkpoint do módulo zerado.")


def gerar_relatorio_diario_execucao(
    erros_por_tribunal: dict,
    sucessos_alteracoes: dict,
    pastas_nao_encontradas: list = None,
    erros_detalhados: list = None,
    pendentes_instabilidade: list = None,
    indisponiveis_vermelho: list = None,
    clientes_analisados: list = None,
    modulo: str = "RJ",
    aba_diario: str = "",
    total_processos: int = 0,
    inicio_execucao: datetime = None,
    processos_validacao: list = None,
    processos_travados: list = None,
) -> str:
    nome_pasta_rel = "relatorios_execucao (TESTE)" if AMBIENTE_TESTE else "relatorios_execucao"
    pasta_rel = os.path.join(os.path.dirname(os.path.abspath(__file__)), nome_pasta_rel)
    os.makedirs(pasta_rel, exist_ok=True)

    agora = datetime.now()
    mod_up = str(modulo or "RJ").strip().upper()
    prefixo = "TESTE - " if AMBIENTE_TESTE else ""
    base_nome = agora.strftime(f"{prefixo}relatorio_{mod_up}_%Y.%m.%d_%H.%M.%S")
    caminho_txt = os.path.join(pasta_rel, f"{base_nome}.txt")
    caminho_xlsx = os.path.join(pasta_rel, f"{base_nome}.xlsx")

    # Log exclusivo na pasta de erros (separado do relatório geral de execução)
    pasta_erros = obter_pasta_relatorios_erros()
    caminho_txt_erros = os.path.join(
        pasta_erros, agora.strftime(f"{prefixo}LOG_ERROS_{mod_up}_%Y.%m.%d_%H.%M.%S.txt")
    )

    pastas_nao_encontradas = pastas_nao_encontradas or []
    erros_detalhados = erros_detalhados or []
    erros_detalhados = [
        dict(erro, fluxo=erro.get("fluxo") or mod_up)
        for erro in erros_detalhados
    ]
    total_contador_erros = sum(int(quantidade) for quantidade in erros_por_tribunal.values())
    diferenca_erros = max(0, total_contador_erros - len(erros_detalhados))
    categorias_erro = [
        categoria
        for categoria, quantidade in erros_por_tribunal.items()
        for _ in range(int(quantidade))
    ]
    for idx_erro in range(diferenca_erros):
        categoria = categorias_erro[idx_erro] if idx_erro < len(categorias_erro) else "Erro sem categoria"
        partes = str(categoria).split()
        erros_detalhados.append({
            "sistema": partes[0].upper() if partes else "AUTOMACAO",
            "uf": partes[1].upper() if len(partes) > 1 else "-",
            "grau": "-",
            "cliente": "-",
            "numero_processo": "-",
            "motivo": (
                f"{categoria}: ocorrência registrada no contador da execução, "
                "sem detalhe individual disponível."
            ),
            "acao_humana": "Verificar o diagnóstico da execução",
            "anotacao": "",
            "fluxo": mod_up,
        })
    pendentes_instabilidade = pendentes_instabilidade or []
    indisponiveis_vermelho = indisponiveis_vermelho or []
    clientes_analisados = clientes_analisados or []
    processos_validacao = processos_validacao or []

    qtd_clientes_com_alteracao = len(sucessos_alteracoes)
    total_manifestacoes_pertinentes = sum(int(v.get("qtd", 0)) for v in sucessos_alteracoes.values())
    total_erros = len(erros_detalhados)
    erros_por_sistema_estado = defaultdict(int)
    for erro in erros_detalhados:
        chave_erro = f"{erro.get('sistema', 'AUTOMACAO')} {erro.get('uf', '-')}".strip()
        erros_por_sistema_estado[chave_erro] += 1
    qtd_sem_alteracao = sum(1 for c in clientes_analisados if c.get("status") == "SEM ALTERAÇÃO PERTINENTE")
    qtd_pulados_chk = sum(1 for c in clientes_analisados if c.get("status") == "JÁ CONCLUÍDO NO CHECKPOINT")
    duracao_str = str(agora - inicio_execucao).split(".")[0] if inicio_execucao else "N/I"

    linhas = [
        "=" * 84,
        f"RELATORIO DA EXECUCAO [{mod_up}] - {agora.strftime('%d/%m/%Y %H:%M:%S')}",
        "=" * 84,
        "",
        "--- RESUMO EXECUTIVO ---",
        f"  Modulo / Aba do Diario                : {mod_up} | {aba_diario or 'Padrao do dia'}",
        f"  Duracao da Execucao                   : {duracao_str}",
        f"  Total de Clientes na Lista/Analisados : {len(clientes_analisados)}",
        f"  Total de Processos Consultados        : {total_processos}",
        f"  Clientes COM Manifestacoes Pertinentes: {qtd_clientes_com_alteracao} cliente(s) ({total_manifestacoes_pertinentes} manifestacao(oes))",
        f"  Clientes SEM Alteracao Pertinente     : {qtd_sem_alteracao}",
        f"  Ja Concluidos no Checkpoint           : {qtd_pulados_chk}",
        f"  Total de Erros Ocorridos              : {total_erros}",
        f"  Pendentes Checkpoint (Bolinha Amarela): {len(pendentes_instabilidade)} processo(s)",
        f"  Nao Pesquisados (Bolinha Vermelha)    : {len(indisponiveis_vermelho)} processo(s)",
        f"  Pastas Nao Encontradas na Rede        : {len(pastas_nao_encontradas)}",
        "",
        "--- CLIENTES COM ALTERACOES PERTINENTES E ENDERECO DAS PASTAS ---",
    ]
    if sucessos_alteracoes:
        for idx_s, (cliente_nome, info_alt) in enumerate(sucessos_alteracoes.items(), 1):
            linhas.append(
                f"  {idx_s:02d}. {cliente_nome} | Manifestacoes Pertinentes: {info_alt['qtd']}"
            )
            linhas.append(f"      Pasta  : {info_alt['pasta']}")
            if info_alt.get("arquivo"):
                linhas.append(f"      Arquivo: {info_alt['arquivo']}")
    else:
        linhas.append("  Nenhum cliente teve manifestacao pertinente registrada nesta execucao.")

    linhas.extend(["", f"--- TODOS OS CLIENTES ANALISADOS ({len(clientes_analisados)}) ---"])
    if clientes_analisados:
        for idx_c, cli in enumerate(clientes_analisados, 1):
            linhas.append(
                f"  {idx_c:03d}. {cli.get('cliente', '-')} | Status: {cli.get('status', '-')} "
                f"| Pertinentes: {cli.get('manifestacoes_pertinentes', 0)} "
                f"| Processos: {cli.get('processos') or '-'}"
            )
            if cli.get("endereco_pasta"):
                linhas.append(f"       Pasta: {cli.get('endereco_pasta')}")
            if cli.get("observacao"):
                linhas.append(f"       Obs. : {cli.get('observacao')}")
    else:
        linhas.append("  Nenhum cliente registrado.")

    linhas.extend(["", "--- ERROS / OCORRENCIAS POR SISTEMA E ESTADO ---"])
    if erros_por_sistema_estado:
        for chave, qtd in sorted(erros_por_sistema_estado.items()):
            linhas.append(f"  {chave}: {qtd} erro(s)")
    else:
        linhas.append("  Nenhum erro registrado.")

    linhas.extend(["", "--- PENDENTES NO CHECKPOINT POR INSTABILIDADE (BOLINHA AMARELA/LARANJA) ---"])
    if pendentes_instabilidade:
        for item_am in pendentes_instabilidade:
            linhas.append(
                f"  • [{item_am.get('sistema', '-')}/{item_am.get('uf', '-')} {item_am.get('grau', '')}ºG] "
                f"Cliente: {item_am.get('cliente', '-')} | Processo: {item_am.get('numero_processo', '-')} "
                f"| Relatorio: {item_am.get('relatorio', '-')}"
            )
        linhas.append("  (Use 'Reprocessar indisponíveis' para tentar somente estes processos novamente.)")
    else:
        linhas.append("  Nenhum processo pulado por instabilidade (bolinha amarela).")

    linhas.extend(["", "--- RELATORIOS NAO PESQUISADOS POR INDISPONIBILIDADE (BOLINHA VERMELHA) ---"])
    if indisponiveis_vermelho:
        for item_vm in indisponiveis_vermelho:
            linhas.append(
                f"  • Relatorio: {item_vm.get('relatorio', '-')} | Cliente: {item_vm.get('cliente', '-')} "
                f"| [{item_vm.get('sistema', '-')}/{item_vm.get('uf', '-')} {item_vm.get('grau', '')}ºG] "
                f"Processo: {item_vm.get('numero_processo', '-')}"
            )
    else:
        linhas.append("  Nenhum relatorio deixou de ser pesquisado por indisponibilidade (bolinha vermelha).")

    linhas.extend(["", "--- PASTAS NAO ENCONTRADAS NA REDE (PENDENTES PARA CHECKPOINT) ---"])
    if pastas_nao_encontradas:
        for item_p in pastas_nao_encontradas:
            linhas.append(f"  • Pasta/Cliente: {item_p['empresa']} | CNPJ: {item_p.get('cnpj') or 'N/I'}")
        linhas.append("  (Dica: corrija o nome das pastas acima na rede e rode no modo 'Continuar do Checkpoint'.)")
    else:
        linhas.append("  Todas as pastas de clientes foram localizadas.")

    linhas.extend(["", "--- DETALHAMENTO DE ERROS E ANOTACOES HUMANAS ---"])
    if erros_detalhados:
        for idx_e, err in enumerate(erros_detalhados, 1):
            linhas.append(
                f"  {idx_e:02d}. [{err.get('sistema', '-')}/{err.get('uf', '-')} {err.get('grau', '')}ºG] "
                f"Cliente: {err.get('cliente', '-')} | Processo: {err.get('numero_processo', '-')}"
            )
            linhas.append(f"      Fluxo: {err.get('fluxo') or mod_up}")
            linhas.append(f"      Motivo: {err.get('motivo', '-')}")
            if err.get("evidencia_txt"):
                linhas.append(f"      Evidência TXT: {err['evidencia_txt']}")
            if err.get("evidencia_print"):
                linhas.append(f"      Evidência PRINT: {err['evidencia_print']}")
            if err.get("acao_humana"):
                linhas.append(f"      Acao Operador: {err.get('acao_humana')}")
            if err.get("anotacao"):
                linhas.append(f"      ANOTACAO P/ CORRECAO: {err.get('anotacao')}")
    else:
        linhas.append("  Nenhuma anotacao ou falha detalhada registrada.")

    processos_travados = processos_travados or []
    linhas.extend(["", f"--- PROCESSOS QUE TRAVARAM (LIMITE DE {TIMEOUT_MAX_PROCESSO_SEG:.0f}s EXCEDIDO) ---"])
    if processos_travados:
        for idx_t, trav in enumerate(processos_travados, 1):
            linhas.append(
                f"  {idx_t:02d}. [{trav.get('sistema', '-')}/{trav.get('uf', '-')} {trav.get('grau', '-')}ºG] "
                f"Cliente: {trav.get('cliente', '-')} | Processo: {trav.get('numero_processo', '-')} | "
                f"Tempo ativo: {trav.get('tempo_seg', 60):.1f}s"
            )
            if trav.get("url"):
                linhas.append(f"      URL: {trav['url']}")
            if trav.get("titulo"):
                linhas.append(f"      Título: {trav['titulo']}")
            for i_ab, ab in enumerate(trav.get("diagnostico_abas") or [], 1):
                if ab.get("modais"):
                    linhas.append(f"      Aba {i_ab} modais: {ab['modais']}")
                if ab.get("iframes"):
                    linhas.append(f"      Aba {i_ab} iframes: {len(ab['iframes'])} ({[f.get('src') or f.get('id') for f in ab['iframes'][:3]]})")
            if trav.get("texto_tela"):
                linhas.append(f"      Tela: {trav['texto_tela'][:300]}")
            if trav.get("evidencia_txt"):
                linhas.append(f"      Diagnóstico TXT: {trav['evidencia_txt']}")
            if trav.get("evidencia_print"):
                linhas.append(f"      Print PNG: {trav['evidencia_print']}")
    else:
        linhas.append("  Nenhum processo excedeu o limite de 60s nesta execucao.")

    linhas.append("=" * 84)

    texto_relatorio = "\n".join(linhas)
    logger.info("\n" + texto_relatorio)
    with open(caminho_txt, "w", encoding="utf-8") as f:
        f.write(texto_relatorio + "\n")

    # Gera o LOG EXCLUSIVO DE ERROS com ranking para filtro e pronto para copiar/colar
    try:
        ranking_tipo = defaultdict(int)
        ranking_tribunal = defaultdict(int)
        ranking_cruzado = defaultdict(int)
        for err in erros_detalhados:
            tp = err.get("tipo_erro") or _classificar_tipo_erro(
                err.get("motivo", ""), err.get("sistema", "")
            )
            trib = f"{err.get('sistema', '-')} {err.get('uf', '-')} {err.get('grau', '-')}ºG"
            ranking_tipo[tp] += 1
            ranking_tribunal[trib] += 1
            ranking_cruzado[(tp, trib)] += 1

        linhas_log_erros = [
            "=" * 84,
            f"LOG EXCLUSIVO DE ERROS [{mod_up}] - {agora.strftime('%d/%m/%Y %H:%M:%S')}",
            f"Total de Erros: {len(erros_detalhados)}",
            "=" * 84,
            "",
            "--- RANKING POR TIPO DE ERRO (ONDE MAIS ACONTECEM) ---",
        ]
        if ranking_tipo:
            for tp, qtd in sorted(ranking_tipo.items(), key=lambda x: x[1], reverse=True):
                linhas_log_erros.append(f"  {qtd:03d}x | {tp}")
        else:
            linhas_log_erros.append("  Nenhum erro registrado.")

        linhas_log_erros.extend(["", "--- RANKING POR TRIBUNAL / UF / GRAU ---"])
        for trib, qtd in sorted(ranking_tribunal.items(), key=lambda x: x[1], reverse=True):
            linhas_log_erros.append(f"  {qtd:03d}x | {trib}")

        linhas_log_erros.extend(["", "--- FILTRO CRUZADO (TIPO x TRIBUNAL) ---"])
        for (tp, trib), qtd in sorted(ranking_cruzado.items(), key=lambda x: x[1], reverse=True):
            linhas_log_erros.append(f"  {qtd:03d}x | {tp} | {trib}")

        linhas_log_erros.extend(["", "--- DETALHES COMPLETOS PARA COPIAR E COLAR ---"])
        for idx_e, err in enumerate(erros_detalhados, 1):
            tp = err.get("tipo_erro") or _classificar_tipo_erro(
                err.get("motivo", ""), err.get("sistema", "")
            )
            linhas_log_erros.append(
                f"\n[ERRO {idx_e:03d}] Tipo: {tp} | {err.get('sistema', '-')}/{err.get('uf', '-')} "
                f"{err.get('grau', '-')}ºG | Cliente: {err.get('cliente', '-')} | Proc: {err.get('numero_processo', '-')}"
            )
            linhas_log_erros.append(f"  Motivo    : {err.get('motivo', '-')}")
            if err.get("url"):
                linhas_log_erros.append(f"  URL       : {err['url']}")
            if err.get("texto_tela"):
                linhas_log_erros.append(f"  Tela      : {err['texto_tela']}")
            if err.get("detalhe"):
                linhas_log_erros.append(f"  Traceback : {err['detalhe'].strip()}")
            if err.get("evidencia_txt"):
                linhas_log_erros.append(f"  Arq. TXT  : {err['evidencia_txt']}")
            if err.get("evidencia_print"):
                linhas_log_erros.append(f"  Arq. Print: {err['evidencia_print']}")

        linhas_log_erros.extend(["", f"--- PROCESSOS QUE TRAVARAM (LIMITE DE {TIMEOUT_MAX_PROCESSO_SEG:.0f}s EXCEDIDO) ---"])
        if processos_travados:
            for idx_t, trav in enumerate(processos_travados, 1):
                linhas_log_erros.append(
                    f"  {idx_t:02d}. [{trav.get('sistema', '-')}/{trav.get('uf', '-')}] "
                    f"Proc: {trav.get('numero_processo', '-')} | Cliente: {trav.get('cliente', '-')} | "
                    f"{trav.get('tempo_seg', 60):.1f}s | URL: {trav.get('url') or '-'}"
                )
                if trav.get("evidencia_txt"):
                    linhas_log_erros.append(f"      TXT: {trav['evidencia_txt']}")
                if trav.get("evidencia_print"):
                    linhas_log_erros.append(f"      PNG: {trav['evidencia_print']}")
        else:
            linhas_log_erros.append("  Nenhum processo travado.")

        with open(caminho_txt_erros, "w", encoding="utf-8") as f:
            f.write("\n".join(linhas_log_erros) + "\n")
        print(f"[LOG ERROS] Exclusivo salvo em: {caminho_txt_erros}")
        try:
            from relatorio_erros_central import gerar_relatorio_erros_centralizado
            res_central = gerar_relatorio_erros_centralizado(
                pasta_erros=pasta_erros,
                checkpoint_semanal=carregar_checkpoint_semanal(agora.strftime("%d/%m/%Y"), dias_validade=7),
                erros_detalhados_atual=erros_detalhados,
                sistemas_por_uf=SISTEMAS_POR_UF,
                mapa_sistema_uf=MAPA_SISTEMA_POR_UF,
            )
            print(f"[ERROS CENTRALIZADO] Atualizado ({res_central['total']} pendência(s)): {res_central['caminho_html']}")
        except Exception as e_cent:
            print(f"[AVISO] Falha ao atualizar relatório centralizado de erros: {e_cent}")
    except Exception as e_cp:
        print(f"[AVISO] Falha ao gerar log exclusivo de erros: {e_cp}")

    try:
        with pd.ExcelWriter(caminho_xlsx, engine="openpyxl") as writer:
            df_exec = pd.DataFrame([
                {"Indicador": "Módulo", "Valor": mod_up},
                {"Indicador": "Aba do Diário", "Valor": aba_diario or "Padrão do dia"},
                {"Indicador": "Data/Hora Finalização", "Valor": agora.strftime("%d/%m/%Y %H:%M:%S")},
                {"Indicador": "Duração", "Valor": duracao_str},
                {"Indicador": "Total de Clientes na Lista/Analisados", "Valor": len(clientes_analisados)},
                {"Indicador": "Total de Processos Consultados", "Valor": total_processos},
                {"Indicador": "Clientes COM Manifestações Pertinentes", "Valor": qtd_clientes_com_alteracao},
                {"Indicador": "Total de Manifestações Pertinentes Inseridas", "Valor": total_manifestacoes_pertinentes},
                {"Indicador": "Clientes SEM Alteração Pertinente", "Valor": qtd_sem_alteracao},
                {"Indicador": "Já Concluídos no Checkpoint", "Valor": qtd_pulados_chk},
                {"Indicador": "Total de Erros Ocorridos", "Valor": total_erros},
                {"Indicador": "Pendentes Checkpoint (Bolinha Amarela)", "Valor": len(pendentes_instabilidade)},
                {"Indicador": "Não Pesquisados (Bolinha Vermelha)", "Valor": len(indisponiveis_vermelho)},
                {"Indicador": "Pastas Não Encontradas na Rede", "Valor": len(pastas_nao_encontradas)},
            ])
            df_exec.to_excel(writer, sheet_name="Resumo_Executivo", index=False)

            df_suc = pd.DataFrame(
                [
                    {
                        "Cliente": k,
                        "Manifestacoes_Pertinentes": v["qtd"],
                        "Endereco_Pasta": v["pasta"],
                        "Arquivo_Gerado": v.get("arquivo", ""),
                    }
                    for k, v in sucessos_alteracoes.items()
                ]
                or [{"Cliente": "Nenhum", "Manifestacoes_Pertinentes": 0, "Endereco_Pasta": "", "Arquivo_Gerado": ""}]
            )
            df_suc.to_excel(writer, sheet_name="Com_Alteracoes_Pastas", index=False)

            df_todos = pd.DataFrame(
                clientes_analisados
                or [{"cliente": "-", "cnpj": "-", "status": "-", "manifestacoes_pertinentes": 0, "processos": "-", "endereco_pasta": "-", "arquivo_gerado": "-", "observacao": "-"}]
            )
            df_todos.to_excel(writer, sheet_name="Todos_Clientes_Analisados", index=False)

            df_resumo = pd.DataFrame(
                [{"Categoria": k, "Quantidade": v} for k, v in sorted(erros_por_sistema_estado.items())]
                or [{"Categoria": "Sem erros", "Quantidade": 0}]
            )
            df_resumo.to_excel(writer, sheet_name="Resumo_Erros", index=False)

            df_det = pd.DataFrame(
                erros_detalhados
                or [{"fluxo": mod_up, "sistema": "-", "uf": "-", "grau": "-", "cliente": "-", "numero_processo": "-", "motivo": "Sem erros", "acao_humana": "", "anotacao": ""}]
            )
            df_det.to_excel(writer, sheet_name="Erros_Detalhados", index=False)

            df_am = pd.DataFrame(
                pendentes_instabilidade
                or [{"relatorio": "Nenhum", "cliente": "-", "sistema": "-", "uf": "-", "grau": "-", "numero_processo": "-"}]
            )
            df_am.to_excel(writer, sheet_name="Pendentes_Bolinha_Amarela", index=False)

            df_vm = pd.DataFrame(
                indisponiveis_vermelho
                or [{"relatorio": "Nenhum", "cliente": "-", "sistema": "-", "uf": "-", "grau": "-", "numero_processo": "-"}]
            )
            df_vm.to_excel(writer, sheet_name="Indisponiveis_Vermelho", index=False)

            df_pastas = pd.DataFrame(
                pastas_nao_encontradas or [{"empresa": "Nenhuma pasta pendente", "cnpj": ""}]
            )
            df_pastas.to_excel(writer, sheet_name="Pastas_Nao_Encontradas", index=False)
    except Exception as e_xlsx:
        print(f"[AVISO] Falha ao gerar Excel do relatorio ({e_xlsx}). TXT salvo normalmente.")

    print(f"[RELATORIO] Resumo salvo em: {caminho_txt}")
    if AMBIENTE_TESTE:
        caminho_validacao = os.path.join(
            pasta_rel,
            agora.strftime(f"{prefixo}validacao_processos_sem_manifestacoes_{mod_up}_%Y.%m.%d_%H.%M.%S.txt"),
        )
        linhas_validacao = [
            f"VALIDACAO DE PROCESSOS SEM MANIFESTACOES / SEM INFORMACAO [{mod_up}]",
            f"Execucao: {agora.strftime('%d/%m/%Y %H:%M:%S')}",
            f"Processos registrados: {len(processos_validacao)}",
            "",
        ]
        if processos_validacao:
            for idx_proc, item_proc in enumerate(processos_validacao, 1):
                linhas_validacao.append(
                    f"{idx_proc:03d}. Processo: {item_proc.get('numero_processo', '-')} | "
                    f"Sistema: {item_proc.get('sistema', '-')} | UF: {item_proc.get('uf', '-')}"
                )
                linhas_validacao.append(
                    f"     Cliente: {item_proc.get('cliente', '-')} | Resultado: {item_proc.get('resultado', '-')}"
                )
        else:
            linhas_validacao.append("Nenhum processo sem manifestacoes ou sem informacao nesta execucao.")
        with open(caminho_validacao, "w", encoding="utf-8") as f_validacao:
            f_validacao.write("\n".join(linhas_validacao) + "\n")
        print(f"[VALIDACAO TESTE] Processos sem manifestacoes/sem informacao: {caminho_validacao}")
    return caminho_txt


# =============================================================================
# INTEGRAÇÃO COM VIANA.PY E RECEITAS DINÂMICAS (gravador_receitas.py)
# =============================================================================
def _resolver_caminho_diario_modulo(modulo: str = "RJ") -> str:
    mod = str(modulo or "RJ").strip().upper()
    pasta_diario = os.path.dirname(CAMINHO_DIARIO)
    if mod == "FL":
        return os.path.join(pasta_diario, "DIARIO FL.xlsx")
    return os.path.join(pasta_diario, "DIARIO RJ.xlsx")


def listar_abas_diario(modulo: str = "RJ") -> list:
    caminho = _resolver_caminho_diario_modulo(modulo)
    if not os.path.exists(caminho):
        raise FileNotFoundError(f"Diário não encontrado: {caminho}")
    excel = pd.ExcelFile(caminho)
    return list(excel.sheet_names)


def obter_pasta_relatorios_execucao(modulo: str = "RJ", ambiente_teste=None) -> str:
    modo_teste = AMBIENTE_TESTE if ambiente_teste is None else bool(ambiente_teste)
    nome_pasta = "relatorios_execucao (TESTE)" if modo_teste else "relatorios_execucao"
    pasta = os.path.join(os.path.dirname(os.path.abspath(__file__)), nome_pasta)
    os.makedirs(pasta, exist_ok=True)
    return pasta


def obter_pasta_diagnostico(modulo: str = "RJ") -> str:
    nome_pasta = "diagnostico_extracao (TESTE)" if AMBIENTE_TESTE else "diagnostico_extracao"
    pasta = os.path.join(os.path.dirname(os.path.abspath(__file__)), nome_pasta)
    os.makedirs(pasta, exist_ok=True)
    return pasta


def obter_pasta_relatorios_nao_encontrados() -> str:
    nome_pasta = "relatorios_nao_encontrados (TESTE)" if AMBIENTE_TESTE else "relatorios_nao_encontrados"
    pasta = os.path.join(os.path.dirname(os.path.abspath(__file__)), nome_pasta)
    os.makedirs(pasta, exist_ok=True)
    return pasta


def obter_pasta_relatorios_erros() -> str:
    """Retorna pasta dedicada exclusivamente a relatórios de erro (separada dos relatórios de execução)."""
    nome_pasta = "relatorios_erros (TESTE)" if AMBIENTE_TESTE else "relatorios_erros"
    pasta = os.path.join(os.path.dirname(os.path.abspath(__file__)), nome_pasta)
    os.makedirs(pasta, exist_ok=True)
    return pasta


def listar_relatorios_erros(modulo: str = "RJ") -> list:
    """Lista arquivos de relatório de erro da pasta dedicada, ordenados do mais recente para o mais antigo."""
    pasta = obter_pasta_relatorios_erros()
    if not os.path.isdir(pasta):
        return []
    prefixo = "TESTE - " if AMBIENTE_TESTE else ""
    arquivos = []
    for nome in os.listdir(pasta):
        if nome.startswith(prefixo) and nome.endswith(".txt"):
            caminho = os.path.join(pasta, nome)
            try:
                mtime = os.path.getmtime(caminho)
            except OSError:
                mtime = 0
            arquivos.append((nome, caminho, mtime))
    arquivos.sort(key=lambda x: x[2], reverse=True)
    return arquivos


def ler_relatorio_erros_mais_recente(modulo: str = "RJ") -> str:
    """Lê o conteúdo do relatório de erro mais recente da pasta dedicada."""
    arquivos = listar_relatorios_erros(modulo)
    if not arquivos:
        return "Nenhum relatório de erro encontrado."
    _, caminho, _ = arquivos[0]
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            return f.read()
    except Exception as e:
        return f"Falha ao ler relatório de erro: {e}"


def limpar_todos_relatorios_diagnosticos_checkpoints() -> dict:
    base = os.path.dirname(os.path.abspath(__file__))
    pastas_alvo = [
        "relatorios_execucao",
        "relatorios_execucao (TESTE)",
        "relatorios_nao_encontrados",
        "relatorios_nao_encontrados (TESTE)",
        "relatorios_erros",
        "relatorios_erros (TESTE)",
        "diagnostico_extracao",
        "diagnostico_extracao (TESTE)",
        "checkpoints",
        "checkpoints (TESTE)",
    ]
    removidos = 0
    falhas = []
    for nome_p in pastas_alvo:
        pasta = os.path.join(base, nome_p)
        if not os.path.isdir(pasta):
            continue
        for raiz, _, arquivos in os.walk(pasta):
            for arq in arquivos:
                caminho_arq = os.path.join(raiz, arq)
                try:
                    os.remove(caminho_arq)
                    removidos += 1
                except OSError as erro:
                    falhas.append({"arquivo": caminho_arq, "erro": str(erro)})
    return {"removidos": removidos, "falhas": falhas}


def limpar_semana_execucao() -> dict:
    """Limpa checkpoints, gravações, caches do Extrato e relatórios para recomeçar a semana do zero."""
    res = limpar_todos_relatorios_diagnosticos_checkpoints()
    removidos = int(res.get("removidos", 0))
    falhas = list(res.get("falhas") or [])

    base = os.path.dirname(os.path.abspath(__file__))
    arquivos_cache = (
        "extrato_consolidado_cache.json",
        "extrato_gravacoes_esteira.json",
        "extrato_checkpoint_cache.json",
        "extrato_checkpoint_cache_TESTE.json",
    )
    for nome_arq in arquivos_cache:
        caminho = os.path.join(base, nome_arq)
        if not os.path.exists(caminho):
            continue
        try:
            os.remove(caminho)
            removidos += 1
        except OSError as erro:
            falhas.append({"arquivo": caminho, "erro": str(erro)})

    return {"removidos": removidos, "falhas": falhas}


def limpar_arquivos_antigos_relatorios_diagnosticos() -> dict:
    base = os.path.dirname(os.path.abspath(__file__))
    pastas_alvo = (
        "relatorios_execucao",
        "relatorios_execucao (TESTE)",
        "relatorios_nao_encontrados",
        "relatorios_nao_encontrados (TESTE)",
        "diagnostico_extracao",
        "diagnostico_extracao (TESTE)",
    )
    extensoes_word = {".doc", ".docx", ".docm", ".dot", ".dotx", ".dotm"}
    limite = datetime.now() - timedelta(days=2)
    removidos = 0
    preservados_word = 0
    falhas = []

    def registrar_erro_pasta(erro):
        falhas.append({
            "arquivo": getattr(erro, "filename", None) or "pasta",
            "erro": str(erro),
        })

    for nome_pasta in pastas_alvo:
        pasta = os.path.join(base, nome_pasta)
        if not os.path.isdir(pasta):
            continue
        for raiz, _, arquivos in os.walk(pasta, onerror=registrar_erro_pasta):
            for nome_arquivo in arquivos:
                caminho = os.path.join(raiz, nome_arquivo)
                if os.path.splitext(nome_arquivo)[1].lower() in extensoes_word:
                    preservados_word += 1
                    continue
                try:
                    modificado_em = datetime.fromtimestamp(os.path.getmtime(caminho))
                    if modificado_em >= limite:
                        continue
                    os.remove(caminho)
                    removidos += 1
                except OSError as erro:
                    falhas.append({"arquivo": caminho, "erro": str(erro)})

    return {
        "removidos": removidos,
        "preservados_word": preservados_word,
        "limite": limite.strftime("%d/%m/%Y %H:%M"),
        "falhas": falhas,
    }


class _LoggerCallback:
    def __init__(self, log_cb=None):
        self.log_cb = log_cb
        self._stdout_orig = sys.stdout
        self._buffer = ""

    def _formatar_linha_com_hora(self, linha: str) -> str:
        txt = str(linha or "")
        if not txt.strip():
            return txt
        if re.match(r"^\[\d{2}:\d{2}:\d{2}(?:\s|\])", txt.lstrip("\a ")):
            return txt
        hora = datetime.now().strftime("%H:%M:%S")
        return f"[{hora}] {txt}"

    def write(self, msg):
        if not msg:
            return
        self._buffer += str(msg)
        while "\n" in self._buffer:
            linha, self._buffer = self._buffer.split("\n", 1)
            linha_fmt = self._formatar_linha_com_hora(linha)
            if self._stdout_orig:
                self._stdout_orig.write(linha_fmt + "\n")
            if self.log_cb and linha_fmt.strip():
                try:
                    self.log_cb(linha_fmt)
                except Exception:
                    pass

    def flush(self):
        if self._buffer:
            linha_fmt = self._formatar_linha_com_hora(self._buffer)
            self._buffer = ""
            if self._stdout_orig:
                self._stdout_orig.write(linha_fmt)
            if self.log_cb and linha_fmt.strip():
                try:
                    self.log_cb(linha_fmt)
                except Exception:
                    pass
        if self._stdout_orig:
            self._stdout_orig.flush()


def _consultar_intervencao_humana(
    intervencao_erro_cb,
    stop_event,
    sistema: str,
    uf: str,
    grau: str,
    cliente: str,
    numero_processo: str,
    motivo: str,
    erros_detalhados: list,
    page=None,
    tentativa: int = 1,
) -> str:
    """Registra a falha e decide o próximo passo SEM popup (a esteira nunca pausa para o operador).

    O parâmetro intervencao_erro_cb é mantido apenas por compatibilidade de assinatura e é ignorado.
    Retorna "PARAR" (stop solicitado), "PULAR_PROCESSO" (BA/SE: não tenta os demais graus) ou "PULAR".
    """
    if stop_event and stop_event.is_set():
        return "PARAR"

    evidencia = registrar_falha_localizacao_extracao(
        sistema, uf, grau, numero_processo, cliente, motivo, page=page
    )
    erros_detalhados.append({
        "sistema": sistema.upper(),
        "uf": uf.upper(),
        "grau": grau,
        "cliente": cliente,
        "numero_processo": numero_processo,
        "motivo": motivo,
        "tentativa": tentativa,
        "limite_tentativas": MAX_TENTATIVAS_REPETICAO,
        "acao_humana": "Automático (sem popup)",
        "anotacao": "",
        "evidencia_txt": (evidencia or {}).get("txt", ""),
        "evidencia_print": (evidencia or {}).get("png", ""),
    })
    if str(uf or "").strip().upper() in UFS_PULAR_PROCESSO_APOS_FALHA:
        return "PULAR_PROCESSO"
    return "PULAR"


def _executar_esteira_com_gui(
    modulo: str = "RJ",
    aba_diario: str = None,
    modo_inicio: str = "zero",
    ambiente_teste: bool = True,
    limitar_teste_dois_por_tribunal: bool = False,
    um_por_estado: bool = False,
    apagar_ao_final: bool = False,
    modo_cloudflare: str = "PAUSAR",
    filtro_sistema: str = "TODOS",
    filtros_sistemas=None,
    filtro_uf: str = "TODOS",
    agrupar_por_sistema: bool = True,
    stop_event=None,
    pause_event=None,
    retomar_event=None,
    finalizar_gravacao_event=None,
    log_cb=None,
    progresso_cb=None,
    perguntar_pular_cb=None,
    aguardar_retomada_cb=None,
    status_gravacao_cb=None,
    solicitar_receita_cb=None,
    intervencao_erro_cb=None,
    aprender_xpath_cb=None,
    forcar_xpath_absoluto: bool = False,
    forcar_indisponiveis: bool = False,
    rodar_todos_dias: bool = False,
    revisar_pdf_cb=None,
    revisar_scans_cb=None,
    somente_pasta_nova: bool = False,
    gerar_extrato_pos: bool = True,
) -> dict:
    global AMBIENTE_TESTE, MODO_TESTE, MODO_CLOUDFLARE, MODO_GRAVACAO_RECEITAS, CAMINHO_DIARIO, _MODULO_ATUAL

    AMBIENTE_TESTE = bool(ambiente_teste)
    MODO_TESTE = bool(apagar_ao_final)
    MODO_CLOUDFLARE = str(modo_cloudflare or "PAUSAR").upper()
    MODO_GRAVACAO_RECEITAS = bool(aprender_xpath_cb is not None or solicitar_receita_cb is not None)
    _MODULO_ATUAL = str(modulo or "RJ").strip().upper()
    CAMINHO_DIARIO = _resolver_caminho_diario_modulo(modulo)
    obter_pasta_relatorios_nao_encontrados()

    filtro_uf = str(filtro_uf or "TODOS").strip().upper()
    if filtro_uf != "TODOS" and filtro_uf not in UFS_BRASIL:
        raise ValueError(f"Filtro de estado inválido: {filtro_uf!r}")

    filtro_sys = str(filtro_sistema or "TODOS").strip().upper()
    sistemas_validos = {"PJE", "PROJUDI", "EPROC", "ESAJ"}
    if filtros_sistemas is None:
        sistemas_selecionados = sistemas_validos.copy() if filtro_sys == "TODOS" else ({filtro_sys} if filtro_sys in sistemas_validos else sistemas_validos.copy())
    else:
        sistemas_selecionados = {str(s).strip().upper() for s in filtros_sistemas if str(s).strip().upper() in sistemas_validos}
    if not sistemas_selecionados:
        sistemas_selecionados = sistemas_validos.copy()
    filtro_sys = ",".join(s for s in ("PJE", "PROJUDI", "EPROC", "ESAJ") if s in sistemas_selecionados)
    todos_sistemas = sistemas_selecionados == sistemas_validos

    inicio_execucao = datetime.now()
    data_hoje_formatada = inicio_execucao.strftime("%d/%m/%Y")
    erros_por_tribunal = defaultdict(int)
    erros_detalhados = []
    global _ERROS_DETALHADOS_EXEC_ATUAL, _ERROS_POR_TRIBUNAL_EXEC_ATUAL
    _ERROS_DETALHADOS_EXEC_ATUAL = erros_detalhados
    _ERROS_POR_TRIBUNAL_EXEC_ATUAL = erros_por_tribunal
    pastas_nao_encontradas = []
    pendentes_instabilidade = []
    indisponiveis_vermelho = []
    processos_validacao = []
    revisoes_sem_manifestacao = []
    sucessos_alteracoes = {}
    registro_clientes_geral = {}
    clientes_ja_processados = set()
    arquivos_criados = []
    interrompido = False
    total_tarefas = 0
    snapshot_path = None
    snapshot_diario = None

    def _tratar_status_whom(status_st: str, sis_st: str, uf_st: str, grau_st: str, emp_st: str, proc_st: str, ctrl_st: dict):
        evidencia_st = getattr(status_st, "evidencia", None)
        nome_rel_st = os.path.basename(ctrl_st["arq_novo"]) if ctrl_st.get("arq_novo") else "-"
        reg_st = {
            "relatorio": nome_rel_st,
            "cliente": emp_st,
            "sistema": sis_st.upper(),
            "uf": uf_st.upper(),
            "grau": grau_st,
            "numero_processo": proc_st,
        }
        if status_st == "STATUS_AMARELO":
            ctrl_st["pendente_checkpoint"] = True
            erros_por_tribunal[f"{sis_st.upper()} {uf_st} (Instabilidade - Bolinha Amarela)"] += 1
            pendentes_instabilidade.append(reg_st)
            salvar_checkpoint(
                _checkpoint_processo(
                    "INDISPONIVEL", emp_st, sis_st, uf_st, proc_st, status_st, grau_st
                ),
                data_hoje_formatada,
            )
            erros_detalhados.append({
                **reg_st,
                "motivo": f"Tribunal com instabilidade no Whom (bolinha amarela/laranja) em {grau_st}ºG - guardado para checkpoint.",
                "acao_humana": "Pulado automaticamente (pendente checkpoint)",
                "anotacao": "",
                "evidencia_txt": (evidencia_st or {}).get("txt", ""),
                "evidencia_print": (evidencia_st or {}).get("png", ""),
            })
        elif status_st == "STATUS_VERMELHO":
            ctrl_st["teve_vermelho"] = True
            erros_por_tribunal[f"{sis_st.upper()} {uf_st} (Indisponivel - Bolinha Vermelha)"] += 1
            indisponiveis_vermelho.append(reg_st)
            salvar_checkpoint(
                _checkpoint_processo(
                    "INDISPONIVEL", emp_st, sis_st, uf_st, proc_st, status_st, grau_st
                ),
                data_hoje_formatada,
            )
            erros_detalhados.append({
                **reg_st,
                "motivo": f"Tribunal indisponivel no Whom (bolinha vermelha) em {grau_st}ºG - relatorio nao pesquisado.",
                "acao_humana": "Pulado automaticamente (indisponivel)",
                "anotacao": "",
                "evidencia_txt": (evidencia_st or {}).get("txt", ""),
                "evidencia_print": (evidencia_st or {}).get("png", ""),
            })
        elif status_st == "STATUS_DESCONHECIDO":
            ctrl_st["pendente_checkpoint"] = True
            erros_por_tribunal[f"{sis_st.upper()} {uf_st} (Status Whom não identificado)"] += 1
            salvar_checkpoint(
                _checkpoint_processo(
                    "INDISPONIVEL", emp_st, sis_st, uf_st, proc_st, status_st, grau_st
                ),
                data_hoje_formatada,
            )
            erros_detalhados.append({
                **reg_st,
                "motivo": f"Não foi possível identificar com segurança o status Whom em {grau_st}ºG; consulta não executada.",
                "acao_humana": "Verificar manualmente o indicador no Whom e retomar pelo checkpoint",
                "anotacao": "",
                "evidencia_txt": (evidencia_st or {}).get("txt", ""),
                "evidencia_print": (evidencia_st or {}).get("png", ""),
            })
        elif status_st == "STATUS_FALHA_AUTENTICACAO":
            ctrl_st["teve_erro"] = True
            erros_por_tribunal[f"{sis_st.upper()} {uf_st} (Falha na Autenticação Whom)"] += 1
            salvar_checkpoint(
                _checkpoint_processo(
                    "INDISPONIVEL", emp_st, sis_st, uf_st, proc_st, status_st, grau_st
                ),
                data_hoje_formatada,
            )
            erros_detalhados.append({
                **reg_st,
                "motivo": f"Falha na Autenticação exibida pelo Whom/Doc9 em {grau_st}ºG.",
                "acao_humana": "Registrado automaticamente e seguido para o próximo",
                "anotacao": "",
                "tipo_erro": "04_autenticacao_ou_whom",
                "evidencia_txt": (evidencia_st or {}).get("txt", ""),
                "evidencia_print": (evidencia_st or {}).get("png", ""),
                "url": (evidencia_st or {}).get("url", ""),
                "texto_tela": (evidencia_st or {}).get("texto_tela", ""),
            })
        elif status_st == "STATUS_SEM_TRIBUNAL":
            ctrl_st["teve_tribunal_ausente"] = True
            print(
                f"  [WHOM] {sis_st.upper()} {uf_st} ({grau_st}ºG) marcado como inexistente; "
                "consulta ignorada sem registrar erro."
            )

    def _finalizar_cliente_relatorio(emp_fim: str, ctrl_fim: dict):
        if ctrl_fim.get("_finalizado"):
            return
        ctrl_fim["_finalizado"] = True
        relatorio_salvo = True
        mapa_linhas_atualizadas = {}
        mapa_insercoes = {}
        if ctrl_fim["atualizacoes"]:
            relatorio_salvo = gravar_andamentos_no_relatorio_docx(
                ctrl_fim["arq_novo"],
                ctrl_fim["atualizacoes"],
                perguntar_pular_cb=perguntar_pular_cb,
                empresa=emp_fim,
                modo_teste=AMBIENTE_TESTE,
                modulo=modulo,
                mapa_linhas_atualizadas=mapa_linhas_atualizadas,
                mapa_insercoes=mapa_insercoes,
            )
        if relatorio_salvo:
            cliente_snapshot = ctrl_fim.get("snapshot_cliente")
            if not AMBIENTE_TESTE and ctrl_fim["atualizacoes"]:
                _registrar_gravacoes_extrato(
                    modulo,
                    emp_fim,
                    (cliente_snapshot or {}).get("processos", []),
                    ctrl_fim["atualizacoes"],
                )
            if cliente_snapshot is not None:
                _atualizar_snapshot_processos_cliente(
                    cliente_snapshot,
                    ctrl_fim["atualizacoes"],
                    ajustar_indices=not AMBIENTE_TESTE,
                    mapa_insercoes=mapa_insercoes,
                )
                _salvar_cursores_snapshot(
                    cliente_snapshot,
                    ctrl_fim.get("cursores_pendentes", []),
                )
                _salvar_snapshot_diario(snapshot_path, snapshot_diario)
            ctrl_fim["cursores_pendentes"] = []
        if relatorio_salvo:
            caminho_word_saida = (
                _obter_caminho_word_teste(emp_fim, modulo)
                if AMBIENTE_TESTE else ctrl_fim["arq_novo"]
            )
            for revisao in ctrl_fim.get("revisoes_sem_manifestacao", []):
                revisao["caminho_word"] = caminho_word_saida
                chave_rev = (
                    revisao.get("idx_paragrafo_insercao"),
                    _normalizar_anotacao_word(revisao.get("anotacao_original")),
                )
                if chave_rev in mapa_linhas_atualizadas:
                    revisao["anotacao_original"] = mapa_linhas_atualizadas[chave_rev]
                revisoes_sem_manifestacao.append(revisao)
        if ctrl_fim["qtd_alteracoes"] > 0:
            sucessos_alteracoes[emp_fim] = {
                "qtd": ctrl_fim["qtd_alteracoes"],
                "pasta": ctrl_fim["caminho_rel"],
                "arquivo": os.path.basename(ctrl_fim["arq_novo"]),
            }
            status_final = "COM ALTERAÇÃO PERTINENTE"
        elif ctrl_fim.get("teve_vermelho"):
            status_final = "NÃO PESQUISADO (BOLINHA VERMELHA)"
        elif ctrl_fim.get("pendente_checkpoint"):
            status_final = "PENDENTE CHECKPOINT (INSTABILIDADE OU STATUS DESCONHECIDO)"
        elif ctrl_fim.get("teve_tribunal_ausente") and not ctrl_fim.get("teve_erro"):
            status_final = "TRIBUNAL NÃO CADASTRADO NO WHOM"
        elif ctrl_fim.get("teve_erro"):
            status_final = "CONCLUÍDO COM ERRO DE CONSULTA"
        else:
            status_final = "SEM ALTERAÇÃO PERTINENTE"

        if emp_fim in registro_clientes_geral:
            registro_clientes_geral[emp_fim]["status"] = status_final
            registro_clientes_geral[emp_fim]["manifestacoes_pertinentes"] = ctrl_fim["qtd_alteracoes"]

        if ctrl_fim.get("pendente_checkpoint"):
            print(f"  [CHECKPOINT] {emp_fim} mantido PENDENTE devido a instabilidade (bolinha amarela).")

    logger = _LoggerCallback(log_cb)
    stdout_antigo = sys.stdout
    sys.stdout = logger

    try:
        if ia_google is not None:
            ia_google.ia_disponivel()

        if modo_inicio == "apagar_recomecar":
            apagar_documentos_gerados_hoje(
                data_hoje_formatada, preservar_relatorios=True
            )
        elif modo_inicio == "primeira_vez_hoje":
            apagar_documentos_gerados_hoje(
                data_hoje_formatada, preservar_relatorios=False
            )
            _limpar_snapshots_e_words_teste_hoje(
                data_hoje_formatada, modulo
            )
        elif modo_inicio in ("checkpoint", "reprocessar_erros"):
            clientes_ja_processados = carregar_checkpoint_semanal(
                data_hoje_formatada, dias_validade=7
            )
            qtd_concluidos = sum(
                1 for chave in clientes_ja_processados if chave.startswith("CONCLUIDO|")
            )
            qtd_indisponiveis = sum(
                1 for chave in clientes_ja_processados if chave.startswith("INDISPONIVEL|")
            )
            print(
                f"[CHECKPOINT 7 DIAS] {qtd_concluidos} processo(s) concluído(s) e "
                f"{qtd_indisponiveis} indisponibilidade(s) registrada(s)."
            )

        snapshot_path, snapshot_diario = _carregar_snapshot_diario(
            data_hoje_formatada, modulo, aba_diario, rodar_todos_dias
        )
        if snapshot_diario is None:
            snapshot_diario = {
                "versao": 2,
                "data": data_hoje_formatada,
                "modulo": str(modulo or "RJ").upper(),
                "aba": _obter_chave_aba_snapshot(aba_diario, rodar_todos_dias),
                "lista_clientes_carregada": False,
                "lista_clientes": [],
                "clientes": [],
            }

        if snapshot_diario.get("lista_clientes_carregada"):
            lista_clientes = [
                {"empresa": item["empresa"], "cnpj": item.get("cnpj", "")}
                for item in snapshot_diario["lista_clientes"]
            ]
            processos_cacheados = sum(
                len(cliente.get("processos") or [])
                for cliente in snapshot_diario.get("clientes", [])
            )
            print(
                f"[SNAPSHOT] Lista diária reutilizada: {len(lista_clientes)} cliente(s), "
                f"{processos_cacheados} processo(s) previamente carregados."
            )
        else:
            if rodar_todos_dias:
                abas = listar_abas_diario(modulo=modulo)
                lista_clientes = []
                for aba in abas:
                    try:
                        lista_clientes.extend(
                            obter_clientes_do_diario(CAMINHO_DIARIO, aba_forcada=aba)
                        )
                    except Exception:
                        continue
            else:
                lista_clientes = obter_clientes_do_diario(
                    CAMINHO_DIARIO, aba_forcada=aba_diario
                )
            snapshot_diario["lista_clientes"] = [
                {"empresa": item["empresa"], "cnpj": item.get("cnpj", "")}
                for item in lista_clientes
            ]
            snapshot_diario["lista_clientes_carregada"] = True
            _salvar_snapshot_diario(snapshot_path, snapshot_diario)

        print(
            f"[OK] {len(lista_clientes)} cliente(s) carregado(s) para o módulo {modulo} "
            f"| Filtro Sistema: {filtro_sys} | Estado: {filtro_uf}."
        )

        # =====================================================================
        # FASE 1: LOCALIZAR PASTAS E MONTAR FILA DE PROCESSOS (SEPARADA POR SISTEMA)
        # =====================================================================
        fila_tarefas = []
        controle_clientes = {}
        estados_1x1_vistos = set()

        total_clientes = len(lista_clientes)

        # Pré-carregamento paralelo de pastas de rede e arquivos Word para acelerar a Fase 1.
        # Não abre popups nem força resolução de PermissionError aqui; se precisar de UI, cai no fluxo principal.
        prefetched_pastas = {}

        def _prefetch_cliente_pasta_e_word(item_cli):
            emp_p = item_cli["empresa"]
            cnpj_p = item_cli["cnpj"]
            if stop_event and stop_event.is_set():
                return None
            snap_cli = _obter_cliente_snapshot(snapshot_diario, emp_p, cnpj_p)
            if snap_cli:
                arq_snap = snap_cli.get("arquivo_relatorio")
                if snap_cli.get("caminho_relatorio") and arq_snap and os.path.isfile(arq_snap):
                    return None
            try:
                caminho_org_p = _obter_caminho_word_organizado(emp_p, modulo) if somente_pasta_nova else ""
                if somente_pasta_nova and caminho_org_p and os.path.exists(caminho_org_p):
                    caminho_rel_p = os.path.dirname(caminho_org_p)
                    arq_novo_p = caminho_org_p
                else:
                    caminho_rel_p = localizar_pasta_relatorio_juridico(
                        emp_p, cnpj_p, modulo=modulo, permitir_popup=False
                    )
                    if not caminho_rel_p:
                        return None
                    if somente_pasta_nova:
                        caminho_fixo_p = (
                            _obter_caminho_word_organizado(emp_p, modulo)
                            if not AMBIENTE_TESTE
                            else ""
                        )
                        if caminho_fixo_p and os.path.exists(caminho_fixo_p):
                            arq_novo_p = caminho_fixo_p
                            caminho_rel_p = os.path.dirname(arq_novo_p)
                        else:
                            arq_base_p = localizar_ultimo_relatorio(
                                caminho_rel_p,
                                ignorar_hoje=(modo_inicio == "primeira_vez_hoje"),
                            )
                            if arq_base_p and not AMBIENTE_TESTE:
                                arq_novo_p = _espelhar_word_pasta_organizada(arq_base_p, emp_p, modulo) or arq_base_p
                                caminho_rel_p = os.path.dirname(arq_novo_p)
                            else:
                                arq_novo_p = arq_base_p
                    else:
                        arq_novo_p, _ = obter_e_duplicar_ultimo_relatorio(
                            caminho_rel_p,
                            ignorar_hoje=(modo_inicio == "primeira_vez_hoje"),
                        )
                if not arq_novo_p:
                    return None
                procs_p = extrair_processos_do_relatorio(arq_novo_p, modulo=modulo)
                return (caminho_rel_p, arq_novo_p, procs_p)
            except Exception:
                return None

        itens_para_prefetch = [
            it for it in lista_clientes
            if not (
                (snap := _obter_cliente_snapshot(snapshot_diario, it["empresa"], it["cnpj"]))
                and snap.get("caminho_relatorio")
                and snap.get("arquivo_relatorio")
                and os.path.isfile(snap.get("arquivo_relatorio"))
            )
        ]
        if len(itens_para_prefetch) > 1 and not (stop_event and stop_event.is_set()):
            print(
                f"[FASE 1] Pré-carregando {len(itens_para_prefetch)} pasta(s)/Word(s) em paralelo..."
            )
            with ThreadPoolExecutor(max_workers=min(6, len(itens_para_prefetch))) as pool_pref:
                futs_pref = {
                    pool_pref.submit(_prefetch_cliente_pasta_e_word, it): (it["empresa"], it["cnpj"])
                    for it in itens_para_prefetch
                }
                for fut, chave_p in futs_pref.items():
                    if stop_event and stop_event.is_set():
                        break
                    try:
                        res_pref = fut.result()
                        if res_pref is not None:
                            prefetched_pastas[chave_p] = res_pref
                    except Exception:
                        pass

        for idx_cli, item in enumerate(lista_clientes, 1):
            if stop_event and stop_event.is_set():
                interrompido = True
                break

            empresa = item["empresa"]
            cnpj = item["cnpj"]
            chave_chk = empresa if todos_sistemas else f"{empresa}|{filtro_sys}"

            if empresa not in registro_clientes_geral:
                registro_clientes_geral[empresa] = {
                    "cliente": empresa,
                    "cnpj": cnpj or "N/I",
                    "status": "EM VERIFICAÇÃO",
                    "manifestacoes_pertinentes": 0,
                    "processos": "",
                    "endereco_pasta": "",
                    "arquivo_gerado": "",
                    "observacao": "",
                }

            print(f"[PASTA {idx_cli:02d}/{total_clientes}] Verificando: {empresa}")
            registrar_etapa_checkpoint(
                "LEITURA_PASTA_WORD",
                idx_cli,
                total_clientes,
                empresa,
                data_hoje_formatada,
            )
            if progresso_cb:
                progresso_cb(idx_cli, total_clientes, f"Lendo pasta/Word: {empresa}")

            cliente_snapshot = _obter_cliente_snapshot(snapshot_diario, empresa, cnpj)
            snapshot_novo = False
            if cliente_snapshot:
                caminho_rel = cliente_snapshot.get("caminho_relatorio")
                arq_novo = cliente_snapshot.get("arquivo_relatorio")
                if not caminho_rel or not arq_novo or not os.path.isfile(arq_novo):
                    print(
                        f"  [SNAPSHOT AVISO] Relatório ausente para {empresa} "
                        f"({arq_novo or 'sem caminho'}); relendo pasta e Word..."
                    )
                    snapshot_diario["clientes"] = [
                        c for c in snapshot_diario.get("clientes", [])
                        if c is not cliente_snapshot
                    ]
                    _salvar_snapshot_diario(snapshot_path, snapshot_diario)
                    cliente_snapshot = None
                else:
                    processos_doc = cliente_snapshot.get("processos") or []
                    print(
                        f"  [SNAPSHOT] {len(processos_doc)} processo(s) reutilizados; "
                        "Excel e Word não serão relidos para montar a lista."
                    )
            if not cliente_snapshot:
                pref_hit = prefetched_pastas.get((empresa, cnpj))
                if pref_hit is not None:
                    caminho_rel, arq_novo, processos_doc = pref_hit
                    pular_cliente = False
                else:
                    caminho_org = _obter_caminho_word_organizado(empresa, modulo) if somente_pasta_nova else ""
                    if somente_pasta_nova and caminho_org and os.path.exists(caminho_org):
                        caminho_rel = os.path.dirname(caminho_org)
                        arq_novo = caminho_org
                        pular_cliente = False
                    else:
                        caminho_rel = localizar_pasta_relatorio_juridico(
                            empresa, cnpj, modulo=modulo
                        )
                        if not caminho_rel:
                            print(f"  [PASTA NÃO ENCONTRADA] {empresa} (CNPJ: {cnpj or 'N/I'}) -> Ficará pendente para o Checkpoint.")
                            erros_por_tribunal["Rede / Pasta não encontrada"] += 1
                            pastas_nao_encontradas.append({"empresa": empresa, "cnpj": cnpj})
                            registrar_pasta_nao_encontrada(empresa, cnpj, data_hoje_formatada)
                            registro_clientes_geral[empresa]["status"] = "PASTA NÃO ENCONTRADA"
                            registro_clientes_geral[empresa]["observacao"] = "Pasta não localizada na rede (pendente para checkpoint)"
                            continue

                        arq_novo = None
                        pular_cliente = False
                        while True:
                            try:
                                if somente_pasta_nova:
                                    caminho_fixo_org = (
                                        _obter_caminho_word_organizado(empresa, modulo)
                                        if not AMBIENTE_TESTE
                                        else ""
                                    )
                                    if caminho_fixo_org and os.path.exists(caminho_fixo_org):
                                        arq_novo = caminho_fixo_org
                                        caminho_rel = os.path.dirname(arq_novo)
                                    else:
                                        arq_base = localizar_ultimo_relatorio(
                                            caminho_rel,
                                            ignorar_hoje=(modo_inicio == "primeira_vez_hoje"),
                                        )
                                        if arq_base and not AMBIENTE_TESTE:
                                            arq_novo = _espelhar_word_pasta_organizada(arq_base, empresa, modulo) or arq_base
                                            caminho_rel = os.path.dirname(arq_novo)
                                        else:
                                            arq_novo = arq_base
                                else:
                                    arq_novo, _ = obter_e_duplicar_ultimo_relatorio(
                                        caminho_rel,
                                        ignorar_hoje=(modo_inicio == "primeira_vez_hoje"),
                                    )
                                break
                            except PermissionError:
                                if perguntar_pular_cb and perguntar_pular_cb(empresa, caminho_rel):
                                    pular_cliente = True
                                    break
                                time.sleep(2)

                    if pular_cliente or not arq_novo:
                        erros_por_tribunal["Word / Arquivo bloqueado ou ausente"] += 1
                        erros_detalhados.append({
                            "sistema": "WORD",
                            "uf": "-",
                            "grau": "-",
                            "cliente": empresa,
                            "numero_processo": "-",
                            "motivo": f"Arquivo Word bloqueado ou ausente em: {caminho_rel}",
                            "acao_humana": "Pulado",
                            "anotacao": "",
                        })
                        registro_clientes_geral[empresa]["status"] = "ERRO - WORD BLOQUEADO/AUSENTE"
                        registro_clientes_geral[empresa]["endereco_pasta"] = caminho_rel
                        registro_clientes_geral[empresa]["observacao"] = "Arquivo Word bloqueado ou ausente na pasta"
                        continue

                    processos_doc = extrair_processos_do_relatorio(arq_novo, modulo=modulo)
                cliente_snapshot = {
                    "empresa": empresa,
                    "cnpj": cnpj,
                    "caminho_relatorio": caminho_rel,
                    "arquivo_relatorio": arq_novo,
                    "processos": processos_doc,
                    "cursores": {},
                }
                snapshot_novo = True
            if filtro_uf != "TODOS":
                processos_doc = [
                    proc for proc in processos_doc
                    if str(proc.get("estado") or "").strip().upper() == filtro_uf
                ]
            if limitar_teste_dois_por_tribunal:
                processos_doc = processos_doc[:2]

            processos_filtrados = []
            for proc in processos_doc:
                uf = proc["estado"]
                if uf in ("N/I", "STJ"):
                    continue
                sistemas_proc = SISTEMAS_POR_UF.get(
                    uf,
                    (MAPA_SISTEMA_POR_UF.get(uf, "pje").upper(),),
                )
                for sis_proc in sistemas_proc:
                    if sis_proc == "TJSE" and uf == "SE":
                        if not ("EPROC" in sistemas_selecionados or todos_sistemas):
                            continue
                    elif sis_proc not in sistemas_selecionados:
                        continue
                    proc_sistema = dict(proc)
                    proc_sistema["_sistema"] = sis_proc
                    processos_filtrados.append(proc_sistema)

            processos_encontrados = len(processos_filtrados)
            if modo_inicio == "reprocessar_erros":
                processos_filtrados = [
                    proc for proc in processos_filtrados
                    if any(
                        _checkpoint_corresponde(
                            chave,
                            "INDISPONIVEL",
                            empresa,
                            proc["_sistema"],
                            proc["estado"],
                            proc["processo"],
                        )
                        for chave in clientes_ja_processados
                    )
                    and not _checkpoint_concluido_outro_sistema(
                        clientes_ja_processados,
                        empresa,
                        proc["estado"],
                        proc["processo"],
                    )
                ]
            elif modo_inicio == "checkpoint" and clientes_ja_processados:
                antes_chk = len(processos_filtrados)
                processos_filtrados = [
                    proc for proc in processos_filtrados
                    if not any(
                        _checkpoint_corresponde(
                            chave,
                            tipo_chk,
                            empresa,
                            proc["_sistema"],
                            proc["estado"],
                            proc["processo"],
                        )
                        for tipo_chk in ("CONCLUIDO", "INDISPONIVEL")
                        for chave in clientes_ja_processados
                    )
                ]
                pulados_cli = antes_chk - len(processos_filtrados)
                if pulados_cli > 0:
                    print(f"  [CHECKPOINT] {empresa}: {pulados_cli} processo(s) já concluído(s) ou na fila de erros pulado(s).")

            if um_por_estado and processos_filtrados:
                processos_1x1 = []
                processo_escolhido_por_uf = {}
                for proc in processos_filtrados:
                    uf_p = proc["estado"]
                    num_p = proc["processo"]
                    if uf_p in estados_1x1_vistos:
                        if processo_escolhido_por_uf.get(uf_p) == num_p:
                            processos_1x1.append(proc)
                        continue
                    estados_1x1_vistos.add(uf_p)
                    processo_escolhido_por_uf[uf_p] = num_p
                    processos_1x1.append(proc)
                processos_filtrados = processos_1x1

            if not processos_filtrados:
                if snapshot_novo and os.path.exists(arq_novo):
                    try:
                        os.remove(arq_novo)
                    except Exception:
                        pass
                if processos_encontrados and modo_inicio == "reprocessar_erros":
                    registro_clientes_geral[empresa]["status"] = "SEM INDISPONIBILIDADES NO CHECKPOINT"
                    registro_clientes_geral[empresa]["observacao"] = "Nenhum processo indisponível deste cliente está pendente no checkpoint."
                elif processos_encontrados and modo_inicio == "checkpoint":
                    registro_clientes_geral[empresa]["status"] = "JÁ CONCLUÍDO NO CHECKPOINT"
                    registro_clientes_geral[empresa]["observacao"] = "Todos os processos já foram concluídos ou estão na fila de erros (Reprocessar indisponíveis)."
                else:
                    registro_clientes_geral[empresa]["status"] = "SEM PROCESSOS ATIVOS NO FILTRO"
                registro_clientes_geral[empresa]["endereco_pasta"] = caminho_rel
                if not registro_clientes_geral[empresa]["observacao"]:
                    registro_clientes_geral[empresa]["observacao"] = (
                        f"Nenhum processo ativo encontrado para os filtros "
                        f"(sistema: {filtro_sys}; estado: {filtro_uf})"
                    )
                continue

            if snapshot_novo:
                snapshot_diario["clientes"].append(cliente_snapshot)
                _salvar_snapshot_diario(snapshot_path, snapshot_diario)

            arquivos_criados.append(arq_novo)
            registrar_documento_gerado(arq_novo, data_hoje_formatada)

            controle_clientes[empresa] = {
                "empresa": empresa,
                "cnpj": cnpj,
                "caminho_rel": caminho_rel,
                "arq_novo": arq_novo,
                "chave_chk": chave_chk,
                "snapshot_cliente": cliente_snapshot,
                "restantes": len(processos_filtrados),
                "atualizacoes": [],
                "revisoes_sem_manifestacao": [],
                "cursores_pendentes": [],
                "qtd_alteracoes": 0,
                "pendente_checkpoint": False,
                "teve_vermelho": False,
                "teve_erro": False,
                "_finalizado": False,
            }

            registro_clientes_geral[empresa].update({
                "status": "AGUARDANDO CONSULTA",
                "processos": ", ".join(p["processo"] for p in processos_filtrados),
                "endereco_pasta": caminho_rel,
                "arquivo_gerado": os.path.basename(arq_novo),
            })

            for proc in processos_filtrados:
                fila_tarefas.append({
                    "empresa": empresa,
                    "cnpj": cnpj,
                    "proc": proc,
                    "sistema": proc["_sistema"].lower(),
                    "sistema_up": proc["_sistema"],
                    "uf": proc["estado"],
                })

        if not interrompido:
            limpar_etapas_checkpoint(data_hoje_formatada)

        if fila_tarefas:
            if agrupar_por_sistema:
                def _grau_ordenacao_fila(tarefa):
                    graus = _graus_disponiveis_sistema(
                        tarefa["sistema"], tarefa["uf"], tarefa["proc"]["processo"]
                    )
                    return str(graus[0]) if graus else "9"

                fila_tarefas.sort(
                    key=lambda t: (
                        _prioridade_uf_fila(t["uf"]),
                        1 if t["uf"] == "AL" and t["sistema_up"] == "EPROC" else 0,
                        ORDEM_SISTEMAS_LOTE.get(t["sistema_up"], 99),
                        t["uf"],
                        _grau_ordenacao_fila(t),
                        t["empresa"],
                    )
                )
                resumo_lotes = defaultdict(int)
                for t in fila_tarefas:
                    resumo_lotes[t["sistema_up"]] += 1
                print("[FILA AGRUPADA POR SISTEMA] " + " | ".join(f"{k}: {v} proc(s)" for k, v in resumo_lotes.items()))
            else:
                fila_tarefas.sort(key=lambda t: _prioridade_uf_fila(t["uf"]))

            qtd_final_prioridade = sum(1 for t in fila_tarefas if _uf_executar_ao_final(t["uf"]))
            if qtd_final_prioridade > 0:
                print(
                    f"[FILA] {qtd_final_prioridade} processo(s) de MT/BA/RR/SE movido(s) "
                    "para o final da execução (MT antes de BA/SE)."
                )

        total_tarefas = len(fila_tarefas)
        if total_tarefas == 0:
            print("[INFO] Nenhum processo pendente para consulta nos critérios selecionados.")
            gerar_relatorio_diario_execucao(
                erros_por_tribunal=erros_por_tribunal,
                sucessos_alteracoes=sucessos_alteracoes,
                pastas_nao_encontradas=pastas_nao_encontradas,
                erros_detalhados=erros_detalhados,
                pendentes_instabilidade=pendentes_instabilidade,
                indisponiveis_vermelho=indisponiveis_vermelho,
                clientes_analisados=list(registro_clientes_geral.values()),
                modulo=modulo,
                aba_diario=aba_diario or ("TODOS OS DIAS" if rodar_todos_dias else ""),
                total_processos=0,
                inicio_execucao=inicio_execucao,
                processos_validacao=processos_validacao,
            )
            return {
                "interrompido": interrompido,
                "total": 0,
                "sucessos": sucessos_alteracoes,
                "erros": dict(erros_por_tribunal),
                "pastas_nao_encontradas": pastas_nao_encontradas,
                "pendentes_instabilidade": pendentes_instabilidade,
                "indisponiveis_vermelho": indisponiveis_vermelho,
                "clientes_analisados": list(registro_clientes_geral.values()),
                "revisoes_sem_manifestacao": [],
                "caminho_relatorio": obter_pasta_relatorios_execucao(modulo=modulo),
            }

        # =====================================================================
        # FASE 2: EXECUÇÃO DOS PROCESSOS NO EDGE (BA/RR/SE NO FINAL)
        # =====================================================================
        with sync_playwright() as p:
            browser = _conectar_edge_cdp(p)
            context = browser.contexts[0]
            print("[OK] Conectado ao Microsoft Edge (porta 9222).")

            # Item 3: reutiliza a página dos portais (PJe / Eproc / Projudi / e-SAJ) por bloco (UF + grau)
            # para processar vários processos sem reabrir o tribunal via Whom a cada um.
            cache_paginas_pje = {}
            cache_urls_inicio_pagina = {}
            cache_sem_2grau = _carregar_cache_sem_2grau()
            cache_sem_2grau_sujo = False
            bloco_paginas_atual = None
            processos_travados = []
            contador_sucessos_tempo_real = 0
            contador_erros_tempo_real = 0
            _notificar_contadores(0, 0)

            def _fechar_pagina_cache(pagina):
                if pagina is None or isinstance(pagina, str):
                    return
                try:
                    if not pagina.is_closed():
                        pagina.close()
                except Exception:
                    pass

            for idx, tarefa in enumerate(fila_tarefas, 1):
                if stop_event and stop_event.is_set():
                    interrompido = True
                    break

                while pause_event and pause_event.is_set():
                    if stop_event and stop_event.is_set():
                        interrompido = True
                        break
                    time.sleep(0.3)

                if interrompido:
                    break

                empresa = tarefa["empresa"]
                proc = tarefa["proc"]
                num_proc = proc["processo"]
                uf = tarefa["uf"]
                sistema = tarefa["sistema"]
                ctrl_cli = controle_clientes[empresa]

                try:
                    if not browser.is_connected():
                        cache_paginas_pje.clear()
                        cache_urls_inicio_pagina.clear()
                        browser = _conectar_edge_cdp(p)
                        context = browser.contexts[0]
                except Exception as _e_reconn:
                    print(f"  [AVISO WATCHDOG] Falha ao reconectar ao Edge: {_e_reconn}")

                # Item 3: ao trocar de sistema/UF, encerra as páginas do bloco anterior.
                chave_bloco_paginas = (sistema, uf)
                if chave_bloco_paginas != bloco_paginas_atual:
                    for pagina_cache in list(cache_paginas_pje.values()):
                        try:
                            if not pagina_cache.is_closed():
                                pagina_cache.close()
                        except Exception:
                            pass
                    cache_paginas_pje.clear()
                    cache_urls_inicio_pagina.clear()
                    bloco_paginas_atual = chave_bloco_paginas

                # --- OTIMIZAÇÃO: se o processo já foi encontrado em outro sistema para esta UF,
                # não precisa consultar neste tribunal (evita consulta desnecessária) ---
                if processo_ja_encontrado_em_outro_sistema(num_proc, uf, empresa):
                    print(
                        f"  [{sistema.upper()} {uf}] Processo {num_proc} já localizado em outro sistema para {uf}; "
                        f"pulando consulta neste tribunal."
                    )
                    ctrl_cli["restantes"] -= 1
                    if ctrl_cli["restantes"] <= 0 and not interrompido:
                        _finalizar_cliente_relatorio(empresa, ctrl_cli)
                    contador_sucessos_tempo_real += 1
                    _notificar_contadores(contador_sucessos_tempo_real, contador_erros_tempo_real)
                    continue

                if (sistema.upper(), uf.upper()) in UFS_PULADAS_TEMPORARIAMENTE:
                    print(
                        f"[{idx:02d}/{total_tarefas}] [{sistema.upper()} {uf}] TRIBUNAL PULADO PELO USUÁRIO: "
                        f"pulando {empresa} | {num_proc} (ficará pendente no checkpoint)."
                    )
                    salvar_checkpoint(
                        _checkpoint_processo(
                            "INDISPONIVEL", empresa, sistema, uf, num_proc,
                            "TRIBUNAL_PULADO",
                        ),
                        data_hoje_formatada,
                    )
                    ctrl_cli["teve_erro"] = True
                    ctrl_cli["restantes"] -= 1
                    if ctrl_cli["restantes"] <= 0 and not interrompido:
                        _finalizar_cliente_relatorio(empresa, ctrl_cli)
                    contador_erros_tempo_real += 1
                    _notificar_contadores(contador_sucessos_tempo_real, contador_erros_tempo_real)
                    continue

                if sistema == "pje" and _delegar_ao_pje("_limite_diario_pje_atingido", uf=uf):
                    print(
                        f"[{idx:02d}/{total_tarefas}] [PJE {uf}] LIMITE DIÁRIO ATINGIDO HOJE: "
                        f"pulando {empresa} | {num_proc} (ficará pendente no checkpoint para amanhã)."
                    )
                    salvar_checkpoint(
                        _checkpoint_processo(
                            "INDISPONIVEL", empresa, sistema, uf, num_proc,
                            "LIMITE_DIARIO",
                        ),
                        data_hoje_formatada,
                    )
                    ctrl_cli["teve_erro"] = True
                    ctrl_cli["restantes"] -= 1
                    if ctrl_cli["restantes"] <= 0 and not interrompido:
                        _finalizar_cliente_relatorio(empresa, ctrl_cli)
                    contador_erros_tempo_real += 1
                    _notificar_contadores(contador_sucessos_tempo_real, contador_erros_tempo_real)
                    continue

                if progresso_cb:
                    progresso_cb(idx - 1, total_tarefas, f"[{sistema.upper()} {uf}] {empresa}")

                print(f"\n[{idx:02d}/{total_tarefas}] [{sistema.upper()} {uf}] CLIENTE: {empresa} | PROC: {num_proc}")
                salvar_checkpoint(
                    _checkpoint_processo(
                        "INDISPONIVEL", empresa, sistema, uf, num_proc,
                        "EM_ANDAMENTO",
                    ),
                    data_hoje_formatada,
                )

                if uf in UFS_PULADAS_TEMPORARIAMENTE:
                    print(f"  [PULADO POR CONFIGURAÇÃO] {sistema.upper()} {uf}: {UFS_PULADAS_TEMPORARIAMENTE[uf]} (ver UFS_PULADAS_TEMPORARIAMENTE em automacao.py).")
                    ctrl_cli["teve_erro"] = True
                    erros_por_tribunal[f"{sistema.upper()} {uf} ({UFS_PULADAS_TEMPORARIAMENTE[uf]})"] += 1
                    if AMBIENTE_TESTE:
                        processos_validacao.append({
                            "numero_processo": num_proc,
                            "sistema": sistema.upper(),
                            "uf": uf.upper(),
                            "cliente": empresa,
                            "resultado": "ERRO / CONSULTA PULADA POR INDISPONIBILIDADE CONFIGURADA",
                        })
                    ctrl_cli["restantes"] -= 1
                    if ctrl_cli["restantes"] <= 0:
                        _finalizar_cliente_relatorio(empresa, ctrl_cli)
                    continue

                alteracoes_antes_proc = ctrl_cli["qtd_alteracoes"]
                erros_antes_proc = sum(erros_por_tribunal.values())
                detalhes_antes_proc = len(erros_detalhados)
                tentativas_falha_processo = 0
                relogin_esaj_feito = False
                relogin_cache_unificado_feito = False
                pular_processo = False
                processo_nao_encontrado_manual = False
                processo_nao_encontrado_confirmado_portal = False
                _corrigir_datas_futuras_processo_word(
                    proc,
                    ctrl_cli.get("arq_novo") or "",
                    modulo=modulo,
                    empresa=empresa,
                )
                tribunal_ausente_whom = False
                wd_proc = WatchdogProcesso(
                    limite_seg=TIMEOUT_MAX_PROCESSO_SEG,
                    stop_event=stop_event,
                    pause_event=pause_event,
                    info_proc={
                        "sistema": sistema,
                        "uf": uf,
                        "numero_processo": num_proc,
                        "cliente": empresa,
                        "modulo": modulo,
                    },
                    ativo=(str(modo_inicio or "").strip().lower() != "reprocessar_erros"),
                )
                wd_proc.__enter__()
                while True:
                    if stop_event and stop_event.is_set():
                        interrompido = True
                        break

                    try:
                        # ---------------------------------------------------------
                        # 0) TJGO via extensão AcessAI (sem depender do Whom)
                        # ---------------------------------------------------------
                        if uf == "GO":
                            import acessai as _modulo_acessai

                            grau_go = "1"
                            cursor_diario = _obter_cursor_snapshot(
                                ctrl_cli["snapshot_cliente"],
                                sistema,
                                uf,
                                num_proc,
                                grau_go,
                            )
                            res_ext = _modulo_acessai.consultar_processo_acessai(
                                context=context,
                                numero_processo=num_proc,
                                uf=uf,
                                proc_info=proc,
                                cliente=empresa,
                                ultima_data_word=_obter_data_word_por_grau(proc, grau_go, sistema),
                                ultimo_id_word=_obter_id_word_por_grau(proc, grau_go, sistema),
                                ids_vistos_snapshot=cursor_diario["ids_vistos"],
                                pasta_pdfs=PASTA_PDFS,
                                modulo=modulo,
                                resumir_fn=resumir_texto_documento_pje,
                                stop_event=stop_event,
                                retomar_event=retomar_event,
                                aguardar_retomada_cb=aguardar_retomada_cb,
                                modo_cloudflare=modo_cloudflare,
                            )
                            if res_ext.get("erro_detalhe"):
                                ctrl_cli["teve_erro"] = True
                                erros_por_tribunal["ACESSAI GO"] += 1
                                registrar_falha_localizacao_extracao(
                                    "acessai", uf, grau_go, num_proc, empresa,
                                    res_ext["erro_detalhe"],
                                )
                                break
                            if res_ext.get("sem_processo"):
                                registrar_relatorio_nao_encontrado(
                                    sistema="acessai",
                                    estado=uf,
                                    grau="1º",
                                    numero_processo=num_proc,
                                    cliente=empresa,
                                    motivo=f"Processo {num_proc} não localizado no AcessAI (TJGO).",
                                )
                                break
                            ctrl_cli["cursores_pendentes"].append(
                                _cursor_pendente_receita(res_ext, sistema, uf, num_proc, grau_go)
                            )
                            registrar_processo_encontrado_cruzado(num_proc, uf, empresa)
                            linhas_rec, qtd_rec = _montar_linhas_word_receita(
                                res_ext, proc, grau_go, data_hoje_formatada
                            )
                            if linhas_rec:
                                ctrl_cli["qtd_alteracoes"] += qtd_rec
                                if qtd_rec == 0:
                                    _registrar_revisao_sem_manifestacao_se_aplicavel(
                                        ctrl_cli,
                                        proc,
                                        sistema,
                                        uf,
                                        grau_go,
                                        empresa,
                                        tarefa.get("cnpj", ""),
                                        linhas_rec,
                                        res_ext=res_ext,
                                    )
                                ctrl_cli["atualizacoes"].append({
                                    "idx_paragrafo_insercao": proc["idx_paragrafo_insercao"],
                                    "linhas_novas": linhas_rec,
                                })
                            break

                        # ---------------------------------------------------------
                        # 0b) TJSE via Portal do Advogado (guia anônima, após EPROC)
                        # ---------------------------------------------------------
                        elif uf == "SE" and sistema == "tjse":
                            if processo_ja_encontrado_em_outro_sistema(num_proc, uf, empresa):
                                print(
                                    f"  [TJSE PORTAL] Processo {num_proc} já localizado no EPROC SE; "
                                    "consulta no Portal do Advogado ignorada."
                                )
                                break

                            import tjse_portal as _modulo_tjse

                            grau_se = "1"
                            cursor_diario = _obter_cursor_snapshot(
                                ctrl_cli["snapshot_cliente"],
                                sistema,
                                uf,
                                num_proc,
                                grau_se,
                            )
                            res_ext = _modulo_tjse.consultar_processo_tjse_portal(
                                context=context,
                                numero_processo=num_proc,
                                cliente=empresa,
                                ultima_data_word=_obter_data_word_por_grau(proc, grau_se, sistema),
                                ids_vistos_snapshot=cursor_diario["ids_vistos"],
                                pasta_pdfs=PASTA_PDFS,
                                modulo=modulo,
                                resumir_fn=resumir_texto_documento_pje,
                                aguardar_retomada_cb=aguardar_retomada_cb,
                                retomar_event=retomar_event,
                                stop_event=stop_event,
                                playwright_inst=p,
                            )
                            if res_ext.get("erro_detalhe"):
                                ctrl_cli["teve_erro"] = True
                                erros_por_tribunal["TJSE PORTAL"] += 1
                                registrar_falha_localizacao_extracao(
                                    "tjse", uf, grau_se, num_proc, empresa,
                                    res_ext["erro_detalhe"],
                                )
                                break
                            if res_ext.get("sem_processo"):
                                registrar_relatorio_nao_encontrado(
                                    sistema="tjse",
                                    estado=uf,
                                    grau="1º",
                                    numero_processo=num_proc,
                                    cliente=empresa,
                                    motivo=f"Processo {num_proc} não localizado no Portal do Advogado TJSE.",
                                )
                                break
                            ctrl_cli["cursores_pendentes"].append(
                                _cursor_pendente_receita(res_ext, sistema, uf, num_proc, grau_se)
                            )
                            registrar_processo_encontrado_cruzado(num_proc, uf, empresa)
                            linhas_rec, qtd_rec = _montar_linhas_word_receita(
                                res_ext, proc, grau_se, data_hoje_formatada
                            )
                            if linhas_rec:
                                ctrl_cli["qtd_alteracoes"] += qtd_rec
                                if qtd_rec == 0:
                                    _registrar_revisao_sem_manifestacao_se_aplicavel(
                                        ctrl_cli,
                                        proc,
                                        sistema,
                                        uf,
                                        grau_se,
                                        empresa,
                                        tarefa.get("cnpj", ""),
                                        linhas_rec,
                                        res_ext=res_ext,
                                    )
                                ctrl_cli["atualizacoes"].append({
                                    "idx_paragrafo_insercao": proc["idx_paragrafo_insercao"],
                                    "linhas_novas": linhas_rec,
                                })
                            break

                        # ---------------------------------------------------------
                        # 1) Sistemas unificados no Whom (Projudi e e-SAJ)
                        # ---------------------------------------------------------
                        elif sistema in ("esaj", "projudi"):
                            eh_projudi_ba = sistema == "projudi" and uf.upper() == "BA"
                            grau_whom = "1" if eh_projudi_ba else "1/2"
                            graus_consulta = _graus_disponiveis_sistema(
                                sistema, uf, num_proc
                            )
                            if not graus_consulta:
                                print(
                                    f"  [{sistema.upper()} {uf}] Consulta ignorada: "
                                    f"{num_proc} termina em 0000 (2º grau), "
                                    "mas este sistema não oferece 2º grau."
                                )
                                break
                            descricao_graus = (
                                f"{graus_consulta[0]}º"
                                if len(graus_consulta) == 1
                                else "1º e 2º"
                            )
                            chave_pagina_unificada = (sistema, uf, str(grau_whom))
                            pg = cache_paginas_pje.get(chave_pagina_unificada)
                            pg_era_do_cache = False
                            if pg is not None and (isinstance(pg, str) or pg.is_closed()):
                                cache_paginas_pje.pop(chave_pagina_unificada, None)
                                cache_urls_inicio_pagina.pop(chave_pagina_unificada, None)
                                pg = None
                            if pg is not None:
                                if _preparar_aba_reutilizada_portal(
                                    pg,
                                    sistema,
                                    cache_urls_inicio_pagina.get(chave_pagina_unificada, ""),
                                ):
                                    pg_era_do_cache = True
                                else:
                                    cache_paginas_pje.pop(chave_pagina_unificada, None)
                                    cache_urls_inicio_pagina.pop(chave_pagina_unificada, None)
                                    _fechar_pagina_cache(pg)
                                    pg = None
                            if pg is None:
                                termo_whom, filtro_whom, cand_whom = _obter_parametros_acesso_whom(sistema, uf, "1")
                                pg = acessar_portal_whom(
                                    context, termo_whom, filtro_extra=filtro_whom,
                                    forcar_indisponiveis=forcar_indisponiveis,
                                    sistema=sistema, uf=uf, grau=grau_whom,
                                    numero_processo=num_proc, cliente=empresa,
                                    candidatos_adicionais=cand_whom,
                                    preservar_paginas=list(cache_paginas_pje.values()),
                                    stop_event=stop_event,
                                )
                                if pg in (
                                    "STATUS_AMARELO", "STATUS_VERMELHO", "STATUS_DESCONHECIDO",
                                    "STATUS_SEM_TRIBUNAL", "STATUS_FALHA_AUTENTICACAO",
                                    "STATUS_PULAR_TRIBUNAL",
                                ):
                                    if pg == "STATUS_PULAR_TRIBUNAL":
                                        salvar_checkpoint(
                                            _checkpoint_processo(
                                                "INDISPONIVEL", empresa, sistema, uf, num_proc,
                                                "TRIBUNAL_PULADO",
                                            ),
                                            data_hoje_formatada,
                                        )
                                        teve_erro_real = True
                                        ctrl_cli["teve_erro"] = True
                                        break
                                    _tratar_status_whom(pg, sistema, uf, grau_whom, empresa, num_proc, ctrl_cli)
                                    tribunal_ausente_whom = pg == "STATUS_SEM_TRIBUNAL"
                                    break
                                if not pg:
                                    tentativas_falha_processo += 1
                                    dec = _consultar_intervencao_humana(
                                        intervencao_erro_cb, stop_event, sistema, uf, grau_whom, empresa, num_proc,
                                        f"Falha ao abrir {termo_whom} no Whom.", erros_detalhados,
                                        tentativa=tentativas_falha_processo,
                                    )
                                    if dec == "REPETIR":
                                        continue
                                    salvar_checkpoint(
                                        _checkpoint_processo(
                                            "INDISPONIVEL", empresa, sistema, uf, num_proc,
                                            "ERRO_PORTAL", grau_whom,
                                        ),
                                        data_hoje_formatada,
                                    )
                                    ctrl_cli["teve_erro"] = True
                                    erros_por_tribunal[f"{sistema.upper()} {uf}"] += 1
                                    break
                                cache_paginas_pje[chave_pagina_unificada] = pg
                                try:
                                    cache_urls_inicio_pagina[chave_pagina_unificada] = str(pg.url or "")
                                except Exception:
                                    pass

                            try:
                                if sistema == "esaj" and not relogin_esaj_feito:
                                    try:
                                        _loc_id = pg.locator(
                                            "a:has-text('Identifique-se'), span:has-text('Identifique-se'), button:has-text('Identifique-se')"
                                        ).first
                                        if _loc_id.count() > 0 and _loc_id.is_visible():
                                            relogin_esaj_feito = True
                                            print(
                                                f"  [ESAJ {uf}] Cabeçalho exibiu 'Identifique-se' (não logado); "
                                                "fechando aba e reautenticando via Whom..."
                                            )
                                            cache_paginas_pje.pop(chave_pagina_unificada, None)
                                            cache_urls_inicio_pagina.pop(chave_pagina_unificada, None)
                                            _fechar_pagina_cache(pg)
                                            pg = None
                                            continue
                                    except Exception:
                                        pass
                                if uf == "RR" and aguardar_retomada_cb and retomar_event:
                                    retomar_event.clear()
                                    aguardar_retomada_cb("Aguardando 2FA no TJRR.")
                                    retomar_event.wait()

                                encontrou_em_algum_grau = False
                                teve_erro_real = False
                                repeticao_solicitada = False

                                for grau in graus_consulta:
                                    pulsar_watchdog_progresso(f"{sistema.upper()} {uf} {grau}G")
                                    if stop_event and stop_event.is_set():
                                        interrompido = True
                                        break
                                    if (
                                        str(grau) == "2"
                                        and not encontrou_em_algum_grau
                                        and _cache_sem_2grau_ativo(
                                            cache_sem_2grau,
                                            sistema,
                                            uf,
                                            num_proc,
                                            proc,
                                            forcar_indisponiveis=forcar_indisponiveis,
                                            modo_inicio=modo_inicio,
                                        )
                                    ):
                                        print(
                                            f"  [CACHE 2ºG {sistema.upper()} {uf}] 2º Grau já confirmado inexistente há menos de "
                                            f"{DIAS_CACHE_SEM_2GRAU} dias; pulando 2º Grau de {num_proc}."
                                        )
                                        processo_nao_encontrado_confirmado_portal = True
                                        continue
                                    cursor_diario = _obter_cursor_snapshot(
                                        ctrl_cli["snapshot_cliente"],
                                        sistema,
                                        uf,
                                        num_proc,
                                        grau,
                                    )
                                    res_ext = {
                                        "ids_vistos_snapshot": cursor_diario["ids_vistos"],
                                        "refs_vistas_snapshot": cursor_diario["refs_vistas"],
                                        "ultima_data_word": _obter_data_word_por_grau(
                                            proc, grau, sistema
                                        ),
                                    }
                                    executou = tentar_consulta_por_receita(
                                        pg,
                                        sistema,
                                        uf,
                                        grau,
                                        num_proc,
                                        proc_info=proc,
                                        cliente=empresa,
                                        gravar_se_ausente=MODO_GRAVACAO_RECEITAS,
                                        aguardar_2fa_cb=aguardar_retomada_cb,
                                        retomar_event=retomar_event,
                                        stop_event=stop_event,
                                        finalizar_gravacao_event=finalizar_gravacao_event,
                                        status_gravacao_cb=status_gravacao_cb,
                                        solicitar_receita_cb=solicitar_receita_cb,
                                        resultado_extracao=res_ext,
                                        erros_detalhados=erros_detalhados,
                                        xpath_download_pdf=XPATH_DOWNLOAD_PDF_EPROC if sistema == "eproc" else None,
                                        pasta_download_pdf=PASTA_PDFS,
                                    )
                                    if executou:
                                        if res_ext.get("processo_nao_encontrado_manual"):
                                            processo_nao_encontrado_manual = True
                                            break
                                        if res_ext.get("sem_processo"):
                                            processo_nao_encontrado_confirmado_portal = True
                                            if str(grau) == "2":
                                                if _registrar_cache_sem_2grau(
                                                    cache_sem_2grau, sistema, uf, num_proc, True
                                                ):
                                                    cache_sem_2grau_sujo = True
                                        else:
                                            if str(grau) == "2":
                                                if _registrar_cache_sem_2grau(
                                                    cache_sem_2grau, sistema, uf, num_proc, False
                                                ):
                                                    cache_sem_2grau_sujo = True
                                            if not res_ext.get("erro_detalhe"):
                                                ctrl_cli["cursores_pendentes"].append(
                                                    _cursor_pendente_receita(
                                                        res_ext, sistema, uf, num_proc, grau
                                                    )
                                                )
                                            encontrou_em_algum_grau = True
                                            registrar_processo_encontrado_cruzado(num_proc, uf, empresa)
                                        linhas_rec, qtd_rec = _montar_linhas_word_receita(res_ext, proc, grau, data_hoje_formatada)
                                        if linhas_rec:
                                            ctrl_cli["qtd_alteracoes"] += qtd_rec
                                            if qtd_rec == 0:
                                                _registrar_revisao_sem_manifestacao_se_aplicavel(
                                                    ctrl_cli,
                                                    proc,
                                                    sistema,
                                                    uf,
                                                    grau,
                                                    empresa,
                                                    tarefa.get("cnpj", ""),
                                                    linhas_rec,
                                                    res_ext=res_ext,
                                                    page=pg,
                                                )
                                            ctrl_cli["atualizacoes"].append({
                                                "idx_paragrafo_insercao": proc["idx_paragrafo_insercao"],
                                                "linhas_novas": linhas_rec,
                                            })
                                    elif (
                                        sistema == "projudi"
                                        and (
                                            str(grau) == "1"
                                            or (str(grau) == "2" and str(uf or "").upper() == "AM")
                                        )
                                        and res_ext.get(f"projudi_{str(grau)}g_falha_extracao")
                                    ):
                                        teve_erro_real = True
                                        motivo_erro_esaj = res_ext["erro_detalhe"]
                                        registrar_falha_localizacao_extracao(
                                            sistema, uf, grau, num_proc, empresa,
                                            motivo_erro_esaj, page=pg,
                                        )
                                    elif (
                                        sistema == "eproc"
                                        and str(grau) == "2"
                                        and res_ext.get("eproc_zip_falha_extracao")
                                    ):
                                        teve_erro_real = True
                                        motivo_erro_esaj = res_ext["erro_detalhe"]
                                        registrar_falha_localizacao_extracao(
                                            sistema, uf, grau, num_proc, empresa,
                                            motivo_erro_esaj, page=pg,
                                        )
                                    elif not forcar_xpath_absoluto:
                                        _, erro_fb, motivo_fb = pesquisar_sistema_sem_extracao(
                                            pg, sistema, num_proc, uf, grau, empresa
                                        )
                                        esaj_nao_encontrado_grau = (
                                            not erro_fb
                                            and sistema == "esaj"
                                            and isinstance(motivo_fb, str)
                                            and motivo_fb.startswith("NAO_ENCONTRADO:")
                                        )
                                        if esaj_nao_encontrado_grau:
                                            processo_nao_encontrado_confirmado_portal = True
                                            if str(grau) == "2":
                                                if _registrar_cache_sem_2grau(
                                                    cache_sem_2grau, sistema, uf, num_proc, True
                                                ):
                                                    cache_sem_2grau_sujo = True
                                        elif not erro_fb and sistema == "esaj":
                                            res_ext = {}
                                            if _extrair_autos_esaj(
                                                pg,
                                                num_proc,
                                                uf,
                                                grau,
                                                proc,
                                                empresa,
                                                res_ext,
                                                stop_event=stop_event,
                                            ):
                                                encontrou_em_algum_grau = True
                                                if str(grau) == "2":
                                                    if _registrar_cache_sem_2grau(
                                                        cache_sem_2grau, sistema, uf, num_proc, False
                                                    ):
                                                        cache_sem_2grau_sujo = True
                                                registrar_processo_encontrado_cruzado(num_proc, uf, empresa)
                                                linhas_rec, qtd_rec = _montar_linhas_word_receita(
                                                    res_ext, proc, grau, data_hoje_formatada
                                                )
                                                if linhas_rec:
                                                    ctrl_cli["qtd_alteracoes"] += qtd_rec
                                                    if qtd_rec == 0:
                                                        _registrar_revisao_sem_manifestacao_se_aplicavel(
                                                            ctrl_cli,
                                                            proc,
                                                            sistema,
                                                            uf,
                                                            grau,
                                                            empresa,
                                                            tarefa.get("cnpj", ""),
                                                            linhas_rec,
                                                            res_ext=res_ext,
                                                        )
                                                    ctrl_cli["atualizacoes"].append({
                                                        "idx_paragrafo_insercao": proc["idx_paragrafo_insercao"],
                                                        "linhas_novas": linhas_rec,
                                                    })
                                            else:
                                                if res_ext.get("sessao_expirada") and not relogin_esaj_feito:
                                                    relogin_esaj_feito = True
                                                    repeticao_solicitada = True
                                                    print(
                                                        f"  [ESAJ {uf} {grau}ºG] Sessão não autenticada ('Identifique-se'); "
                                                        "reabrindo via Whom..."
                                                    )
                                                    break
                                                erro_fb = True
                                                motivo_fb = res_ext.get("erro_detalhe") or (
                                                    f"Falha ao extrair a Pasta Digital do e-SAJ {uf} {grau}ºG."
                                                )
                                                registrar_falha_localizacao_extracao(
                                                    sistema,
                                                    uf,
                                                    grau,
                                                    num_proc,
                                                    empresa,
                                                    motivo_fb,
                                                    page=pg,
                                                )
                                        if erro_fb:
                                            teve_erro_real = True
                                            motivo_erro_esaj = motivo_fb or f"Falha na consulta/receita do {sistema.upper()} {uf} {grau}ºG."
                                    else:
                                        teve_erro_real = True
                                        motivo_erro_esaj = f"Falha ao executar receita de {sistema.upper()} {uf} {grau}ºG."
                                        registrar_falha_localizacao_extracao(
                                            sistema, uf, grau, num_proc, empresa,
                                            motivo_erro_esaj, page=pg
                                        )

                                if cache_sem_2grau_sujo:
                                    _salvar_cache_sem_2grau(cache_sem_2grau)
                                    cache_sem_2grau_sujo = False

                                if (
                                    teve_erro_real
                                    and not encontrou_em_algum_grau
                                    and pg_era_do_cache
                                    and not relogin_cache_unificado_feito
                                ):
                                    relogin_cache_unificado_feito = True
                                    print(
                                        f"  [{sistema.upper()} {uf}] Aba reaproveitada falhou ou expirou; "
                                        "reabrindo automaticamente via Whom..."
                                    )
                                    cache_paginas_pje.pop(chave_pagina_unificada, None)
                                    cache_urls_inicio_pagina.pop(chave_pagina_unificada, None)
                                    _fechar_pagina_cache(pg)
                                    pg = None
                                    continue

                                if teve_erro_real and not encontrou_em_algum_grau:
                                    motivo_final = motivo_erro_esaj if 'motivo_erro_esaj' in locals() else f"Falha na consulta/receita do {sistema.upper()} {uf}."
                                    dec = _consultar_intervencao_humana(
                                        intervencao_erro_cb, stop_event, sistema, uf, grau_whom, empresa, num_proc,
                                        motivo_final, erros_detalhados,
                                        page=pg, tentativa=tentativas_falha_processo + 1,
                                    )
                                    if dec == "REPETIR":
                                        tentativas_falha_processo += 1
                                        repeticao_solicitada = True
                                    else:
                                        ctrl_cli["teve_erro"] = True
                                        erros_por_tribunal[f"{sistema.upper()} {uf}"] += 1
                                        pular_processo = dec == "PULAR_PROCESSO"
                                elif (
                                    not encontrou_em_algum_grau
                                    and not processo_nao_encontrado_manual
                                    and not tribunal_ausente_whom
                                ):
                                    if processo_ja_encontrado_em_outro_sistema(num_proc, uf, empresa):
                                        print(
                                            f"  [{sistema.upper()} {uf}] Processo {num_proc} já encontrado em outro sistema; "
                                            f"não conta como não localizado (falso positivo)."
                                        )
                                    elif locals().get("processo_nao_encontrado_confirmado_portal") or len(graus_consulta) < 2:
                                        motivo_nl = f"Processo nao encontrado em {descricao_graus} Grau no {sistema.upper()} {uf} (confirmado pelo portal)." if locals().get("processo_nao_encontrado_confirmado_portal") else f"Processo nao encontrado em {descricao_graus} Grau no {sistema.upper()} {uf}."
                                        print(f"  [{sistema.upper()} {uf}] {motivo_nl}")
                                        registrar_relatorio_nao_encontrado(
                                            sistema=sistema,
                                            estado=uf,
                                            grau=descricao_graus,
                                            numero_processo=num_proc,
                                            cliente=empresa,
                                            classificacao="NAO ENCONTRADO CONFIRMADO" if locals().get("processo_nao_encontrado_confirmado_portal") else "NAO ENCONTRADO",
                                            motivo=motivo_nl,
                                            page=pg,
                                        )
                                    else:
                                        ctrl_cli["teve_erro"] = True
                                        erros_por_tribunal[f"{sistema.upper()} {uf}"] += 1
                                        motivo_nl = f"Processo nao encontrado em {descricao_graus} Grau no {sistema.upper()} {uf}."
                                        ev_nl = registrar_falha_localizacao_extracao(
                                            sistema, uf, descricao_graus, num_proc, empresa,
                                            motivo_nl, page=pg, tipo_erro="01_nao_encontrado",
                                        )
                                        erros_detalhados.append({
                                            "sistema": sistema.upper(),
                                            "uf": uf.upper(),
                                            "grau": descricao_graus,
                                            "cliente": empresa,
                                            "numero_processo": num_proc,
                                            "motivo": motivo_nl,
                                            "acao_humana": "Registrado como erro (não encontrado)",
                                            "anotacao": "",
                                            "evidencia_txt": (ev_nl or {}).get("txt", ""),
                                            "evidencia_print": (ev_nl or {}).get("png", ""),
                                            "tipo_erro": "01_nao_encontrado",
                                            "url": (ev_nl or {}).get("url", ""),
                                            "texto_tela": (ev_nl or {}).get("texto_tela", ""),
                                        })

                                if pular_processo:
                                    break

                                if repeticao_solicitada:
                                    cache_paginas_pje.pop(chave_pagina_unificada, None)
                                    cache_urls_inicio_pagina.pop(chave_pagina_unificada, None)
                                    _fechar_pagina_cache(pg)
                                    pg = None
                                    continue
                            finally:
                                mantida_em_cache = (
                                    not interrompido
                                    and not teve_erro_real
                                    and not pular_processo
                                    and cache_paginas_pje.get(chave_pagina_unificada) is pg
                                )
                                if not mantida_em_cache:
                                    if cache_paginas_pje.get(chave_pagina_unificada) is pg:
                                        cache_paginas_pje.pop(chave_pagina_unificada, None)
                                        cache_urls_inicio_pagina.pop(chave_pagina_unificada, None)
                                    try:
                                        if pg and not isinstance(pg, str) and not pg.is_closed():
                                            pg.close()
                                    except Exception:
                                        pass
                            break

                        # ---------------------------------------------------------
                        # 3) Sistemas separados no Whom por Grau (PJe e Eproc)
                        # ---------------------------------------------------------
                        encontrou_em_algum_grau = False
                        teve_erro_real = False

                        graus_disponiveis = _graus_disponiveis_sistema(
                            sistema, uf, num_proc
                        )
                        if not graus_disponiveis:
                            print(
                                f"  [{sistema.upper()} {uf}] Consulta ignorada: "
                                f"{num_proc} termina em 0000 (2º grau), "
                                "mas este sistema não oferece 2º grau."
                            )
                            break
                        ultima_pg_consulta = None
                        prints_por_grau = {}
                        for grau in graus_disponiveis:
                            pulsar_watchdog_progresso(f"{sistema.upper()} {uf} {grau}G")
                            tentativas_relogin_sessao = 0
                            if stop_event and stop_event.is_set():
                                interrompido = True
                                break

                            if (
                                str(grau) == "2"
                                and not encontrou_em_algum_grau
                                and _cache_sem_2grau_ativo(
                                    cache_sem_2grau,
                                    sistema,
                                    uf,
                                    num_proc,
                                    proc,
                                    forcar_indisponiveis=forcar_indisponiveis,
                                    modo_inicio=modo_inicio,
                                )
                            ):
                                print(
                                    f"  [CACHE 2ºG {sistema.upper()} {uf}] 2º Grau já confirmado inexistente há menos de "
                                    f"{DIAS_CACHE_SEM_2GRAU} dias; pulando 2º Grau de {num_proc}."
                                )
                                processo_nao_encontrado_confirmado_portal = True
                                continue

                            # Reaproveita a página do portal já aberta para este UF/grau.
                            chave_pagina_pje = (sistema, uf, str(grau))
                            pg_era_do_cache = False
                            if sistema in _SISTEMAS_REUSO_ABA:
                                pg = cache_paginas_pje.get(chave_pagina_pje)
                                if pg is not None and (
                                    isinstance(pg, str) or pg.is_closed()
                                ):
                                    cache_paginas_pje.pop(chave_pagina_pje, None)
                                    cache_urls_inicio_pagina.pop(chave_pagina_pje, None)
                                    pg = None
                                if pg is not None:
                                    if _preparar_aba_reutilizada_portal(
                                        pg,
                                        sistema,
                                        cache_urls_inicio_pagina.get(chave_pagina_pje, ""),
                                    ):
                                        pg_era_do_cache = True
                                    else:
                                        cache_paginas_pje.pop(chave_pagina_pje, None)
                                        cache_urls_inicio_pagina.pop(chave_pagina_pje, None)
                                        _fechar_pagina_cache(pg)
                                        pg = None
                            else:
                                pg = None
                            while True:
                                if stop_event and stop_event.is_set():
                                    interrompido = True
                                    break

                                if pg is None or pg.is_closed():
                                    termo_whom, filtro_whom, cand_whom = _obter_parametros_acesso_whom(sistema, uf, grau)
                                    pg_res = acessar_portal_whom(
                                        context, termo_whom, filtro_extra=filtro_whom,
                                        forcar_indisponiveis=forcar_indisponiveis,
                                        sistema=sistema, uf=uf, grau=grau,
                                        numero_processo=num_proc, cliente=empresa,
                                        candidatos_adicionais=cand_whom,
                                        preservar_paginas=list(cache_paginas_pje.values()),
                                        stop_event=stop_event,
                                    )
                                    if pg_res in (
                                        "STATUS_AMARELO", "STATUS_VERMELHO", "STATUS_DESCONHECIDO",
                                        "STATUS_SEM_TRIBUNAL", "STATUS_FALHA_AUTENTICACAO",
                                        "STATUS_PULAR_TRIBUNAL",
                                    ):
                                        if pg_res == "STATUS_PULAR_TRIBUNAL":
                                            salvar_checkpoint(
                                                _checkpoint_processo(
                                                    "INDISPONIVEL", empresa, sistema, uf, num_proc,
                                                    "TRIBUNAL_PULADO", grau,
                                                ),
                                                data_hoje_formatada,
                                            )
                                            teve_erro_real = True
                                        else:
                                            _tratar_status_whom(pg_res, sistema, uf, grau, empresa, num_proc, ctrl_cli)
                                        if pg_res == "STATUS_SEM_TRIBUNAL":
                                            tribunal_ausente_whom = True
                                        else:
                                            teve_erro_real = True
                                        if sistema in _SISTEMAS_REUSO_ABA:
                                            cache_paginas_pje.pop(chave_pagina_pje, None)
                                            cache_urls_inicio_pagina.pop(chave_pagina_pje, None)
                                            _fechar_pagina_cache(pg)
                                        pg = None
                                        break
                                    if not pg_res:
                                        tentativas_falha_processo += 1
                                        dec = _consultar_intervencao_humana(
                                            intervencao_erro_cb, stop_event, sistema, uf, grau, empresa, num_proc,
                                            f"Falha ao abrir {termo_whom} no Whom.", erros_detalhados,
                                            tentativa=tentativas_falha_processo,
                                        )
                                        if dec == "REPETIR":
                                            if sistema in _SISTEMAS_REUSO_ABA:
                                                cache_paginas_pje.pop(chave_pagina_pje, None)
                                                cache_urls_inicio_pagina.pop(chave_pagina_pje, None)
                                                pg = None
                                            continue
                                        pular_processo = dec == "PULAR_PROCESSO"
                                        salvar_checkpoint(
                                            _checkpoint_processo(
                                                "INDISPONIVEL", empresa, sistema, uf, num_proc,
                                                "ERRO_PORTAL", grau,
                                            ),
                                            data_hoje_formatada,
                                        )
                                        teve_erro_real = True
                                        ctrl_cli["teve_erro"] = True
                                        erros_por_tribunal[f"{sistema.upper()} {uf} {grau}ºG"] += 1
                                        if sistema in _SISTEMAS_REUSO_ABA:
                                            cache_paginas_pje.pop(chave_pagina_pje, None)
                                            cache_urls_inicio_pagina.pop(chave_pagina_pje, None)
                                            _fechar_pagina_cache(pg)
                                        pg = None
                                        break
                                    pg = pg_res
                                    pg_era_do_cache = False
                                    if sistema in _SISTEMAS_REUSO_ABA:
                                        cache_paginas_pje[chave_pagina_pje] = pg
                                        try:
                                            cache_urls_inicio_pagina[chave_pagina_pje] = str(pg.url or "")
                                        except Exception:
                                            pass

                                if sistema == "pje":
                                    fechar_modal_certificado_pje(pg, timeout_seg=1.5)
                                    id_ref = _obter_id_word_por_grau(proc, grau, sistema)
                                    data_ref = _obter_data_word_por_grau(proc, grau, sistema)
                                    cursor_diario = _obter_cursor_snapshot(
                                        ctrl_cli["snapshot_cliente"],
                                        sistema,
                                        uf,
                                        num_proc,
                                        grau,
                                    )
                                    movs, erro_pje = consultar_processo_pje(
                                        pg,
                                        num_proc,
                                        uf,
                                        grau,
                                        id_ref,
                                        ultima_data_word=data_ref,
                                        ids_checkpoint=cursor_diario["ids_vistos"],
                                        cliente=empresa,
                                        stop_event=stop_event,
                                        retomar_event=retomar_event,
                                        aguardar_retomada_cb=aguardar_retomada_cb,
                                        erros_detalhados=erros_detalhados,
                                    )
                                    if stop_event and stop_event.is_set():
                                        interrompido = True
                                        break
                                    if erro_pje:
                                        if erro_pje == "LIMITE_DIARIO_PJE":
                                            print(
                                                f"  [PJE {uf} {grau}ºG] Limite diário de consultas a terceiros excedido; "
                                                "tribunal bloqueado apenas por hoje e processo mantido no checkpoint para amanhã."
                                            )
                                            salvar_checkpoint(
                                                _checkpoint_processo(
                                                    "INDISPONIVEL", empresa, sistema, uf, num_proc,
                                                    "LIMITE_DIARIO", grau,
                                                ),
                                                data_hoje_formatada,
                                            )
                                            teve_erro_real = True
                                            ctrl_cli["teve_erro"] = True
                                            cache_paginas_pje.pop(chave_pagina_pje, None)
                                            _fechar_pagina_cache(pg)
                                            pg = None
                                            break
                                        url_pg_erro = ""
                                        try:
                                            url_pg_erro = str(pg.url or "").lower() if pg and not pg.is_closed() else ""
                                        except Exception:
                                            url_pg_erro = ""
                                        if (
                                            ("sso.cloud.pje" in url_pg_erro or "/login.seam" in url_pg_erro)
                                            and tentativas_relogin_sessao < 1
                                        ):
                                            tentativas_relogin_sessao += 1
                                            print(
                                                f"  [PJE {uf} {grau}ºG] Sessão expirada (SSO/login); "
                                                "reautenticando automaticamente via Whom..."
                                            )
                                            cache_paginas_pje.pop(chave_pagina_pje, None)
                                            _fechar_pagina_cache(pg)
                                            pg = None
                                            continue
                                        tentativas_falha_processo += 1
                                        dec = _consultar_intervencao_humana(
                                            intervencao_erro_cb, stop_event, "pje", uf, grau, empresa, num_proc,
                                            f"Erro ao consultar/ler timeline no PJe {uf} {grau}ºG.", erros_detalhados,
                                            page=pg, tentativa=tentativas_falha_processo,
                                        )
                                        if dec == "REPETIR":
                                            cache_paginas_pje.pop(chave_pagina_pje, None)
                                            _fechar_pagina_cache(pg)
                                            pg = None
                                            continue
                                        pular_processo = dec == "PULAR_PROCESSO"
                                        teve_erro_real = True
                                        ctrl_cli["teve_erro"] = True
                                        erros_por_tribunal[f"PJE {uf} {grau}ºG"] += 1
                                        cache_paginas_pje.pop(chave_pagina_pje, None)
                                        _fechar_pagina_cache(pg)
                                        pg = None
                                        break
                                    elif movs:
                                        encontrou_em_algum_grau = True
                                        registrar_processo_encontrado_cruzado(num_proc, uf, empresa)
                                        grau_txt = f"{grau}º Grau"
                                        primeiro_id_mov = next(
                                            (str(m.get("id") or "").strip() for m in (movs or []) if str(m.get("id") or "").strip()),
                                            None,
                                        )
                                        id_trib = primeiro_id_mov or id_ref
                                        movs_novas = [
                                            item for item in movs if item.get("_pje_nova", True)
                                        ]
                                        leitura_incompleta = any(
                                            item.get("nome_doc")
                                            and not item.get("_pje_checkpoint_ok", False)
                                            for item in movs_novas
                                        )
                                        if not leitura_incompleta:
                                            ids_encontrados = [
                                                str(item.get("id") or "").strip()
                                                for item in movs
                                                if str(item.get("id") or "").strip()
                                                and item.get("_pje_checkpoint_ok", True)
                                            ]
                                            ctrl_cli["cursores_pendentes"].append({
                                                "sistema": sistema,
                                                "uf": uf,
                                                "processo": num_proc,
                                                "grau": grau,
                                                "ids_vistos": ids_encontrados,
                                                "refs_vistas": [],
                                            })
                                        print(
                                            f"  [PJE {grau}ºG] Timeline retornou {len(movs)} movimentação(ões); "
                                            f"ID mais recente no tribunal={primeiro_id_mov or '(ausente)'}, "
                                            f"ID no Word={id_ref or '(ausente)'}, "
                                            f"data no Word={data_ref or '(ausente)'}, "
                                            f"novas após os cortes={len(movs_novas)}."
                                        )
                                        if leitura_incompleta:
                                            ids_incompletos = [
                                                str(item.get("id") or "").strip()
                                                for item in movs_novas
                                                if item.get("nome_doc") and not item.get("_pje_checkpoint_ok", False)
                                            ]
                                            motivo_inc = (
                                                f"Leitura incompleta de documento(s) no PJe {uf} {grau}ºG "
                                                f"(tratamento manual necessário; IDs: {', '.join(ids_incompletos) or '-'})."
                                            )
                                            print(
                                                f"  [PJE {grau}ºG] Leitura de documento incompleta; "
                                                "Word e cursor não serão avançados para permitir nova tentativa "
                                                "e registrado no extrato para tratamento manual."
                                            )
                                            ctrl_cli["teve_erro"] = True
                                            erros_por_tribunal[f"PJE {uf} {grau}ºG"] += 1
                                            ev_inc = registrar_falha_localizacao_extracao(
                                                sistema, uf, grau, num_proc, empresa,
                                                motivo_inc, page=pg,
                                            )
                                            erros_detalhados.append({
                                                "sistema": "PJE",
                                                "uf": uf.upper(),
                                                "grau": grau,
                                                "cliente": empresa,
                                                "numero_processo": num_proc,
                                                "motivo": motivo_inc,
                                                "acao_humana": "Tratamento manual (leitura incompleta)",
                                                "anotacao": "",
                                                "evidencia_txt": (ev_inc or {}).get("txt", ""),
                                                "evidencia_print": (ev_inc or {}).get("png", ""),
                                                "tipo_erro": (ev_inc or {}).get("tipo_erro", "05_extracao_ou_pdf"),
                                            })
                                        elif not movs_novas:
                                            print(
                                                f"  [PJE {grau}ºG] Nenhuma movimentação nova após "
                                                "os cortes de data, ID e checkpoint."
                                            )
                                            if not (
                                                data_ref == data_hoje_formatada
                                                and id_ref
                                                and str(id_trib or "").strip() == str(id_ref).strip()
                                            ):
                                                linha_sem_manifestacao = (
                                                    f"\t{data_hoje_formatada} – Sem manifestações pertinentes; "
                                                    f"PJE ID({id_trib}) - {grau_txt}"
                                                )
                                                c_print_pje = movs[0].get("_caminho_print_revisao", "")
                                                _registrar_revisao_sem_manifestacao_se_aplicavel(
                                                    ctrl_cli,
                                                    proc,
                                                    sistema,
                                                    uf,
                                                    grau,
                                                    empresa,
                                                    tarefa.get("cnpj", ""),
                                                    [linha_sem_manifestacao],
                                                    id_trib=primeiro_id_mov,
                                                    iguais=False,
                                                    caminho_print_direto=c_print_pje,
                                                )
                                                ctrl_cli["atualizacoes"].append({
                                                    "idx_paragrafo_insercao": proc["idx_paragrafo_insercao"],
                                                    "linhas_novas": [linha_sem_manifestacao],
                                                })
                                        else:
                                            perts = []
                                            for m in movs_novas:
                                                # Triagem com o texto completo do PDF; a
                                                # linha do Word usa o resumo curto.
                                                texto_triagem = (
                                                    m.get("texto_documento")
                                                    or m.get("conteudo_painel")
                                                    or m.get("descricao")
                                                    or ""
                                                )
                                                if m.get("_pje_ignorado_anexo"):
                                                    eh_pertinente = False
                                                elif "_pje_pertinente" in m:
                                                    eh_pertinente = bool(m["_pje_pertinente"])
                                                else:
                                                    eh_pertinente = verificar_palavras_pertinentes(texto_triagem)
                                                print(
                                                    f"  [PJE {grau}ºG] ID {m.get('id') or '(sem ID)'}: "
                                                    f"{'pertinente' if eh_pertinente else 'sem palavra-chave pertinente'}; "
                                                    f"texto avaliado: {texto_triagem[:180]!r}"
                                                )
                                                if eh_pertinente:
                                                    perts.append(m)
                                            perts.reverse()
                                            print(
                                                f"  [PJE {grau}ºG] Resultado da triagem: "
                                                f"{len(perts)} movimentação(ões) pertinente(s) "
                                                f"de {len(movs_novas)} nova(s)."
                                            )
                                            ctrl_cli["qtd_alteracoes"] += len(perts)
                                            linhas = [
                                                f"\t{np.get('data') or data_hoje_formatada} – {np.get('conteudo_painel') or np.get('descricao')}; PJE ID({np.get('id')}) - {grau_txt}"
                                                for np in perts
                                            ]
                                            linhas.append(f"\t{data_hoje_formatada} – Sem manifestações pertinentes; PJE ID({id_trib}) - {grau_txt}")
                                            if not perts:
                                                c_print_pje = movs[0].get("_caminho_print_revisao", "")
                                                c_pdf_pje = next(
                                                    (m.get("caminho_pdf", "") for m in movs_novas if m.get("caminho_pdf")),
                                                    "",
                                                )
                                                _registrar_revisao_sem_manifestacao_se_aplicavel(
                                                    ctrl_cli,
                                                    proc,
                                                    sistema,
                                                    uf,
                                                    grau,
                                                    empresa,
                                                    tarefa.get("cnpj", ""),
                                                    [linhas[-1]],
                                                    id_trib=primeiro_id_mov,
                                                    iguais=False,
                                                    caminho_print_direto=c_print_pje,
                                                    caminho_pdf_direto=c_pdf_pje,
                                                )
                                            ctrl_cli["atualizacoes"].append({
                                                "idx_paragrafo_insercao": proc["idx_paragrafo_insercao"],
                                                "linhas_novas": linhas,
                                            })
                                    break
                                elif sistema == "eproc" and uf.upper() == "MG":
                                    import eproc as _eproc_mg
                                    id_ref = _obter_id_word_por_grau(proc, grau, sistema)
                                    data_ref = _obter_data_word_por_grau(proc, grau, sistema)
                                    cursor_diario = _obter_cursor_snapshot(
                                        ctrl_cli["snapshot_cliente"],
                                        sistema,
                                        uf,
                                        num_proc,
                                        grau,
                                    )
                                    res_ext = _eproc_mg.consultar_processo_eproc_mg(
                                        pg,
                                        num_proc,
                                        grau=grau,
                                        cliente=empresa,
                                        ultima_data_word=data_ref,
                                        ultimo_id_word=id_ref,
                                        ids_vistos_snapshot=cursor_diario["ids_vistos"],
                                        pasta_pdfs=PASTA_PDFS,
                                        modulo=modulo,
                                        resumir_fn=resumir_texto_documento_pje,
                                        stop_event=stop_event,
                                    )
                                    ultima_pg_consulta = pg
                                    if res_ext.get("erro_detalhe"):
                                        motivo_mg = res_ext["erro_detalhe"]
                                        if (
                                            (motivo_mg == "SESSAO_EXPIRADA" or pg_era_do_cache)
                                            and tentativas_relogin_sessao < 1
                                        ):
                                            tentativas_relogin_sessao += 1
                                            print(
                                                f"  [EPROC MG {grau}ºG] Sessão/aba expirada ({motivo_mg}); "
                                                "reautenticando automaticamente via Whom..."
                                            )
                                            cache_paginas_pje.pop(chave_pagina_pje, None)
                                            cache_urls_inicio_pagina.pop(chave_pagina_pje, None)
                                            _fechar_pagina_cache(pg)
                                            pg = None
                                            pg_era_do_cache = False
                                            ultima_pg_consulta = None
                                            continue
                                        teve_erro_real = True
                                        ctrl_cli["teve_erro"] = True
                                        erros_por_tribunal[f"EPROC MG {grau}ºG"] += 1
                                        ev_mg = registrar_falha_localizacao_extracao(
                                            sistema, uf, grau, num_proc, empresa,
                                            motivo_mg, page=pg,
                                        )
                                        erros_detalhados.append({
                                            "sistema": "EPROC",
                                            "uf": "MG",
                                            "grau": grau,
                                            "cliente": empresa,
                                            "numero_processo": num_proc,
                                            "motivo": motivo_mg,
                                            "acao_humana": f"Erro no fluxo HTML EPROC MG ({grau}ºG)",
                                            "anotacao": "",
                                            "evidencia_txt": (ev_mg or {}).get("txt", ""),
                                            "evidencia_print": (ev_mg or {}).get("png", ""),
                                            "tipo_erro": (ev_mg or {}).get("tipo_erro", "05_extracao_ou_pdf"),
                                        })
                                        cache_paginas_pje.pop(chave_pagina_pje, None)
                                        cache_urls_inicio_pagina.pop(chave_pagina_pje, None)
                                        _fechar_pagina_cache(pg)
                                        pg = None
                                        break
                                    if res_ext.get("sem_processo"):
                                        processo_nao_encontrado_confirmado_portal = True
                                        if str(grau) == "2":
                                            if _registrar_cache_sem_2grau(
                                                cache_sem_2grau, sistema, uf, num_proc, True
                                            ):
                                                _salvar_cache_sem_2grau(cache_sem_2grau)
                                                cache_sem_2grau_sujo = False
                                        try:
                                            _p_dir = os.path.join(PASTA_ERROS_DIAGNOSTICO, "01_nao_encontrado")
                                            os.makedirs(_p_dir, exist_ok=True)
                                            _p_arq = os.path.join(
                                                _p_dir,
                                                f"print_temp_MG_EPROC_{grau}G_{_sanitizar_nome_arquivo_evidencia(num_proc)}.png",
                                            )
                                            pg.screenshot(path=_p_arq, timeout=4000)
                                            prints_por_grau[f"{grau}G"] = _p_arq
                                        except Exception:
                                            pass
                                        break
                                    encontrou_em_algum_grau = True
                                    if str(grau) == "2":
                                        if _registrar_cache_sem_2grau(
                                            cache_sem_2grau, sistema, uf, num_proc, False
                                        ):
                                            _salvar_cache_sem_2grau(cache_sem_2grau)
                                            cache_sem_2grau_sujo = False
                                    ctrl_cli["cursores_pendentes"].append(
                                        _cursor_pendente_receita(
                                            res_ext, sistema, uf, num_proc, grau
                                        )
                                    )
                                    registrar_processo_encontrado_cruzado(num_proc, uf, empresa)
                                    linhas_rec, qtd_rec = _montar_linhas_word_receita(
                                        res_ext, proc, grau, data_hoje_formatada
                                    )
                                    if linhas_rec:
                                        ctrl_cli["qtd_alteracoes"] += qtd_rec
                                        if qtd_rec == 0:
                                            _registrar_revisao_sem_manifestacao_se_aplicavel(
                                                ctrl_cli,
                                                proc,
                                                sistema,
                                                uf,
                                                grau,
                                                empresa,
                                                tarefa.get("cnpj", ""),
                                                linhas_rec,
                                                res_ext=res_ext,
                                                page=pg,
                                            )
                                        ctrl_cli["atualizacoes"].append({
                                            "idx_paragrafo_insercao": proc["idx_paragrafo_insercao"],
                                            "linhas_novas": linhas_rec,
                                        })
                                    break
                                else:
                                    cursor_diario = _obter_cursor_snapshot(
                                        ctrl_cli["snapshot_cliente"],
                                        sistema,
                                        uf,
                                        num_proc,
                                        grau,
                                    )
                                    res_ext = {
                                        "ids_vistos_snapshot": cursor_diario["ids_vistos"],
                                        "refs_vistas_snapshot": cursor_diario["refs_vistas"],
                                        "ultima_data_word": _obter_data_word_por_grau(
                                            proc, grau, sistema
                                        ),
                                    }
                                    executou = tentar_consulta_por_receita(
                                        pg,
                                        sistema,
                                        uf,
                                        grau,
                                        num_proc,
                                        proc_info=proc,
                                        cliente=empresa,
                                        gravar_se_ausente=MODO_GRAVACAO_RECEITAS,
                                        aguardar_2fa_cb=aguardar_retomada_cb,
                                        retomar_event=retomar_event,
                                        stop_event=stop_event,
                                        finalizar_gravacao_event=finalizar_gravacao_event,
                                        status_gravacao_cb=status_gravacao_cb,
                                        solicitar_receita_cb=solicitar_receita_cb,
                                        resultado_extracao=res_ext,
                                        erros_detalhados=erros_detalhados,
                                        xpath_download_pdf=XPATH_DOWNLOAD_PDF_EPROC if sistema == "eproc" else None,
                                        pasta_download_pdf=PASTA_PDFS,
                                    )
                                    if executou:
                                        if res_ext.get("processo_nao_encontrado_manual"):
                                            processo_nao_encontrado_manual = True
                                            break
                                        if res_ext.get("sem_processo"):
                                            processo_nao_encontrado_confirmado_portal = True
                                            if str(grau) == "2":
                                                if _registrar_cache_sem_2grau(
                                                    cache_sem_2grau, sistema, uf, num_proc, True
                                                ):
                                                    _salvar_cache_sem_2grau(cache_sem_2grau)
                                                    cache_sem_2grau_sujo = False
                                        else:
                                            if str(grau) == "2":
                                                if _registrar_cache_sem_2grau(
                                                    cache_sem_2grau, sistema, uf, num_proc, False
                                                ):
                                                    _salvar_cache_sem_2grau(cache_sem_2grau)
                                                    cache_sem_2grau_sujo = False
                                            if not res_ext.get("erro_detalhe"):
                                                ctrl_cli["cursores_pendentes"].append(
                                                    _cursor_pendente_receita(
                                                        res_ext, sistema, uf, num_proc, grau
                                                    )
                                                )
                                            encontrou_em_algum_grau = True
                                            registrar_processo_encontrado_cruzado(num_proc, uf, empresa)
                                        linhas_rec, qtd_rec = _montar_linhas_word_receita(res_ext, proc, grau, data_hoje_formatada)
                                        if linhas_rec:
                                            ctrl_cli["qtd_alteracoes"] += qtd_rec
                                            if qtd_rec == 0:
                                                _registrar_revisao_sem_manifestacao_se_aplicavel(
                                                    ctrl_cli,
                                                    proc,
                                                    sistema,
                                                    uf,
                                                    grau,
                                                    empresa,
                                                    tarefa.get("cnpj", ""),
                                                    linhas_rec,
                                                    res_ext=res_ext,
                                                    page=pg,
                                                )
                                            ctrl_cli["atualizacoes"].append({
                                                "idx_paragrafo_insercao": proc["idx_paragrafo_insercao"],
                                                "linhas_novas": linhas_rec,
                                            })
                                        break
                                    elif (
                                        sistema == "projudi"
                                        and (
                                            str(grau) == "1"
                                            or (str(grau) == "2" and str(uf or "").upper() == "AM")
                                        )
                                        and res_ext.get(f"projudi_{str(grau)}g_falha_extracao")
                                    ):
                                        teve_erro_real = True
                                        motivo_erro_esaj = res_ext["erro_detalhe"]
                                        registrar_falha_localizacao_extracao(
                                            sistema, uf, grau, num_proc, empresa,
                                            motivo_erro_esaj, page=pg,
                                        )
                                        break
                                    elif (
                                        sistema == "eproc"
                                        and (
                                            res_ext.get("erro_detalhe")
                                            or (str(grau) == "2" and res_ext.get("eproc_zip_falha_extracao"))
                                        )
                                    ):
                                        if pg_era_do_cache and tentativas_relogin_sessao < 1:
                                            tentativas_relogin_sessao += 1
                                            print(
                                                f"  [EPROC {uf} {grau}ºG] Aba reaproveitada falhou; "
                                                "reautenticando via Whom..."
                                            )
                                            cache_paginas_pje.pop(chave_pagina_pje, None)
                                            cache_urls_inicio_pagina.pop(chave_pagina_pje, None)
                                            _fechar_pagina_cache(pg)
                                            pg = None
                                            pg_era_do_cache = False
                                            continue
                                        teve_erro_real = True
                                        ctrl_cli["teve_erro"] = True
                                        erros_por_tribunal[f"EPROC {uf} {grau}ºG"] += 1
                                        motivo_erro_esaj = res_ext.get("erro_detalhe") or (
                                            f"Falha ao extrair Eproc {uf} {grau}ºG."
                                        )
                                        ev_eproc = registrar_falha_localizacao_extracao(
                                            sistema, uf, grau, num_proc, empresa,
                                            motivo_erro_esaj, page=pg,
                                        )
                                        erros_detalhados.append({
                                            "sistema": "EPROC",
                                            "uf": uf.upper(),
                                            "grau": grau,
                                            "cliente": empresa,
                                            "numero_processo": num_proc,
                                            "motivo": motivo_erro_esaj,
                                            "acao_humana": "Automático (falha na receita Eproc)",
                                            "anotacao": "",
                                            "evidencia_txt": (ev_eproc or {}).get("txt", ""),
                                            "evidencia_print": (ev_eproc or {}).get("png", ""),
                                            "tipo_erro": (ev_eproc or {}).get("tipo_erro", "05_extracao_ou_pdf"),
                                        })
                                        cache_paginas_pje.pop(chave_pagina_pje, None)
                                        cache_urls_inicio_pagina.pop(chave_pagina_pje, None)
                                        _fechar_pagina_cache(pg)
                                        pg = None
                                        break
                                    elif not forcar_xpath_absoluto:
                                        if pg_era_do_cache and tentativas_relogin_sessao < 1:
                                            tentativas_relogin_sessao += 1
                                            print(
                                                f"  [{sistema.upper()} {uf} {grau}ºG] Aba reaproveitada não executou receita; "
                                                "reabrindo via Whom..."
                                            )
                                            cache_paginas_pje.pop(chave_pagina_pje, None)
                                            cache_urls_inicio_pagina.pop(chave_pagina_pje, None)
                                            _fechar_pagina_cache(pg)
                                            pg = None
                                            pg_era_do_cache = False
                                            continue
                                        _, erro_fb, motivo_fb = pesquisar_sistema_sem_extracao(
                                            pg, sistema, num_proc, uf, grau, empresa
                                        )
                                        esaj_nao_encontrado_grau = (
                                            not erro_fb
                                            and sistema == "esaj"
                                            and isinstance(motivo_fb, str)
                                            and motivo_fb.startswith("NAO_ENCONTRADO:")
                                        )
                                        if esaj_nao_encontrado_grau:
                                            processo_nao_encontrado_confirmado_portal = True
                                        elif not erro_fb and sistema == "esaj":
                                            res_ext = {}
                                            if _extrair_autos_esaj(
                                                pg,
                                                num_proc,
                                                uf,
                                                grau,
                                                proc,
                                                empresa,
                                                res_ext,
                                                stop_event=stop_event,
                                            ):
                                                encontrou_em_algum_grau = True
                                                registrar_processo_encontrado_cruzado(num_proc, uf, empresa)
                                                linhas_rec, qtd_rec = _montar_linhas_word_receita(
                                                    res_ext, proc, grau, data_hoje_formatada
                                                )
                                                if linhas_rec:
                                                    ctrl_cli["qtd_alteracoes"] += qtd_rec
                                                    if qtd_rec == 0:
                                                        _registrar_revisao_sem_manifestacao_se_aplicavel(
                                                            ctrl_cli,
                                                            proc,
                                                            sistema,
                                                            uf,
                                                            grau,
                                                            empresa,
                                                            tarefa.get("cnpj", ""),
                                                            linhas_rec,
                                                            res_ext=res_ext,
                                                        )
                                                    ctrl_cli["atualizacoes"].append({
                                                        "idx_paragrafo_insercao": proc["idx_paragrafo_insercao"],
                                                        "linhas_novas": linhas_rec,
                                                    })
                                            else:
                                                if res_ext.get("sessao_expirada") and not relogin_esaj_feito:
                                                    relogin_esaj_feito = True
                                                    repeticao_solicitada = True
                                                    print(
                                                        f"  [ESAJ {uf} {grau}ºG] Sessão não autenticada ('Identifique-se'); "
                                                        "reabrindo via Whom..."
                                                    )
                                                    break
                                                erro_fb = True
                                                motivo_fb = res_ext.get("erro_detalhe") or (
                                                    f"Falha ao extrair a Pasta Digital do e-SAJ {uf} {grau}ºG."
                                                )
                                                registrar_falha_localizacao_extracao(
                                                    sistema,
                                                    uf,
                                                    grau,
                                                    num_proc,
                                                    empresa,
                                                    motivo_fb,
                                                    page=pg,
                                                )
                                        if erro_fb:
                                            teve_erro_real = True
                                            motivo_erro_esaj = motivo_fb or f"Falha na consulta/receita do {sistema.upper()} {uf} {grau}ºG."
                                        break
                                    else:
                                        tentativas_falha_processo += 1
                                        dec = _consultar_intervencao_humana(
                                            intervencao_erro_cb, stop_event, sistema, uf, grau, empresa, num_proc,
                                            f"Falha na receita {sistema.upper()} {uf} {grau}ºG.", erros_detalhados,
                                            page=pg, tentativa=tentativas_falha_processo,
                                        )
                                        if dec == "REPETIR":
                                            continue
                                        pular_processo = dec == "PULAR_PROCESSO"
                                        teve_erro_real = True
                                        ctrl_cli["teve_erro"] = True
                                        erros_por_tribunal[f"{sistema.upper()} {uf} {grau}ºG"] += 1
                                        break

                            # Item 3: no PJe/e-SAJ a página é mantida no cache do bloco;
                            # nos demais sistemas guardamos a última página para print e fechamos após o registro.
                            if pg and not isinstance(pg, str) and not pg.is_closed():
                                if not encontrou_em_algum_grau and not teve_erro_real:
                                    try:
                                        _ajustar_tela_antes_do_print(pg)
                                        prints_por_grau[str(grau)] = {
                                            "bytes": pg.screenshot(type="png", timeout=5000),
                                            "url": str(getattr(pg, "url", "") or ""),
                                            "titulo": str(pg.title() or ""),
                                        }
                                    except Exception:
                                        pass
                                if sistema not in _SISTEMAS_REUSO_ABA and ultima_pg_consulta and ultima_pg_consulta is not pg and not ultima_pg_consulta.is_closed():
                                    try:
                                        ultima_pg_consulta.close()
                                    except Exception:
                                        pass
                                ultima_pg_consulta = pg
                            if pular_processo:
                                break
                            if processo_nao_encontrado_manual:
                                break
                            if encontrou_em_algum_grau:
                                break
                            continue

                        if (
                            not interrompido
                            and not (stop_event and stop_event.is_set())
                            and not encontrou_em_algum_grau
                            and not teve_erro_real
                            and not processo_nao_encontrado_manual
                            and not tribunal_ausente_whom
                        ):
                            if processo_ja_encontrado_em_outro_sistema(num_proc, uf, empresa):
                                print(
                                    f"  [{sistema.upper()} {uf}] Processo {num_proc} já encontrado em outro sistema; "
                                    f"não conta como não localizado (falso positivo)."
                                )
                            elif processo_nao_encontrado_confirmado_portal or len(graus_disponiveis) < 2:
                                descricao_graus = (
                                    f"{graus_disponiveis[0]}º Grau"
                                    if len(graus_disponiveis) == 1
                                    else "1º nem 2º Grau"
                                )
                                grau_registro = " e ".join(graus_disponiveis)
                                motivo_nl = (
                                    f"Processo nao encontrado em {descricao_graus} ({sistema.upper()} {uf}) - confirmado pelo portal."
                                    if processo_nao_encontrado_confirmado_portal
                                    else f"Processo nao encontrado em {descricao_graus} ({sistema.upper()} {uf})."
                                )
                                print(f"  [{sistema.upper()} {uf}] {motivo_nl}")
                                registrar_relatorio_nao_encontrado(
                                    sistema=sistema,
                                    estado=uf,
                                    grau=grau_registro,
                                    numero_processo=num_proc,
                                    cliente=empresa,
                                    classificacao="NAO ENCONTRADO CONFIRMADO" if processo_nao_encontrado_confirmado_portal else "NAO ENCONTRADO",
                                    motivo=motivo_nl,
                                    page=ultima_pg_consulta,
                                )
                            else:
                                ctrl_cli["teve_erro"] = True
                                erros_por_tribunal[f"{sistema.upper()} {uf}"] += 1
                                descricao_graus = (
                                    f"{graus_disponiveis[0]}º Grau"
                                    if len(graus_disponiveis) == 1
                                    else "1º nem 2º Grau"
                                )
                                grau_registro = " e ".join(graus_disponiveis)
                                motivo_nl = f"Processo nao encontrado em {descricao_graus} ({sistema.upper()} {uf})."
                                ev_nl = registrar_falha_localizacao_extracao(
                                    sistema, uf, grau_registro, num_proc, empresa,
                                    motivo_nl, page=ultima_pg_consulta, tipo_erro="01_nao_encontrado",
                                    prints_por_grau=prints_por_grau,
                                )
                                erros_detalhados.append({
                                    "sistema": sistema.upper(),
                                    "uf": uf.upper(),
                                    "grau": grau_registro,
                                    "cliente": empresa,
                                    "numero_processo": num_proc,
                                    "motivo": motivo_nl,
                                    "acao_humana": "Registrado como erro (não encontrado)",
                                    "anotacao": "",
                                    "evidencia_txt": (ev_nl or {}).get("txt", ""),
                                    "evidencia_print": (ev_nl or {}).get("png", ""),
                                    "tipo_erro": "01_nao_encontrado",
                                })
                        if sistema not in ("pje", "esaj") and ultima_pg_consulta and not isinstance(ultima_pg_consulta, str) and not ultima_pg_consulta.is_closed():
                            try:
                                ultima_pg_consulta.close()
                            except Exception:
                                pass
                        break

                    except Exception as e_proc:
                        traceback_completo = traceback.format_exc()
                        tb_curto = traceback_completo.splitlines()[-1] if traceback_completo else str(e_proc)
                        if wd_proc.disparado:
                            print(
                                f"  [WATCHDOG 60s - PULANDO] {sistema.upper()} {uf} | "
                                f"{num_proc}: limite de {TIMEOUT_MAX_PROCESSO_SEG:.0f}s excedido; avançando para o próximo."
                            )
                            break
                        # Tratar TargetClosedError separadamente para não parar a esteira inteira
                        is_target_closed = (
                            "TargetClosedError" in str(e_proc)
                            or "Target closed" in str(e_proc).lower()
                        )
                        if is_target_closed:
                            print(
                                f"  [AVISO E-TEIRA] {sistema.upper()} {uf} | {num_proc}: "
                                "página fechada durante operação; processo marcado para reprocessamento e esteira continua."
                            )
                            cache_paginas_pje.clear()
                            cache_urls_inicio_pagina.clear()
                            ctrl_cli["teve_erro"] = True
                            erros_por_tribunal[f"{sistema.upper()} {uf}"] += 1
                            erros_detalhados.append({
                                "sistema": sistema.upper(),
                                "uf": uf.upper(),
                                "grau": "1/2",
                                "cliente": empresa,
                                "numero_processo": num_proc,
                                "motivo": "Página fechada durante operação; registrada para reprocessamento no checkpoint.",
                                "detalhe": traceback_completo,
                                "acao_humana": "Processo marcado para reprocessamento; esteira continua",
                                "tipo_erro": "TARGET_CLOSED",
                            })
                            try:
                                for chave_pendente in carregar_checkpoint(data_hoje_formatada):
                                    if _checkpoint_corresponde(
                                        chave_pendente, "INDISPONIVEL", empresa, sistema, uf, num_proc
                                    ):
                                        remover_checkpoint(chave_pendente, data_hoje_formatada)
                                salvar_checkpoint(
                                    _checkpoint_processo(
                                        "INDISPONIVEL", empresa, sistema, uf, num_proc,
                                        "TARGET_CLOSED", "1/2",
                                    ),
                                    data_hoje_formatada,
                                )
                            except Exception:
                                pass
                            break
                        else:
                            print(
                                f"  [ERRO PROCESSO - PULANDO] {sistema.upper()} {uf} | "
                                f"{num_proc}: {tb_curto}"
                            )
                            ctrl_cli["teve_erro"] = True
                            erros_por_tribunal[f"{sistema.upper()} {uf}"] += 1
                            erros_detalhados.append({
                                "sistema": sistema.upper(),
                                "uf": uf.upper(),
                                "grau": "1/2",
                                "cliente": empresa,
                                "numero_processo": num_proc,
                                "motivo": f"Erro interno no processo (pulado p/ checkpoint): {e_proc}",
                                "detalhe": traceback_completo,
                                "acao_humana": "Processo marcado para reprocessamento; esteira continua",
                                "tipo_erro": "07_erro_interno",
                            })
                            try:
                                for chave_pendente in carregar_checkpoint(data_hoje_formatada):
                                    if _checkpoint_corresponde(
                                        chave_pendente, "INDISPONIVEL", empresa, sistema, uf, num_proc
                                    ):
                                        remover_checkpoint(chave_pendente, data_hoje_formatada)
                                salvar_checkpoint(
                                    _checkpoint_processo(
                                        "INDISPONIVEL", empresa, sistema, uf, num_proc,
                                        "ERRO_INTERNO", "1/2",
                                    ),
                                    data_hoje_formatada,
                                )
                            except Exception as erro_checkpoint:
                                logger.error(f"  [ERRO FATAL] Não foi possível salvar o checkpoint: {erro_checkpoint}")
                            break

                wd_proc.__exit__(None, None, None)
                if wd_proc.disparado and not interrompido:
                    ctrl_cli["teve_erro"] = True
                    cache_paginas_pje.clear()
                    cache_urls_inicio_pagina.clear()
                    diag_wd = getattr(wd_proc, "diagnostico", None) or {}
                    erros_por_tribunal[f"{sistema.upper()} {uf}"] += 1
                    ev_wd = registrar_timeout_processo_watchdog(
                        sistema=sistema,
                        uf=uf,
                        grau="1/2",
                        numero_processo=num_proc,
                        cliente=empresa,
                        tempo_seg=wd_proc.tempo_ativo_disparo,
                        diag=diag_wd,
                        fluxo=modulo,
                    )
                    reg_trav = {
                        "sistema": sistema.upper(),
                        "uf": uf.upper(),
                        "grau": "1/2",
                        "cliente": empresa,
                        "numero_processo": num_proc,
                        "tempo_seg": round(float(wd_proc.tempo_ativo_disparo or TIMEOUT_MAX_PROCESSO_SEG), 1),
                        "url": ev_wd.get("url") or "",
                        "titulo": (diag_wd.get("titulo_principal") or ""),
                        "texto_tela": ev_wd.get("texto_tela") or "",
                        "abas_abertas": diag_wd.get("abas_abertas") or [],
                        "diagnostico_abas": diag_wd.get("diagnostico_abas") or [],
                        "abas_fechadas": diag_wd.get("abas_fechadas") or [],
                        "evidencia_txt": ev_wd.get("txt") or "",
                        "evidencia_print": ev_wd.get("png") or "",
                        "motivo": ev_wd.get("motivo") or f"Timeout watchdog ({TIMEOUT_MAX_PROCESSO_SEG:.0f}s).",
                    }
                    processos_travados.append(reg_trav)
                    erros_detalhados.append({
                        "sistema": sistema.upper(),
                        "uf": uf.upper(),
                        "grau": "1/2",
                        "cliente": empresa,
                        "numero_processo": num_proc,
                        "motivo": reg_trav["motivo"],
                        "detalhe": diag_wd.get("resumo_texto") or "",
                        "acao_humana": "Processo travou (>60s), diagnóstico coletado e avançado automaticamente",
                        "url": reg_trav["url"],
                        "texto_tela": reg_trav["texto_tela"],
                        "evidencia_txt": reg_trav["evidencia_txt"],
                        "evidencia_print": reg_trav["evidencia_print"],
                        "tipo_erro": "08_timeout_travamento",
                    })

                if (
                    AMBIENTE_TESTE
                    and ctrl_cli["qtd_alteracoes"] == alteracoes_antes_proc
                ):
                    teve_erro_nesta_consulta = sum(erros_por_tribunal.values()) > erros_antes_proc
                    processos_validacao.append({
                        "numero_processo": num_proc,
                        "sistema": sistema.upper(),
                        "uf": uf.upper(),
                        "cliente": empresa,
                        "resultado": (
                            "ERRO / SEM INFORMACAO - validar o motivo no relatorio de erros"
                            if teve_erro_nesta_consulta
                            else "SEM MANIFESTACOES PERTINENTES OU SEM INFORMACAO - validar manualmente"
                        ),
                    })

                if not interrompido:
                    chave_concluido = _checkpoint_processo(
                        "CONCLUIDO", empresa, sistema, uf, num_proc
                    )
                    houve_erro_proc = (
                        sum(erros_por_tribunal.values()) > erros_antes_proc
                        or len(erros_detalhados) > detalhes_antes_proc
                    )
                    if houve_erro_proc:
                        detalhes_proc = erros_detalhados[detalhes_antes_proc:]
                        grau_pendente = next(
                            (item.get("grau") for item in detalhes_proc if item.get("grau")),
                            "1/2",
                        )
                        for chave_pendente in carregar_checkpoint(data_hoje_formatada):
                            if _checkpoint_corresponde(
                                chave_pendente, "INDISPONIVEL", empresa, sistema, uf, num_proc
                            ):
                                remover_checkpoint(chave_pendente, data_hoje_formatada)
                        salvar_checkpoint(
                            _checkpoint_processo(
                                "INDISPONIVEL", empresa, sistema, uf, num_proc,
                                "ERRO_CONSULTA", grau_pendente,
                            ),
                            data_hoje_formatada,
                        )
                        print(
                            f"[CHECKPOINT] {empresa} | {num_proc} -> "
                            "falha registrada para reprocessamento."
                        )
                    if houve_erro_proc:
                        remover_checkpoint(chave_concluido, data_hoje_formatada)
                        contador_erros_tempo_real += 1
                    else:
                        salvar_checkpoint(chave_concluido, data_hoje_formatada)
                        for chave_pendente in carregar_checkpoint(data_hoje_formatada):
                            if _checkpoint_corresponde(
                                chave_pendente, "INDISPONIVEL", empresa, sistema, uf, num_proc
                            ):
                                remover_checkpoint(chave_pendente, data_hoje_formatada)
                        contador_sucessos_tempo_real += 1
                    _notificar_contadores(contador_sucessos_tempo_real, contador_erros_tempo_real)

                ctrl_cli["restantes"] -= 1
                if ctrl_cli["restantes"] <= 0 and not interrompido:
                    _finalizar_cliente_relatorio(empresa, ctrl_cli)

                if progresso_cb:
                    progresso_cb(idx, total_tarefas, f"[{sistema.upper()} {uf}] {empresa}")

            # Item 3: encerra as páginas mantidas em cache ao final da execução.
            for pagina_cache in list(cache_paginas_pje.values()):
                try:
                    if not pagina_cache.is_closed():
                        pagina_cache.close()
                except Exception:
                    pass
            cache_paginas_pje.clear()
            cache_urls_inicio_pagina.clear()
            if cache_sem_2grau_sujo:
                _salvar_cache_sem_2grau(cache_sem_2grau)
                cache_sem_2grau_sujo = False

        # Garante fechamento/registro de qualquer cliente que tenha restado se houve parada antecipada
        for emp_rest, ctrl_rest in controle_clientes.items():
            if not ctrl_rest.get("_finalizado"):
                relatorio_salvo = not bool(ctrl_rest["atualizacoes"])
                mapa_insercoes_rest = {}
                if ctrl_rest["atualizacoes"]:
                    try:
                        relatorio_salvo = gravar_andamentos_no_relatorio_docx(
                            ctrl_rest["arq_novo"],
                            ctrl_rest["atualizacoes"],
                            perguntar_pular_cb=perguntar_pular_cb,
                            empresa=emp_rest,
                            modo_teste=AMBIENTE_TESTE,
                            modulo=modulo,
                            mapa_insercoes=mapa_insercoes_rest,
                        )
                    except Exception as erro_gravacao:
                        print(
                            f"  [WORD ERRO] Falha ao salvar atualizações parciais de "
                            f"{emp_rest}: {erro_gravacao}"
                        )
                        relatorio_salvo = False
                if relatorio_salvo:
                    cliente_snapshot = ctrl_rest.get("snapshot_cliente")
                    if cliente_snapshot is not None:
                        _atualizar_snapshot_processos_cliente(
                            cliente_snapshot,
                            ctrl_rest["atualizacoes"],
                            ajustar_indices=not AMBIENTE_TESTE,
                            mapa_insercoes=mapa_insercoes_rest,
                        )
                        _salvar_cursores_snapshot(
                            cliente_snapshot,
                            ctrl_rest.get("cursores_pendentes", []),
                        )
                        _salvar_snapshot_diario(snapshot_path, snapshot_diario)
                    ctrl_rest["cursores_pendentes"] = []
                if emp_rest in registro_clientes_geral and registro_clientes_geral[emp_rest]["status"] == "AGUARDANDO CONSULTA":
                    registro_clientes_geral[emp_rest]["status"] = "INTERROMPIDO / PARCIAL"
                    registro_clientes_geral[emp_rest]["manifestacoes_pertinentes"] = ctrl_rest["qtd_alteracoes"]

        gerar_relatorio_diario_execucao(
            erros_por_tribunal=erros_por_tribunal,
            sucessos_alteracoes=sucessos_alteracoes,
            pastas_nao_encontradas=pastas_nao_encontradas,
            erros_detalhados=erros_detalhados,
            pendentes_instabilidade=pendentes_instabilidade,
            indisponiveis_vermelho=indisponiveis_vermelho,
            clientes_analisados=list(registro_clientes_geral.values()),
            modulo=modulo,
            aba_diario=aba_diario or ("TODOS OS DIAS" if rodar_todos_dias else ""),
            total_processos=total_tarefas,
            inicio_execucao=inicio_execucao,
            processos_validacao=processos_validacao,
            processos_travados=processos_travados,
        )
        if gerar_extrato_pos and not AMBIENTE_TESTE and str(modulo or "").strip().upper() in ("RJ", "FL"):
            try:
                import threading
                import extrato_gestao as _mod_ext_unico
                threading.Thread(
                    target=_mod_ext_unico.atualizar_relatorio_unico_pos_esteira,
                    kwargs={"modulo": modulo},
                    daemon=True,
                ).start()
                print("  [RELATÓRIO ÚNICO] Atualização automática iniciada em segundo plano (botões liberados).")
            except Exception as _e_ext_unico:
                print(f"  [RELATÓRIO ÚNICO AVISO] {_e_ext_unico}")
        
        # Revisão final de PDFs escaneados: nunca abre popup manual quando IA Gemini está ativa.
        fila_scans = obter_fila_revisao_scans()
        _ia_ativa_revisao = ia_google is not None and ia_google.ia_disponivel()
        if fila_scans and revisar_scans_cb is not None and not _ia_ativa_revisao:
            print(
                f"\n[PDF SCAN] Revisão final: {len(fila_scans)} PDF(s) escaneado(s) "
                f"aguardando validação humana..."
            )
            try:
                revisar_scans_cb(fila_scans)
            except Exception as e_rev:
                print(f"  [ERRO PDF SCAN] Falha na janela de revisão: {e_rev}")
                erros_detalhados.append({
                    "sistema": "PDF SCAN",
                    "uf": "-",
                    "grau": "-",
                    "cliente": "Revisão Final PDFs Escaneados",
                    "numero_processo": "-",
                    "motivo": f"Falha na janela de revisão final de PDFs escaneados: {e_rev}",
                    "acao_humana": "Erro na revisão",
                    "anotacao": "",
                    "evidencia_txt": "",
                    "evidencia_print": "",
                })
        elif fila_scans and _ia_ativa_revisao:
            print(
                f"  [PDF SCAN] {len(fila_scans)} item(ns) sem texto extraível/restrito(s) registrado(s) "
                "sem abrir janela de revisão manual (IA Gemini ativa)."
            )
            limpar_fila_revisao_scans()

        if MODO_TESTE:
            for arq in arquivos_criados:
                try:
                    if os.path.exists(arq):
                        os.remove(arq)
                except Exception:
                    pass

        resumo_executivo_ia = ""
        if ia_google is not None and ia_google.ia_disponivel() and not interrompido and total_tarefas > 0:
            try:
                resumo_executivo_ia = ia_google.gerar_resumo_executivo_dia_ia(
                    {
                        "total": total_tarefas,
                        "sucessos": sucessos_alteracoes,
                        "pastas_nao_encontradas": pastas_nao_encontradas,
                        "erros_detalhados": erros_detalhados,
                    },
                    modulo=modulo,
                )
                if resumo_executivo_ia:
                    print("\n[RESUMO EXECUTIVO IA]\n" + resumo_executivo_ia)
            except Exception as e_res_exec:
                print(f"  [AVISO RESUMO EXECUTIVO IA] {e_res_exec}")

        return {
            "interrompido": interrompido,
            "total": total_tarefas,
            "sucessos": sucessos_alteracoes,
            "erros": dict(erros_por_tribunal),
            "pastas_nao_encontradas": pastas_nao_encontradas,
            "pendentes_instabilidade": pendentes_instabilidade,
            "indisponiveis_vermelho": indisponiveis_vermelho,
            "clientes_analisados": list(registro_clientes_geral.values()),
            "erros_detalhados": erros_detalhados,
            "processos_travados": processos_travados,
            "revisoes_sem_manifestacao": revisoes_sem_manifestacao,
            "resumo_executivo_ia": resumo_executivo_ia,
            "caminho_relatorio": obter_pasta_relatorios_execucao(modulo=modulo),
        }
    finally:
        sys.stdout = stdout_antigo


def executar_esteira_rj(**kwargs) -> dict:
    return _executar_esteira_com_gui(**kwargs)


def executar_esteira_fl(**kwargs) -> dict:
    kwargs["modulo"] = "FL"
    return _executar_esteira_com_gui(**kwargs)


def _obter_servicos_automacao():
    """Retorna o próprio módulo automacao como provedor de serviços."""
    return sys.modules[__name__]


def abrir_processo_para_revisao(
    revisao: dict,
    stop_event=None,
    retomar_event=None,
    aguardar_retomada_cb=None,
    forcar_indisponiveis: bool = False,
) -> str:
    sistema = str(revisao.get("sistema") or "").strip().lower()
    uf = str(revisao.get("uf") or "").strip().upper()
    grau = str(revisao.get("grau") or "1").strip()
    numero = str(revisao.get("numero_processo") or "").strip()
    cliente = str(revisao.get("cliente") or "Não informado")
    if sistema not in ("pje", "esaj", "eproc", "projudi") or not uf or not numero:
        raise ValueError("Dados insuficientes para abrir o processo no tribunal.")

    termo_whom, filtro_whom, candidatos = _obter_parametros_acesso_whom(sistema, uf, grau)
    with sync_playwright() as playwright:
        browser = playwright.chromium.connect_over_cdp("http://localhost:9222")
        if not browser.contexts:
            raise RuntimeError("Não há contexto do Edge disponível na porta 9222.")
        context = browser.contexts[0]
        pagina = acessar_portal_whom(
            context,
            termo_whom,
            filtro_extra=filtro_whom,
            forcar_indisponiveis=forcar_indisponiveis,
            sistema=sistema,
            uf=uf,
            grau=grau,
            numero_processo=numero,
            cliente=cliente,
            candidatos_adicionais=candidatos,
        )
        if pagina == "STATUS_SEM_TRIBUNAL":
            raise RuntimeError(f"{sistema.upper()} {uf} ({grau}ºG) está marcado como inexistente no Whom.")
        if not pagina or isinstance(pagina, str):
            raise RuntimeError(f"Não foi possível abrir {sistema.upper()} {uf} pelo Whom (status: {pagina}).")

        if sistema == "pje":
            _, erro = _delegar_ao_pje(
                "consultar_processo_pje",
                page=pagina,
                numero_processo=numero,
                uf=uf,
                grau=grau,
                cliente=cliente,
                stop_event=stop_event,
                retomar_event=retomar_event,
                aguardar_retomada_cb=aguardar_retomada_cb,
                apenas_abrir_movimentacoes=True,
            )
            if erro:
                raise RuntimeError(f"Falha ao abrir a lista de movimentações no PJe {uf} ({grau}º Grau).")
        else:
            _, erro, motivo = pesquisar_sistema_sem_extracao(
                pagina,
                sistema,
                numero,
                uf,
                grau,
                cliente=cliente,
                abrir_movimentacoes=(sistema == "projudi"),
            )
            if erro:
                raise RuntimeError(motivo or f"Não foi possível abrir as movimentações no {sistema.upper()} {uf}.")
    return f"{sistema.upper()} {uf} ({grau}º Grau): processo aberto na lista de movimentações."


# =============================================================================
# VALIDAÇÃO DE PROCESSOS POR TRIBUNAL/GRAU
# =============================================================================
def validar_processo_no_tribunal(
    page,
    numero_processo: str,
    uf: str,
    sistema: str,
    grau: str,
    cliente: str = "Não informado",
    stop_event=None,
    retomar_event=None,
    aguardar_retomada_cb=None,
    erros_detalhados: list = None,
) -> dict:
    """
    Valida se um processo realmente existe em um tribunal específico.
    
    Acessa o tribunal via Whom, consulta o processo e verifica se ele realmente existe.
    
    Retorna um dict com:
      - encontrado: bool
      - sistema: str
      - uf: str
      - grau: str
      - numero_processo: str
      - motivo: str
      - etapas: list
    """
    servicos = _obter_servicos_automacao()
    digitos = extrair_apenas_digitos(numero_processo)
    if len(digitos) != 20:
        return {
            "encontrado": False,
            "sistema": sistema,
            "uf": uf,
            "grau": grau,
            "numero_processo": numero_processo,
            "motivo": f"Número CNJ inválido: {numero_processo} (esperados 20 dígitos, recebidos {len(digitos)})",
            "etapas": [],
        }
    if (
        sistema.strip().lower() == "eproc"
        and uf.strip().upper() == "AL"
        and str(grau).strip().startswith("2")
    ):
        return {
            "encontrado": False,
            "sistema": sistema,
            "uf": uf,
            "grau": grau,
            "numero_processo": numero_processo,
            "motivo": "O TJAL EPROC possui somente 1º Grau; consulta de 2º Grau ignorada.",
            "etapas": [],
        }

    etapas = []
    def anotar(etapa: str):
        etapas.append(etapa)
        logger.info(f"  [{sistema.upper()} {uf} {grau}ºG] {etapa}")

    try:
        # 1. Acessar o tribunal via Whom
        anotar(f"Acessando {sistema.upper()} {uf} {grau}ºG via Whom...")
        
        termo_whom, filtro_whom, _ = _obter_parametros_acesso_whom(sistema, uf, grau)
        
        # Conectar ao Edge via CDP
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            browser = p.chromium.connect_over_cdp("http://localhost:9222")
            context = browser.contexts[0]
            
            pg = acessar_portal_whom(
                context,
                termo_whom,
                filtro_extra=filtro_whom,
                sistema=sistema,
                uf=uf,
                grau=grau,
                numero_processo=numero_processo,
                cliente=cliente,
            )
            
            if pg in (
                "STATUS_AMARELO", "STATUS_VERMELHO", "STATUS_DESCONHECIDO",
                "STATUS_SEM_TRIBUNAL", None,
            ):
                if pg == "STATUS_SEM_TRIBUNAL":
                    motivo = f"{sistema.upper()} {uf} ({grau}ºG) marcado como inexistente no Whom."
                else:
                    motivo = f"Não foi possível acessar {sistema.upper()} {uf} via Whom (status: {pg})"
                anotar(motivo)
                return {
                    "encontrado": False,
                    "sistema": sistema,
                    "uf": uf,
                    "grau": grau,
                    "numero_processo": numero_processo,
                    "motivo": motivo,
                    "etapas": etapas,
                }
            
            # 2. Consultar o processo usando pesquisar_sistema_sem_extracao
            anotar(f"Consultando processo {numero_processo} no {sistema.upper()} {uf} {grau}ºG...")
            
            resultado = pesquisar_sistema_sem_extracao(
                pg,
                sistema,
                numero_processo,
                uf,
                grau,
                cliente=cliente,
                sistema_nome=sistema,
                registrar_falha_localizacao_extracao=registrar_falha_localizacao_extracao,
                extrair_apenas_digitos=extrair_apenas_digitos,
                MSGS_NAO_ENCONTRADO=MSGS_NAO_ENCONTRADO,
            )
            
            # pesquisar_sistema_sem_extracao retorna (movs, teve_erro_real, motivo_erro)
            if isinstance(resultado, tuple) and len(resultado) == 3:
                movs, teve_erro, motivo_erro = resultado
            else:
                movs, teve_erro = resultado
                motivo_erro = ""
            
            if movs and len(movs) > 0:
                anotar(f"PROCESSO ENCONTRADO: {len(movs)} movimento(ões) encontrada(s)")
                pg.close()
                return {
                    "encontrado": True,
                    "sistema": sistema,
                    "uf": uf,
                    "grau": grau,
                    "numero_processo": numero_processo,
                    "motivo": f"Processo encontrado com {len(movs)} movimento(ões)",
                    "etapas": etapas,
                }
            else:
                anotar(f"Processo NÃO encontrado no {sistema.upper()} {uf} {grau}ºG: {motivo_erro or 'não encontrado'}")
                pg.close()
                return {
                    "encontrado": False,
                    "sistema": sistema,
                    "uf": uf,
                    "grau": grau,
                    "numero_processo": numero_processo,
                    "motivo": motivo_erro or "Processo não encontrado",
                    "etapas": etapas,
                }
    
    except Exception as e:
        motivo = f"Erro interno ao validar processo no {sistema.upper()} {uf}: {str(e)}"
        anotar(motivo)
        return {
            "encontrado": False,
            "sistema": sistema,
            "uf": uf,
            "grau": grau,
            "numero_processo": numero_processo,
            "motivo": motivo,
            "etapas": etapas,
        }


def validar_processos_por_tribunal_grau(
    processos: list,
    modulo: str = "RJ",
    stop_event=None,
    log_cb=None,
) -> dict:
    """
    Valida se processos realmente existem nos tribunais correspondentes.
    
    Para cada processo, acessa o tribunal via Whom e consulta se ele realmente existe.
    
    Retorna um dict com:
      - resultados: lista de dicts com detalhes de cada validação
      - caminho_relatorio: caminho do arquivo TXT gerado
      - total_encontrados: int
      - total_nao_encontrados: int
      - total_erros: int
      - total_ignorados: int
    """
    from automacao import (
        obter_pasta_relatorios_execucao,
        AMBIENTE_TESTE,
    )
    
    def _log(msg: str):
        logger.info(msg)
        if log_cb:
            try:
                log_cb(msg)
            except Exception:
                pass
    
    _log(f"[VALIDAÇÃO] Iniciando validação de {len(processos)} processo(s) por tribunal/grau...")
    
    resultados = []
    total_encontrados = 0
    total_nao_encontrados = 0
    total_erros = 0
    total_ignorados = 0
    
    from playwright.sync_api import sync_playwright
    
    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp("http://localhost:9222")
        context = browser.contexts[0]
        print("[OK] Conectado ao Edge (porta 9222) para validação de processos.")
        
        for idx, proc in enumerate(processos, 1):
            if stop_event and stop_event.is_set():
                _log("[VALIDAÇÃO] Interrompido pelo usuário.")
                break
            
            num_proc = proc.get("processo", "")
            uf = proc.get("estado", "")
            sistema = proc.get("sistema", "")
            grau = proc.get("grau", "1º e 2º")
            cliente = proc.get("cliente", "")
            
            _log(f"\n[VALIDAÇÃO {idx}/{len(processos)}] {num_proc} | {sistema} {uf} {grau} | {cliente}")
            
            # Determinar qual grau consultar primeiro
            if sistema.strip().lower() == "eproc" and uf.strip().upper() == "AL":
                graus_solicitados = ["1"]
            else:
                graus_solicitados = ["1", "2"] if "2º" in grau else ["1"]
            graus_validos = _graus_disponiveis_sistema(sistema, uf, num_proc)
            graus_a_consultar = [
                grau_atual for grau_atual in graus_solicitados
                if grau_atual in graus_validos
            ]

            if not graus_a_consultar:
                motivo_final = "Consulta ignorada: não há grau solicitado disponível para este sistema e processo."
                digitos_processo = re.sub(r"\D", "", str(num_proc or ""))
                if len(digitos_processo) == 20 and digitos_processo.endswith("0000"):
                    motivo_final = (
                        "Consulta ignorada: o número CNJ termina em 0000 (somente 2º grau), "
                        "mas este sistema não oferece o 2º grau necessário."
                    )
                total_ignorados += 1
                resultados.append({
                    "processo": num_proc,
                    "cliente": cliente,
                    "estado": uf,
                    "sistema": sistema,
                    "grau": grau,
                    "encontrado": False,
                    "ignorado": True,
                    "motivo": motivo_final,
                    "etapas": [],
                })
                _log(f"  [IGNORADO] {motivo_final}")
                continue
            
            encontrado_em_qualquer_grau = False
            motivo_final = ""
            etapas_totais = []
            
            for grau_atual in graus_a_consultar:
                if stop_event and stop_event.is_set():
                    break
                
                resultado = validar_processo_no_tribunal(
                    context,
                    num_proc,
                    uf,
                    sistema,
                    grau_atual,
                    cliente,
                    stop_event=stop_event,
                    erros_detalhados=[],
                )
                
                etapas_totais.extend(resultado.get("etapas", []))
                
                if resultado["encontrado"]:
                    encontrado_em_qualquer_grau = True
                    motivo_final = resultado["motivo"]
                    total_encontrados += 1
                    _log(f"  ✓ ENCONTRADO: {resultado['motivo']}")
                    break
                else:
                    motivo_final = resultado["motivo"]
                    total_nao_encontrados += 1
                    _log(f"  ✗ NÃO ENCONTRADO: {resultado['motivo']}")
            
            if not encontrado_em_qualquer_grau:
                total_erros += 1
            
            resultados.append({
                "processo": num_proc,
                "cliente": cliente,
                "estado": uf,
                "sistema": sistema,
                "grau": grau,
                "encontrado": encontrado_em_qualquer_grau,
                "motivo": motivo_final,
                "etapas": etapas_totais,
            })
    
    # Gerar relatório
    agora = datetime.now()
    prefixo = "TESTE - " if AMBIENTE_TESTE else ""
    nome_arquivo = f"{prefixo}validacao_processos_por_tribunal_{agora.strftime('%Y.%m.%d_%H.%M.%S')}.txt"
    
    pasta_rel = "relatorios_execucao (TESTE)" if AMBIENTE_TESTE else "relatorios_execucao"
    pasta_rel = os.path.join(os.path.dirname(os.path.abspath(__file__)), pasta_rel)
    os.makedirs(pasta_rel, exist_ok=True)
    caminho_relatorio = os.path.join(pasta_rel, nome_arquivo)
    
    linhas = []
    linhas.append("=" * 100)
    linhas.append("RELATÓRIO DE VALIDAÇÃO DE PROCESSOS POR TRIBUNAL/GRAU")
    linhas.append("=" * 100)
    linhas.append("")
    linhas.append(f"Data/Hora: {agora.strftime('%d/%m/%Y %H:%M:%S')}")
    linhas.append(f"Módulo: {modulo}")
    linhas.append(f"Total de processos validados: {len(resultados) - total_ignorados}")
    linhas.append(f"Encontrados: {total_encontrados}")
    linhas.append(f"Não encontrados: {total_nao_encontrados}")
    linhas.append(f"Erros: {total_erros}")
    linhas.append(f"Ignorados por grau indisponível: {total_ignorados}")
    linhas.append("")
    linhas.append("DETALHE POR PROCESSO:")
    linhas.append("-" * 100)
    
    for r in resultados:
        if r.get("ignorado"):
            status = "⚠ IGNORADO"
        else:
            status = "✓ ENCONTRADO" if r["encontrado"] else "✗ NÃO ENCONTRADO"
        linhas.append(f"  {r['processo']} | {r['estado']} | {r['sistema']} | {r['grau']} | {status} | {r['motivo']} | {r['cliente']}")
    
    linhas.append("")
    linhas.append("=" * 100)
    
    with open(caminho_relatorio, "w", encoding="utf-8") as f:
        f.write("\n".join(linhas))
    
    _log(f"[VALIDAÇÃO] Relatório salvo em: {caminho_relatorio}")
    _log(f"[VALIDAÇÃO] Encontrados: {total_encontrados} | Não encontrados: {total_nao_encontrados} | Erros: {total_erros}")
    
    return {
        "resultados": resultados,
        "caminho_relatorio": caminho_relatorio,
        "total_encontrados": total_encontrados,
        "total_nao_encontrados": total_nao_encontrados,
        "total_erros": total_erros,
        "total_ignorados": total_ignorados,
    }


def obter_combinacoes_cobertura() -> list:
    """Retorna a lista fixa de combinações de tribunal, UF e grau do validador."""
    combinacoes = []
    for uf in UFS_BRASIL:
        sistemas_uf = SISTEMAS_POR_UF.get(
            uf,
            (MAPA_SISTEMA_POR_UF.get(uf, "PJE").upper(),),
        )
        for sistema_uf in sistemas_uf:
            for grau in ("1", "2"):
                if uf == "BA" and sistema_uf.upper() == "PROJUDI" and grau == "2":
                    continue
                if grau not in _graus_disponiveis_sistema(sistema_uf, uf):
                    continue
                combinacoes.append({
                    "uf": uf,
                    "sistema": sistema_uf.upper(),
                    "grau": grau,
                    "processo": "",
                    "cliente": "",
                    "encontrado": False,
                    "motivo": "",
                })
    return combinacoes


def _caminho_checkpoint_cobertura(modulo: str, ambiente_teste=None) -> str:
    modo_teste = AMBIENTE_TESTE if ambiente_teste is None else bool(ambiente_teste)
    prefixo = "TESTE - " if modo_teste else ""
    modulo_seguro = re.sub(r"[^A-Za-z0-9_-]", "_", str(modulo or "RJ").upper())
    return os.path.join(
        _obter_pasta_controle(),
        f"{prefixo}cobertura_tribunais_{modulo_seguro}.json",
    )


def carregar_checkpoint_cobertura(modulo: str = "RJ", ambiente_teste=None) -> list:
    combinacoes = obter_combinacoes_cobertura()
    por_chave = {
        (item["uf"], item["sistema"], item["grau"]): item
        for item in combinacoes
    }
    caminho = _caminho_checkpoint_cobertura(modulo, ambiente_teste)
    if not os.path.exists(caminho):
        return combinacoes

    with open(caminho, "r", encoding="utf-8") as arquivo:
        dados = json.load(arquivo)
    if (
        not isinstance(dados, dict)
        or dados.get("versao") != 1
        or dados.get("modulo") != str(modulo or "RJ").upper()
    ):
        raise ValueError(f"Formato de checkpoint de cobertura inválido: {caminho}")
    registros = dados.get("cobertura")
    if not isinstance(registros, list):
        raise ValueError(f"Lista de cobertura inválida no checkpoint: {caminho}")

    combinacoes_vistas = set()
    for registro in registros:
        if not isinstance(registro, dict):
            raise ValueError(f"Registro inválido no checkpoint: {caminho}")
        chave = (
            str(registro.get("uf", "")).upper(),
            str(registro.get("sistema", "")).upper(),
            str(registro.get("grau", "")),
        )
        if chave not in por_chave:
            raise ValueError(f"Combinação desconhecida no checkpoint: {chave}")
        if chave in combinacoes_vistas:
            raise ValueError(f"Combinação duplicada no checkpoint: {chave}")
        combinacoes_vistas.add(chave)
        processo = str(registro.get("processo", "")).strip()
        if not processo:
            raise ValueError(f"Processo vazio em combinação validada: {chave}")
        destino = por_chave[chave]
        destino.update({
            "processo": processo,
            "cliente": str(registro.get("cliente", "")),
            "encontrado": True,
            "motivo": str(registro.get("motivo", "")),
        })
    return combinacoes


def salvar_checkpoint_cobertura(modulo: str, cobertura: list, ambiente_teste=None) -> str:
    caminho = _caminho_checkpoint_cobertura(modulo, ambiente_teste)
    registros = []
    combinacoes_validas = {
        (item["uf"], item["sistema"], item["grau"])
        for item in obter_combinacoes_cobertura()
    }
    combinacoes_salvas = set()
    for registro in cobertura:
        if not registro.get("encontrado") or not str(registro.get("processo", "")).strip():
            continue
        chave = (
            str(registro["uf"]).upper(),
            str(registro["sistema"]).upper(),
            str(registro["grau"]),
        )
        if chave not in combinacoes_validas:
            raise ValueError(f"Combinação desconhecida para salvar no checkpoint: {chave}")
        if chave in combinacoes_salvas:
            raise ValueError(f"Combinação duplicada para salvar no checkpoint: {chave}")
        combinacoes_salvas.add(chave)
        registros.append({
            "uf": chave[0],
            "sistema": chave[1],
            "grau": chave[2],
            "processo": str(registro["processo"]).strip(),
            "cliente": str(registro.get("cliente", "")),
            "encontrado": True,
            "motivo": str(registro.get("motivo", "")),
        })

    dados = {
        "versao": 1,
        "modulo": str(modulo or "RJ").upper(),
        "cobertura": registros,
    }
    caminho_temporario = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            dir=os.path.dirname(caminho),
            prefix=".cobertura_",
            suffix=".tmp",
            delete=False,
        ) as arquivo:
            caminho_temporario = arquivo.name
            json.dump(dados, arquivo, ensure_ascii=False, indent=2)
            arquivo.write("\n")
        os.replace(caminho_temporario, caminho)
    except Exception:
        if caminho_temporario and os.path.exists(caminho_temporario):
            os.remove(caminho_temporario)
        raise
    return caminho


def validar_cobertura_tribunais(
    modulo: str = "RJ",
    log_cb=None,
    resultado_cb=None,
    ambiente_teste=None,
) -> dict:
    """
    Varredura de cobertura: para cada UF + Tribunal + Grau, encontra UM processo
    que realmente existe naquele tribunal. Consulta os números existentes nos
    relatórios sem extrair movimentações:
    - e-SAJ / Projudi / eproc: pesquisar_sistema_sem_extracao()
    - PJe: consultar_processo_pje(..., somente_validar=True)
    Para quando encontra um processo válido para cada combinação.
    """
    from automacao import (
        obter_clientes_do_diario,
        listar_abas_diario,
        localizar_pasta_relatorio_juridico,
        localizar_ultimo_relatorio,
        extrair_processos_do_relatorio,
        identificar_uf_por_processo,
        MAPA_SISTEMA_POR_UF,
        SISTEMAS_POR_UF,
        UFS_BRASIL,
        _obter_parametros_acesso_whom,
        acessar_portal_whom,
        pesquisar_sistema_sem_extracao,
        consultar_processo_pje,
        extrair_apenas_digitos,
        AMBIENTE_TESTE,
    )

    def _log(msg: str):
        logger.info(msg)
        if log_cb:
            try:
                log_cb(msg)
            except Exception:
                pass

    _log("[COBERTURA] Iniciando varredura — UM processo por combinação (UF + Sistema + Grau)...")
    _log("[COBERTURA] Estados excluídos: GO, SE")
    modo_teste = AMBIENTE_TESTE if ambiente_teste is None else bool(ambiente_teste)

    abas = listar_abas_diario(modulo=modulo)
    _log(f"[COBERTURA] {len(abas)} aba(s) encontrada(s) no Diário.")

    combinacoes = obter_combinacoes_cobertura()
    grupos = {
        (item["uf"], item["sistema"], item["grau"]): []
        for item in combinacoes
    }
    checkpoint = carregar_checkpoint_cobertura(modulo, modo_teste)
    cobertura = {
        (item["uf"], item["sistema"], item["grau"]): dict(item)
        for item in checkpoint
        if item["encontrado"] and item["processo"]
    }
    _log(
        f"[COBERTURA] {len(cobertura)} de {len(grupos)} combinação(ões) "
        "já estavam validadas; serão ignoradas."
    )
    processos_vistos = set()

    total_clientes_lidos = 0
    total_processos_extraidos = 0
    total_clientes_pulados_exclusao = 0
    total_processos_pulados_exclusao = 0

    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp("http://localhost:9222")
        context = browser.contexts[0]
        _log("[COBERTURA] Conectado ao Edge (porta 9222).")

        for idx_aba, aba in enumerate(abas, start=1):
            _log(f"\n[COBERTURA] Lendo aba {idx_aba}/{len(abas)}: '{aba}'")

            try:
                clientes_aba = obter_clientes_do_diario(aba_forcada=aba)
            except Exception as e:
                _log(f"  [AVISO] Falha ao ler aba '{aba}': {e}")
                continue

            for cliente in clientes_aba:
                total_clientes_lidos += 1
                empresa = cliente.get("empresa", "")
                cnpj = cliente.get("cnpj", "")

                _log(f"\n[COBERTURA CLIENTE {total_clientes_lidos}] {empresa} (CNPJ: {cnpj})")

                processo_diario = str(cliente.get("processo") or "").strip()
                if processo_diario:
                    processos = [{
                        "processo": processo_diario,
                        "grau": "1º e 2º",
                    }]
                    _log(f"  Usando processo informado no Diário: {processo_diario}")
                else:
                    # Se o Diário não trouxer o número, usa o relatório Word do cliente.
                    try:
                        caminho_rel = localizar_pasta_relatorio_juridico(
                            empresa,
                            cnpj,
                            modulo=modulo,
                        )
                    except Exception as e:
                        _log(f"  [AVISO] Falha ao localizar pasta: {e}")
                        continue

                    if not caminho_rel or not os.path.exists(caminho_rel):
                        _log(f"  [AVISO] Pasta não encontrada para {empresa}.")
                        continue

                    try:
                        arq_novo = localizar_ultimo_relatorio(caminho_rel)
                    except Exception as e:
                        _log(f"  [AVISO] Falha ao localizar relatório: {e}")
                        continue

                    if not arq_novo or not os.path.exists(arq_novo):
                        _log(f"  [AVISO] Arquivo Word não encontrado para {empresa}.")
                        continue

                    try:
                        processos = extrair_processos_do_relatorio(arq_novo, modulo=modulo)
                    except Exception as e:
                        _log(f"  [AVISO] Falha ao extrair processos: {e}")
                        continue

                if not processos:
                    _log(f"  [INFO] Nenhum processo encontrado para {empresa}.")
                    continue

                total_processos_extraidos += len(processos)

                # Expande cada número para todos os sistemas configurados para a UF.
                processos_por_sistema = []
                for proc in processos:
                    num_proc = proc.get("processo", "")
                    if not num_proc:
                        continue

                    digitos = extrair_apenas_digitos(num_proc)
                    if not digitos or len(digitos) < 10:
                        continue

                    uf = str(proc.get("estado") or identificar_uf_por_processo(num_proc, "")).upper()
                    if not uf or uf == "N/I" or uf not in UFS_BRASIL:
                        continue

                    sistemas_uf = SISTEMAS_POR_UF.get(
                        uf,
                        (MAPA_SISTEMA_POR_UF.get(uf, "PJE").upper(),),
                    )
                    for sistema_uf in sistemas_uf:
                        proc_sistema = dict(proc)
                        proc_sistema["_uf_validacao"] = uf
                        proc_sistema["_sistema_validacao"] = sistema_uf.upper()
                        processos_por_sistema.append(proc_sistema)

                # Para cada processo, agrupar por combinação e validar se ainda não tem cobertura.
                for proc in processos_por_sistema:
                    num_proc = proc.get("processo", "")
                    digitos = extrair_apenas_digitos(num_proc)
                    uf = proc["_uf_validacao"]
                    sistema = proc["_sistema_validacao"]
                    grau_str = proc.get("grau", "1º e 2º")

                    graus = []
                    if "1º" in grau_str:
                        graus.append("1")
                    if "2º" in grau_str:
                        graus.append("2")
                    if not graus:
                        graus = ["1"]

                    for g in graus:
                        if uf == "BA" and sistema == "PROJUDI" and g == "2":
                            continue
                        if g not in _graus_disponiveis_sistema(sistema, uf, num_proc):
                            continue

                        chave = (uf, sistema, g)

                        grupos[chave].append({
                            "processo": num_proc,
                            "cliente": empresa,
                        })

                        if chave in cobertura:
                            continue

                        chave_proc = f"{digitos}|{chave[0]}|{chave[1]}|{chave[2]}"
                        if chave_proc in processos_vistos:
                            continue
                        processos_vistos.add(chave_proc)

                        _log(f"  Testando {sistema} {uf} {g}ºG — processo: {num_proc} | {empresa}")

                        encontrado = False
                        motivo_final = ""
                        sistema_lower = sistema.lower()
                        grau_whom = (
                            "1" if sistema == "PROJUDI" and uf == "BA"
                            else "1/2" if sistema in ("ESAJ", "PROJUDI")
                            else g
                        )
                        grau_config = "1" if sistema in ("ESAJ", "PROJUDI") else g
                        termo_whom, filtro_whom, cand_whom = _obter_parametros_acesso_whom(
                            sistema_lower, uf, grau_config
                        )
                        pg = acessar_portal_whom(
                            context,
                            termo_whom,
                            filtro_extra=filtro_whom,
                            sistema=sistema_lower,
                            uf=uf,
                            grau=grau_whom,
                            numero_processo=num_proc,
                            cliente=empresa,
                            candidatos_adicionais=cand_whom,
                        )

                        if pg in (
                            "STATUS_AMARELO", "STATUS_VERMELHO", "STATUS_DESCONHECIDO",
                            "STATUS_SEM_TRIBUNAL", None,
                        ):
                            motivo_final = f"Não foi possível acessar {sistema} {uf} via Whom (status: {pg})"
                            _log(f"  ✗ {motivo_final}")
                            continue

                        try:
                            _log(f"  [WHOM] Página aberta: {pg.url}")
                        except Exception:
                            pass

                        if sistema == "PJE":
                            validacao_pje = {}
                            _, erro_pje = consultar_processo_pje(
                                pg,
                                num_proc,
                                uf,
                                g,
                                cliente=empresa,
                                erros_detalhados=[],
                                somente_validar=True,
                                resultado_validacao=validacao_pje,
                            )
                            encontrado = bool(validacao_pje.get("encontrado"))
                            motivo_final = str(
                                validacao_pje.get("motivo")
                                or f"Processo não confirmado no PJe {uf} {g}ºG"
                            )
                            if erro_pje:
                                motivo_final += " (erro durante a consulta)"
                        else:
                            _, teve_erro, motivo_consulta = pesquisar_sistema_sem_extracao(
                                pg,
                                sistema_lower,
                                num_proc,
                                uf,
                                g,
                                cliente=empresa,
                            )
                            encontrado = not teve_erro and not motivo_consulta
                            motivo_final = motivo_consulta or (
                                f"Processo confirmado no {sistema} {uf} {g}ºG"
                                if encontrado
                                else f"Processo não confirmado no {sistema} {uf} {g}ºG"
                            )

                        try:
                            pg.close()
                        except Exception:
                            pass

                        if encontrado:
                            registro_validado = {
                                "uf": uf,
                                "sistema": sistema,
                                "grau": g,
                                "processo": num_proc,
                                "cliente": empresa,
                                "encontrado": True,
                                "motivo": motivo_final,
                            }
                            cobertura[chave] = registro_validado
                            salvar_checkpoint_cobertura(
                                modulo,
                                list(cobertura.values()),
                                modo_teste,
                            )
                            if resultado_cb:
                                resultado_cb(dict(registro_validado))
                        else:
                            _log(f"  ✗ Não encontrado: {motivo_final}")

                        # Verifica se todas as combinações descobertas têm cobertura
                        descobertas = set(grupos.keys())
                        cobertas = set(cobertura.keys())
                        if descobertas and descobertas == cobertas:
                            _log(f"\n[COBERTURA] Todas as {len(cobertas)} combinação(ões) têm cobertura. Parando varredura.")
                            break

            descobertas = set(grupos.keys())
            cobertas = set(cobertura.keys())
            if descobertas and descobertas == cobertas:
                _log(f"\n[COBERTURA] Todas as {len(cobertas)} combinação(ões) têm cobertura. Parando varredura.")
                break

    # Monta resultado final
    total_combinacoes = len(grupos)
    total_com_cobertura = len(cobertura)
    total_sem_cobertura = total_combinacoes - total_com_cobertura

    cobertura_lista = []
    for chave in sorted(grupos.keys()):
        uf, sistema, grau = chave
        if chave in cobertura:
            c = cobertura[chave]
            cobertura_lista.append({
                "uf": uf,
                "sistema": sistema,
                "grau": grau,
                "processo": c["processo"],
                "cliente": c["cliente"],
                "encontrado": True,
                "motivo": c["motivo"],
            })
        else:
            cobertura_lista.append({
                "uf": uf,
                "sistema": sistema,
                "grau": grau,
                "processo": "",
                "cliente": "",
                "encontrado": False,
                "motivo": "Nenhum processo válido encontrado para esta combinação",
            })

    _log(f"[COBERTURA] Clientes lidos: {total_clientes_lidos} | Processos ignorados (GO/SE): {total_processos_pulados_exclusao} | Números identificados: {total_processos_extraidos}")
    _log(f"[COBERTURA] Combinações: {total_combinacoes} | Com cobertura: {total_com_cobertura} | Sem cobertura: {total_sem_cobertura}")

    # Gera relatório TXT
    agora = datetime.now()
    prefixo = "TESTE - " if modo_teste else ""
    nome_arquivo = f"{prefixo}cobertura_tribunais_{agora.strftime('%Y.%m.%d_%H.%M.%S')}.txt"

    pasta_rel = "relatorios_execucao (TESTE)" if modo_teste else "relatorios_execucao"
    pasta_rel = os.path.join(os.path.dirname(os.path.abspath(__file__)), pasta_rel)
    os.makedirs(pasta_rel, exist_ok=True)
    caminho_relatorio = os.path.join(pasta_rel, nome_arquivo)

    linhas = []
    linhas.append("=" * 100)
    linhas.append("RELATÓRIO DE COBERTURA DE TRIBUNAIS (UF + SISTEMA + GRAU)")
    linhas.append("=" * 100)
    linhas.append("")
    linhas.append(f"Data/Hora: {agora.strftime('%d/%m/%Y %H:%M:%S')}")
    linhas.append(f"Módulo: {modulo}")
    linhas.append(f"Clientes lidos: {total_clientes_lidos}")
    linhas.append(f"Processos ignorados (GO/SE): {total_processos_pulados_exclusao}")
    linhas.append(f"Números de processos identificados: {total_processos_extraidos}")
    linhas.append(f"Total de combinações: {total_combinacoes}")
    linhas.append(f"Com cobertura (processo válido): {total_com_cobertura}")
    linhas.append(f"Sem cobertura: {total_sem_cobertura}")
    linhas.append("")
    linhas.append("DETALHE POR COMBINAÇÃO:")
    linhas.append("-" * 100)

    for c in cobertura_lista:
        status = "✓ COM COBERTURA" if c["encontrado"] else "✗ SEM COBERTURA"
        linhas.append(
            f"  {c['uf']} | {c['sistema']} | {c['grau']}ºG | {status} | "
            f"Processo: {c['processo'] or '-'} | Cliente: {c['cliente'] or '-'} | {c['motivo']}"
        )

    linhas.append("")
    linhas.append("=" * 100)

    with open(caminho_relatorio, "w", encoding="utf-8") as f:
        f.write("\n".join(linhas))

    _log(f"[COBERTURA] Relatório salvo em: {caminho_relatorio}")

    return {
        "cobertura": cobertura_lista,
        "caminho_relatorio": caminho_relatorio,
        "total_combinacoes": total_combinacoes,
        "total_com_cobertura": total_com_cobertura,
        "total_sem_cobertura": total_sem_cobertura,
    }


def gerar_planilha_validacao_manual(
    modulo: str = "RJ",
    log_cb=None,
    ambiente_teste=None,
) -> dict:
    """Gera uma lista local de processos por UF, sem acessar Whom ou os tribunais."""
    modo_teste = AMBIENTE_TESTE if ambiente_teste is None else bool(ambiente_teste)

    def _log(msg: str):
        print(msg)
        if log_cb:
            log_cb(msg)

    abas = listar_abas_diario(modulo=modulo)
    _log(f"[VALIDAÇÃO MANUAL] Lendo {len(abas)} aba(s) do Diário; nenhuma consulta web será feita.")

    registros = {}
    avisos = []

    def _aviso(msg: str):
        avisos.append(msg)
        _log(f"[AVISO] {msg}")

    for idx_aba, aba in enumerate(abas, start=1):
        _log(f"[VALIDAÇÃO MANUAL] Aba {idx_aba}/{len(abas)}: {aba}")
        try:
            clientes_aba = obter_clientes_do_diario(aba_forcada=aba)
        except Exception as exc:
            _aviso(f"Não foi possível ler a aba '{aba}': {exc}")
            continue

        for cliente in clientes_aba:
            empresa = str(cliente.get("empresa") or "Cliente não identificado").strip()
            cnpj = cliente.get("cnpj", "")
            processo_diario = str(cliente.get("processo") or "").strip()
            origem = f"Diário — {aba}"

            if processo_diario:
                processos = [{"processo": processo_diario}]
            else:
                try:
                    pasta_relatorio = localizar_pasta_relatorio_juridico(
                        empresa,
                        cnpj,
                        modulo=modulo,
                    )
                except Exception as exc:
                    _aviso(f"{empresa} ({aba}): falha ao localizar a pasta do relatório: {exc}")
                    continue

                if not pasta_relatorio or not os.path.exists(pasta_relatorio):
                    _aviso(f"{empresa} ({aba}): pasta do relatório não encontrada.")
                    continue

                try:
                    caminho_relatorio = localizar_ultimo_relatorio(pasta_relatorio)
                except Exception as exc:
                    _aviso(f"{empresa} ({aba}): falha ao localizar o relatório Word: {exc}")
                    continue

                if not caminho_relatorio or not os.path.exists(caminho_relatorio):
                    _aviso(f"{empresa} ({aba}): relatório Word não encontrado.")
                    continue

                try:
                    processos = extrair_processos_do_relatorio(caminho_relatorio, modulo=modulo)
                except Exception as exc:
                    _aviso(f"{empresa} ({aba}): falha ao ler o relatório Word: {exc}")
                    continue
                origem = f"Relatório — {os.path.basename(caminho_relatorio)} (aba {aba})"

            for processo in processos:
                numero = str(processo.get("processo") or "").strip()
                digitos = extrair_apenas_digitos(numero)
                if not numero or not digitos:
                    _aviso(f"{empresa} ({aba}): número de processo vazio ou inválido.")
                    continue

                uf = str(
                    processo.get("estado")
                    or identificar_uf_por_processo(numero, "")
                    or "N/I"
                ).strip().upper()
                if uf not in UFS_BRASIL:
                    uf = "N/I"

                sistemas = SISTEMAS_POR_UF.get(uf)
                if not sistemas:
                    sistema_padrao = MAPA_SISTEMA_POR_UF.get(uf)
                    sistemas = (sistema_padrao.upper(),) if sistema_padrao else ("Não estimado",)

                chave = (uf, digitos)
                registro = registros.setdefault(
                    chave,
                    {
                        "uf": uf,
                        "processo": numero,
                        "clientes": set(),
                        "sistemas": set(),
                        "origens": set(),
                    },
                )
                registro["clientes"].add(empresa)
                registro["sistemas"].update(str(sistema).upper() for sistema in sistemas)
                registro["origens"].add(origem)

    if not registros:
        _log("[VALIDAÇÃO MANUAL] Nenhum processo foi encontrado.")
        return {
            "caminho_planilha": "",
            "total_processos": 0,
            "total_estados": 0,
            "total_avisos": len(avisos),
            "avisos": avisos,
        }

    por_estado = defaultdict(list)
    for registro in registros.values():
        por_estado[registro["uf"]].append({
            "Número do processo": registro["processo"],
            "Cliente(s)": "; ".join(sorted(registro["clientes"])),
            "Sistema(s) provável(is)": " / ".join(sorted(registro["sistemas"])),
            "Origem": "; ".join(sorted(registro["origens"])),
            "Sistema confirmado (manual)": "",
            "XPath absoluto (manual)": "",
        })

    agora = datetime.now()
    prefixo = "TESTE - " if modo_teste else ""
    nome_arquivo = (
        f"{prefixo}validacao_manual_{str(modulo or 'RJ').upper()}_"
        f"{agora.strftime('%Y.%m.%d_%H.%M.%S_%f')}.xlsx"
    )
    pasta_saida = obter_pasta_relatorios_execucao(modulo, ambiente_teste=modo_teste)
    caminho_planilha = os.path.join(pasta_saida, nome_arquivo)

    with pd.ExcelWriter(caminho_planilha, engine="openpyxl") as writer:
        for uf in sorted(por_estado):
            nome_aba = "Sem UF" if uf == "N/I" else uf
            linhas = sorted(
                por_estado[uf],
                key=lambda linha: (
                    extrair_apenas_digitos(linha["Número do processo"]),
                    linha["Cliente(s)"],
                ),
            )
            frame = pd.DataFrame(linhas)
            frame.to_excel(writer, sheet_name=nome_aba, index=False)
            planilha = writer.sheets[nome_aba]
            planilha.freeze_panes = "A2"
            planilha.auto_filter.ref = planilha.dimensions
            for coluna in planilha.columns:
                largura = max(
                    len(str(celula.value or ""))
                    for celula in coluna
                )
                planilha.column_dimensions[coluna[0].column_letter].width = min(
                    max(largura + 2, 14),
                    60,
                )

    total_estados = len(por_estado)
    _log(
        f"[VALIDAÇÃO MANUAL] Planilha pronta: {len(registros)} processo(s), "
        f"{total_estados} aba(s) por estado, {len(avisos)} aviso(s)."
    )
    _log(f"[VALIDAÇÃO MANUAL] Arquivo salvo em: {caminho_planilha}")
    return {
        "caminho_planilha": caminho_planilha,
        "total_processos": len(registros),
        "total_estados": total_estados,
        "total_avisos": len(avisos),
        "avisos": avisos,
    }


# =============================================================================
# MOTOR PRINCIPAL (MODO LINHA DE COMANDO)
# =============================================================================
if __name__ == "__main__":
    print("=" * 70)
    print("ESTEIRA COMPLETA DE CONSULTA E PREENCHIMENTO DE RELATORIOS")
    print(f"AMBIENTE_TESTE: {AMBIENTE_TESTE} | MODO_TESTE: {MODO_TESTE} | GRAVACAO: {MODO_GRAVACAO_RECEITAS}")
    print("=" * 70)

    res = _executar_esteira_com_gui(
        modulo="RJ",
        ambiente_teste=AMBIENTE_TESTE,
        apagar_ao_final=MODO_TESTE,
        modo_cloudflare=MODO_CLOUDFLARE,
    )
    print(f"\nConcluído. Total: {res.get('total', 0)} | Sucessos: {len(res.get('sucessos', {}))}")
