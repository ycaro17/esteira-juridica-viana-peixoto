# -*- coding: utf-8 -*-
"""
agro.py
Módulo dedicado da Esteira AGRO (Santander PCJ + PJe + IA Gemini + Preenchimento de Relatório Word    filtro_uf=filtro_uf,
Módulo dedicado da Esteira AGRO (Santander PCJ + PJe + IA Gemini + Preenchimento de Relatório Word).
Recebe por injeção as funções de navegador compartilhadas, mantendo o fluxo AGRO independente.
"""

import copy
import io
import json
import os
import re
import shutil
import sys
import time
import traceback
import unicodedata
import urllib.parse
from datetime import datetime

import docx
from docx.oxml.ns import qn
from docx.table import Table
import pandas as pd

# Dependências compartilhadas são injetadas pelo composition root (viana.py).
# O módulo AGRO não importa o orquestrador RJ/FL diretamente.
_SERVICOS_AGRO = None

# Pasta dedicada para Word gerados em modo TESTE (não salva na rede)
PASTA_WORD_TESTE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "word_teste")
_SERVICOS_AGRO_OBRIGATORIOS = (
    "AMBIENTE_TESTE",
    "MODO_CLOUDFLARE",
    "CAMINHO_PROCESSOS_BASE",
    "MAPA_SISTEMA_POR_UF",
    "MSGS_NAO_ENCONTRADO",
    "SEL_BTN_LIMPAR_PJE",
    "TIMEOUT_RESULTADOS_PJE_SEG",
    "TIMEOUT_RESULTADOS_PJE_2G_SEG",
    "_LoggerCallback",
    "_graus_disponiveis_sistema",
    "_sanitizar_nome_arquivo",
    "_obter_pasta_controle",
    "_obter_parametros_acesso_whom",
    "acessar_portal_whom",
    "fechar_modal_certificado_pje",
    "identificar_uf_por_processo",
    "instalar_aceite_dialogo",
    "localizar_campos_numero_pje",
    "preparar_tela_consulta_pje",
)


def configurar_servicos_agro(servicos) -> None:
    """Configura os serviços compartilhados usados pelo fluxo AGRO."""
    global _SERVICOS_AGRO
    if servicos is None:
        raise ValueError("O AGRO precisa receber os serviços compartilhados de execução.")
    ausentes = [nome for nome in _SERVICOS_AGRO_OBRIGATORIOS if not hasattr(servicos, nome)]
    if ausentes:
        raise TypeError(
            "Provedor de serviços incompatível com o AGRO; faltam: " + ", ".join(ausentes)
        )
    _SERVICOS_AGRO = servicos


def _obter_servicos_agro():
    if _SERVICOS_AGRO is None:
        raise RuntimeError(
            "Serviços do AGRO ainda não configurados. Execute a esteira pela GUI "
            "ou chame configurar_servicos_agro(servicos) antes das rotinas dependentes."
        )
    return _SERVICOS_AGRO


def _normalizar_texto_agro(texto: str) -> str:
    if not texto:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return t.replace("°", "º").replace(" ", "").upper()


def _normalizar_para_comparacao_agro(texto: str) -> str:
    if not texto:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    t = re.sub(r"^[\s_\-]+", "", t)
    return re.sub(r"\s+", " ", t).strip().upper()


def _extrair_apenas_digitos_agro(texto: str) -> str:
    return re.sub(r"\D", "", str(texto)) if texto else ""


def _obter_pasta_diagnostico_agro(sistema: str, uf: str) -> str:
    """
    Retorna pasta de diagnóstico organizada por TRIBUNAL/ESTADO.
    Ex: diagnostico_extracao (TESTE)/PJE/CE/
    """
    servicos = _obter_servicos_agro()
    nome_pasta_base = "diagnostico_extracao (TESTE)" if servicos.AMBIENTE_TESTE else "diagnostico_extracao"
    base = os.path.join(os.path.dirname(os.path.abspath(__file__)), nome_pasta_base)
    sistema_norm = (sistema or "DESCONHECIDO").strip().upper()
    uf_norm = (uf or "NI").strip().upper()
    pasta = os.path.join(base, sistema_norm, uf_norm)
    os.makedirs(pasta, exist_ok=True)
    return pasta


def _salvar_diagnostico_agro(
    sistema: str,
    uf: str,
    grau: str,
    numero_processo: str,
    cliente: str,
    motivo: str,
    page=None,
    fluxo: str = "AGRO",
    detalhes: list = None,
    etapa: str = "navegação",
    estado: str = "seletor não localizado",
    bolinha_whom: str = "Normal / Não aplicável",
) -> dict:
    """
    Salva diagnóstico (TXT + PNG) na pasta TRIBUNAL/ESTADO/.
    Retorna dict com caminhos dos arquivos.
    """
    pasta_diag = _obter_pasta_diagnostico_agro(sistema, uf)

    servicos = _obter_servicos_agro()
    prefixo_teste = "TESTE - " if servicos.AMBIENTE_TESTE else ""
    agora = datetime.now()
    digitos_processo = _extrair_apenas_digitos_agro(numero_processo) or "sem_processo"
    fluxo_atual = str(fluxo or "AGRO").strip().upper()
    sistema_norm = (sistema or "DESCONHECIDO").strip().upper()
    uf_norm = (uf or "NI").strip().upper()

    nome_base = servicos._sanitizar_nome_arquivo(
        f"{prefixo_teste}falha_{estado.upper()}_{sistema_norm}_{grau}G_"
        f"{digitos_processo}_{agora.strftime('%Y.%m.%d_%H.%M.%S.%f')}"
    )
    caminho_txt = os.path.join(pasta_diag, f"{nome_base}.txt")
    caminho_png = os.path.join(pasta_diag, f"{nome_base}.png")

    conteudo = (
        f"Fluxo: {fluxo_atual}\n"
        f"Sistema: {sistema_norm}\n"
        f"Estado/UF: {uf_norm}\n"
        f"Grau: {grau}º\n"
        f"Número do processo: {numero_processo}\n"
        f"Cliente: {cliente}\n"
        f"Data: {agora.strftime('%d/%m/%Y')}\n"
        f"Horário: {agora.strftime('%H:%M:%S')}\n"
        f"Etapa: {etapa}\n"
        f"Estado: {estado}\n"
        f"Bolinha Whom: {bolinha_whom}\n"
        f"Motivo: {motivo}\n"
    )
    if detalhes:
        conteudo += "\nEtapas registradas:\n" + "\n".join(str(item) for item in detalhes) + "\n"

    with open(caminho_txt, "w", encoding="utf-8") as arquivo:
        arquivo.write(conteudo)

    caminho_png_salvo = None
    if page is not None:
        try:
            if not page.is_closed():
                try:
                    import automacao as _automacao_tela

                    _automacao_tela._ajustar_tela_antes_do_print(page)
                except Exception:
                    pass
                page.screenshot(path=caminho_png, timeout=5000)
                caminho_png_salvo = caminho_png
                print(f"  [DIAGNOSTICO AGRO] Falha e Print salvos em: {sistema_norm}/{uf_norm}/{nome_base}.txt / .png")
        except Exception as e_shot:
            print(f"  [AVISO AGRO] Falha ao capturar print ({e_shot}).")

    if caminho_png_salvo is None:
        print(f"  [DIAGNOSTICO AGRO] Falha ({estado.upper()}) registrada em: {sistema_norm}/{uf_norm}/{nome_base}.txt")

    return {"txt": caminho_txt, "png": caminho_png_salvo}


try:
    import integracao_google as ia_google
except Exception:
    ia_google = None

for _mod_esaj in ("esaj_4", "esaj_3", "esaj"):
    try:
        consultar_processo_esaj_agro = getattr(__import__(_mod_esaj), "consultar_processo_esaj_agro")
        break
    except Exception:
        consultar_processo_esaj_agro = None

for _mod_projudi in ("projudi_4", "projudi_3", "projudi"):
    try:
        consultar_processo_projudi_agro = getattr(__import__(_mod_projudi), "consultar_processo_projudi_agro")
        break
    except Exception:
        consultar_processo_projudi_agro = None

for _mod_eproc in ("eproc_4", "eproc_3", "eproc"):
    try:
        consultar_processo_eproc_agro = getattr(__import__(_mod_eproc), "consultar_processo_eproc_agro")
        break
    except Exception:
        consultar_processo_eproc_agro = None

try:
    import pypdf
except ImportError:
    pypdf = None

# =============================================================================
# CONFIGURAÇÕES E XPATHS DO PORTAL PARCEIRO SANTANDER / PCJ / PJE (AGRO)
# =============================================================================
URL_PARCEIRO_SANTANDER = "https://www.parceirosantander.com.br/spa-base/landing-page"
CPF_ACESSO_SANTANDER = "05252169365"
SENHA_ACESSO_SANTANDER = "5Patoin@"

XPATHS_SANTANDER = {
    "btn_acessar_portal": "/html/body/fve-root/fve-landing/section/header/div[2]/button",
    "input_cpf": "/html/body/main/div/div[3]/div/form/login-form//div[1]/div/input",
    "label_senha": "/html/body/main/div/div[3]/div/form/login-form//div[2]/div/label",
    "btn_entrar": "/html/body/main/div/div[3]/div/form/button",
    "radio_email_2fa": "/html/body/main/form/div/div[2]/div[2]/label",
    "btn_enviar_2fa": "/html/body/main/form/div/div[4]/button[2]",
    "btn_acessar_pcj": (
        "/html/body/fve-root/fve-logged-area/main/fve-mfe-home-element/div/fve-services/main/"
        "fve-mfe-external-services-carrousel-element/fve-carrousel/div/div/"
        "dss-product-card[2]/div/div/dss-product-card-content/div/button"
    ),
    "menu_cobranca_judicial": "/html/body/form/div[3]/div[1]/div/div[2]/span/ul/li[3]/a",
    "submenu_clientes": "/html/body/form/div[3]/div[1]/div/div[2]/span/ul/li[3]/ul/li[1]/a",
    "input_filtro_cpf": (
        "/html/body/form/div[3]/div[3]/div[3]/div[1]/div[3]/div[1]/div/div/div[2]/div/div[2]/"
        "span/div/div/div/div[4]/div/div/div[1]/div[2]/span/input"
    ),
    "input_filtro_cnpj": (
        "/html/body/form/div[3]/div[3]/div[3]/div[1]/div[3]/div[1]/div/div/div[2]/div/div[2]/"
        "span/div/div/div/div[4]/div/div/div[2]/div[1]/span/input"
    ),
    "btn_pesquisar_cliente": (
        "/html/body/form/div[3]/div[3]/div[3]/div[1]/div[3]/div[1]/div/div/div[2]/div/div[2]/"
        "span/div/div/div/div[3]/a[2]"
    ),
    "linha_cliente_1": (
        "/html/body/form/div[3]/div[3]/div[3]/div[1]/div[3]/div[1]/div/div/div[2]/div/div[2]/"
        "div[3]/table/tbody/tr[1]/td[2]"
    ),
    "aba_operacoes": "/html/body/form/div[3]/div[3]/div[3]/div[1]/div[3]/div[2]/div/div/div[1]/div[1]/span",
    "tbody_operacoes": (
        "/html/body/form/div[3]/div[3]/div[3]/div[1]/div[3]/div[2]/div/div/div[2]/div/div[2]/div[4]/table/tbody"
    ),
    "aba_dossies": "/html/body/form/div[3]/div[3]/div[3]/div[1]/div[3]/div[3]/div/div/div[1]/div[1]/span",
    "tbody_dossies": (
        "/html/body/form/div[3]/div[3]/div[3]/div[1]/div[3]/div[3]/div/div/div[2]/div/div[2]/div[4]/table/tbody"
    ),
}

XPATHS_PJE_AGRO = {
    "toggle_dados_processo": "/html/body/div[1]/div[1]/div/form/ul/li/a[1]",
    "valor_causa_11": "/html/body/div[1]/div[1]/div/form/ul/li/ul/li/div[2]/dl/dd[6]",
    "tbody_polo_passivo_10": "/html/body/div[1]/div[1]/div/form/ul/li/ul/li/div[4]/table/tbody",
    "peticao_inicial_exemplo": (
        "/html/body/div[1]/div[2]/div[2]/table/tbody/tr[2]/td/table/tbody/tr/td/"
        "form[1]/div[2]/div[1]/div[52]/div[2]/div[1]/a/span"
    ),
    "status_ultima_atividade_12": (
        "/html/body/div[1]/div[2]/div[2]/table/tbody/tr[2]/td/table/tbody/tr/td/"
        "form[1]/div[2]/div[1]/div[3]/div[2]/div[1]/span"
    ),
}


# =============================================================================
# PERSISTÊNCIA DE CONFIGURAÇÕES DO AGRO (PLANILHA CLUSTER E MODELO WORD)
# =============================================================================
def _obter_caminho_config_agro() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "agro_config.json")


def carregar_config_agro() -> dict:
    """Carrega os últimos caminhos salvos de Cluster, Modelo Word e Filtro de Vencimento."""
    arq = _obter_caminho_config_agro()
    padrao = {
        "caminho_cluster": "",
        "caminho_modelo_docx": "",
        "filtro_vencimento": "PROXIMO",
    }
    if not os.path.exists(arq):
        return padrao
    try:
        with open(arq, "r", encoding="utf-8") as f:
            dados = json.load(f)
        if isinstance(dados, dict):
            padrao.update({k: v for k, v in dados.items() if v is not None})
    except Exception:
        pass
    return padrao


def salvar_config_agro(
    caminho_cluster: str = None,
    caminho_modelo_docx: str = None,
    filtro_vencimento: str = None,
) -> dict:
    """Salva de forma persistente os caminhos do Cluster, do Modelo Word e o filtro selecionado."""
    cfg = carregar_config_agro()
    alterou = False

    if caminho_cluster and str(caminho_cluster).strip():
        cfg["caminho_cluster"] = str(caminho_cluster).strip()
        alterou = True
    if caminho_modelo_docx and str(caminho_modelo_docx).strip():
        cfg["caminho_modelo_docx"] = str(caminho_modelo_docx).strip()
        alterou = True
    if filtro_vencimento and str(filtro_vencimento).strip():
        cfg["filtro_vencimento"] = str(filtro_vencimento).strip()
        alterou = True

    if alterou:
        try:
            with open(_obter_caminho_config_agro(), "w", encoding="utf-8") as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
        except Exception as e_cfg:
            print(f"  [AVISO CONFIG AGRO] Não foi possível salvar agro_config.json: {e_cfg}")
    return cfg


# =============================================================================
# CHECKPOINT E MANIFESTO DE GERADOS (EXCLUSIVOS DO AGRO)
# =============================================================================
def _obter_caminho_checkpoint_agro(data_hoje: str) -> str:
    prefixo = "TESTE - " if _obter_servicos_agro().AMBIENTE_TESTE else ""
    return os.path.join(
        _obter_servicos_agro()._obter_pasta_controle(),
        f"{prefixo}agro_checkpoint_{data_hoje.replace('/', '-')}.txt",
    )


def _obter_caminho_manifesto_agro(data_hoje: str) -> str:
    prefixo = "TESTE - " if _obter_servicos_agro().AMBIENTE_TESTE else ""
    return os.path.join(
        _obter_servicos_agro()._obter_pasta_controle(),
        f"{prefixo}agro_gerados_{data_hoje.replace('/', '-')}.txt",
    )


def _chave_cliente_agro(cliente: dict) -> str:
    dig = str(cliente.get("digitos") or "").strip()
    nome = _normalizar_texto_agro(cliente.get("nome") or "")
    return f"{dig}|{nome}"


def carregar_checkpoint_agro(data_hoje: str) -> set:
    arq = _obter_caminho_checkpoint_agro(data_hoje)
    if not os.path.exists(arq):
        return set()
    with open(arq, "r", encoding="utf-8") as f:
        return set(linha.strip() for linha in f if linha.strip())


def _chave_pendente_cliente_agro(chave_cliente: str) -> str:
    return f"PENDENTE|{chave_cliente}"


def _remover_chave_checkpoint_agro(chave: str, data_hoje: str) -> None:
    arq = _obter_caminho_checkpoint_agro(data_hoje)
    if not os.path.exists(arq):
        return
    with open(arq, "r", encoding="utf-8") as f:
        linhas = [linha for linha in f if linha.strip() != chave]
    with open(arq, "w", encoding="utf-8") as f:
        f.writelines(linhas)


def salvar_checkpoint_agro(chave_cliente: str, data_hoje: str) -> None:
    arq = _obter_caminho_checkpoint_agro(data_hoje)
    existentes = carregar_checkpoint_agro(data_hoje)
    chave_pendente = _chave_pendente_cliente_agro(chave_cliente)
    if chave_pendente in existentes:
        _remover_chave_checkpoint_agro(chave_pendente, data_hoje)
    if chave_cliente not in existentes:
        with open(arq, "a", encoding="utf-8") as f:
            f.write(f"{chave_cliente}\n")


def salvar_checkpoint_pendente_agro(chave_cliente: str, data_hoje: str) -> None:
    arq = _obter_caminho_checkpoint_agro(data_hoje)
    existentes = carregar_checkpoint_agro(data_hoje)
    chave_pendente = _chave_pendente_cliente_agro(chave_cliente)
    if chave_cliente in existentes:
        _remover_chave_checkpoint_agro(chave_cliente, data_hoje)
    if chave_pendente not in existentes:
        with open(arq, "a", encoding="utf-8") as f:
            f.write(f"{chave_pendente}\n")


def registrar_documento_gerado_agro(caminho_docx: str, data_hoje: str) -> None:
    arq = _obter_caminho_manifesto_agro(data_hoje)
    with open(arq, "a", encoding="utf-8") as f:
        f.write(f"{caminho_docx}\n")


def apagar_documentos_gerados_hoje_agro(data_hoje: str, filtro_uf: str = "TODOS") -> None:
    filtro_uf = filtro_uf.strip().upper()
    arq_man = _obter_caminho_manifesto_agro(data_hoje)
    arq_chk = _obter_caminho_checkpoint_agro(data_hoje)
    removidos = 0
    if filtro_uf == "TODOS":
        if os.path.exists(arq_man):
            with open(arq_man, "r", encoding="utf-8") as f:
                caminhos = [l.strip() for l in f if l.strip()]
            for cam in set(caminhos):
                try:
                    if os.path.exists(cam):
                        os.remove(cam)
                        print(f"  [LIMPO AGRO] Documento anterior removido: {os.path.basename(cam)}")
                        removidos += 1
                except OSError as e_rm:
                    print(f"  [ALERTA AGRO] Falha ao remover {os.path.basename(cam)}: {e_rm}")
            try:
                os.remove(arq_man)
            except OSError as e_rm:
                print(f"  [ALERTA AGRO] Falha ao remover manifesto: {e_rm}")

        if os.path.exists(arq_chk):
            try:
                os.remove(arq_chk)
            except OSError as e_rm:
                print(f"  [ALERTA AGRO] Falha ao remover checkpoint: {e_rm}")
        print(f"[LIMPEZA AGRO] {removidos} documento(s) removidos. Checkpoint AGRO zerado.")
        return

    sufixo_nome = f" - UF {filtro_uf}.DOCX"
    if os.path.exists(arq_man):
        with open(arq_man, "r", encoding="utf-8") as f:
            linhas_man = f.readlines()
        linhas_restantes = []
        for linha in linhas_man:
            caminho = linha.strip()
            if not caminho or not os.path.basename(caminho).upper().endswith(sufixo_nome):
                linhas_restantes.append(linha)
                continue
            try:
                if os.path.exists(caminho):
                    os.remove(caminho)
                    print(f"  [LIMPO AGRO] Documento {filtro_uf} removido: {os.path.basename(caminho)}")
                    removidos += 1
            except OSError as e_rm:
                print(f"  [ALERTA AGRO] Falha ao remover {os.path.basename(caminho)}: {e_rm}")
                linhas_restantes.append(linha)
        if linhas_restantes:
            with open(arq_man, "w", encoding="utf-8") as f:
                f.writelines(linhas_restantes)
        else:
            os.remove(arq_man)

    if os.path.exists(arq_chk):
        with open(arq_chk, "r", encoding="utf-8") as f:
            linhas_chk = f.readlines()
        marcador_uf = f"|UF:{filtro_uf}"
        linhas_restantes = [linha for linha in linhas_chk if not linha.strip().endswith(marcador_uf)]
        if linhas_restantes:
            with open(arq_chk, "w", encoding="utf-8") as f:
                f.writelines(linhas_restantes)
        else:
            os.remove(arq_chk)

    print(f"[LIMPEZA AGRO {filtro_uf}] {removidos} documento(s) removidos. Checkpoint da UF limpo.")


# =============================================================================
# LEITURA E FILTRAGEM DA PLANILHA CLUSTER (PRÓXIMOS VENCIMENTOS + AGRO SEM RJ)
# =============================================================================
def _parse_data_prazo(valor) -> datetime | None:
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return None
    if isinstance(valor, datetime):
        return valor.replace(hour=0, minute=0, second=0, microsecond=0)
    if isinstance(valor, pd.Timestamp):
        return valor.to_pydatetime().replace(hour=0, minute=0, second=0, microsecond=0)

    txt = str(valor).strip()
    if not txt or txt.lower() == "nan":
        return None

    m = re.search(r"\b(\d{2})/(\d{2})/(\d{4})\b", txt)
    if m:
        try:
            return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None

    m_iso = re.search(r"\b(\d{4})-(\d{2})-(\d{2})\b", txt)
    if m_iso:
        try:
            return datetime(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))
        except ValueError:
            return None

    try:
        dt = pd.to_datetime(txt, dayfirst=True, errors="coerce")
        if pd.notna(dt):
            return dt.to_pydatetime().replace(hour=0, minute=0, second=0, microsecond=0)
    except Exception:
        pass
    return None


def _eh_segmento_agro_sem_rj(segmento: str) -> bool:
    if not segmento:
        return False
    seg_norm = _normalizar_texto_agro(segmento).upper()
    if "AGRO" not in seg_norm:
        return False
    if "RECUP" in seg_norm or "JUDIC" in seg_norm or re.search(r"\bRJ\b", seg_norm):
        return False
    return True


def listar_vencimentos_cluster(caminho_cluster: str) -> list:
    """Retorna lista ordenada de datas 'dd/mm/yyyy' presentes na coluna Prazo (linhas AGRO sem RJ)."""
    if not caminho_cluster or not os.path.exists(caminho_cluster):
        return []
    salvar_config_agro(caminho_cluster=caminho_cluster)
    df = pd.read_excel(caminho_cluster, dtype=str)
    col_seg = next((c for c in df.columns if "SEGMENTO" in _normalizar_texto_agro(c)), None)
    col_prazo = next((c for c in df.columns if "PRAZO" in _normalizar_texto_agro(c)), None)
    if not col_prazo:
        return []

    datas = set()
    for _, row in df.iterrows():
        if col_seg and not _eh_segmento_agro_sem_rj(row.get(col_seg, "")):
            continue
        dt = _parse_data_prazo(row.get(col_prazo))
        if dt:
            datas.add(dt)

    return [d.strftime("%d/%m/%Y") for d in sorted(datas)]


def carregar_clientes_cluster_agro(caminho_cluster: str, filtro_vencimento: str = "PROXIMO") -> tuple:
    """
    Filtra o Cluster Excel:
    - Coluna Segmento: apenas AGRO sem Recuperação Judicial.
    - Coluna Prazo: próximos vencimentos ('PROXIMO' = próxima data >= hoje; 'TODOS_PROXIMOS' = todas >= hoje;
      ou data específica 'dd/mm/yyyy').
    Retorna (lista_clientes, datas_utilizadas_str).
    """
    if not caminho_cluster or not os.path.exists(caminho_cluster):
        raise FileNotFoundError(f"Planilha Cluster não encontrada: {caminho_cluster}")

    salvar_config_agro(caminho_cluster=caminho_cluster, filtro_vencimento=filtro_vencimento)

    df = pd.read_excel(caminho_cluster, dtype=str)
    col_doc = next((c for c in df.columns if "CPF" in _normalizar_texto_agro(c) or "CNPJ" in _normalizar_texto_agro(c)), None)
    col_nome = next((c for c in df.columns if "CLIENTE" in _normalizar_texto_agro(c) or "NOME" in _normalizar_texto_agro(c)), None)
    col_seg = next((c for c in df.columns if "SEGMENTO" in _normalizar_texto_agro(c)), None)
    col_prazo = next((c for c in df.columns if "PRAZO" in _normalizar_texto_agro(c)), None)

    if not col_doc or not col_nome or not col_seg or not col_prazo:
        raise ValueError(
            f"Colunas obrigatórias não localizadas no Cluster. Encontradas: {list(df.columns)}"
        )

    registros_agro = []
    for _, row in df.iterrows():
        seg = str(row.get(col_seg) or "").strip()
        if not _eh_segmento_agro_sem_rj(seg):
            continue
        dt_prazo = _parse_data_prazo(row.get(col_prazo))
        if not dt_prazo:
            continue
        doc = str(row.get(col_doc) or "").strip()
        nome = str(row.get(col_nome) or "").strip()
        if not doc or doc.lower() == "nan" or not nome or nome.lower() == "nan":
            continue
        registros_agro.append({
            "cpf_cnpj": doc,
            "digitos": _extrair_apenas_digitos_agro(doc),
            "nome": nome,
            "segmento": seg,
            "prazo_dt": dt_prazo,
            "prazo_str": dt_prazo.strftime("%d/%m/%Y"),
        })

    if not registros_agro:
        return [], "Nenhuma data encontrada"

    hoje = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    datas_unicas = sorted({r["prazo_dt"] for r in registros_agro})
    datas_futuras = [d for d in datas_unicas if d >= hoje]

    modo_venc = str(filtro_vencimento or "PROXIMO").strip().upper()
    datas_alvo = set()

    if re.match(r"^\d{2}/\d{2}/\d{4}$", modo_venc):
        dt_esp = _parse_data_prazo(modo_venc)
        if dt_esp:
            datas_alvo.add(dt_esp)
    elif "TODOS" in modo_venc:
        datas_alvo = set(datas_futuras or datas_unicas)
    else:
        if datas_futuras:
            datas_alvo.add(datas_futuras[0])
        else:
            datas_alvo.add(datas_unicas[-1])

    filtrados = []
    vistos_doc = set()
    for r in registros_agro:
        if r["prazo_dt"] not in datas_alvo:
            continue
        chave_doc = r["digitos"] or r["nome"].upper()
        if chave_doc in vistos_doc:
            continue
        vistos_doc.add(chave_doc)
        filtrados.append(r)

    datas_txt = ", ".join(d.strftime("%d/%m/%Y") for d in sorted(datas_alvo))
    return filtrados, datas_txt


# =============================================================================
# AUTOMAÇÃO PORTAL PARCEIRO SANTANDER + PCJ
# =============================================================================
def _listar_todas_paginas_abertas(context) -> list:
    """Retorna todas as abas abertas e válidas em todos os contextos do navegador."""
    paginas = []
    vistos = set()
    try:
        contextos = list(context.browser.contexts) if context and context.browser else [context]
    except Exception:
        contextos = [context] if context else []

    for ctx in contextos:
        if ctx is None:
            continue
        try:
            for pg in list(ctx.pages):
                if id(pg) in vistos:
                    continue
                vistos.add(id(pg))
                try:
                    if not pg.is_closed():
                        paginas.append(pg)
                except Exception:
                    continue
        except Exception:
            continue
    return paginas


def _eh_aba_pcj_benner(pg) -> bool:
    """Identifica se a aba é o sistema PCJ (Benner Jurídico / tela 'Início' com menu Cobrança Judicial)."""
    try:
        if pg is None or pg.is_closed():
            return False
        u = (pg.url or "").lower()
        if "parceirosantander.com.br/spa-base" in u:
            return False
        if u.startswith("edge://") or u.startswith("chrome://") or u == "about:blank":
            return False
        if any(k in u for k in ("pcj", "cobranca", "portalcobranca", "benner", "juridico", ".aspx")):
            return True
        titulo = (pg.title() or "").strip().lower()
        if titulo in ("início", "inicio") or "cobrança" in titulo or "cobranca" in titulo or "pcj" in titulo:
            return True
        if pg.locator("a:has-text('Cobrança Judicial')").count() > 0:
            return True
    except Exception:
        pass
    return False


def _obter_aba_ativa_santander(context):
    """Retorna a aba aberta mais relevante do Parceiro Santander / PCJ."""
    paginas = _listar_todas_paginas_abertas(context)
    for pg in paginas:
        if _eh_aba_pcj_benner(pg):
            return pg

    candidata_geral = None
    for pg in paginas:
        try:
            u = (pg.url or "").lower()
            if "logged-area" in u:
                candidata_geral = pg
            elif ("parceirosantander" in u or "santander" in u) and candidata_geral is None:
                candidata_geral = pg
        except Exception:
            continue
    if candidata_geral is not None:
        return candidata_geral
    return paginas[-1] if paginas else None


def _focar_aba_segura(context, page=None):
    """Traz a aba para frente com segurança; se a aba tiver sido fechada em um redirect, recupera outra aba ativa."""
    candidatos = []
    if page is not None:
        candidatos.append(page)
    ativa = _obter_aba_ativa_santander(context)
    if ativa is not None and ativa not in candidatos:
        candidatos.append(ativa)
    for pg in _listar_todas_paginas_abertas(context):
        if pg not in candidatos:
            candidatos.append(pg)

    for cand in candidatos:
        try:
            if not cand.is_closed():
                cand.bring_to_front()
                return cand
        except Exception:
            continue

    nova = context.new_page()
    nova.bring_to_front()
    return nova


def _na_tela_busca_clientes_pcj(page_pcj) -> bool:
    """
    True somente se o filtro de CPF/CNPJ da busca de CLIENTES estiver visível E editável.
    """
    if page_pcj is None or page_pcj.is_closed():
        return False
    seletores = [
        f"xpath={XPATHS_SANTANDER['input_filtro_cpf']}",
        f"xpath={XPATHS_SANTANDER['input_filtro_cnpj']}",
        "input[id*='CPF']:not([readonly])",
        "input[id*='CNPJ']:not([readonly])",
    ]
    for frame in [page_pcj.main_frame] + [f for f in page_pcj.frames if f != page_pcj.main_frame]:
        for sel in seletores:
            try:
                loc = frame.locator(sel).locator("visible=true").first
                if loc.count() > 0 and loc.is_editable():
                    return True
            except Exception:
                continue
    return False


def _garantir_tela_busca_clientes_pcj(context, page_pcj, aguardar_retomada_cb=None, retomar_event=None, stop_event=None):
    """
    Garante que page_pcj está na tela de busca de Clientes antes de cada
    cliente (o AGRO PCJ depende de UMA aba reusada; sem essa garantia, o
    cliente seguinte herdava a ficha/busca do anterior e só o primeiro era
    pesquisado de fato). Recarrega e, em último caso, recria a aba do PCJ.
    """
    try:
        if page_pcj is None or page_pcj.is_closed():
            raise RuntimeError("aba PCJ fechada")
    except Exception:
        return autenticar_e_acessar_pcj(
            context,
            aguardar_retomada_cb=aguardar_retomada_cb,
            retomar_event=retomar_event,
            stop_event=stop_event,
        )

    if _na_tela_busca_clientes_pcj(page_pcj):
        return page_pcj

    _fechar_abas_whom_e_voltar_uma_tela_pcj(context, page_pcj)
    if _na_tela_busca_clientes_pcj(page_pcj):
        return page_pcj

    print("  [PCJ RESET] Tela de Clientes não confirmada; recarregando a página e navegando novamente...")
    try:
        page_pcj.reload(wait_until="domcontentloaded", timeout=15000)
        time.sleep(0.6)
    except Exception:
        pass
    if navegar_para_clientes_pcj(page_pcj):
        return page_pcj

    print("  [PCJ RESET] Ainda fora da tela de Clientes; recriando a aba do PCJ...")
    try:
        nova_pcj = autenticar_e_acessar_pcj(
            context,
            aguardar_retomada_cb=aguardar_retomada_cb,
            retomar_event=retomar_event,
            stop_event=stop_event,
        )
        return nova_pcj or page_pcj
    except Exception:
        return page_pcj


def _fechar_abas_whom_e_voltar_uma_tela_pcj(context, page_pcj):
    """
    Fecha abas abertas do Whom / PJe / tribunais que não sejam do PCJ ou Santander Home,
    foca na aba do PCJ e retorna com segurança para a tela de busca de Clientes.
    """
    for pg in _listar_todas_paginas_abertas(context):
        if pg == page_pcj:
            continue
        try:
            u = (pg.url or "").lower()
            if "parceirosantander.com.br" in u or _eh_aba_pcj_benner(pg):
                continue
            if not pg.is_closed():
                print(f"  [NAVEGAÇÃO] Fechando aba externa/Whom: {pg.url}")
                pg.close()
        except Exception:
            pass

    if page_pcj is None or page_pcj.is_closed():
        return

    try:
        page_pcj.bring_to_front()
        time.sleep(0.35)
    except Exception:
        return

    try:
        if _na_tela_busca_clientes_pcj(page_pcj):
            return

        print("  [NAVEGAÇÃO] Retornando à busca pelo menu Cobrança Judicial -> Clientes...")
        if navegar_para_clientes_pcj(page_pcj):
            fim_volta = time.time() + 6.0
            while time.time() < fim_volta:
                if _na_tela_busca_clientes_pcj(page_pcj):
                    return
                time.sleep(0.3)

        # Tenta botão 'Voltar' / 'Cancelar' / breadcrumb 'Clientes' próprio do sistema Benner PCJ antes de usar histórico do navegador
        btn_voltar_benner = page_pcj.locator(
            "a:has-text('Voltar'), button:has-text('Voltar'), a.breadcrumb-item:has-text('Clientes'), "
            "ul.breadcrumb a:has-text('Clientes'), a[id*='Voltar'], a[id*='Cancelar']"
        ).locator("visible=true").first
        if btn_voltar_benner.count() > 0:
            print("  [NAVEGAÇÃO] Clicando em 'Voltar/Clientes' interno do PCJ...")
            btn_voltar_benner.click(force=True)
            time.sleep(1.0)
            if _na_tela_busca_clientes_pcj(page_pcj):
                return

        # Último recurso: volta 1 página no histórico com proteção total contra erro de postback ASP.NET
        try:
            page_pcj.go_back(wait_until="domcontentloaded", timeout=5000)
            time.sleep(0.8)
        except Exception:
            pass
    except Exception as e_nav:
        print(f"  [AVISO NAVEGAÇÃO] Falha não-crítica ao retornar tela do PCJ: {e_nav}")


def _clicar_xpath_ou_fallback(page, xpath: str, fallbacks: list, timeout_ms: int = 8000, fazer_hover: bool = False) -> bool:
    seletores = []
    if xpath and "//" not in xpath[1:]:
        seletores.append(xpath if xpath.startswith("xpath=") else f"xpath={xpath}")
    seletores.extend(fallbacks or [])

    fim = time.time() + (timeout_ms / 1000.0)
    while time.time() < fim:
        try:
            if page is None or page.is_closed():
                return False
            frames = [page.main_frame] + [f for f in page.frames if f != page.main_frame]
        except Exception:
            return False

        for frame in frames:
            for sel in seletores:
                try:
                    loc = frame.locator(sel).locator("visible=true").first
                    if loc.count() > 0:
                        loc.scroll_into_view_if_needed()
                        if fazer_hover:
                            try:
                                loc.hover(force=True)
                                time.sleep(0.25)
                            except Exception:
                                pass
                        loc.click(force=True)
                        return True
                except Exception:
                    continue
        time.sleep(0.25)
    return False


def _preencher_xpath_ou_fallback(page, xpath: str, fallbacks: list, valor: str, timeout_ms: int = 8000) -> bool:
    seletores = []
    if xpath and "//" not in xpath[1:]:
        seletores.append(xpath if xpath.startswith("xpath=") else f"xpath={xpath}")
    seletores.extend(fallbacks or [])

    fim = time.time() + (timeout_ms / 1000.0)
    while time.time() < fim:
        try:
            if page is None or page.is_closed():
                return False
            frames = [page.main_frame] + [f for f in page.frames if f != page.main_frame]
        except Exception:
            return False

        for frame in frames:
            for sel in seletores:
                try:
                    loc = frame.locator(sel).locator("visible=true").first
                    if loc.count() > 0:
                        loc.click(force=True)
                        loc.fill("")
                        loc.press_sequentially(str(valor), delay=18)
                        return True
                except Exception:
                    continue
        time.sleep(0.25)
    return False


def _pagina_tem_login_santander(pg) -> bool:
    """Verifica se a aba (ou algum frame dela) contém a tela de login do Parceiro Santander."""
    try:
        if pg.is_closed():
            return False
        for frame in [pg.main_frame] + [f for f in pg.frames if f != pg.main_frame]:
            try:
                if frame.locator("login-form").count() > 0:
                    return True
                if frame.locator("input[type='password']").count() > 0 and (
                    "santander" in (pg.url or "").lower() or frame.locator("button:has-text('Entrar')").count() > 0
                ):
                    return True
            except Exception:
                continue
    except Exception:
        pass
    return False


def _localizar_visivel_em_todas_abas(context, seletores_css: list, timeout_ms: int = 10000):
    """Procura o primeiro elemento visível em qualquer aba aberta e em qualquer frame (atravessando Shadow DOM)."""
    fim = time.time() + (timeout_ms / 1000.0)
    while time.time() < fim:
        for pg in _listar_todas_paginas_abertas(context):
            try:
                frames = [pg.main_frame] + [f for f in pg.frames if f != pg.main_frame]
                for frame in frames:
                    for sel in seletores_css:
                        try:
                            loc = frame.locator(sel).locator("visible=true").first
                            if loc.count() > 0:
                                return loc, pg
                        except Exception:
                            continue
            except Exception:
                continue
        time.sleep(0.25)
    return None, None


def _clicar_acessar_pcj_e_abrir_aba(context, page):
    """
    Clica no botão 'Acessar' do card PCJ na home do Parceiro Santander,
    captura a nova aba aberta ('Início' / PCJ) e nunca volta para a aba Home.
    """
    for pg in _listar_todas_paginas_abertas(context):
        if _eh_aba_pcj_benner(pg):
            return _focar_aba_segura(context, pg)

    page = _focar_aba_segura(context, page)
    print("  [SANTANDER] Aguardando carregamento dos cards de serviços (PCJ)...")

    fim_espera = time.time() + 18.0
    while time.time() < fim_espera:
        try:
            tem_card = page.evaluate(r"""() => {
                function temPcj(root) {
                    if (!root) return false;
                    const cards = root.querySelectorAll('dss-product-card');
                    if (cards.length >= 2) return true;
                    const txt = (root.body ? root.body.innerText : root.textContent) || '';
                    if (txt.includes('PCJ') && txt.includes('Acessar')) return true;
                    for (const el of root.querySelectorAll('*')) {
                        if (el.shadowRoot && temPcj(el.shadowRoot)) return true;
                    }
                    return false;
                }
                return temPcj(document);
            }""")
            if tem_card:
                break
        except Exception:
            pass
        time.sleep(0.4)

    abas_antes = _listar_todas_paginas_abertas(context)
    qtd_antes = len(abas_antes)

    clicou = _clicar_xpath_ou_fallback(
        page,
        XPATHS_SANTANDER["btn_acessar_pcj"],
        [
            "dss-product-card:nth-of-type(2) button",
            "dss-product-card:nth-of-type(2) a",
            "dss-product-card:has-text('PCJ') button",
            "dss-product-card:has-text('PCJ') a",
            "dss-product-card:has-text('PCJ') >> text=Acessar",
        ],
        timeout_ms=5000,
    )

    if not clicou:
        try:
            clicou = bool(page.evaluate(r"""() => {
                function coletarCards(root, lista) {
                    if (!root) return;
                    for (const c of root.querySelectorAll('dss-product-card')) {
                        lista.push(c);
                    }
                    for (const el of root.querySelectorAll('*')) {
                        if (el.shadowRoot) coletarCards(el.shadowRoot, lista);
                    }
                }
                function encontrarBotaoAcessar(root) {
                    if (!root) return null;
                    const candidatos = root.querySelectorAll('button, a, [role="button"]');
                    for (const b of candidatos) {
                        const txt = (b.innerText || b.textContent || '').trim().toLowerCase();
                        if (txt.includes('acessar')) return b;
                    }
                    if (candidatos.length > 0) return candidatos[0];
                    for (const el of root.querySelectorAll('*')) {
                        if (el.shadowRoot) {
                            const achado = encontrarBotaoAcessar(el.shadowRoot);
                            if (achado) return achado;
                        }
                    }
                    return null;
                }

                const cards = [];
                coletarCards(document, cards);
                let alvoCard = cards.find(c => (c.innerText || c.textContent || '').toUpperCase().includes('PCJ'));
                if (!alvoCard && cards.length >= 2) alvoCard = cards[1];
                if (!alvoCard) return false;

                alvoCard.scrollIntoView({block: 'center'});
                const btn = encontrarBotaoAcessar(alvoCard.shadowRoot || alvoCard) || encontrarBotaoAcessar(alvoCard);
                if (btn) {
                    btn.click();
                    return true;
                }
                return false;
            }"""))
        except Exception:
            clicou = False

    if not clicou:
        # Fallback genérico independente do nome da tag do card (Shadow DOM / divs / iframes)
        for escopo in [page] + list(page.frames):
            try:
                if escopo.is_closed():
                    continue
                clicou = bool(escopo.evaluate(r"""() => {
                    function coletarElementos(root, lista) {
                        if (!root) return;
                        for (const el of root.querySelectorAll('*')) {
                            lista.push(el);
                            if (el.shadowRoot) coletarElementos(el.shadowRoot, lista);
                        }
                    }
                    const todos = [];
                    coletarElementos(document, todos);
                    const visiveis = todos.filter(el => {
                        const r = el.getBoundingClientRect();
                        return r.width > 0 && r.height > 0;
                    });
                    const tituloPcj = visiveis.find(el => {
                        const t = (el.innerText || el.textContent || '').trim();
                        return t === 'PCJ' && el.children.length <= 1;
                    });
                    if (!tituloPcj) return false;
                    const rPcj = tituloPcj.getBoundingClientRect();
                    const acessares = visiveis.filter(el => {
                        const t = (el.innerText || el.textContent || '').trim().toLowerCase();
                        return t === 'acessar' && (el.tagName === 'A' || el.tagName === 'BUTTON' || el.getAttribute('role') === 'button' || el.children.length === 0);
                    });
                    if (!acessares.length) return false;
                    // Escolhe o 'Acessar' logo abaixo do título PCJ (mesma coluna horizontal)
                    let melhor = null;
                    let melhorDist = Infinity;
                    for (const ac of acessares) {
                        const rAc = ac.getBoundingClientRect();
                        if (rAc.top < rPcj.top) continue;
                        const dx = Math.abs(rAc.left - rPcj.left);
                        const dy = rAc.top - rPcj.top;
                        if (dx > 220 || dy > 350) continue;
                        const dist = dx + dy;
                        if (dist < melhorDist) {
                            melhorDist = dist;
                            melhor = ac;
                        }
                    }
                    if (melhor) {
                        melhor.scrollIntoView({block: 'center'});
                        melhor.click();
                        return true;
                    }
                    return false;
                }"""))
                if clicou:
                    break
            except Exception:
                continue

    if not clicou:
        try:
            card_loc = page.locator("dss-product-card:has-text('PCJ')").first
            if card_loc.count() == 0:
                card_loc = page.locator("dss-product-card").nth(1)
            if card_loc.count() > 0:
                card_loc.scroll_into_view_if_needed()
                box = card_loc.bounding_box()
                if box:
                    page.mouse.click(box["x"] + 45, box["y"] + box["height"] - 28)
                    clicou = True
        except Exception:
            pass

    if not clicou:
        try:
            acessar_btns = page.locator("a:text-is('Acessar'), button:text-is('Acessar'), [role='button']:text-is('Acessar')")
            if acessar_btns.count() >= 2:
                acessar_btns.nth(1).scroll_into_view_if_needed(timeout=3000)
                acessar_btns.nth(1).click(timeout=5000)
                clicou = True
        except Exception:
            pass

    if not clicou:
        raise RuntimeError("Não foi possível clicar no botão 'Acessar' do card PCJ no Portal Parceiro Santander.")

    print("  [SANTANDER] Clique em PCJ realizado. Aguardando abertura da nova aba...")

    aba_pcj = None
    fim_aba = time.time() + 15.0
    while time.time() < fim_aba:
        abertas_agora = _listar_todas_paginas_abertas(context)
        for pg in abertas_agora:
            if _eh_aba_pcj_benner(pg):
                aba_pcj = pg
                break
        if aba_pcj is not None:
            break

        if len(abertas_agora) > qtd_antes:
            candidatas_novas = [
                pg for pg in abertas_agora
                if "parceirosantander.com.br/spa-base" not in (pg.url or "").lower()
                and not (pg.url or "").lower().startswith("edge://")
            ]
            if candidatas_novas:
                aba_pcj = candidatas_novas[-1]
                break
        time.sleep(0.35)

    if aba_pcj is None:
        abertas_agora = _listar_todas_paginas_abertas(context)
        outras = [
            pg for pg in abertas_agora
            if pg != page and "parceirosantander.com.br/spa-base" not in (pg.url or "").lower()
        ]
        if outras:
            aba_pcj = outras[-1]

    if aba_pcj is None:
        raise RuntimeError("A nova aba do PCJ não foi detectada após clicar em 'Acessar'.")

    aba_pcj.bring_to_front()
    try:
        aba_pcj.wait_for_load_state("domcontentloaded", timeout=15000)
    except Exception:
        pass
    time.sleep(1.5)
    aba_pcj.bring_to_front()
    print(f"  [PCJ] Aba ativa do PCJ focada: {aba_pcj.url}")
    return aba_pcj


def autenticar_e_acessar_pcj(
    context,
    aguardar_retomada_cb=None,
    retomar_event=None,
    stop_event=None,
):
    page = None
    ja_na_tela_login = False
    paginas_iniciais = _listar_todas_paginas_abertas(context)

    for pg in paginas_iniciais:
        if _eh_aba_pcj_benner(pg):
            pg.bring_to_front()
            return pg

    for pg in paginas_iniciais:
        try:
            if "logged-area" in (pg.url or "").lower():
                page = pg
                break
        except Exception:
            continue

    if page is None:
        for pg in paginas_iniciais:
            if _pagina_tem_login_santander(pg):
                page = pg
                ja_na_tela_login = True
                break

    if page is None:
        for pg in paginas_iniciais:
            try:
                if "parceirosantander" in (pg.url or "").lower():
                    page = pg
                    break
            except Exception:
                continue

    page = _focar_aba_segura(context, page)
    url_atual = (page.url or "").lower()

    if "logged-area" not in url_atual and not _eh_aba_pcj_benner(page):
        if not ja_na_tela_login and not _pagina_tem_login_santander(page):
            if "parceirosantander.com.br" not in url_atual:
                print(f"  [SANTANDER] Acessando {URL_PARCEIRO_SANTANDER}...")
                page.goto(URL_PARCEIRO_SANTANDER)
                try:
                    page.wait_for_load_state("domcontentloaded", timeout=12000)
                except Exception:
                    pass
                time.sleep(1.2)

            btn_portal, pg_btn = _localizar_visivel_em_todas_abas(
                context,
                ["button:has-text('Acessar o Portal')", "button:has-text('Acessar portal')"],
                timeout_ms=5000,
            )
            if btn_portal is not None:
                print("  [SANTANDER] Clicando em 'Acessar o Portal'...")
                abas_antes = set(_listar_todas_paginas_abertas(context))
                btn_portal.click(force=True)
                time.sleep(1.8)
                novas_abas = [p for p in _listar_todas_paginas_abertas(context) if p not in abas_antes]
                alvo = novas_abas[0] if novas_abas else pg_btn
                page = _focar_aba_segura(context, alvo)
                try:
                    page.wait_for_load_state("domcontentloaded", timeout=12000)
                except Exception:
                    pass
                time.sleep(1.0)

        print("  [SANTANDER] Preenchendo CPF e Senha...")
        campo_cpf, pg_login = _localizar_visivel_em_todas_abas(
            context,
            [
                "login-form input:not([type='password']):not([type='hidden'])",
                "login-form input",
                "input[formcontrolname*='cpf' i]",
                "input[id*='cpf' i]",
                "input[name*='cpf' i]",
                "form input:not([type='password']):not([type='hidden'])",
            ],
            timeout_ms=10000,
        )

        if pg_login is not None:
            page = _focar_aba_segura(context, pg_login)

        if campo_cpf is not None:
            campo_cpf.click(force=True)
            campo_cpf.press("Control+A")
            campo_cpf.press("Backspace")
            campo_cpf.press_sequentially(CPF_ACESSO_SANTANDER, delay=18)

            campo_senha, _ = _localizar_visivel_em_todas_abas(
                context,
                [
                    "login-form input[type='password']",
                    "input[type='password']",
                ],
                timeout_ms=6000,
            )
            if campo_senha is not None:
                campo_senha.click(force=True)
                campo_senha.press("Control+A")
                campo_senha.press("Backspace")
                campo_senha.press_sequentially(SENHA_ACESSO_SANTANDER, delay=18)
            else:
                page.keyboard.press("Tab")
                page.keyboard.type(SENHA_ACESSO_SANTANDER, delay=18)
        else:
            loc_lf, pg_lf = _localizar_visivel_em_todas_abas(context, ["login-form"], timeout_ms=4000)
            if loc_lf is None or pg_lf is None:
                raise RuntimeError("Campo CPF de login do Parceiro Santander não localizado.")
            page = _focar_aba_segura(context, pg_lf)
            box = loc_lf.bounding_box()
            if not box:
                raise RuntimeError("Campo CPF de login do Parceiro Santander não localizado.")
            page.mouse.click(box["x"] + box["width"] * 0.5, box["y"] + 38)
            time.sleep(0.15)
            page.keyboard.press("Control+A")
            page.keyboard.press("Backspace")
            page.keyboard.type(CPF_ACESSO_SANTANDER, delay=18)
            time.sleep(0.15)
            page.keyboard.press("Tab")
            time.sleep(0.15)
            page.keyboard.press("Control+A")
            page.keyboard.press("Backspace")
            page.keyboard.type(SENHA_ACESSO_SANTANDER, delay=18)

        time.sleep(0.4)
        btn_entrar, _ = _localizar_visivel_em_todas_abas(
            context,
            [
                "form button[type='submit']",
                "button:has-text('Entrar')",
            ],
            timeout_ms=6000,
        )
        abas_antes_login = set(_listar_todas_paginas_abertas(context))
        if btn_entrar is not None:
            btn_entrar.click(force=True)
        else:
            page.keyboard.press("Enter")

        time.sleep(1.0)
        abas_novas_login = [
            pg for pg in _listar_todas_paginas_abertas(context)
            if pg not in abas_antes_login
        ]
        if abas_novas_login:
            page = _focar_aba_segura(context, abas_novas_login[-1])

        try:
            page.wait_for_load_state("domcontentloaded", timeout=10000)
        except Exception:
            pass
        time.sleep(1.5)

        print("  [SANTANDER 2FA] Selecionando recebimento de código por e-mail...")
        if _clicar_xpath_ou_fallback(
            page,
            XPATHS_SANTANDER["radio_email_2fa"],
            ["label:has-text('@')", "label:has-text('vianapeixoto')"],
            timeout_ms=10000,
        ):
            time.sleep(0.4)
            _clicar_xpath_ou_fallback(
                page,
                XPATHS_SANTANDER["btn_enviar_2fa"],
                ["button:has-text('Enviar')"],
                timeout_ms=8000,
            )
            try:
                page.wait_for_load_state("domcontentloaded", timeout=10000)
            except Exception:
                pass
            time.sleep(1.0)

        print("\a  [SANTANDER 2FA] Aguardando operador inserir o código de validação no Edge e clicar em 'Continuar'...")
        if aguardar_retomada_cb and retomar_event:
            retomar_event.clear()
            aguardar_retomada_cb(
                "Insira o código enviado por e-mail no Edge, clique em 'Continuar' no site e depois clique em 'Retomar (2FA / Captcha Concluído)'."
            )
            while not retomar_event.is_set():
                if stop_event and stop_event.is_set():
                    return None
                time.sleep(0.3)
        else:
            input("  >>> Digite o código 2FA no Edge, clique em Continuar e pressione ENTER aqui...")

    time.sleep(0.8)
    page = _focar_aba_segura(context, page)
    try:
        page.wait_for_load_state("domcontentloaded", timeout=10000)
    except Exception:
        pass
    time.sleep(0.8)

    if not _eh_aba_pcj_benner(page):
        page = _clicar_acessar_pcj_e_abrir_aba(context, page)

    return page


def navegar_para_clientes_pcj(page_pcj) -> bool:
    if page_pcj is None or page_pcj.is_closed():
        return False
    page_pcj.bring_to_front()
    time.sleep(0.4)

    if _na_tela_busca_clientes_pcj(page_pcj):
        return True

    print("  [PCJ] Abrindo menu Cobrança Judicial -> Clientes...")

    fim = time.time() + 15.0
    while time.time() < fim:
        for frame in [page_pcj.main_frame] + [f for f in page_pcj.frames if f != page_pcj.main_frame]:
            try:
                loc_menu = frame.locator(f"xpath={XPATHS_SANTANDER['menu_cobranca_judicial']}").first
                if loc_menu.count() == 0:
                    loc_menu = frame.locator("a:has-text('Cobrança Judicial')").first

                if loc_menu.count() > 0:
                    try:
                        loc_menu.hover(force=True, timeout=2000)
                    except Exception:
                        pass
                    time.sleep(0.3)

                    loc_sub = frame.locator(f"xpath={XPATHS_SANTANDER['submenu_clientes']}").first
                    if loc_sub.count() == 0:
                        loc_sub = frame.locator("li:has-text('Cobrança Judicial') ul li a:has-text('Clientes')").first

                    if loc_sub.count() > 0:
                        try:
                            loc_sub.click(force=True, timeout=2000)
                        except Exception:
                            loc_sub.evaluate("el => el.click()")
                        try:
                            page_pcj.wait_for_load_state("domcontentloaded", timeout=12000)
                        except Exception:
                            pass
                        time.sleep(1.0)
                        if _na_tela_busca_clientes_pcj(page_pcj):
                            return True
                    else:
                        try:
                            loc_menu.click(force=True, timeout=2000)
                        except Exception:
                            pass
            except Exception:
                continue
        time.sleep(0.35)

    return _na_tela_busca_clientes_pcj(page_pcj)


def _abrir_pasta_cliente_pcj(page_pcj, digitos: str) -> bool:
    """
    Aguarda a linha do cliente aparecer na grade de CLIENTES do PCJ e clica diretamente
    no código da coluna 'Pasta cliente' (td[2], ex.: URJ0000039754/25) para abrir a ficha.
    """
    fim_grade = time.time() + 10.0
    linha_alvo = None
    xp_tbody_clientes = XPATHS_SANTANDER["linha_cliente_1"].rsplit("/tr[1]/td[2]", 1)[0]

    while time.time() < fim_grade:
        try:
            linhas = page_pcj.locator(f"xpath={xp_tbody_clientes}/tr")
            if linhas.count() == 0:
                linhas = page_pcj.locator("table tbody tr")
            total_tr = linhas.count()
            for i in range(total_tr):
                tr = linhas.nth(i)
                if not tr.is_visible():
                    continue
                txt_tr = (tr.inner_text() or "").strip()
                txt_dig = _extrair_apenas_digitos_agro(txt_tr)
                if digitos and digitos in txt_dig:
                    linha_alvo = tr
                    break
            if linha_alvo is not None:
                break
        except Exception:
            pass
        time.sleep(0.35)

    if linha_alvo is None:
        return False

    def _entrou_na_pasta() -> bool:
        try:
            if page_pcj.locator(f"xpath={XPATHS_SANTANDER['aba_operacoes']}").count() > 0:
                return True
            if page_pcj.locator(f"xpath={XPATHS_SANTANDER['aba_dossies']}").count() > 0:
                return True
        except Exception:
            pass
        return False

    cel_pasta = linha_alvo.locator("td").nth(1)
    cod_pasta = (cel_pasta.inner_text() or "").strip()
    print(f"  [PCJ] Clicando em Pasta cliente: {cod_pasta}...")

    try:
        alvo_texto = cel_pasta.locator("a, span, div").first
        if alvo_texto.count() > 0:
            alvo_texto.click(force=True)
        else:
            cel_pasta.click(force=True)
    except Exception:
        try:
            cel_pasta.click(force=True)
        except Exception:
            pass

    time.sleep(1.2)

    if not _entrou_na_pasta():
        try:
            cel_pasta.dblclick(force=True)
            time.sleep(1.0)
        except Exception:
            pass

    if not _entrou_na_pasta():
        try:
            linha_alvo.evaluate(r"""(tr) => {
                const td1 = tr.querySelector('td:nth-child(2)');
                const el1 = td1 ? (td1.querySelector('a, span, div') || td1) : tr;
                el1.click();
                el1.dispatchEvent(new MouseEvent('dblclick', {bubbles: true}));
            }""")
            time.sleep(1.0)
        except Exception:
            pass

    if not _entrou_na_pasta():
        try:
            cel_acoes = linha_alvo.locator("td").nth(0)
            btn_acao = cel_acoes.locator("a, button, span, i, div").first
            if btn_acao.count() > 0:
                btn_acao.click(force=True)
            else:
                cel_acoes.click(force=True)
            time.sleep(1.0)
        except Exception:
            pass

    try:
        page_pcj.wait_for_load_state("domcontentloaded", timeout=10000)
    except Exception:
        pass
    time.sleep(1.0)
    if not _entrou_na_pasta():
        raise RuntimeError(
            f"Cliente localizado no PCJ ({cod_pasta}), mas não foi possível abrir a pasta do cliente."
        )
    return True


def consultar_cliente_no_pcj(page_pcj, cliente: dict) -> dict:
    if page_pcj is None or page_pcj.is_closed():
        raise RuntimeError("Aba do PCJ foi fechada.")
    page_pcj.bring_to_front()

    if not navegar_para_clientes_pcj(page_pcj):
        raise RuntimeError("Não foi possível navegar até Cobrança Judicial -> Clientes no PCJ.")

    digitos = cliente["digitos"]
    eh_cnpj = len(digitos) > 11
    xp_campo = XPATHS_SANTANDER["input_filtro_cnpj"] if eh_cnpj else XPATHS_SANTANDER["input_filtro_cpf"]
    fallbacks_campo = ["input[id*='CNPJ']"] if eh_cnpj else ["input[id*='CPF']"]

    def _valor_atual_do_campo_pcj() -> str:
        for fr in [page_pcj.main_frame] + [f for f in page_pcj.frames if f != page_pcj.main_frame]:
            for sel in [f"xpath={xp_campo}"] + fallbacks_campo:
                try:
                    loc_c = fr.locator(sel).locator("visible=true").first
                    if loc_c.count() > 0:
                        return _extrair_apenas_digitos_agro(loc_c.input_value(timeout=1000) or "")
                except Exception:
                    continue
        return ""

    def _pesquisar_e_abrir_pcj() -> bool:
        for xp_limpar in (XPATHS_SANTANDER["input_filtro_cpf"], XPATHS_SANTANDER["input_filtro_cnpj"]):
            try:
                loc_l = page_pcj.locator(f"xpath={xp_limpar}").first
                if loc_l.count() > 0 and loc_l.is_visible():
                    loc_l.click(force=True)
                    loc_l.press("Control+A")
                    loc_l.press("Delete")
            except Exception:
                pass

        if not _preencher_xpath_ou_fallback(page_pcj, xp_campo, fallbacks_campo, digitos, timeout_ms=8000):
            raise RuntimeError(f"Campo de pesquisa {'CNPJ' if eh_cnpj else 'CPF'} não localizado no PCJ.")

        time.sleep(0.3)
        valor_campo = _valor_atual_do_campo_pcj()
        if valor_campo and valor_campo != digitos:
            print(f"  [PCJ AVISO] Campo de pesquisa com documento divergente ({valor_campo} != {digitos}); preenchendo novamente...")
            _preencher_xpath_ou_fallback(page_pcj, xp_campo, fallbacks_campo, digitos, timeout_ms=8000)
            time.sleep(0.3)
            valor_campo = _valor_atual_do_campo_pcj()
        if valor_campo and valor_campo != digitos:
            raise RuntimeError(
                f"Campo de pesquisa do PCJ não ficou com o documento do cliente ({valor_campo} != {digitos}); "
                "busca abortada para não pesquisar o cliente anterior."
            )

        if not _clicar_xpath_ou_fallback(
            page_pcj,
            XPATHS_SANTANDER["btn_pesquisar_cliente"],
            ["a[title*='Pesquisar']", "button:has-text('Pesquisar')", "a:has(.fa-search)"],
            timeout_ms=8000,
        ):
            raise RuntimeError("Botão Pesquisar não localizado na tela de Clientes do PCJ.")

        time.sleep(1.2)
        return _abrir_pasta_cliente_pcj(page_pcj, digitos)

    abriu_pasta = _pesquisar_e_abrir_pcj()
    if not abriu_pasta:
        # Estado sujo do cliente anterior não pode virar "sem dossiê": recarrega
        # a tela de Clientes e pesquisa uma segunda vez antes de desistir.
        print("  [PCJ] Pasta não localizada na 1ª tentativa; recarregando a tela de Clientes e pesquisando novamente...")
        try:
            page_pcj.reload(wait_until="domcontentloaded", timeout=15000)
            time.sleep(0.6)
        except Exception:
            pass
        if not navegar_para_clientes_pcj(page_pcj):
            raise RuntimeError("Não foi possível retornar à tela de Clientes do PCJ na segunda tentativa de pesquisa.")
        abriu_pasta = _pesquisar_e_abrir_pcj()
    if not abriu_pasta:
        return {"encontrado": False, "operacoes": [], "dossies": []}

    try:
        # Sempre ativa a aba Operações: o tbody pode existir (oculto) sem a
        # aba estar selecionada, e a leitura precisa do painel já ativado.
        _clicar_xpath_ou_fallback(
            page_pcj,
            XPATHS_SANTANDER["aba_operacoes"],
            ["span:has-text('Operações')", "a:has-text('Operações')"],
            timeout_ms=4000,
        )
        time.sleep(0.8)
    except Exception:
        pass

    js_operacoes = r"""(xpTbody) => {
            const rxDossie = /\d{2}\.\d{2}\.\d{3}\.\d{10}\/\d{2}/;
            const parsePorColunas = (tbody) => {
                const out = [];
                for (const tr of tbody.querySelectorAll('tr')) {
                    const tds = tr.querySelectorAll('td');
                    if (tds.length < 6) continue;
                    const op = (tds[2]?.innerText || '').trim();
                    const prod = (tds[5]?.innerText || '').trim();
                    const ultDossieTxt = (tds[8]?.innerText || '').trim();
                    if (op.replace(/\D/g, '').length < 15) continue;
                    const m = ultDossieTxt.match(rxDossie);
                    out.push({
                        operacao: op,
                        produto: prod,
                        ultimo_dossie: m ? m[0] : '',
                        ajuizada: m ? 'Sim' : 'Não'
                    });
                }
                return out;
            };
            const res = document.evaluate(xpTbody, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null);
            const tbody = res.singleNodeValue;
            let out = tbody ? parsePorColunas(tbody) : [];
            if (out.length) return out;
            // Fallback genérico (XPath/colunas mudaram): qualquer tabela visível
            // com linhas contendo operação longa (>=15 dígitos) ou dossiê.
            let melhor = [];
            for (const tab of Array.from(document.querySelectorAll('table'))) {
                const cs = getComputedStyle(tab);
                if (cs.display === 'none' || cs.visibility === 'hidden') continue;
                const cand = [];
                for (const tr of Array.from(tab.querySelectorAll('tbody tr'))) {
                    const tds = Array.from(tr.querySelectorAll('td')).map(td => (td.innerText || '').trim());
                    if (!tds.length) continue;
                    const txtRow = tds.join(' ').replace(/\s+/g, ' ').trim();
                    const celOp = tds.find(t => t.replace(/\D/g, '').length >= 15);
                    const mD = txtRow.match(rxDossie);
                    if (!celOp && !mD) continue;
                    cand.push({
                        operacao: celOp || '',
                        produto: txtRow.slice(0, 200),
                        ultimo_dossie: mD ? mD[0] : '',
                        ajuizada: mD ? 'Sim' : 'Não'
                    });
                }
                if (cand.length > melhor.length) melhor = cand;
            }
            return melhor;
        }"""

    operacoes = []
    fim_ops = time.time() + 8.0
    while True:
        operacoes = page_pcj.evaluate(js_operacoes, XPATHS_SANTANDER["tbody_operacoes"]) or []
        if operacoes or time.time() >= fim_ops:
            break
        time.sleep(0.4)
    if not operacoes:
        raise RuntimeError(
            "Tabela de Operações do PCJ não carregou ou não possui operações válidas "
            "(a pasta do cliente pode não ter sido aberta)."
        )

    try:
        # Sempre ativa a aba Dossiês antes da leitura (painel oculto atrás de
        # Operações fazia linhas reais, como a do Frank, serem perdidas).
        _clicar_xpath_ou_fallback(
            page_pcj,
            XPATHS_SANTANDER["aba_dossies"],
            ["span:has-text('Dossiês')", "a:has-text('Dossiês')"],
            timeout_ms=4000,
        )
        time.sleep(0.8)
    except Exception:
        pass

    js_dossies = r"""(xpTbody) => {
            const rxDossie = /\d{2}\.\d{2}\.\d{3}\.\d{10}\/\d{2}/;
            const rxCnj = /\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}/;
            const rxData = /\d{2}\/\d{2}\/\d{4}/;
            const parsePorColunas = (tbody) => {
                const out = [];
                for (const tr of tbody.querySelectorAll('tr')) {
                    const tds = tr.querySelectorAll('td');
                    if (tds.length < 7) continue;
                    const dataDist = (tds[4]?.innerText || '').trim();
                    const dossie = (tds[5]?.innerText || '').trim();
                    const numProc = (tds[6]?.innerText || '').trim();
                    const tipoAcao = (tds[8]?.innerText || '').trim();
                    const mD = dossie.match(rxDossie);
                    const mP = numProc.match(rxCnj);
                    if (!mD && !mP) continue;
                    out.push({
                        dossie: mD ? mD[0] : dossie,
                        operacao_produto: '',
                        tipo_acao: tipoAcao,
                        data_distribuicao: dataDist,
                        processo: mP ? mP[0] : numProc
                    });
                }
                return out;
            };
            const res = document.evaluate(xpTbody, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null);
            const tbody = res.singleNodeValue;
            let out = tbody ? parsePorColunas(tbody) : null;
            if (out && out.length) return out;
            // Fallback genérico: qualquer tabela visível com dossiê/CNJ na linha.
            let melhor = [];
            for (const tab of Array.from(document.querySelectorAll('table'))) {
                const cs = getComputedStyle(tab);
                if (cs.display === 'none' || cs.visibility === 'hidden') continue;
                const cand = [];
                for (const tr of Array.from(tab.querySelectorAll('tbody tr'))) {
                    const tds = Array.from(tr.querySelectorAll('td')).map(td => (td.innerText || '').trim());
                    if (!tds.length) continue;
                    const txtRow = tds.join(' ').replace(/\s+/g, ' ').trim();
                    const mD = txtRow.match(rxDossie);
                    const mP = txtRow.match(rxCnj);
                    if (!mD && !mP) continue;
                    const mData = txtRow.match(rxData);
                    cand.push({
                        dossie: mD ? mD[0] : '',
                        operacao_produto: '',
                        tipo_acao: tds[tds.length - 1] || '',
                        data_distribuicao: mData ? mData[0] : '',
                        processo: mP ? mP[0] : ''
                    });
                }
                if (cand.length > melhor.length) melhor = cand;
            }
            if (melhor.length) return melhor;
            return out;
        }"""

    dossies = None
    fim_dos = time.time() + 10.0
    while True:
        dossies = page_pcj.evaluate(js_dossies, XPATHS_SANTANDER["tbody_dossies"])
        if dossies or time.time() >= fim_dos:
            break
        time.sleep(0.4)
    if dossies is None:
        raise RuntimeError(
            "Seção Dossiês do PCJ não carregou (tabela não localizada por XPath nem fallback); "
            "cliente NÃO será concluído como sem dossiê."
        )

    operacoes = operacoes or []
    dossies = dossies or []
    print(f"  [PCJ COLETA] {len(operacoes)} operação(ões) e {len(dossies)} dossiê(s) lido(s).")
    for i_op, op_item in enumerate(operacoes, 1):
        print(
            f"    • Operação {i_op}: {op_item.get('operacao', '')} | "
            f"Produto: {op_item.get('produto', '')} | Ajuizada: {op_item.get('ajuizada', '')}"
        )
    for i_d, dos_item in enumerate(dossies, 1):
        print(
            f"    • Dossiê {i_d}: {dos_item.get('dossie', '')} | "
            f"Processo: {dos_item.get('processo', '')} | "
            f"Tipo: {dos_item.get('tipo_acao', '')} | "
            f"Distribuição: {dos_item.get('data_distribuicao', '')}"
        )

    return {
        "encontrado": True,
        "operacoes": operacoes,
        "dossies": dossies,
    }


# =============================================================================
# DETECÇÃO E PAUSA DE CAPTCHA EM FORMULÁRIOS DO PJE (EX.: PJE BA)
# =============================================================================
def _captcha_pje_pendente(page, target_frame) -> tuple:
    frames_busca = [target_frame, page] + [f for f in page.frames if f not in (target_frame, page)]
    seletores_token = (
        'input[name="cf-turnstile-response"]',
        'textarea[name="g-recaptcha-response"]',
        'textarea[name="h-captcha-response"]',
    )
    for fr in frames_busca:
        if fr is None:
            continue
        try:
            for sel in seletores_token:
                loc = fr.locator(sel).first
                if loc.count() > 0:
                    val = (loc.input_value(timeout=500) or "").strip()
                    if len(val) < 10:
                        return True, "CAPTCHA (Turnstile/reCAPTCHA) aguardando resolução"
        except Exception:
            pass

        try:
            iframe_cap = fr.locator(
                'iframe[src*="challenges.cloudflare.com"], iframe[src*="turnstile"], '
                'iframe[src*="recaptcha"], iframe[src*="hcaptcha"]'
            ).locator("visible=true").first
            if iframe_cap.count() > 0:
                tem_token_ok = False
                for sel in seletores_token:
                    loc = fr.locator(sel).first
                    if loc.count() > 0 and len((loc.input_value(timeout=400) or "").strip()) >= 10:
                        tem_token_ok = True
                        break
                if not tem_token_ok:
                    return True, "Widget CAPTCHA visível no formulário"
        except Exception:
            pass

        try:
            inp_cap = fr.locator('input[type="text"][id*="captcha" i], input[name*="captcha" i]').locator("visible=true").first
            if inp_cap.count() > 0 and len((inp_cap.input_value(timeout=400) or "").strip()) == 0:
                return True, "Campo de texto CAPTCHA vazio"
        except Exception:
            pass

    return False, ""


def _aguardar_resolucao_captcha_pje(
    page,
    target_frame,
    uf: str,
    grau: str = "1",
    stop_event=None,
    aguardar_retomada_cb=None,
    retomar_event=None,
    timeout_seg: float = 180.0,
) -> str:
    pendente, motivo = _captcha_pje_pendente(page, target_frame)
    if not pendente:
        return "OK"

    print(f"  [CAPTCHA] {motivo} em {uf} {grau}ºG. Aguardando validação automática (4s)...")
    fim_auto = time.time() + 4.0
    while time.time() < fim_auto:
        if stop_event and stop_event.is_set():
            return "PARADO"
        time.sleep(0.5)
        pendente, _ = _captcha_pje_pendente(page, target_frame)
        if not pendente:
            print("  [CAPTCHA] Validado automaticamente!")
            return "OK"

    try:
        page.bring_to_front()
    except Exception:
        pass

    print(f"\a  [CAPTCHA - PAUSA] Resolva o CAPTCHA no Edge ({uf} {grau}ºG)!")
    print(f"  [CAPTCHA - PAUSA] Assim que validar (ou clicar em Retomar), o robô continuará (limite: {int(timeout_seg)}s)...")
    if aguardar_retomada_cb and retomar_event:
        retomar_event.clear()
        aguardar_retomada_cb(
            f"Resolva o CAPTCHA no Edge ({uf} {grau}ºG). O robô retomará automaticamente assim que validar (ou clique em 'Retomar')."
        )

    limite_total = time.time() + float(timeout_seg)
    while True:
        if stop_event and stop_event.is_set():
            return "PARADO"
        if time.time() >= limite_total:
            print(f"  [CAPTCHA - TIMEOUT] Tempo limite ({int(timeout_seg)}s) esgotado aguardando resolução do CAPTCHA em {uf} {grau}ºG.")
            return "TIMEOUT"
        time.sleep(0.6)
        if page.is_closed():
            return "FECHADO"

        if retomar_event and retomar_event.is_set():
            print("  [CAPTCHA] Retomada confirmada pelo operador!")
            return "OK"

        try:
            if target_frame.locator("table[id*='processosTable'] tbody tr, a.btn-link").count() > 0:
                print("  [CAPTCHA] Pesquisa já acionada manualmente! Continuando...")
                return "JA_PESQUISADO"
        except Exception:
            pass

        pendente, _ = _captcha_pje_pendente(page, target_frame)
        if not pendente:
            print("  [CAPTCHA] Resolvido! Acionando pesquisa...")
            page.wait_for_timeout(400)
            return "OK"


# =============================================================================
# CONSULTA NO PJE (TIMELINE SEMÂNTICA + IA GEMINI + FALLBACK REGEX)
# =============================================================================
def _extrair_texto_documento_pje_aberto(aba_detalhes) -> tuple:
    texto_extraido = ""
    pdf_bytes = b""
    fim = time.time() + 6.0

    while time.time() < fim and not texto_extraido and not pdf_bytes:
        todos_frames = [aba_detalhes.main_frame] + [f for f in aba_detalhes.frames if f != aba_detalhes.main_frame]

        pdf_url = ""
        for f in todos_frames:
            try:
                pdf_url = f.evaluate(r"""() => {
                    const fontes = [window.location.href];
                    for (const el of document.querySelectorAll('iframe[src], embed[src], object[data]')) {
                        fontes.push(el.getAttribute('src') || el.getAttribute('data') || '');
                    }
                    for (const fonte of fontes) {
                        if (!fonte || fonte.startsWith('about:')) continue;
                        if (fonte.includes('file=')) {
                            const m = fonte.match(/[?&]file=([^&]+)/);
                            if (m) return decodeURIComponent(m[1]);
                        }
                        if (/^https?:/i.test(fonte) && /pdf|documento|binario/i.test(fonte)) {
                            return fonte;
                        }
                    }
                    return '';
                }""")
                if pdf_url:
                    break
            except Exception:
                continue

        if pdf_url:
            try:
                if pdf_url.startswith("/"):
                    ub = urllib.parse.urlparse(aba_detalhes.url)
                    pdf_url = f"{ub.scheme}://{ub.netloc}{pdf_url}"
                if pdf_url.startswith("http"):
                    resp = aba_detalhes.context.request.get(pdf_url, timeout=8000)
                    if resp.ok and b"%PDF" in resp.body()[:2048]:
                        pdf_bytes = resp.body()
                        if pypdf is not None:
                            leitor = pypdf.PdfReader(io.BytesIO(pdf_bytes))
                            texto_extraido = "\n".join(
                                (pg.extract_text() or "") for pg in leitor.pages[:25]
                            ).strip()
            except Exception:
                pass

        if not texto_extraido and not pdf_bytes:
            for f in todos_frames:
                try:
                    t_app = f.evaluate(r"""async () => {
                        const pdf = window.PDFViewerApplication?.pdfDocument;
                        if (!pdf) return {text: '', timedOut: false};

                        let timer;
                        const extrair = (async () => {
                            const total = Math.min(pdf.numPages, 25);
                            const partes = [];
                            for (let i = 1; i <= total; i++) {
                                const pg = await pdf.getPage(i);
                                const tc = await pg.getTextContent();
                                partes.push(tc.items.map(it => it.str || '').join(' '));
                            }
                            return {text: partes.join('\\n'), timedOut: false};
                        })();
                        const limite = new Promise(resolve => {
                            timer = setTimeout(
                                () => resolve({text: '', timedOut: true}),
                                8000
                            );
                        });
                        try {
                            return await Promise.race([extrair, limite]);
                        } finally {
                            clearTimeout(timer);
                        }
                    }""")
                    if t_app and t_app.get("timedOut"):
                        raise TimeoutError("PDF.js excedeu 8s ao extrair o documento.")
                    texto_app = (t_app or {}).get("text", "").strip()
                    if len(texto_app) > 25:
                        texto_extraido = texto_app
                        break
                except TimeoutError:
                    raise
                except Exception:
                    continue

        if not texto_extraido:
            for f in todos_frames:
                try:
                    tl = f.locator(".textLayer")
                    if tl.count() > 0:
                        t_tl = "\n".join(tl.all_inner_texts()).strip()
                        if len(t_tl) > 25:
                            texto_extraido = t_tl
                            break
                except Exception:
                    pass

        if not texto_extraido and not pdf_bytes:
            seletores_html_documento = (
                "[role='dialog'] .modal-body, .modal-body, "
                "[role='dialog'] .documento, .document-viewer, "
                "#documentViewer, [id*='visualizarDocumento' i]"
            )
            for f in todos_frames:
                try:
                    blocos = f.locator(seletores_html_documento)
                    for idx_bloco in range(blocos.count()):
                        bloco = blocos.nth(idx_bloco)
                        if bloco.is_visible(timeout=500):
                            texto_html = (bloco.inner_text(timeout=1200) or "").strip()
                            if len(texto_html) > 80:
                                texto_extraido = texto_html
                                break
                    if texto_extraido:
                        break
                except Exception:
                    continue

        if not texto_extraido and not pdf_bytes:
            try:
                for pagina_nova in aba_detalhes.context.pages:
                    if pagina_nova == aba_detalhes or pagina_nova.is_closed():
                        continue
                    url_doc = (pagina_nova.url or "").lower()
                    if not any(t in url_doc for t in ("document", "visualiz", "arquivo", "html")):
                        continue
                    texto_html = (pagina_nova.locator("body").inner_text(timeout=1200) or "").strip()
                    if len(texto_html) > 80:
                        texto_extraido = texto_html
                        break
            except Exception:
                pass

        if not texto_extraido and not pdf_bytes:
            aba_detalhes.wait_for_timeout(300)

    return texto_extraido, pdf_bytes


def _localizar_link_documento_pje_agro(aba_detalhes, id_documento: str):
    id_alvo = str(id_documento or "").strip()
    if not id_alvo:
        return None
    links = aba_detalhes.locator("a")
    indice = links.evaluate_all(
        """(elementos, idAlvo) => elementos.findIndex(el => {
            const texto = (el.innerText || '').replace(/\\s+/g, ' ').trim();
            const match = texto.match(/^(\\d{6,12})\\s*[-–]/);
            return match && match[1] === idAlvo;
        })""",
        id_alvo,
    )
    return links.nth(indice) if indice >= 0 else None


def _coletar_itens_timeline_pje_agro(aba_detalhes) -> list:
    """
    Rola até o início do processo (base da timeline) e coleta todos os documentos
    usando seletores relativos/semânticos (resistente a variações de div[N] e UF).
    """
    try:
        aba_detalhes.evaluate(r"""() => {
            const containers = document.querySelectorAll('#divTimeLine, .timeline, [id*="timeline" i], [class*="timeline" i]');
            for (const c of containers) {
                if (c.scrollHeight > c.clientHeight) {
                    c.scrollTop = c.scrollHeight;
                }
            }
            window.scrollTo(0, document.body.scrollHeight);
        }""")
        aba_detalhes.wait_for_timeout(600)
    except Exception:
        pass

    js_timeline = r"""() => {
        const meses = {'jan':'01','fev':'02','mar':'03','abr':'04','mai':'05','jun':'06','jul':'07','ago':'08','set':'09','out':'10','nov':'11','dez':'12'};
        function extrairDataFormatada(texto) {
            if (!texto) return '';
            const mBarra = texto.match(/\b(\d{2})\/(\d{2})\/(\d{4})\b/);
            if (mBarra) return mBarra[0];
            const mExt = texto.match(/\b(\d{1,2})\s+(?:de\s+)?([a-z]{3})[a-z\.]*\s+(?:de\s+)?(\d{4})\b/i);
            if (mExt) {
                const mes = meses[mExt[2].toLowerCase()] || '';
                return mes ? `${mExt[1].padStart(2,'0')}/${mes}/${mExt[3]}` : '';
            }
            return '';
        }
        function buscarData(elOrigem) {
            const cardPai = elOrigem.closest('.media, .timeline-item, li, div[class*="timeline"]') || elOrigem.parentElement;
            if (cardPai) {
                const dCard = extrairDataFormatada(cardPai.innerText);
                if (dCard) return dCard;
                let cursor = cardPai;
                for (let n = 0; n < 3 && cursor; n++) {
                    let irmao = cursor.previousElementSibling;
                    let passos = 0;
                    while (irmao && passos < 25) {
                        const dIrmao = extrairDataFormatada(irmao.innerText);
                        if (dIrmao) return dIrmao;
                        irmao = irmao.previousElementSibling;
                        passos++;
                    }
                    cursor = cursor.parentElement;
                }
            }
            return '';
        }

        const itens = [];
        const vistos = new Set();
        for (const elLink of document.querySelectorAll('a, span.btn-link, .media a, .timeline-item a')) {
            const txtLink = (elLink.innerText || '').trim();
            const mDoc = txtLink.match(/^(\d{6,12})\s*-\s*(.+)/);
            if (!mDoc) continue;
            const idDoc = mDoc[1];
            if (vistos.has(idDoc)) continue;
            vistos.add(idDoc);
            const nomeDoc = mDoc[2];
            const cardPai = elLink.closest('.media, .timeline-item, li, div[class*="timeline"]') || elLink.parentElement;
            let tituloMov = '';
            if (cardPai) {
                const elTit = cardPai.querySelector('span.texto-movimento, .texto-movimento, strong, b, h4');
                if (elTit && !elTit.innerText.includes(idDoc)) tituloMov = elTit.innerText.trim();
            }
            itens.push({
                id: idDoc,
                data: buscarData(elLink),
                nome_doc: nomeDoc,
                descricao: tituloMov ? `${tituloMov} (${nomeDoc})` : nomeDoc
            });
        }
        return itens;
    }"""

    try:
        return aba_detalhes.evaluate(js_timeline) or []
    except Exception:
        return []


def _interpretar_peticao_inicial_agro(texto_inicial: str, nome_cliente_fallback: str) -> dict:
    dados = {
        "devedor_principal": nome_cliente_fallback,
        "avalista": "Não consta",
        "garantia": "Não consta",
    }
    if not texto_inicial:
        return dados

    txt_limpo = re.sub(r"\s+", " ", texto_inicial).strip()

    m_dev = re.search(
        r"(?:em\s+desfavor\s+de|EXECUTAD[OA]\(S\)?:|DEVEDOR(?:A)?\s+PRINCIPAL:)\s*([A-ZÀ-Ú][A-ZÀ-Ú\s\.\-&]{4,80}?)(?:,|\s+brasileir|\s+inscrit|\s+pessoa)",
        txt_limpo,
        re.IGNORECASE,
    )
    if m_dev:
        dados["devedor_principal"] = m_dev.group(1).strip(" ,.-")

    m_aval = re.search(
        r"(?:seu\s+avalista|avalista(?:s)?|devedor(?:es)?\s+solid[áa]rio(?:s)?|fiador(?:es)?)[:\s]+([A-ZÀ-Ú][A-ZÀ-Ú\s\.\-&]{4,90}?)(?:,|\s+brasileir|\s+inscrit|\s+portador)",
        txt_limpo,
        re.IGNORECASE,
    )
    if m_aval:
        dados["avalista"] = m_aval.group(1).strip(" ,.-")

    m_gar = re.search(
        r"((?:PENHOR\s+CEDULAR|PENHOR\s+AGR[ÍI]COLA|PENHOR\s+PECU[ÁA]RIO|PENHOR\s+MERCANTIL|HIPOTECA|ALIENA[ÇC][ÃA]O\s+FIDUCI[ÁA]RIA)[^.;]{10,260})",
        txt_limpo,
        re.IGNORECASE,
    )
    if m_gar:
        dados["garantia"] = m_gar.group(1).strip(" ,.-")
    else:
        m_gar2 = re.search(
            r"(?:ofereceu\s+em\s+(?:hipoteca|penhor|garantia)|garantia\s+(?:real|fiduci[áa]ria))[:\s]+([^.;]{15,240})",
            txt_limpo,
            re.IGNORECASE,
        )
        if m_gar2:
            dados["garantia"] = m_gar2.group(1).strip(" ,.-")

    return dados


def _falha_pje_agro(
    numero_processo: str,
    uf: str,
    etapa: str,
    estado_consulta: str,
    motivo: str,
) -> dict:
    """Padroniza retorno de falha/bloqueio/timeout no PJe AGRO preservando compatibilidade com 'erro'."""
    msg = str(motivo or f"Falha na consulta do processo {numero_processo} no PJe {uf}").strip()
    print(f"  [PJE {uf} AGRO - {estado_consulta.upper()}] ({etapa}) {numero_processo}: {msg}")
    return {
        "encontrado": False,
        "numero_processo": numero_processo,
        "sistema": "PJE",
        "uf": uf,
        "etapa": etapa,
        "estado_consulta": estado_consulta,
        "motivo": msg,
        "erro": msg,
        "campos_incompletos": [],
    }


def consultar_processo_pje_agro(
    page,
    numero_processo: str,
    uf: str,
    cliente: dict,
    pasta_ctr_temp: str,
    stop_event=None,
    aguardar_retomada_cb=None,
    retomar_event=None,
    grau: str = "1",
) -> dict:
    servicos = _obter_servicos_agro()
    digitos = _extrair_apenas_digitos_agro(numero_processo)
    if len(digitos) != 20:
        return _falha_pje_agro(
            numero_processo,
            uf,
            etapa="preparação",
            estado_consulta="consulta não encontrada",
            motivo=f"Número CNJ inválido para {numero_processo} (esperados 20 dígitos, obtidos {len(digitos)}).",
        )

    servicos.instalar_aceite_dialogo(page)

    print(f"  [PJE {uf} AGRO] Etapa 1/5 (preparação): preparando tela de consulta para {numero_processo}...")
    t_prep = time.time()
    if not servicos.preparar_tela_consulta_pje(page, uf, grau, numero_processo, cliente["nome"]):
        dt_prep = time.time() - t_prep
        estado_prep = "timeout" if dt_prep >= 12.0 else "seletor não localizado"
        return _falha_pje_agro(
            numero_processo,
            uf,
            etapa="preparação",
            estado_consulta=estado_prep,
            motivo=f"Tela de consulta do PJe {uf} não carregou para {numero_processo} (tempo: {dt_prep:.1f}s).",
        )

    print(f"  [PJE {uf} AGRO] Etapa 2/5 (navegação): localizando campos do número CNJ para {numero_processo}...")
    campos, target_frame = servicos.localizar_campos_numero_pje(page)
    qtd_campos = 0
    try:
        qtd_campos = campos.count() if campos is not None else 0
    except Exception:
        qtd_campos = 0
    if campos is None or target_frame is None or qtd_campos < 6:
        return _falha_pje_agro(
            numero_processo,
            uf,
            etapa="navegação",
            estado_consulta="seletor não localizado",
            motivo=f"Campos de pesquisa CNJ não localizados no PJe {uf} para {numero_processo} (encontrados: {qtd_campos}/6).",
        )

    partes = [digitos[0:7], digitos[7:9], digitos[9:13], digitos[13:14], digitos[14:16], digitos[16:20]]

    try:
        btn_limpar = target_frame.locator(servicos.SEL_BTN_LIMPAR_PJE).first
        if btn_limpar.count() > 0 and btn_limpar.is_visible(timeout=800):
            print(f"  [PJE {uf} AGRO] Limpando formulário anterior antes de preencher {numero_processo}...")
            btn_limpar.click(force=True, timeout=2500)
            page.wait_for_timeout(250)
    except Exception as e_limp:
        print(f"  [PJE {uf} AGRO] Aviso ao acionar Limpar ({numero_processo}): {e_limp}")

    print(f"  [PJE {uf} AGRO] Etapa 3/5 (navegação): preenchendo partes do processo {numero_processo}...")
    try:
        preenchido = servicos.preencher_campos_numero_pje(
            page,
            campos,
            digitos,
            stop_event=stop_event,
        )
    except Exception as e_preenchimento:
        return _falha_pje_agro(
            numero_processo,
            uf,
            etapa="navegação",
            estado_consulta="seletor não localizado",
            motivo=f"Falha ao preencher/validar os seis campos CNJ de {numero_processo} no PJe {uf}: {e_preenchimento}",
        )
    if not preenchido:
        return _falha_pje_agro(
            numero_processo,
            uf,
            etapa="navegação",
            estado_consulta="não implementado",
            motivo=f"Consulta interrompida durante o preenchimento do número no PJe {uf}.",
        )

    servicos.fechar_modal_certificado_pje(page, timeout_seg=1.0)
    sel_btn_pesquisar = (
        "input[id*='searchProcessos'], input[value='Pesquisar'], input[value='PESQUISAR'], button:has-text('Pesquisar')"
    )
    print(f"  [PJE {uf} AGRO] Etapa 4/5 (navegação): enviando pesquisa para {numero_processo}...")
    try:
        btn_pesq = target_frame.locator(sel_btn_pesquisar).first
        if btn_pesq.count() == 0:
            return _falha_pje_agro(
                numero_processo,
                uf,
                etapa="navegação",
                estado_consulta="seletor não localizado",
                motivo=f"Botão Pesquisar não localizado no PJe {uf} para {numero_processo}.",
            )
        btn_pesq.click(force=True, timeout=4000)
    except Exception as e_btn:
        msg_btn = str(e_btn)
        estado_btn = "timeout" if "timeout" in msg_btn.lower() else "seletor não localizado"
        return _falha_pje_agro(
            numero_processo,
            uf,
            etapa="navegação",
            estado_consulta=estado_btn,
            motivo=f"Falha ao clicar em Pesquisar para {numero_processo} no PJe {uf}: {msg_btn}",
        )
    page.wait_for_timeout(700)
    servicos.fechar_modal_certificado_pje(page, timeout_seg=1.0)

    timeout_resultados = (
        servicos.TIMEOUT_RESULTADOS_PJE_2G_SEG
        if str(grau or "").strip().startswith("2")
        else servicos.TIMEOUT_RESULTADOS_PJE_SEG
    )
    print(
        f"  [PJE {uf} AGRO] Etapa 5/5 (coleta): aguardando retorno da busca de "
        f"{numero_processo} (limite {int(timeout_resultados)}s)..."
    )
    link = None
    captcha_pos_tratado = False
    fim_busca = time.time() + timeout_resultados
    while time.time() < fim_busca:
        if stop_event and stop_event.is_set():
            return _falha_pje_agro(
                numero_processo,
                uf,
                etapa="coleta",
                estado_consulta="não implementado",
                motivo=f"Consulta de {numero_processo} interrompida enquanto aguardava resultado no PJe {uf}.",
            )

        pendente_pos, _ = _captcha_pje_pendente(page, target_frame)
        if pendente_pos:
            if captcha_pos_tratado:
                return _falha_pje_agro(
                    numero_processo,
                    uf,
                    etapa="navegação",
                    estado_consulta="seletor não localizado",
                    motivo=f"CAPTCHA persistente após envio da consulta de {numero_processo} no PJe {uf}.",
                )
            captcha_pos_tratado = True
            st_pos = _aguardar_resolucao_captcha_pje(
                page,
                target_frame,
                uf,
                grau,
                stop_event=stop_event,
                aguardar_retomada_cb=aguardar_retomada_cb,
                retomar_event=retomar_event,
                timeout_seg=180.0,
            )
            if st_pos in ("FECHADO", "PARADO"):
                return _falha_pje_agro(
                    numero_processo,
                    uf,
                    etapa="navegação",
                    estado_consulta="não implementado",
                    motivo=f"Consulta de {numero_processo} interrompida durante CAPTCHA pós-pesquisa no PJe {uf}.",
                )
            if st_pos == "TIMEOUT":
                return _falha_pje_agro(
                    numero_processo,
                    uf,
                    etapa="navegação",
                    estado_consulta="timeout",
                    motivo=f"Tempo limite (180s) esgotado aguardando resolução do CAPTCHA pós-pesquisa para {numero_processo} no PJe {uf}.",
                )
            if st_pos != "JA_PESQUISADO":
                try:
                    target_frame.locator(sel_btn_pesquisar).first.click(force=True, timeout=4000)
                except Exception as e_btn2:
                    return _falha_pje_agro(
                        numero_processo,
                        uf,
                        etapa="navegação",
                        estado_consulta="timeout" if "timeout" in str(e_btn2).lower() else "seletor não localizado",
                        motivo=f"Falha ao acionar Pesquisar após CAPTCHA para {numero_processo} no PJe {uf}: {e_btn2}",
                    )
            fim_busca = time.time() + timeout_resultados
            continue

        try:
            link = target_frame.locator(
                f"xpath=//a[contains(translate(normalize-space(.), '.-/ ', ''), '{digitos}')]"
            ).first
            if link.count() == 0:
                link = target_frame.locator(
                    f"a.btn-link:has-text('{partes[0]}'), a[id*='processosTable']:has-text('{partes[0]}')"
                ).first
            if link.count() > 0 and link.is_visible(timeout=500):
                print(f"  [PJE {uf} AGRO] Processo {numero_processo} localizado na grade de resultados.")
                break
        except Exception:
            pass

        try:
            msgs = target_frame.locator(
                ".rich-messages, .alert, .alert-warning, #mensagemAlerta, "
                "span.rich-messages-label, .ui-messages-warn, table[id*='processosTable'] tbody"
            )
            for idx_m in range(msgs.count()):
                el_m = msgs.nth(idx_m)
                if el_m.is_visible(timeout=400):
                    txt_m = " ".join((el_m.inner_text(timeout=600) or "").split())
                    if any(k in txt_m.lower() for k in ("captcha", "robô", "robo")):
                        if captcha_pos_tratado:
                            return _falha_pje_agro(
                                numero_processo,
                                uf,
                                etapa="navegação",
                                estado_consulta="seletor não localizado",
                                motivo=f"Alerta de CAPTCHA recorrente para {numero_processo} no PJe {uf}: {txt_m[:80]}",
                            )
                        captcha_pos_tratado = True
                        print(f"  [CAPTCHA] Alerta do PJe: {txt_m[:70]}")
                        st_alerta = _aguardar_resolucao_captcha_pje(
                            page,
                            target_frame,
                            uf,
                            grau,
                            stop_event=stop_event,
                            aguardar_retomada_cb=aguardar_retomada_cb,
                            retomar_event=retomar_event,
                            timeout_seg=180.0,
                        )
                        if st_alerta in ("FECHADO", "PARADO"):
                            return _falha_pje_agro(
                                numero_processo,
                                uf,
                                etapa="navegação",
                                estado_consulta="não implementado",
                                motivo=f"Consulta de {numero_processo} interrompida durante alerta de CAPTCHA no PJe {uf}.",
                            )
                        if st_alerta == "TIMEOUT":
                            return _falha_pje_agro(
                                numero_processo,
                                uf,
                                etapa="navegação",
                                estado_consulta="timeout",
                                motivo=f"Tempo limite (180s) esgotado aguardando resolução do alerta CAPTCHA para {numero_processo} no PJe {uf}.",
                            )
                        if st_alerta != "JA_PESQUISADO":
                            try:
                                target_frame.locator(sel_btn_pesquisar).first.click(force=True, timeout=4000)
                            except Exception as e_btn3:
                                return _falha_pje_agro(
                                    numero_processo,
                                    uf,
                                    etapa="navegação",
                                    estado_consulta="timeout" if "timeout" in str(e_btn3).lower() else "seletor não localizado",
                                    motivo=f"Falha ao acionar Pesquisar após alerta CAPTCHA para {numero_processo}: {e_btn3}",
                                )
                        fim_busca = time.time() + timeout_resultados
                        break
                    if txt_m and any(m in txt_m.lower() for m in servicos.MSGS_NAO_ENCONTRADO):
                        return _falha_pje_agro(
                            numero_processo,
                            uf,
                            etapa="coleta",
                            estado_consulta="consulta não encontrada",
                            motivo=f"Processo {numero_processo} não localizado no PJe {uf} ({txt_m[:80]}).",
                        )
        except Exception:
            pass

        page.wait_for_timeout(250)

    if not link or link.count() == 0 or not link.is_visible():
        return _falha_pje_agro(
            numero_processo,
            uf,
            etapa="coleta",
            estado_consulta="timeout",
            motivo=(
                f"Tempo limite ({int(timeout_resultados)}s) aguardando resultado ou processo "
                f"{numero_processo} ausente na grade do PJe {uf}."
            ),
        )

    print(f"  [PJE {uf} AGRO] Abrindo autos/detalhes do processo {numero_processo}...")
    abas_antes = set(page.context.pages)
    aba_detalhes = None
    try:
        print(f"  [PJE {uf} AGRO] Aguardando a aba de detalhes (limite 6s)...")
        with page.context.expect_page(timeout=6000) as pop:
            link.evaluate("el => el.click()")
        aba_detalhes = pop.value
    except Exception:
        page.wait_for_timeout(800)
        dif = set(page.context.pages) - abas_antes
        aba_detalhes = list(dif)[0] if dif else page

    servicos.instalar_aceite_dialogo(aba_detalhes)
    aba_detalhes.bring_to_front()
    try:
        aba_detalhes.wait_for_load_state("domcontentloaded", timeout=10000)
    except Exception:
        pass
    aba_detalhes.wait_for_timeout(1200)
    print(f"  [PJE {uf} AGRO] Aba de detalhes aberta: {aba_detalhes.url}")

    detalhes_ok = False
    fim_det = time.time() + 15.0
    while time.time() < fim_det:
        try:
            if aba_detalhes.is_closed():
                break
            if (
                aba_detalhes.locator(f"xpath={XPATHS_PJE_AGRO['toggle_dados_processo']}").count() > 0
                or aba_detalhes.locator(f"xpath={XPATHS_PJE_AGRO['valor_causa_11']}").count() > 0
                or aba_detalhes.locator(
                    "xpath=//dt[contains(translate(., 'VALOR DA CAUSA', 'valor da causa'), 'valor da causa')]"
                ).count() > 0
                or aba_detalhes.locator("span.texto-movimento, .texto-movimento").count() > 0
            ):
                detalhes_ok = True
                break
        except Exception:
            pass
        try:
            aba_detalhes.wait_for_timeout(300)
        except Exception:
            break

    if not detalhes_ok:
        if aba_detalhes != page:
            try:
                if not aba_detalhes.is_closed():
                    aba_detalhes.close()
            except Exception:
                pass
        _focar_aba_segura(page.context, page)
        return _falha_pje_agro(
            numero_processo,
            uf,
            etapa="coleta",
            estado_consulta="timeout",
            motivo=(
                f"Detalhes do processo {numero_processo} não carregaram no PJe {uf} "
                f"(aba de detalhes não abriu ou excedeu 15s)."
            ),
        )

    print(f"  [PJE {uf} AGRO] Detalhes do processo carregados; lendo cabeçalho e timeline...")
    resultado = {
        "encontrado": True,
        "numero_processo": numero_processo,
        "sistema": "PJE",
        "uf": uf,
        "etapa": "coleta",
        "estado_consulta": "consultado",
        "motivo": f"Processo {numero_processo} consultado com sucesso no PJe {uf}",
        "reus": "",
        "valor_causa": "",
        "status_numero": "",
        "devedor_principal": cliente["nome"],
        "avalista": "Não consta",
        "garantia": "Não consta",
        "avaliacao_recente": "",
        "ctr_arquivo": "",
    }

    try:
        loc_vc = aba_detalhes.locator(f"xpath={XPATHS_PJE_AGRO['valor_causa_11']}").first
        try:
            painel_aberto = loc_vc.count() > 0 and loc_vc.is_visible()
        except Exception:
            painel_aberto = False

        if not painel_aberto:
            toggle = aba_detalhes.locator(f"xpath={XPATHS_PJE_AGRO['toggle_dados_processo']}").first
            if toggle.count() > 0:
                toggle.click(force=True, timeout=3000)
                try:
                    loc_vc.wait_for(state="visible", timeout=5000)
                except Exception:
                    aba_detalhes.wait_for_timeout(700)

        if loc_vc.count() > 0:
            txt_vc = (loc_vc.inner_text(timeout=2000) or "").strip()
            if not txt_vc:
                txt_vc = (loc_vc.text_content(timeout=2000) or "").strip()
            resultado["valor_causa"] = txt_vc
        if not resultado["valor_causa"]:
            loc_vc_fb = aba_detalhes.locator(
                "xpath=//dt[contains(translate(., 'VALOR DA CAUSA', 'valor da causa'), 'valor da causa')]/following-sibling::dd[1]"
            ).first
            if loc_vc_fb.count() > 0:
                resultado["valor_causa"] = (loc_vc_fb.inner_text(timeout=2000) or "").strip()

        try:
            if loc_vc.count() > 0 and loc_vc.is_visible():
                toggle = aba_detalhes.locator(
                    f"xpath={XPATHS_PJE_AGRO['toggle_dados_processo']}"
                ).first
                if toggle.count() > 0:
                    toggle.click(force=True, timeout=3000)
                    loc_vc.wait_for(state="hidden", timeout=3000)
                    print(f"  [PJE {uf} AGRO] Quadro de dados do processo recolhido.")
        except Exception as e_painel:
            print(f"  [AVISO PJE {uf} AGRO] Não foi possível recolher o quadro de dados: {e_painel}")

        js_reus = r"""(xpTbody) => {
                const res = document.evaluate(xpTbody, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null);
                const tbody = res.singleNodeValue;
                if (!tbody) return [];
                const nomes = [];
                for (const tr of tbody.querySelectorAll('tr')) {
                    const sp = tr.querySelector('td span span') || tr.querySelector('td span') || tr.querySelector('td');
                    const txt = (sp?.innerText || '').replace(/\s+/g, ' ').trim();
                    if (txt && !nomes.includes(txt)) nomes.push(txt);
                }
                return nomes;
            }"""
        reus_lista = []
        fim_reus = time.time() + 5.0
        while True:
            reus_lista = aba_detalhes.evaluate(js_reus, XPATHS_PJE_AGRO["tbody_polo_passivo_10"]) or []
            if reus_lista or time.time() >= fim_reus:
                break
            aba_detalhes.wait_for_timeout(300)
        if reus_lista:
            resultado["reus"] = "; ".join(reus_lista)
    except Exception as e_cab:
        print(f"  [AVISO PJE AGRO] Falha ao ler cabeçalho (Réus/Valor) de {numero_processo}: {e_cab}")

    try:
        txt_ult_ativ = ""
        loc_st = aba_detalhes.locator(f"xpath={XPATHS_PJE_AGRO['status_ultima_atividade_12']}").first
        try:
            loc_st.wait_for(state="attached", timeout=6000)
        except Exception:
            pass
        if loc_st.count() > 0:
            txt_ult_ativ = (loc_st.inner_text(timeout=2000) or "").strip()

        if not txt_ult_ativ:
            loc_st_fb = aba_detalhes.locator("span.texto-movimento, .texto-movimento, div.media").first
            if loc_st_fb.count() > 0:
                txt_ult_ativ = (loc_st_fb.inner_text(timeout=2000) or "").strip()

        nums_encontrados = re.findall(r"\b\d{5,12}\b", txt_ult_ativ)
        if nums_encontrados:
            resultado["status_numero"] = nums_encontrados[-1]
        else:
            primeiro_doc = aba_detalhes.locator("a:has-text(' - ')").first
            if primeiro_doc.count() > 0:
                m_id_doc = re.match(r"^(\d{6,12})\s*-", (primeiro_doc.inner_text(timeout=2000) or "").strip())
                if m_id_doc:
                    resultado["status_numero"] = m_id_doc.group(1)
    except Exception as e_st:
        print(f"  [AVISO PJE AGRO] Falha ao extrair número da última atividade (12) de {numero_processo}: {e_st}")

    # =========================================================================
    # LEITURA DA TIMELINE + LOCALIZAÇÃO/EXTRAÇÃO DA INICIAL E CTR (IA + FALLBACK)
    # =========================================================================
    try:
        itens_timeline = _coletar_itens_timeline_pje_agro(aba_detalhes)
        print(f"  [PJE {uf} AGRO] Timeline lida: {len(itens_timeline)} documento(s) localizado(s).")
        ids_inicial_ia = []
        ids_ctr_ia = []

        if itens_timeline and ia_google is not None and ia_google.ia_disponivel():
            print(f"  [IA GEMINI] Analisando {len(itens_timeline)} documento(s) da timeline para localizar Inicial e CTR...")
            selecao_ia = ia_google.identificar_documentos_timeline_ia(itens_timeline)
            ids_inicial_ia = selecao_ia.get("ids_inicial") or []
            ids_ctr_ia = selecao_ia.get("ids_ctr") or []
            print(
                f"  [IA GEMINI] Seleção concluída -> Inicial: {ids_inicial_ia} | "
                f"CTR/Garantia: {ids_ctr_ia}"
            )

        textos_iniciais = []
        textos_ctrs = []
        bytes_ctr_principal = b""

        if ids_inicial_ia:
            for id_doc in ids_inicial_ia:
                print(f"  [PJE {uf} AGRO] Lendo documento inicial ID {id_doc}...")
                link_id = _localizar_link_documento_pje_agro(aba_detalhes, id_doc)
                if link_id is not None:
                    link_id.scroll_into_view_if_needed(timeout=3000)
                    link_id.click(force=True, timeout=3000)
                    print(f"  [PJE {uf} AGRO] Documento inicial ID {id_doc} aberto; iniciando extração.")
                    txt_doc, _ = _extrair_texto_documento_pje_aberto(aba_detalhes)
                    if txt_doc:
                        textos_iniciais.append(txt_doc)
                    print(f"  [PJE {uf} AGRO] Documento inicial ID {id_doc}: {len(txt_doc)} caractere(s) extraído(s).")
        if not textos_iniciais:
            link_inicial = aba_detalhes.locator(
                "a:has-text('Petição Inicial'), a:has-text('PETIÇÃO INICIAL')"
            ).first
            if link_inicial.count() == 0:
                link_inicial = aba_detalhes.locator(
                    f"xpath={XPATHS_PJE_AGRO['peticao_inicial_exemplo']}"
                ).first
            if link_inicial.count() == 0:
                link_inicial = aba_detalhes.locator(
                    "a:has-text('Inicial'), a:has-text('INICIAL')"
                ).first
            if link_inicial.count() > 0:
                print(f"  [PJE {uf} AGRO] Tentando localizar a petição inicial pelo nome do documento...")
                link_inicial.scroll_into_view_if_needed(timeout=3000)
                link_inicial.click(force=True, timeout=3000)
                print(f"  [PJE {uf} AGRO] Petição inicial aberta; iniciando extração.")
                txt_ini_fb, _ = _extrair_texto_documento_pje_aberto(aba_detalhes)
                if txt_ini_fb:
                    textos_iniciais.append(txt_ini_fb)
                print(f"  [PJE {uf} AGRO] Petição inicial: {len(txt_ini_fb)} caractere(s) extraído(s).")

        abriu_ctr = False
        if ids_ctr_ia:
            for id_ctr in ids_ctr_ia:
                print(f"  [PJE {uf} AGRO] Lendo documento CTR/garantia ID {id_ctr}...")
                link_c = _localizar_link_documento_pje_agro(aba_detalhes, id_ctr)
                if link_c is not None:
                    link_c.scroll_into_view_if_needed(timeout=3000)
                    link_c.click(force=True, timeout=3000)
                    print(f"  [PJE {uf} AGRO] Documento CTR/garantia ID {id_ctr} aberto; iniciando extração.")
                    txt_c, bytes_c = _extrair_texto_documento_pje_aberto(aba_detalhes)
                    if txt_c:
                        textos_ctrs.append(txt_c)
                    if bytes_c and not bytes_ctr_principal:
                        bytes_ctr_principal = bytes_c
                    abriu_ctr = True
                    print(f"  [PJE {uf} AGRO] Documento CTR/garantia ID {id_ctr}: {len(txt_c)} caractere(s) extraído(s).")

        if not abriu_ctr:
            link_ctr = aba_detalhes.locator(
                "a:has-text('CTR'), a:has-text('Cédula'), a:has-text('Cedula'), "
                "a:has-text('Contrato'), a:has-text('Título'), a:has-text('Titulo'), a:has-text('Garantia')"
            ).first
            if link_ctr.count() > 0:
                print(f"  [PJE {uf} AGRO] Tentando localizar CTR/garantia pelo nome do documento...")
                link_ctr.scroll_into_view_if_needed(timeout=3000)
                link_ctr.click(force=True, timeout=3000)
                print(f"  [PJE {uf} AGRO] CTR/garantia aberto; iniciando extração.")
                txt_c_fb, bytes_c_fb = _extrair_texto_documento_pje_aberto(aba_detalhes)
                if txt_c_fb:
                    textos_ctrs.append(txt_c_fb)
                if bytes_c_fb:
                    bytes_ctr_principal = bytes_c_fb
                abriu_ctr = True
                print(f"  [PJE {uf} AGRO] CTR/garantia: {len(txt_c_fb)} caractere(s) extraído(s).")

        if abriu_ctr:
            os.makedirs(pasta_ctr_temp, exist_ok=True)
            nome_safe = re.sub(r"[^A-Za-z0-9_\-]", "_", cliente["nome"])[:40]
            if bytes_ctr_principal:
                caminho_ctr = os.path.join(pasta_ctr_temp, f"CTR_{nome_safe}_{digitos}.pdf")
                with open(caminho_ctr, "wb") as f_ctr:
                    f_ctr.write(bytes_ctr_principal)
                resultado["ctr_arquivo"] = caminho_ctr
            else:
                caminho_png = os.path.join(pasta_ctr_temp, f"CTR_{nome_safe}_{digitos}.png")
                aba_detalhes.screenshot(path=caminho_png)
                resultado["ctr_arquivo"] = caminho_png

        txt_inicial_unificado = "\n\n".join(textos_iniciais).strip()
        txt_ctr_unificado = "\n\n".join(textos_ctrs).strip()

        if txt_inicial_unificado:
            resultado.update(_interpretar_peticao_inicial_agro(txt_inicial_unificado, cliente["nome"]))
        if txt_ctr_unificado:
            m_av = re.search(
                r"(?:avalia[çc][ãa]o|valor\s+do\s+bem|valor\s+da\s+garantia)[^R\$]{0,40}(R\$\s*[\d\.,]+)",
                txt_ctr_unificado,
                re.IGNORECASE,
            )
            if m_av:
                resultado["avaliacao_recente"] = m_av.group(1).strip()

        if (txt_inicial_unificado or txt_ctr_unificado) and ia_google is not None and ia_google.ia_disponivel():
            print("  [IA GEMINI] Extraindo Devedor, Avalista, Garantia e Avaliação dos documentos...")
            dados_ia = ia_google.extrair_dados_iniciais_agro_ia(
                txt_inicial_unificado,
                txt_ctr_unificado,
                cliente["nome"],
            )
            if dados_ia:
                resultado.update(dados_ia)
                print(
                    f"  [IA GEMINI OK] Devedor: {resultado.get('devedor_principal')} | "
                    f"Avalista: {resultado.get('avalista')} | "
                    f"Garantia: {str(resultado.get('garantia'))[:70]}..."
                )
    except Exception as e_doc:
        print(f"  [AVISO PJE AGRO] Falha ao ler Petição Inicial / CTR de {numero_processo}: {e_doc}")
        if isinstance(e_doc, TimeoutError):
            campos_incompletos = resultado.setdefault("campos_incompletos", [])
            if "extração do PDF (Petição Inicial/CTR)" not in campos_incompletos:
                campos_incompletos.append("extração do PDF (Petição Inicial/CTR)")

    if aba_detalhes != page and not aba_detalhes.is_closed():
        try:
            aba_detalhes.close()
        except Exception:
            pass
    _focar_aba_segura(page.context, page)

    print(
        f"  [PJE COLETA] Processo {numero_processo} | Réus: {resultado.get('reus') or '-'} | "
        f"Valor Causa: {resultado.get('valor_causa') or '-'} | "
        f"Status/Atividade (12): {resultado.get('status_numero') or '-'} | "
        f"Devedor: {resultado.get('devedor_principal') or '-'} | "
        f"Avalista: {resultado.get('avalista') or '-'} | "
        f"Garantia: {resultado.get('garantia') or '-'} | "
        f"Avaliação CTR: {resultado.get('avaliacao_recente') or '-'}"
    )

    return resultado


def _interpretar_documentos_agro_cb(texto_combinado: str, cliente: str = "") -> dict:
    """Combina extração por regex e IA Gemini para preencher campos da inicial/CTR nos sistemas não-PJe."""
    dados = _interpretar_peticao_inicial_agro(texto_combinado, cliente)
    if texto_combinado:
        m_val = re.search(
            r"(?:valor\s+da\s+causa|d[áa]-se\s+[àa]\s+causa\s+o\s+valor\s+de)[:\s]*R\$\s*([\d\.,]+)",
            texto_combinado,
            re.IGNORECASE,
        )
        if m_val:
            dados["valor_causa"] = f"R$ {m_val.group(1).strip()}"
        m_av = re.search(
            r"(?:avalia[çc][ãa]o|valor\s+do\s+bem|valor\s+da\s+garantia)[^R\$]{0,40}(R\$\s*[\d\.,]+)",
            texto_combinado,
            re.IGNORECASE,
        )
        if m_av:
            dados["avaliacao_recente"] = m_av.group(1).strip()

    if texto_combinado and ia_google is not None and ia_google.ia_disponivel():
        try:
            dados_ia = ia_google.extrair_dados_iniciais_agro_ia(texto_combinado, "", cliente)
            if isinstance(dados_ia, dict):
                for k, v in dados_ia.items():
                    if v:
                        dados[k] = v
        except Exception as e_ia:
            print(f"  [AVISO IA AGRO] Falha ao interpretar documento via Gemini: {e_ia}")
    return dados


ESTADOS_CONSULTA_AGRO = (
    "não implementado",
    "seletor não localizado",
    "falha de autenticação",
    "consulta não encontrada",
    "timeout",
    "consultado",
)


def _classificar_diagnostico_processo_agro(
    num_proc: str,
    sistema: str,
    uf: str,
    dados_sis: dict,
) -> dict:
    """
    Padroniza o diagnóstico por processo sempre com numero_processo, sistema, uf,
    etapa (preparação/navegação/coleta/homologação), estado e motivo.
    """
    dados_sis = dados_sis or {}
    sis_up = str(sistema or dados_sis.get("sistema_usado") or "DESCONHECIDO").strip().upper()
    uf_up = str(uf or "-").strip().upper()
    bolinha = dados_sis.get("bolinha_whom") or "Normal / Não aplicável"
    campos_inc = list(dados_sis.get("campos_incompletos") or [])
    encontrado = bool(dados_sis.get("encontrado"))

    if encontrado:
        etapa = str(dados_sis.get("etapa") or "coleta").strip()
        if campos_inc:
            motivo = (
                f"Consultado no {sis_up} ({uf_up}) com coleta incompleta "
                f"(campos pendentes: {', '.join(campos_inc)})"
            )
        else:
            motivo = f"Processo {num_proc} consultado com sucesso no {sis_up} ({uf_up})"
        return {
            "numero_processo": num_proc or "-",
            "sistema": sis_up,
            "uf": uf_up,
            "etapa": etapa,
            "estado": "consultado",
            "motivo": motivo,
            "bolinha_whom": bolinha,
            "encontrado": True,
            "campos_incompletos": campos_inc,
        }

    motivo_bruto = str(
        dados_sis.get("motivo")
        or dados_sis.get("motivo_erro")
        or dados_sis.get("erro")
        or f"Processo {num_proc} não analisado no {sis_up} ({uf_up})"
    ).strip()
    low = motivo_bruto.lower()

    estado_explicito = str(dados_sis.get("estado_consulta") or "").strip().lower()
    etapa_explicita = str(dados_sis.get("etapa") or "").strip().lower()

    if estado_explicito in ESTADOS_CONSULTA_AGRO:
        estado = estado_explicito
        etapa = etapa_explicita or "navegação"
        motivo = motivo_bruto
    elif (
        dados_sis.get("nao_analisado")
        or sis_up == "DESCONHECIDO"
        or any(
            k in low
            for k in (
                "não implementado",
                "nao implementado",
                "homologação",
                "homologacao",
                "módulo extrator",
                "modulo extrator",
                "indisponível — preparo manual",
                "indisponivel — preparo manual",
                "desmarcado no filtro",
                "uf não identificada",
                "uf nao identificada",
                "não é pje",
                "nao e pje",
                "interrompida",
                "parado",
            )
        )
    ):
        estado = "não implementado"
        if "homolog" in low:
            etapa = "homologação"
        elif any(k in low for k in ("interrompida", "parado")):
            etapa = "navegação"
        else:
            etapa = "preparação"
        if "não é pje" in low or "nao e pje" in low:
            motivo = (
                f"Extrator automático para {sis_up} ({uf_up}) ainda não implementado/homologado "
                f"(requer mapeamento de seletores e homologação)"
            )
        else:
            motivo = motivo_bruto
    elif any(k in low for k in ("timeout", "tempo limite", "tempo esgotado", "demorou mais de", "excedeu")):
        estado = "timeout"
        etapa = (
            "coleta"
            if any(k in low for k in ("detalhes", "documento", "pdf", "timeline", "capa", "petição", "peticao", "ctr"))
            else "navegação"
        )
        motivo = motivo_bruto
    elif any(
        k in low
        for k in (
            "seletor",
            "campo",
            "botão",
            "botao",
            "tela de consulta",
            "capa do processo",
            "bolinha amarela",
            "bolinha vermelha",
            "falha ao abrir",
            "painel",
            "tabela",
            "link do processo",
            "aba de detalhes",
        )
    ):
        estado = "seletor não localizado"
        etapa = (
            "coleta"
            if any(k in low for k in ("capa", "detalhes", "tabela", "documento", "painel", "valor da causa", "polo passivo", "timeline"))
            else "navegação"
        )
        motivo = motivo_bruto
    elif any(
        k in low
        for k in (
            "não localizado",
            "nao localizado",
            "não encontrado",
            "nao encontrado",
            "não existem informações",
            "nenhum processo",
            "cnj inválido",
            "cnj invalido",
        )
    ):
        estado = "consulta não encontrada"
        etapa = "preparação" if ("cnj inválido" in low or "cnj invalido" in low) else "coleta"
        motivo = motivo_bruto
    elif any(k in low for k in ("erro", "falha")):
        estado = "seletor não localizado"
        etapa = "navegação"
        motivo = motivo_bruto
    else:
        estado = "consulta não encontrada"
        etapa = "coleta"
        motivo = motivo_bruto

    return {
        "numero_processo": num_proc or "-",
        "sistema": sis_up,
        "uf": uf_up,
        "etapa": etapa_explicita or etapa,
        "estado": estado,
        "motivo": motivo,
        "bolinha_whom": bolinha,
        "encontrado": False,
        "campos_incompletos": campos_inc,
    }


def consultar_processo_agro_por_sistema(
    context,
    num_proc: str,
    uf: str,
    cli: dict,
    pasta_ctr_temp: str,
    sistemas_habilitados: set = None,
    stop_event=None,
    aguardar_retomada_cb=None,
    retomar_event=None,
    forcar_indisponiveis: bool = False,
) -> dict:
    """
    Roteia a consulta do dossiê AGRO para o sistema do tribunal (PJE, ESAJ, PROJUDI, EPROC),
    aplicando fallback SP/AL (e-SAJ -> Eproc) e devolvendo diagnóstico padronizado por processo.
    """
    servicos = _obter_servicos_agro()
    sistema_base = servicos.MAPA_SISTEMA_POR_UF.get(uf, "pje").lower() if uf not in ("N/I", "STJ") else "desconhecido"
    digitos_num_proc = _extrair_apenas_digitos_agro(num_proc)
    grau_consulta = "2" if len(digitos_num_proc) == 20 and digitos_num_proc.endswith("0000") else "1"

    def _finalizar_retorno(raw: dict, sis_ref: str) -> dict:
        diag = _classificar_diagnostico_processo_agro(num_proc, sis_ref, uf, raw)
        out = dict(raw)
        out.setdefault("grau", grau_consulta)
        out["numero_processo"] = diag["numero_processo"]
        out["sistema_usado"] = diag["sistema"]
        out["sistema"] = diag["sistema"]
        out["uf"] = diag["uf"]
        out["etapa"] = diag["etapa"]
        out["estado"] = diag["estado"]
        out["motivo"] = diag["motivo"]
        out["bolinha_whom"] = diag["bolinha_whom"]
        out["campos_incompletos"] = diag["campos_incompletos"]
        out["nao_analisado"] = diag["estado"] == "não implementado"
        out["falha"] = (not diag["encontrado"]) and (diag["estado"] != "não implementado")
        return out

    if sistema_base == "desconhecido":
        return _finalizar_retorno(
            {
                "encontrado": False,
                "sistema_usado": "DESCONHECIDO",
                "nao_analisado": True,
                "etapa": "preparação",
                "estado_consulta": "não implementado",
                "motivo": f"UF não identificada para o processo {num_proc} ({uf}) — tribunal não mapeado",
                "bolinha_whom": "Normal / Não aplicável",
                "campos_incompletos": [],
            },
            "DESCONHECIDO",
        )

    candidatos = ["esaj", "eproc"] if uf in ("SP", "AL") else [sistema_base]
    if sistemas_habilitados is not None:
        candidatos = [s for s in candidatos if s.upper() in sistemas_habilitados]
        if not candidatos:
            return _finalizar_retorno(
                {
                    "encontrado": False,
                    "sistema_usado": sistema_base.upper(),
                    "nao_analisado": True,
                    "etapa": "preparação",
                    "estado_consulta": "não implementado",
                    "motivo": f"Sistema {sistema_base.upper()} ({uf}) desmarcado no filtro de sistemas",
                    "bolinha_whom": "Normal / Não aplicável",
                    "campos_incompletos": [],
                },
                sistema_base.upper(),
            )

    candidatos = [
        sistema
        for sistema in candidatos
        if grau_consulta in servicos._graus_disponiveis_sistema(sistema, uf, num_proc)
    ]
    if not candidatos:
        return _finalizar_retorno(
            {
                "encontrado": False,
                "sistema_usado": sistema_base.upper(),
                "nao_analisado": True,
                "etapa": "preparação",
                "estado_consulta": "não implementado",
                "motivo": (
                    f"Nenhum sistema habilitado para {uf} consulta processo de "
                    f"{grau_consulta}º grau ({num_proc})."
                ),
                "bolinha_whom": "Normal / Não aplicável",
                "campos_incompletos": [],
            },
            sistema_base.upper(),
        )

    extratores_nao_pje = {
        "esaj": consultar_processo_esaj_agro,
        "projudi": consultar_processo_projudi_agro,
        "eproc": consultar_processo_eproc_agro,
    }

    ultima_falha = None
    for idx_cand, sis_cand in enumerate(candidatos):
        if stop_event and stop_event.is_set():
            ultima_falha = _finalizar_retorno(
                {
                    "encontrado": False,
                    "sistema_usado": sis_cand.upper(),
                    "nao_analisado": True,
                    "etapa": "navegação",
                    "estado_consulta": "não implementado",
                    "motivo": f"Consulta interrompida pelo operador antes de analisar {num_proc} no {sis_cand.upper()} ({uf})",
                    "bolinha_whom": "Normal / Não aplicável",
                    "campos_incompletos": [],
                },
                sis_cand.upper(),
            )
            break

        sis_up = sis_cand.upper()
        if sis_cand != "pje" and extratores_nao_pje.get(sis_cand) is None:
            ultima_falha = _finalizar_retorno(
                {
                    "encontrado": False,
                    "sistema_usado": sis_up,
                    "nao_analisado": True,
                    "etapa": "homologação",
                    "estado_consulta": "não implementado",
                    "motivo": f"Extrator {sis_up} ({uf}) não implementado/carregado no módulo — pendente homologação",
                    "bolinha_whom": "Normal / Não aplicável",
                    "campos_incompletos": [],
                },
                sis_up,
            )
            if idx_cand + 1 < len(candidatos):
                print(f"  [AGRO {uf}] Extrator {sis_up} indisponível; tentando {candidatos[idx_cand + 1].upper()}...")
                continue
            return ultima_falha

        pg_sis = None
        try:
            termo_whom, filtro_whom, cand_whom = servicos._obter_parametros_acesso_whom(sis_cand, uf, grau_consulta)
            pg_sis = servicos.acessar_portal_whom(
                context,
                termo_whom,
                filtro_extra=filtro_whom,
                forcar_indisponiveis=forcar_indisponiveis,
                sistema=sis_cand,
                uf=uf,
                grau=grau_consulta,
                numero_processo=num_proc,
                cliente=cli.get("nome", ""),
                fluxo="AGRO",
                candidatos_adicionais=cand_whom,
            )

            if pg_sis in ("STATUS_AMARELO", "STATUS_VERMELHO"):
                if pg_sis == "STATUS_AMARELO":
                    tag_bolinha = "Bolinha Amarela/Laranja (Instabilidade no Whom)"
                    motivo_bolinha = f"Bolinha Amarela no Whom: {termo_whom} com instabilidade na etapa de navegação"
                else:
                    tag_bolinha = "Bolinha Vermelha (Indisponível no Whom)"
                    motivo_bolinha = f"Bolinha Vermelha no Whom: {termo_whom} indisponível na etapa de navegação"

                print(f"  [WHOM - {tag_bolinha.upper()}] {cli['nome']} | {num_proc} -> {motivo_bolinha}")
                evidencia_whom = getattr(pg_sis, "evidencia", None) or {}
                ultima_falha = _finalizar_retorno(
                    {
                        "encontrado": False,
                        "sistema_usado": sis_up,
                        "etapa": "navegação",
                        "estado_consulta": "seletor não localizado",
                        "motivo": motivo_bolinha,
                        "bolinha_whom": tag_bolinha,
                        "campos_incompletos": [],
                        "evidencia_txt": evidencia_whom.get("txt", ""),
                        "evidencia_print": evidencia_whom.get("png", ""),
                    },
                    sis_up,
                )
                if idx_cand + 1 < len(candidatos):
                    print(f"  [AGRO {uf}] {sis_up} indisponível no Whom; tentando {candidatos[idx_cand + 1].upper()}...")
                    continue
                return ultima_falha

            if pg_sis == "STATUS_SEM_TRIBUNAL":
                ultima_falha = _finalizar_retorno(
                    {
                        "encontrado": False,
                        "sistema_usado": sis_up,
                        "nao_analisado": True,
                        "etapa": "navegação",
                        "estado_consulta": "não implementado",
                        "motivo": f"{sis_up} {uf} marcado como inexistente no Whom; consulta ignorada.",
                        "bolinha_whom": "Normal / Não aplicável",
                        "campos_incompletos": [],
                    },
                    sis_up,
                )
                if idx_cand + 1 < len(candidatos):
                    print(f"  [AGRO {uf}] {sis_up} não existe no Whom; tentando {candidatos[idx_cand + 1].upper()}...")
                    continue
                return ultima_falha

            if not pg_sis:
                motivo_whom = f"Falha na navegação ao abrir portal {termo_whom} no Whom"
                ultima_falha = _finalizar_retorno(
                    {
                        "encontrado": False,
                        "sistema_usado": sis_up,
                        "etapa": "navegação",
                        "estado_consulta": "seletor não localizado",
                        "motivo": motivo_whom,
                        "bolinha_whom": "Normal / Não aplicável",
                        "campos_incompletos": [],
                    },
                    sis_up,
                )
                if idx_cand + 1 < len(candidatos):
                    print(f"  [AGRO {uf}] Falha ao abrir {sis_up}; tentando {candidatos[idx_cand + 1].upper()}...")
                    continue
                return ultima_falha

            if sis_cand == "pje":
                dados = consultar_processo_pje_agro(
                    pg_sis,
                    num_proc,
                    uf,
                    cli,
                    pasta_ctr_temp,
                    stop_event=stop_event,
                    aguardar_retomada_cb=aguardar_retomada_cb,
                    retomar_event=retomar_event,
                    grau=grau_consulta,
                )
            elif sis_cand == "esaj":
                dados = consultar_processo_esaj_agro(
                    pg_sis,
                    num_proc,
                    uf,
                    grau=grau_consulta,
                    cliente=cli["nome"],
                    pasta_ctrs=pasta_ctr_temp,
                    interpretar_peticao_cb=_interpretar_documentos_agro_cb,
                    servicos=servicos,
                )
            elif sis_cand == "projudi":
                dados = consultar_processo_projudi_agro(
                    pg_sis,
                    num_proc,
                    uf,
                    grau=grau_consulta,
                    cliente=cli["nome"],
                    pasta_ctrs=pasta_ctr_temp,
                    interpretar_peticao_cb=_interpretar_documentos_agro_cb,
                    servicos=servicos,
                    aguardar_retomada_cb=aguardar_retomada_cb,
                    retomar_event=retomar_event,
                    stop_event=stop_event,
                )
            else:
                dados = consultar_processo_eproc_agro(
                    pg_sis,
                    num_proc,
                    uf,
                    grau=grau_consulta,
                    cliente=cli["nome"],
                    pasta_ctrs=pasta_ctr_temp,
                    interpretar_peticao_cb=_interpretar_documentos_agro_cb,
                    servicos=servicos,
                )

            if dados.get("encontrado"):
                campos_inc = list(dados.get("campos_incompletos") or [])
                for obg in ("reus", "valor_causa", "status_numero"):
                    if not dados.get(obg) and obg not in campos_inc:
                        campos_inc.append(obg)
                dados["campos_incompletos"] = campos_inc
                return _finalizar_retorno(dados, sis_up)

            motivo_nl = dados.get("motivo_erro") or dados.get("erro") or f"Processo {num_proc} não localizado no {sis_up} ({uf})"
            dados_falha = dict(dados)
            dados_falha["encontrado"] = False
            dados_falha["motivo"] = str(motivo_nl)
            ultima_falha = _finalizar_retorno(dados_falha, sis_up)
            if idx_cand + 1 < len(candidatos):
                print(f"  [AGRO {uf}] Processo não localizado no {sis_up}; tentando {candidatos[idx_cand + 1].upper()}...")
                continue
        except Exception as e_sis:
            msg_sis = f"Erro {sis_up}/Whom no processo {num_proc} ({cli['nome']}): {e_sis}"
            print(f"  [ERRO {sis_up}] {msg_sis}")
            ultima_falha = _finalizar_retorno(
                {
                    "encontrado": False,
                    "sistema_usado": sis_up,
                    "motivo": str(e_sis),
                    "bolinha_whom": "Normal / Não aplicável",
                    "campos_incompletos": [],
                    "excecao": msg_sis,
                },
                sis_up,
            )
            if idx_cand + 1 < len(candidatos):
                print(f"  [AGRO {uf}] Falha no {sis_up}; tentando {candidatos[idx_cand + 1].upper()}...")
                continue
        finally:
            try:
                if pg_sis and not isinstance(pg_sis, str) and not pg_sis.is_closed():
                    pg_sis.close()
            except Exception:
                pass

    return ultima_falha or _finalizar_retorno(
        {
            "encontrado": False,
            "sistema_usado": sistema_base.upper(),
            "motivo": f"Processo {num_proc} não localizado",
            "bolinha_whom": "Normal / Não aplicável",
            "campos_incompletos": [],
        },
        sistema_base.upper(),
    )


# =============================================================================
# PREENCHIMENTO DO MODELO WORD (.DOCX) E SALVAMENTO NA REDE
# =============================================================================
def _substituir_marcadores_texto(texto: str, mapa: dict) -> str:
    novo = texto
    for k, v in mapa.items():
        novo = novo.replace(f"({k})", str(v if v is not None else ""))
    return novo


def _preencher_paragrafo_preservando_estilo(paragrafo, mapa: dict):
    if not paragrafo.text:
        return
    if any(f"({k})" in paragrafo.text for k in mapa):
        texto_atualizado = _substituir_marcadores_texto(paragrafo.text, mapa)
        if paragrafo.runs:
            paragrafo.runs[0].text = texto_atualizado
            for r in paragrafo.runs[1:]:
                r.text = ""
        else:
            paragrafo.text = texto_atualizado


def _escrever_celula_preservando_estilo(cell, valor: str):
    txt = str(valor if valor is not None else "")
    if not cell.paragraphs:
        cell.text = txt
        return
    p0 = cell.paragraphs[0]
    if p0.runs:
        p0.runs[0].text = txt
        for r in p0.runs[1:]:
            r.text = ""
    else:
        p0.text = txt
    for p_extra in cell.paragraphs[1:]:
        for r in p_extra.runs:
            r.text = ""


def _celulas_unicas_linha(row) -> list:
    unicas = []
    vistos = set()
    for cell in row.cells:
        if id(cell._tc) not in vistos:
            vistos.add(id(cell._tc))
            unicas.append(cell)
    return unicas


def _copiar_linha_tabela(tabela, idx_modelo: int):
    tr_modelo = tabela.rows[idx_modelo]._tr
    tr_novo = copy.deepcopy(tr_modelo)
    tr_modelo.addnext(tr_novo)
    return tabela.rows[idx_modelo + 1]


def _coletar_todas_tabelas_docx(doc) -> list:
    """Coleta todas as tabelas do documento na ordem do XML (topo, aninhadas e content controls)."""
    tabelas = []
    vistos = set()
    for tbl_el in doc.element.body.iter(qn("w:tbl")):
        if id(tbl_el) in vistos:
            continue
        vistos.add(id(tbl_el))
        tabelas.append(Table(tbl_el, doc))
    return tabelas


def _localizar_tabela_por_cabecalho(
    tabelas: list,
    palavras_obrigatorias: tuple,
    palavras_complementares: tuple,
    fallback_idx: int = None,
):
    """
    Localiza a tabela pelo texto da linha de cabeçalho e devolve (tabela, idx_linha_dados).
    Evita erro quando existem tabelas de cabeçalho/cliente antes das tabelas principais.
    """
    for tab in tabelas:
        for r_idx, row in enumerate(tab.rows):
            txt_norm = _normalizar_para_comparacao_agro(
                " ".join(c.text for c in _celulas_unicas_linha(row))
            )
            if not txt_norm:
                continue
            tem_obrig = all(p in txt_norm for p in palavras_obrigatorias)
            tem_comp = any(p in txt_norm for p in palavras_complementares)
            if tem_obrig and tem_comp:
                idx_dados = r_idx + 1
                if idx_dados >= len(tab.rows):
                    tab.add_row()
                return tab, idx_dados

    if fallback_idx is not None and fallback_idx < len(tabelas):
        tab = tabelas[fallback_idx]
        idx_dados = 1 if len(tab.rows) > 1 else 0
        return tab, idx_dados

    return None, None


def _op_do_dossie(operacoes: list, dos: dict) -> dict:
    """
    Liga um dossiê à operação cujo 'Último dossiê' (PCJ) é o código do próprio dossiê.
    Sem correspondência exata, usa a única operação ajuizada (se existir somente uma).
    """
    operacoes = operacoes or []
    cod = str((dos or {}).get("dossie", "") or "").strip()
    if cod:
        for op in operacoes:
            if str(op.get("ultimo_dossie", "") or "").strip() == cod:
                return op
    ajuizadas = [op for op in operacoes if op.get("ajuizada") == "Sim"]
    if len(ajuizadas) == 1:
        return ajuizadas[0]
    return {}


def gerar_relatorio_word_agro(
    caminho_modelo_docx: str,
    cliente: dict,
    operacoes: list,
    dossies_completos: list,
    filtro_uf: str = "TODOS",
) -> str:
    r"""
    Preenche o arquivo modelo Word com:
    - Tabela OPERAÇÕES/GARANTIAS DO SANTANDER: campos 1 a 7
    - Tabela AÇÕES ATIVAS: Dossiê (8), Operação/Produto, Tipo de Ação (9), Réus/Executados (10),
      Valor da Causa (11), Status do Processo (12) — em ordem para 1 ou N dossiês
    - Bloco ANDAMENTO PROCESSUAL: Ação (12), Número do Processo (14), Data da distribuição (13)
    Salva na pasta \\pandora\...\PROCESSOS\<INICIAL>\<NOME CLIENTE>\RELATORIO JURIDICO <NOME CLIENTE>.docx
    """
    if not caminho_modelo_docx or not os.path.exists(caminho_modelo_docx):
        raise FileNotFoundError(f"Arquivo modelo Word não encontrado: {caminho_modelo_docx}")

    salvar_config_agro(caminho_modelo_docx=caminho_modelo_docx)
    doc = docx.Document(caminho_modelo_docx)

    primeiro_dos = dossies_completos[0] if dossies_completos else {}
    primeira_op = operacoes[0] if operacoes else {}

    mapa_geral = {
        "1": primeira_op.get("operacao", ""),
        "2": primeira_op.get("produto", ""),
        "3": primeiro_dos.get("devedor_principal") or cliente["nome"],
        "4": primeiro_dos.get("avalista", "Não consta"),
        "5": primeiro_dos.get("garantia", "Não consta"),
        "6": primeiro_dos.get("avaliacao_recente", ""),
        "7": primeira_op.get("ajuizada", "Sim" if dossies_completos else "Não"),
        "8": primeiro_dos.get("dossie", ""),
        "9": primeiro_dos.get("operacao_produto", ""),
        "10": primeiro_dos.get("reus", ""),
        "11": primeiro_dos.get("valor_causa", ""),
        "12": primeiro_dos.get("status_numero", ""),
        "13": primeiro_dos.get("data_distribuicao", ""),
        "14": primeiro_dos.get("processo", ""),
    }

    todas_tabelas = _coletar_todas_tabelas_docx(doc)

    # 1) Tabela OPERAÇÕES/GARANTIAS DO SANTANDER
    tab1, idx_dados_t1 = _localizar_tabela_por_cabecalho(
        todas_tabelas,
        palavras_obrigatorias=("OPERACAO",),
        palavras_complementares=("PRODUTO", "DEVEDOR", "AVALISTA", "GARANTIA"),
        fallback_idx=0 if len(todas_tabelas) >= 1 else None,
    )

    if tab1 is not None:
        if operacoes:
            itens_tab1 = []
            for op in operacoes:
                dos_op = next((d for d in dossies_completos if _op_do_dossie(operacoes, d) is op), {})
                itens_tab1.append({
                    "operacao": op.get("operacao", ""),
                    "produto": op.get("produto", ""),
                    "devedor_principal": dos_op.get("devedor_principal") or cliente["nome"],
                    "avalista": dos_op.get("avalista", ""),
                    "garantia": dos_op.get("garantia", ""),
                    "avaliacao_recente": dos_op.get("avaliacao_recente", ""),
                    "ajuizada": op.get("ajuizada") or ("Sim" if dos_op else "Não"),
                })
        else:
            itens_tab1 = dossies_completos if dossies_completos else [
                {
                    "operacao": "",
                    "produto": "",
                    "devedor_principal": cliente["nome"],
                    "avalista": "",
                    "garantia": "",
                    "avaliacao_recente": "",
                    "ajuizada": "Não",
                }
            ]

        for i_item, item in enumerate(itens_tab1):
            row = (
                tab1.rows[idx_dados_t1 + i_item]
                if (idx_dados_t1 + i_item) < len(tab1.rows)
                else _copiar_linha_tabela(tab1, idx_dados_t1)
            )
            celulas = _celulas_unicas_linha(row)
            valores_t1 = [
                item.get("operacao") or primeira_op.get("operacao", ""),
                item.get("produto") or primeira_op.get("produto", ""),
                item.get("devedor_principal") or cliente["nome"],
                item.get("avalista", ""),
                item.get("garantia", ""),
                item.get("avaliacao_recente", ""),
                item.get("ajuizada") or ("Sim" if dossies_completos else "Não"),
            ]
            for c_idx, val in enumerate(valores_t1):
                if c_idx < len(celulas):
                    _escrever_celula_preservando_estilo(celulas[c_idx], str(val or ""))

    # 2) Tabela AÇÕES ATIVAS
    tab2, idx_dados_t2 = _localizar_tabela_por_cabecalho(
        todas_tabelas,
        palavras_obrigatorias=("DOSSIE",),
        palavras_complementares=("REUS", "EXECUTADOS", "VALOR DA CAUSA", "STATUS DO PROCESSO", "TIPO DE ACAO"),
        fallback_idx=1 if len(todas_tabelas) >= 2 else None,
    )

    if tab2 is not None and dossies_completos:
        for i_dos, dos in enumerate(dossies_completos):
            row = (
                tab2.rows[idx_dados_t2 + i_dos]
                if (idx_dados_t2 + i_dos) < len(tab2.rows)
                else _copiar_linha_tabela(tab2, idx_dados_t2)
            )
            celulas = _celulas_unicas_linha(row)
            valores_t2 = [
                dos.get("dossie", ""),
                dos.get("operacao_produto", ""),
                dos.get("tipo_acao", ""),
                dos.get("reus", ""),
                dos.get("valor_causa", ""),
                dos.get("status_numero", ""),
            ]
            for c_idx, val in enumerate(valores_t2):
                if c_idx < len(celulas):
                    _escrever_celula_preservando_estilo(celulas[c_idx], str(val or ""))

    # 3) Substitui marcadores (1)..(14) em outras tabelas (ex.: cabeçalho superior) e nos parágrafos
    for tab_out in todas_tabelas:
        if tab_out is tab1 or tab_out is tab2:
            continue
        for row in tab_out.rows:
            for cell in _celulas_unicas_linha(row):
                for p_cell in cell.paragraphs:
                    _preencher_paragrafo_preservando_estilo(p_cell, mapa_geral)

    for p in doc.paragraphs:
        _preencher_paragrafo_preservando_estilo(p, mapa_geral)

    for txbx in doc.element.body.iter(qn("w:txbxContent")):
        for p_el in txbx.iter(qn("w:p")):
            p_box = docx.text.paragraph.Paragraph(p_el, doc)
            _preencher_paragrafo_preservando_estilo(p_box, mapa_geral)

    if len(dossies_completos) > 1:
        for dos_extra in dossies_completos[1:]:
            doc.add_paragraph("")
            doc.add_paragraph("Processo Principal (Adicional)")
            doc.add_paragraph(f"Ação: {dos_extra.get('status_numero', '')}")
            doc.add_paragraph(f"Número do Processo: {dos_extra.get('processo', '')}")
            doc.add_paragraph(f"Data da distribuição: {dos_extra.get('data_distribuicao', '')}")

    svc = _obter_servicos_agro()
    nome_upper = re.sub(r'[\\/*?:"<>|]', "", cliente["nome"].strip()).upper()
    inicial = nome_upper[0] if nome_upper else "A"
    pasta_inicial = os.path.join(svc.CAMINHO_PROCESSOS_BASE, inicial)
    pasta_cliente = None

    # 1) Verifica mapeamento fixo salvo anteriormente
    if hasattr(svc, "_obter_pasta_mapeada"):
        pasta_cliente = svc._obter_pasta_mapeada(cliente["nome"], cliente.get("cpf_cnpj", ""), "AGRO")

    # 2) Procura na pasta da rede pela letra inicial / CNPJ
    if not pasta_cliente and os.path.isdir(pasta_inicial):
        for sub in os.listdir(pasta_inicial):
            cam_sub = os.path.join(pasta_inicial, sub)
            if os.path.isdir(cam_sub):
                if _normalizar_texto_agro(sub) == _normalizar_texto_agro(nome_upper) or (
                    cliente["digitos"] and cliente["digitos"] in _extrair_apenas_digitos_agro(sub)
                ):
                    pasta_cliente = cam_sub
                    break

    # 3) Se não encontrou pasta existente (e não é modo teste), pede ao usuário localizar e fixa no JSON
    if not pasta_cliente and not svc.AMBIENTE_TESTE and hasattr(svc, "_obter_callback_pasta_cliente"):
        cb_pasta = svc._obter_callback_pasta_cliente()
        if callable(cb_pasta):
            try:
                escolhida = cb_pasta(cliente["nome"], cliente.get("cpf_cnpj", ""), "AGRO")
                if escolhida and os.path.isdir(escolhida):
                    pasta_cliente = escolhida
                    if hasattr(svc, "_salvar_pasta_mapeada"):
                        svc._salvar_pasta_mapeada(cliente["nome"], cliente.get("cpf_cnpj", ""), "AGRO", escolhida)
            except Exception:
                pass

    if pasta_cliente:
        os.makedirs(pasta_cliente, exist_ok=True)
    elif os.path.isdir(pasta_inicial):
        pasta_cliente = os.path.join(pasta_inicial, nome_upper)
        os.makedirs(pasta_cliente, exist_ok=True)
    else:
        pasta_cliente = os.path.join(os.path.dirname(os.path.abspath(__file__)), "saida_agro_local", inicial, nome_upper)
        os.makedirs(pasta_cliente, exist_ok=True)

    prefixo = "TESTE - " if _obter_servicos_agro().AMBIENTE_TESTE else ""
    sufixo_uf = f" - UF {filtro_uf}" if filtro_uf != "TODOS" else ""
    nome_arquivo = f"{prefixo}RELATORIO JURIDICO {nome_upper}{sufixo_uf}.docx"

    # Em modo TESTE, salva na pasta local word_teste em vez da rede
    if _obter_servicos_agro().AMBIENTE_TESTE:
        caminho_final = os.path.join(PASTA_WORD_TESTE, nome_arquivo)
    else:
        caminho_final = os.path.join(pasta_cliente, nome_arquivo)

    if os.path.exists(caminho_final):
        try:
            os.remove(caminho_final)
        except Exception:
            pass

    doc.save(caminho_final)
    print(f"  [WORD AGRO SALVO] {caminho_final}")
    return caminho_final


def _salvar_cliente_agro_na_hora(
    caminho_modelo_docx: str,
    cli: dict,
    chave_cli: str,
    operacoes: list,
    dossies_completos: list,
    data_hoje_formatada: str,
    sucessos_agro: list,
    erros_agro: list,
    erros_detalhados_agro: list = None,
    gravar_checkpoint: bool = True,
    filtro_uf: str = "TODOS",
) -> str | None:
    """Salva o documento Word e, se não houver pendências/falhas, grava o checkpoint do cliente."""
    try:
        arq_salvo = gerar_relatorio_word_agro(
            caminho_modelo_docx,
            cli,
            operacoes,
            dossies_completos,
            filtro_uf=filtro_uf,
        )
        registrar_documento_gerado_agro(arq_salvo, data_hoje_formatada)
        if gravar_checkpoint:
            salvar_checkpoint_agro(chave_cli, data_hoje_formatada)
            print(f"  [SALVO ANTES DO PRÓXIMO] {cli['nome']} -> {arq_salvo}")
        else:
            print(f"  [SALVO PARCIAL - SEM CHECKPOINT] {cli['nome']} -> {arq_salvo}")
        sucessos_agro.append({
            "cpf_cnpj": cli["cpf_cnpj"],
            "nome": cli["nome"],
            "arquivo": arq_salvo,
            "status": "CONCLUÍDO" if gravar_checkpoint else "PARCIAL (PENDENTE REPROCESSAMENTO)",
        })
        return arq_salvo
    except Exception as e_w:
        msg_w = f"Erro ao salvar Word de {cli['nome']}: {e_w}"
        print(f"  [ERRO WORD] {msg_w}")
        erros_agro.append(msg_w)

        procs_str = ", ".join(d.get("processo", "") for d in (dossies_completos or []) if d.get("processo")) or "N/A"

        _salvar_diagnostico_agro(
            sistema="WORD",
            uf="-",
            grau="1",
            numero_processo=procs_str,
            cliente=cli["nome"],
            motivo=f"Erro ao salvar relatório Word: {e_w}",
            page=None,
            fluxo="AGRO",
            etapa="coleta",
            estado="seletor não localizado",
            bolinha_whom="Normal / Não aplicável",
        )

        if erros_detalhados_agro is not None:
            erros_detalhados_agro.append({
                "cliente": cli["nome"],
                "cpf_cnpj": cli.get("cpf_cnpj", "N/I"),
                "numero_processo": procs_str,
                "sistema": "WORD",
                "uf": "-",
                "etapa": "coleta",
                "estado": "seletor não localizado",
                "bolinha_whom": "Normal / Não aplicável",
                "motivo": f"Erro ao salvar relatório Word: {e_w}",
            })
        return None


# =============================================================================
# RELATÓRIO FINAL AGRO (CLIENTES REGISTRADOS, TOTAL DE ERROS E DETALHAMENTO)
# =============================================================================
def gerar_relatorio_final_agro(
    pendentes_preparo: list,
    sucessos_agro: list,
    erros_agro: list,
    clientes_registrados: list = None,
    erros_detalhados: list = None,
    datas_filtradas: str = "",
    inicio_execucao: datetime = None,
    resultados_processos: list = None,
) -> str:
    nome_pasta = "relatorios_execucao (TESTE)" if _obter_servicos_agro().AMBIENTE_TESTE else "relatorios_execucao"
    pasta_rel = os.path.join(os.path.dirname(os.path.abspath(__file__)), nome_pasta)
    os.makedirs(pasta_rel, exist_ok=True)

    agora = datetime.now()
    prefixo = "TESTE - " if _obter_servicos_agro().AMBIENTE_TESTE else ""
    base_nome = agora.strftime(f"{prefixo}relatorio_agro_%Y.%m.%d_%H.%M.%S")
    caminho_txt = os.path.join(pasta_rel, f"{base_nome}.txt")
    caminho_xlsx = os.path.join(pasta_rel, f"{base_nome}.xlsx")

    clientes_registrados = clientes_registrados or []
    erros_detalhados = erros_detalhados or []
    resultados_processos = resultados_processos or []
    erros_detalhados = [
        dict(erro, fluxo=erro.get("fluxo") or "AGRO")
        for erro in erros_detalhados
    ]
    resultados_processos = [
        dict(resultado, fluxo=resultado.get("fluxo") or "AGRO")
        for resultado in resultados_processos
    ]

    total_erros = len(erros_detalhados) if erros_detalhados else len(erros_agro)
    qtd_bolinha_amarela = sum(1 for e in erros_detalhados if "Amarela" in str(e.get("bolinha_whom", "")))
    qtd_bolinha_vermelha = sum(1 for e in erros_detalhados if "Vermelha" in str(e.get("bolinha_whom", "")))
    qtd_concluidos = sum(
        1
        for c in clientes_registrados
        if str(c.get("status", "")).startswith("CONCLUÍDO (")
        or str(c.get("status", "")) == "JÁ CONCLUÍDO NO CHECKPOINT"
    )
    qtd_proc_consultado = sum(1 for r in resultados_processos if r.get("estado") == "consultado")
    qtd_proc_nao_impl = sum(1 for r in resultados_processos if r.get("estado") == "não implementado")
    qtd_proc_seletor = sum(1 for r in resultados_processos if r.get("estado") == "seletor não localizado")
    qtd_proc_nao_enc = sum(1 for r in resultados_processos if r.get("estado") == "consulta não encontrada")
    qtd_proc_timeout = sum(1 for r in resultados_processos if r.get("estado") == "timeout")
    duracao_str = str(agora - inicio_execucao).split(".")[0] if inicio_execucao else "N/I"

    linhas = [
        "=" * 84,
        f"RELATORIO DA EXECUCAO [AGRO] - {agora.strftime('%d/%m/%Y %H:%M:%S')}",
        "Fluxo: AGRO",
        "=" * 84,
        "",
        "--- RESUMO EXECUTIVO AGRO ---",
        f"  Vencimento(s) Filtrado(s)             : {datas_filtradas or 'N/I'}",
        f"  Duracao da Execucao                   : {duracao_str}",
        f"  Total de Clientes Registrados         : {len(clientes_registrados)}",
        f"  Clientes com Word Gerado              : {len(sucessos_agro)} (Concluidos completos/chk: {qtd_concluidos})",
        f"  Processos Mapeados no AGRO            : {len(resultados_processos)}",
        f"    - Estado [consultado]               : {qtd_proc_consultado}",
        f"    - Estado [não implementado]         : {qtd_proc_nao_impl}",
        f"    - Estado [seletor não localizado]   : {qtd_proc_seletor}",
        f"    - Estado [consulta não encontrada]  : {qtd_proc_nao_enc}",
        f"    - Estado [timeout]                  : {qtd_proc_timeout}",
        f"  Total de Erros / Lacunas Ocorridos    : {total_erros}",
        f"    - Por Bolinha Amarela (Instavel)    : {qtd_bolinha_amarela}",
        f"    - Por Bolinha Vermelha (Indisp.)    : {qtd_bolinha_vermelha}",
        f"    - Outros Erros / Nao Analisados     : {max(0, total_erros - qtd_bolinha_amarela - qtd_bolinha_vermelha)}",
        "",
        f"--- TODOS OS CLIENTES REGISTRADOS ({len(clientes_registrados)}) ---",
    ]
    if clientes_registrados:
        for idx_c, cli in enumerate(clientes_registrados, 1):
            linhas.append(
                f"  {idx_c:03d}. {cli.get('nome', '-')} | CPF/CNPJ: {cli.get('cpf_cnpj', 'N/I')} "
                f"| Prazo: {cli.get('prazo', '-')} | Status: {cli.get('status', '-')}"
            )
            if cli.get("processos"):
                linhas.append(f"       Processo(s): {cli.get('processos')}")
            if cli.get("arquivo"):
                linhas.append(f"       Arquivo    : {cli.get('arquivo')}")
    else:
        linhas.append("  Nenhum cliente registrado nesta execução.")

    linhas.extend(["", f"--- DIAGNOSTICO PADRONIZADO POR PROCESSO ({len(resultados_processos)}) ---"])
    if resultados_processos:
        for idx_p, rp in enumerate(resultados_processos, 1):
            linhas.append(
                f"  {idx_p:02d}. Processo: {rp.get('numero_processo', '-')} | "
                f"Sistema: {rp.get('sistema', '-')} | UF: {rp.get('uf', '-')} | "
                f"Etapa: {rp.get('etapa', '-')} | Estado: {rp.get('estado', '-')}"
            )
            linhas.append(f"      Fluxo: {rp.get('fluxo') or 'AGRO'}")
            linhas.append(
                f"      Cliente : {rp.get('cliente', '-')} (CPF/CNPJ: {rp.get('cpf_cnpj', 'N/I')})"
            )
            linhas.append(
                f"      Motivo  : {rp.get('motivo', '-')}"
            )
    else:
        linhas.append("  Nenhum processo individual registrado nesta execução.")

    linhas.extend(["", f"--- RELATORIO DE ERROS / SISTEMAS NAO ANALISADOS ({total_erros}) ---"])
    if erros_detalhados:
        for idx_e, err in enumerate(erros_detalhados, 1):
            linhas.append(
                f"  {idx_e:02d}. Cliente : {err.get('cliente', '-')} (CPF/CNPJ: {err.get('cpf_cnpj', 'N/I')})"
            )
            linhas.append(
                f"      Processo: {err.get('numero_processo', '-')} | Sistema: {err.get('sistema', '-')} ({err.get('uf', '-')})"
            )
            linhas.append(f"      Fluxo   : {err.get('fluxo') or 'AGRO'}")
            linhas.append(
                f"      Etapa   : {err.get('etapa', '-')} | Estado: {err.get('estado', '-')}"
            )
            linhas.append(
                f"      Bolinha : {err.get('bolinha_whom', 'Normal / Não aplicável')}"
            )
            linhas.append(
                f"      Por que : {err.get('motivo', '-')}"
            )
    elif erros_agro:
        for idx_e, msg_e in enumerate(erros_agro, 1):
            linhas.append(f"  {idx_e:02d}. Fluxo: AGRO | {msg_e}")
    else:
        linhas.append("  Nenhum erro ocorreu nesta execução do Agro.")

    linhas.extend([
        "",
        "--- CLIENTES / PROCESSOS PULADOS PARA PREPARO MANUAL (CPF, PROCESSO E ESTADO) ---",
    ])
    if pendentes_preparo:
        for idx, item in enumerate(pendentes_preparo, 1):
            linhas.append(
                f"  {idx:02d}. CPF/CNPJ: {item.get('cpf_cnpj', 'N/I')} | "
                f"Cliente: {item.get('nome', '-')} | "
                f"Processo: {item.get('processo', 'Sem dossiê')} | "
                f"UF: {item.get('uf', '-')} ({item.get('sistema', '-')}) | "
                f"Etapa: {item.get('etapa', '-')} | "
                f"Estado: {item.get('estado', '-')} | "
                f"Motivo: {item.get('motivo', '-')}"
            )
    else:
        linhas.append("  Nenhum cliente ou processo pendente de preparo manual.")

    linhas.extend(["", "--- RELATORIOS WORD AGRO GERADOS ---"])
    if sucessos_agro:
        for s in sucessos_agro:
            st_doc = f" [{s['status']}]" if s.get("status") else ""
            linhas.append(f"  • {s['nome']} ({s['cpf_cnpj']}){st_doc} -> {s['arquivo']}")
    else:
        linhas.append("  Nenhum relatório Word gerado nesta execução.")

    if erros_agro:
        linhas.extend(["", "--- OCORRÊNCIAS / ERROS ---"])
        for e in erros_agro:
            linhas.append(f"  • {e}")

    linhas.append("=" * 84)
    texto_final = "\n".join(linhas)
    print("\n" + texto_final)

    with open(caminho_txt, "w", encoding="utf-8") as f:
        f.write(texto_final + "\n")

    if _obter_servicos_agro().AMBIENTE_TESTE:
        processos_validacao = [
            resultado
            for resultado in resultados_processos
            if (
                not resultado.get("encontrado")
                or resultado.get("estado") != "consultado"
                or resultado.get("campos_incompletos")
            )
        ]
        caminho_validacao = os.path.join(
            pasta_rel,
            agora.strftime(f"{prefixo}validacao_processos_sem_informacao_AGRO_%Y.%m.%d_%H.%M.%S.txt"),
        )
        linhas_validacao = [
            "VALIDACAO AGRO - PROCESSOS SEM INFORMACAO OU COM COLETA INCOMPLETA",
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
                    f"     Resultado: {item_proc.get('estado', '-')} | "
                    f"Cliente: {item_proc.get('cliente', '-')}"
                )
                linhas_validacao.append(f"     Motivo: {item_proc.get('motivo', '-')}")
                if item_proc.get("campos_incompletos"):
                    linhas_validacao.append(
                        f"     Campos sem informacao: {', '.join(item_proc['campos_incompletos'])}"
                    )
        else:
            linhas_validacao.append("Nenhum processo sem informacao ou com coleta incompleta nesta execucao.")
        with open(caminho_validacao, "w", encoding="utf-8") as f_validacao:
            f_validacao.write("\n".join(linhas_validacao) + "\n")
        print(f"[VALIDACAO TESTE AGRO] Processos sem informacao: {caminho_validacao}")

    try:
        with pd.ExcelWriter(caminho_xlsx, engine="openpyxl") as writer:
            pd.DataFrame([
                {"Indicador": "Módulo", "Valor": "AGRO"},
                {"Indicador": "Data/Hora Finalização", "Valor": agora.strftime("%d/%m/%Y %H:%M:%S")},
                {"Indicador": "Vencimento(s) Filtrado(s)", "Valor": datas_filtradas or "N/I"},
                {"Indicador": "Duração da Execução", "Valor": duracao_str},
                {"Indicador": "Total de Clientes Registrados", "Valor": len(clientes_registrados)},
                {"Indicador": "Clientes Concluídos Completos (Checkpoint)", "Valor": qtd_concluidos},
                {"Indicador": "Relatórios Word Gerados (Total/Parciais)", "Valor": len(sucessos_agro)},
                {"Indicador": "Processos Mapeados no AGRO", "Valor": len(resultados_processos)},
                {"Indicador": "Processos [consultado]", "Valor": qtd_proc_consultado},
                {"Indicador": "Processos [não implementado]", "Valor": qtd_proc_nao_impl},
                {"Indicador": "Processos [seletor não localizado]", "Valor": qtd_proc_seletor},
                {"Indicador": "Processos [consulta não encontrada]", "Valor": qtd_proc_nao_enc},
                {"Indicador": "Processos [timeout]", "Valor": qtd_proc_timeout},
                {"Indicador": "Total de Erros / Lacunas Ocorridos", "Valor": total_erros},
                {"Indicador": "Erros por Bolinha Amarela (Instabilidade)", "Valor": qtd_bolinha_amarela},
                {"Indicador": "Erros por Bolinha Vermelha (Indisponível)", "Valor": qtd_bolinha_vermelha},
            ]).to_excel(writer, sheet_name="Resumo_Agro", index=False)

            pd.DataFrame(
                clientes_registrados
                or [{"nome": "Nenhum", "cpf_cnpj": "-", "prazo": "-", "status": "-", "processos": "-", "arquivo": ""}]
            ).to_excel(writer, sheet_name="Clientes_Registrados", index=False)

            pd.DataFrame(
                resultados_processos
                or [{"cliente": "-", "cpf_cnpj": "-", "numero_processo": "-", "sistema": "-", "uf": "-", "etapa": "-", "estado": "-", "motivo": "-"}]
            ).to_excel(writer, sheet_name="Diagnostico_Processos", index=False)

            pd.DataFrame(
                erros_detalhados
                or [{"cliente": "Sem erros", "cpf_cnpj": "-", "numero_processo": "-", "sistema": "-", "uf": "-", "etapa": "-", "estado": "-", "bolinha_whom": "-", "motivo": "-"}]
            ).to_excel(writer, sheet_name="Relatorio_Erros", index=False)

            pd.DataFrame(
                pendentes_preparo
                or [{"cpf_cnpj": "-", "nome": "Nenhum pendente", "processo": "-", "uf": "-", "sistema": "-", "etapa": "-", "estado": "-", "motivo": ""}]
            ).to_excel(writer, sheet_name="Pendentes_Preparo", index=False)

            pd.DataFrame(
                sucessos_agro or [{"cpf_cnpj": "-", "nome": "Nenhum", "arquivo": "", "status": "-"}]
            ).to_excel(writer, sheet_name="Relatorios_Gerados", index=False)
    except Exception:
        pass

    print(f"[RELATORIO AGRO] Salvo em: {caminho_txt}")
    return pasta_rel


# =============================================================================
# ORQUESTRADOR PRINCIPAL DO MÓDULO AGRO
# =============================================================================
def executar_esteira_agro(
    caminho_cluster: str = "",
    caminho_modelo_docx: str = "",
    filtro_vencimento: str = "PROXIMO",
    modo_inicio: str = "zero",
    ambiente_teste: bool = True,
    modo_cloudflare: str = "PAUSAR",
    stop_event=None,
    pause_event=None,
    retomar_event=None,
    log_cb=None,
    progresso_cb=None,
    aguardar_retomada_cb=None,
    revisar_ctrs_cb=None,
    servicos=None,
    filtro_uf: str = "TODOS",
    **kwargs,
) -> dict:
    from playwright.sync_api import sync_playwright

    configurar_servicos_agro(servicos)
    filtros_sistemas = kwargs.get("filtros_sistemas")
    filtro_uf = str(filtro_uf or "TODOS").strip().upper()
    if filtro_uf != "TODOS" and filtro_uf not in _obter_servicos_agro().UFS_BRASIL:
        raise ValueError(f"Filtro de estado inválido: {filtro_uf!r}")
    forcar_indisponiveis = bool(kwargs.get("forcar_indisponiveis", False))
    sistemas_suportados_agro = {"PJE", "ESAJ", "EPROC", "PROJUDI"}
    sistemas_habilitados = None
    if filtros_sistemas is not None:
        sistemas_habilitados = {str(s).strip().upper() for s in filtros_sistemas} & sistemas_suportados_agro
        if not sistemas_habilitados:
            mensagem = "[FILTRO AGRO] Nenhum sistema compatível (PJe, e-SAJ, Eproc ou Projudi) está selecionado."
            if log_cb:
                log_cb(mensagem)
            else:
                print(mensagem)
            return {"interrompido": False, "erro": mensagem, "total_processos": 0}
    _obter_servicos_agro().AMBIENTE_TESTE = bool(ambiente_teste)
    _obter_servicos_agro().MODO_CLOUDFLARE = str(modo_cloudflare or "PAUSAR").upper()

    cfg_salva = carregar_config_agro()
    caminho_cluster = (caminho_cluster or cfg_salva.get("caminho_cluster") or "").strip()
    caminho_modelo_docx = (caminho_modelo_docx or cfg_salva.get("caminho_modelo_docx") or "").strip()
    filtro_vencimento = (filtro_vencimento or cfg_salva.get("filtro_vencimento") or "PROXIMO").strip()

    inicio_execucao = datetime.now()
    data_hoje_formatada = inicio_execucao.strftime("%d/%m/%Y")
    clientes_ja_processados = set()
    interrompido = False

    logger = _obter_servicos_agro()._LoggerCallback(log_cb)
    stdout_antigo = sys.stdout
    sys.stdout = logger

    pendentes_preparo = []
    sucessos_agro = []
    erros_agro = []
    erros_detalhados_agro = []
    resultados_processos_agro = []
    registro_clientes_agro = {}

    def _registrar_erro_agro(
        cli_err: dict,
        numero_processo: str,
        sistema_err: str,
        uf_err: str,
        motivo_err: str,
        bolinha_whom: str = "Normal / Não aplicável",
        etapa_err: str = "navegação",
        estado_err: str = "consulta não encontrada",
    ) -> None:
        erros_detalhados_agro.append({
            "fluxo": "AGRO",
            "cliente": cli_err.get("nome", "-"),
            "cpf_cnpj": cli_err.get("cpf_cnpj", "N/I"),
            "numero_processo": numero_processo or "-",
            "sistema": str(sistema_err or "-").upper(),
            "uf": str(uf_err or "-").upper(),
            "etapa": str(etapa_err or "-"),
            "estado": str(estado_err or "-"),
            "bolinha_whom": bolinha_whom,
            "motivo": str(motivo_err or "-").strip(),
        })

    pasta_ctr_temp = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ctr_agro_temp")
    if os.path.isdir(pasta_ctr_temp):
        shutil.rmtree(pasta_ctr_temp, ignore_errors=True)

    try:
        if not caminho_cluster or not os.path.exists(caminho_cluster):
            raise FileNotFoundError("Selecione a planilha Cluster (Forca Tarefa Clusters.xlsx) antes de iniciar.")
        if not caminho_modelo_docx or not os.path.exists(caminho_modelo_docx):
            raise FileNotFoundError("Selecione o arquivo Modelo Word (.docx) antes de iniciar.")

        salvar_config_agro(
            caminho_cluster=caminho_cluster,
            caminho_modelo_docx=caminho_modelo_docx,
            filtro_vencimento=filtro_vencimento,
        )

        # Verifica status da integração IA logo no início do log
        if ia_google is not None:
            ia_google.ia_disponivel()

        if modo_inicio in ("apagar_recomecar", "primeira_vez_hoje"):
            apagar_documentos_gerados_hoje_agro(data_hoje_formatada, filtro_uf=filtro_uf)
        elif modo_inicio in ("checkpoint", "reprocessar_erros"):
            clientes_ja_processados = carregar_checkpoint_agro(data_hoje_formatada)
            if clientes_ja_processados:
                concluidos = sum(
                    1 for chave in clientes_ja_processados
                    if not chave.startswith("PENDENTE|")
                )
                pendentes = len(clientes_ja_processados) - concluidos
                print(
                    f"[CHECKPOINT AGRO] {concluidos} concluído(s), "
                    f"{pendentes} pendente(s) hoje."
                )

        clientes_agro, datas_filtradas = carregar_clientes_cluster_agro(caminho_cluster, filtro_vencimento)
        print(
            f"[AGRO] Vencimento(s) filtrado(s): {datas_filtradas} | Estado: {filtro_uf} | "
            f"{len(clientes_agro)} cliente(s) AGRO sem RJ encontrado(s)."
        )

        for cli_reg in clientes_agro:
            chave_reg = _chave_cliente_agro(cli_reg)
            registro_clientes_agro[chave_reg] = {
                "nome": cli_reg["nome"],
                "cpf_cnpj": cli_reg["cpf_cnpj"],
                "prazo": cli_reg.get("prazo_str", "-"),
                "status": "AGUARDANDO ANÁLISE",
                "processos": "",
                "arquivo": "",
            }

        if not clientes_agro:
            pasta_rel = gerar_relatorio_final_agro(
                pendentes_preparo,
                sucessos_agro,
                erros_agro,
                clientes_registrados=list(registro_clientes_agro.values()),
                erros_detalhados=erros_detalhados_agro,
                datas_filtradas=datas_filtradas,
                inicio_execucao=inicio_execucao,
                resultados_processos=resultados_processos_agro,
            )
            return {
                "interrompido": False,
                "total": 0,
                "sucessos": {},
                "pendentes_preparo": pendentes_preparo,
                "clientes_registrados": list(registro_clientes_agro.values()),
                "erros_detalhados": erros_detalhados_agro,
                "resultados_processos": resultados_processos_agro,
                "caminho_relatorio": pasta_rel,
            }

        with sync_playwright() as p:
            browser = p.chromium.connect_over_cdp("http://localhost:9222")
            context = browser.contexts[0]
            print("[OK] Conectado ao Microsoft Edge (porta 9222).")

            page_pcj = autenticar_e_acessar_pcj(
                context,
                aguardar_retomada_cb=aguardar_retomada_cb,
                retomar_event=retomar_event,
                stop_event=stop_event,
            )
            if not page_pcj:
                pasta_rel = gerar_relatorio_final_agro(
                    pendentes_preparo,
                    sucessos_agro,
                    erros_agro,
                    clientes_registrados=list(registro_clientes_agro.values()),
                    erros_detalhados=erros_detalhados_agro,
                    datas_filtradas=datas_filtradas,
                    inicio_execucao=inicio_execucao,
                    resultados_processos=resultados_processos_agro,
                )
                return {
                    "interrompido": True,
                    "total": 0,
                    "sucessos": {},
                    "clientes_registrados": list(registro_clientes_agro.values()),
                    "erros_detalhados": erros_detalhados_agro,
                    "resultados_processos": resultados_processos_agro,
                    "caminho_relatorio": pasta_rel,
                }

            total_cli = len(clientes_agro)
            fila_revisao_global = []
            clientes_para_regerar = []
            for idx, cli in enumerate(clientes_agro, 1):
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

                chave_cliente = _chave_cliente_agro(cli)
                chave_cli = (
                    f"{chave_cliente}|UF:{filtro_uf}"
                    if filtro_uf != "TODOS"
                    else chave_cliente
                )
                reg_cli = registro_clientes_agro[chave_cliente]

                if chave_cli in clientes_ja_processados:
                    print(f"[{idx:02d}/{total_cli}] [CHECKPOINT AGRO] {cli['nome']} ({cli['cpf_cnpj']}) -> Já concluído hoje. Pulando...")
                    reg_cli["status"] = "JÁ CONCLUÍDO NO CHECKPOINT"
                    if progresso_cb:
                        progresso_cb(idx, total_cli, f"[CHECKPOINT] {cli['nome']}")
                    continue

                print(f"\n[{idx:02d}/{total_cli}] [AGRO] Cliente: {cli['nome']} | Doc: {cli['cpf_cnpj']} | Prazo: {cli['prazo_str']}")
                salvar_checkpoint_pendente_agro(chave_cli, data_hoje_formatada)
                reg_cli["status"] = "EM ANÁLISE"
                if progresso_cb:
                    progresso_cb(idx - 1, total_cli, f"[AGRO] {cli['nome']}")

                # Garante aba do PCJ ativa E na tela de busca de Clientes antes
                # de cada cliente (sem isso, só o primeiro era pesquisado de fato).
                page_pcj = _focar_aba_segura(context, page_pcj)
                page_pcj = _garantir_tela_busca_clientes_pcj(
                    context,
                    page_pcj,
                    aguardar_retomada_cb=aguardar_retomada_cb,
                    retomar_event=retomar_event,
                    stop_event=stop_event,
                )

                try:
                    info_pcj = consultar_cliente_no_pcj(page_pcj, cli)
                except Exception as e_pcj:
                    msg_e = f"Erro ao consultar {cli['nome']} no PCJ: {e_pcj}"
                    print(f"  [ERRO PCJ] {msg_e}")
                    salvar_checkpoint_pendente_agro(chave_cli, data_hoje_formatada)
                    erros_agro.append(msg_e)
                    reg_cli["status"] = "PENDENTE REPROCESSAMENTO (ERRO NA CONSULTA PCJ)"
                    etapa_pcj = "navegação"
                    estado_pcj = "timeout" if "timeout" in str(e_pcj).lower() else "seletor não localizado"

                    # Salva diagnóstico com nova estrutura TRIBUNAL/ESTADO/
                    _salvar_diagnostico_agro(
                        sistema="PCJ",
                        uf="-",
                        grau="1",
                        numero_processo="N/A (Consulta PCJ)",
                        cliente=cli["nome"],
                        motivo=str(e_pcj),
                        page=page_pcj,
                        fluxo="AGRO",
                        etapa=etapa_pcj,
                        estado=estado_pcj,
                        bolinha_whom="Normal / Não aplicável",
                    )

                    _registrar_erro_agro(
                        cli,
                        "N/A (Consulta PCJ)",
                        "PCJ",
                        "-",
                        str(e_pcj),
                        etapa_err=etapa_pcj,
                        estado_err=estado_pcj,
                    )
                    pendentes_preparo.append({
                        "cpf_cnpj": cli["cpf_cnpj"],
                        "nome": cli["nome"],
                        "processo": "Erro consulta PCJ",
                        "uf": "-",
                        "sistema": "PCJ",
                        "etapa": etapa_pcj,
                        "estado": estado_pcj,
                        "motivo": str(e_pcj),
                    })
                    _fechar_abas_whom_e_voltar_uma_tela_pcj(context, page_pcj)
                    continue

                if not info_pcj.get("encontrado"):
                    print(f"  [AVISO PCJ] Cliente não localizado no PCJ: {cli['nome']}")
                    salvar_checkpoint_pendente_agro(chave_cli, data_hoje_formatada)
                    reg_cli["status"] = "PENDENTE REPROCESSAMENTO (NÃO LOCALIZADO NO PCJ)"

                    _salvar_diagnostico_agro(
                        sistema="PCJ",
                        uf="-",
                        grau="1",
                        numero_processo="N/A (Consulta PCJ)",
                        cliente=cli["nome"],
                        motivo="Cliente não encontrado no PCJ",
                        page=page_pcj,
                        fluxo="AGRO",
                        etapa="coleta",
                        estado="consulta não encontrada",
                        bolinha_whom="Normal / Não aplicável",
                    )

                    _registrar_erro_agro(
                        cli,
                        "N/A (Consulta PCJ)",
                        "PCJ",
                        "-",
                        "Cliente não encontrado no PCJ",
                        etapa_err="coleta",
                        estado_err="consulta não encontrada",
                    )
                    pendentes_preparo.append({
                        "cpf_cnpj": cli["cpf_cnpj"],
                        "nome": cli["nome"],
                        "processo": "Não localizado no PCJ",
                        "uf": "-",
                        "sistema": "PCJ",
                        "etapa": "coleta",
                        "estado": "consulta não encontrada",
                        "motivo": "Cliente não encontrado no PCJ",
                    })
                    _fechar_abas_whom_e_voltar_uma_tela_pcj(context, page_pcj)
                    continue

                operacoes = info_pcj.get("operacoes") or []
                dossies = info_pcj.get("dossies") or []

                if not dossies:
                    print(f"  [PCJ] {cli['nome']} não possui dossiês ajuizados. Salvando relatório inicial antes de avançar...")
                    pendentes_preparo.append({
                        "cpf_cnpj": cli["cpf_cnpj"],
                        "nome": cli["nome"],
                        "processo": "Sem dossiê",
                        "uf": "-",
                        "sistema": "PCJ",
                        "etapa": "coleta",
                        "estado": "consulta não encontrada",
                        "motivo": "Cliente sem dossiê cadastrado no PCJ",
                    })
                    arq_sem_dos = _salvar_cliente_agro_na_hora(
                        caminho_modelo_docx,
                        cli,
                        chave_cli,
                        operacoes,
                        [],
                        data_hoje_formatada,
                        sucessos_agro,
                        erros_agro,
                        erros_detalhados_agro=erros_detalhados_agro,
                        gravar_checkpoint=True,
                        filtro_uf=filtro_uf,
                    )
                    if arq_sem_dos:
                        reg_cli["status"] = "CONCLUÍDO (SEM DOSSIÊ AJUIZADO - WORD GERADO)"
                        reg_cli["arquivo"] = arq_sem_dos
                    else:
                        salvar_checkpoint_pendente_agro(chave_cli, data_hoje_formatada)
                        reg_cli["status"] = "PENDENTE REPROCESSAMENTO (ERRO AO SALVAR WORD)"
                    _fechar_abas_whom_e_voltar_uma_tela_pcj(context, page_pcj)
                    if progresso_cb:
                        progresso_cb(idx, total_cli, f"[AGRO] {cli['nome']}")
                    continue

                if filtro_uf != "TODOS":
                    dossies = [
                        dos for dos in dossies
                        if _obter_servicos_agro().identificar_uf_por_processo(
                            dos.get("processo", "").strip()
                        ) == filtro_uf
                    ]
                    if not dossies:
                        print(
                            f"  [FILTRO ESTADO AGRO] {cli['nome']}: nenhum dossiê da UF "
                            f"{filtro_uf}; cliente fora desta execução."
                        )
                        reg_cli["status"] = f"FORA DO FILTRO DE ESTADO ({filtro_uf})"
                        reg_cli["processos"] = ""
                        _remover_chave_checkpoint_agro(
                            _chave_pendente_cliente_agro(chave_cli),
                            data_hoje_formatada,
                        )
                        _fechar_abas_whom_e_voltar_uma_tela_pcj(context, page_pcj)
                        if progresso_cb:
                            progresso_cb(idx, total_cli, f"[AGRO] {cli['nome']} - fora do filtro")
                        continue

                reg_cli["processos"] = ", ".join(
                    d.get("processo", "").strip() for d in dossies if d.get("processo", "").strip()
                )

                dossies_completos = []
                fila_revisao_cliente = []
                resultados_processos_cliente = []
                houve_falha_cliente = False
                houve_nao_analisado_cliente = False
                houve_extracao_parcial_cliente = False

                for idx_d, dos in enumerate(dossies):
                    num_proc = dos.get("processo", "").strip()
                    digitos_num_proc = _extrair_apenas_digitos_agro(num_proc)
                    grau_previsto = (
                        "2"
                        if len(digitos_num_proc) == 20 and digitos_num_proc.endswith("0000")
                        else "1"
                    )
                    uf = _obter_servicos_agro().identificar_uf_por_processo(num_proc)
                    sis_previsto = (
                        _obter_servicos_agro().MAPA_SISTEMA_POR_UF.get(uf, "PJE").upper()
                        if uf not in ("N/I", "STJ")
                        else "DESCONHECIDO"
                    )

                    if stop_event and stop_event.is_set():
                        interrompido = True
                        houve_nao_analisado_cliente = True
                        motivo_int = (
                            f"Processo {num_proc or '-'} não analisado devido à interrupção da execução"
                        )
                        reg_proc_int = {
                            "cliente": cli["nome"],
                            "cpf_cnpj": cli["cpf_cnpj"],
                            "numero_processo": num_proc or "-",
                            "grau": grau_previsto,
                            "sistema": sis_previsto,
                            "uf": uf,
                            "etapa": "preparação",
                            "estado": "não implementado",
                            "motivo": motivo_int,
                            "bolinha_whom": "Normal / Não aplicável",
                            "encontrado": False,
                            "campos_incompletos": [],
                        }
                        resultados_processos_cliente.append(reg_proc_int)
                        resultados_processos_agro.append(reg_proc_int)
                        _registrar_erro_agro(
                            cli,
                            num_proc,
                            sis_previsto,
                            uf,
                            motivo_int,
                            etapa_err="preparação",
                            estado_err="não implementado",
                        )
                        pendentes_preparo.append({
                            "cpf_cnpj": cli["cpf_cnpj"],
                            "nome": cli["nome"],
                            "processo": num_proc or "-",
                            "uf": uf,
                            "sistema": sis_previsto,
                            "etapa": "preparação",
                            "estado": "não implementado",
                            "motivo": motivo_int,
                        })
                        continue

                    op_vinculada = _op_do_dossie(operacoes, dos)
                    if not op_vinculada:
                        print(
                            f"  [AVISO PCJ] Dossiê {dos.get('dossie', '')} sem operação correspondente "
                            f"(Último dossiê); Operação/Produto ficará em branco."
                        )
                    op_produto_txt = " / ".join(
                        x for x in (op_vinculada.get("operacao", ""), op_vinculada.get("produto", "")) if x
                    )

                    dados_sis = consultar_processo_agro_por_sistema(
                        context,
                        num_proc,
                        uf,
                        cli,
                        pasta_ctr_temp,
                        sistemas_habilitados=sistemas_habilitados,
                        stop_event=stop_event,
                        aguardar_retomada_cb=aguardar_retomada_cb,
                        retomar_event=retomar_event,
                        forcar_indisponiveis=forcar_indisponiveis,
                    )
                    sis_usado = dados_sis.get("sistema_usado", sis_previsto)
                    etapa_proc = dados_sis.get("etapa", "coleta")
                    estado_proc = dados_sis.get("estado", "consultado" if dados_sis.get("encontrado") else "consulta não encontrada")
                    motivo_proc = dados_sis.get("motivo", "")
                    bolinha_proc = dados_sis.get("bolinha_whom", "Normal / Não aplicável")
                    campos_inc = list(dados_sis.get("campos_incompletos") or [])

                    reg_proc = {
                        "fluxo": "AGRO",
                        "cliente": cli["nome"],
                        "cpf_cnpj": cli["cpf_cnpj"],
                        "numero_processo": num_proc or "-",
                        "grau": dados_sis.get("grau", grau_previsto),
                        "sistema": sis_usado,
                        "uf": uf,
                        "etapa": etapa_proc,
                        "estado": estado_proc,
                        "motivo": motivo_proc,
                        "bolinha_whom": bolinha_proc,
                        "encontrado": bool(dados_sis.get("encontrado")),
                        "campos_incompletos": campos_inc,
                    }
                    resultados_processos_cliente.append(reg_proc)
                    resultados_processos_agro.append(reg_proc)

                    if not dados_sis.get("encontrado"):
                        if estado_proc == "não implementado" or dados_sis.get("nao_analisado"):
                            houve_nao_analisado_cliente = True
                        else:
                            houve_falha_cliente = True
                        if dados_sis.get("excecao"):
                            erros_agro.append(dados_sis["excecao"])

                        # Salva diagnóstico com nova estrutura TRIBUNAL/ESTADO/
                        _salvar_diagnostico_agro(
                            sistema=sis_usado,
                            uf=uf,
                            grau=dados_sis.get("grau", grau_previsto),
                            numero_processo=num_proc or "-",
                            cliente=cli["nome"],
                            motivo=motivo_proc,
                            page=None,  # page não disponível aqui facilmente
                            fluxo="AGRO",
                            etapa=etapa_proc,
                            estado=estado_proc,
                            bolinha_whom=bolinha_proc,
                        )

                        _registrar_erro_agro(
                            cli,
                            num_proc,
                            sis_usado,
                            uf,
                            motivo_proc,
                            bolinha_whom=bolinha_proc,
                            etapa_err=etapa_proc,
                            estado_err=estado_proc,
                        )
                        pendentes_preparo.append({
                            "cpf_cnpj": cli["cpf_cnpj"],
                            "nome": cli["nome"],
                            "processo": num_proc or "-",
                            "uf": uf,
                            "sistema": sis_usado,
                            "etapa": etapa_proc,
                            "estado": estado_proc,
                            "motivo": motivo_proc,
                        })
                        continue

                    if campos_inc:
                        houve_extracao_parcial_cliente = True
                        print(f"  [PENDÊNCIA PARCIAL] {cli['nome']} | {num_proc} -> {motivo_proc}")

                        # Salva diagnóstico com nova estrutura TRIBUNAL/ESTADO/
                        _salvar_diagnostico_agro(
                            sistema=sis_usado,
                            uf=uf,
                            grau=dados_sis.get("grau", grau_previsto),
                            numero_processo=num_proc or "-",
                            cliente=cli["nome"],
                            motivo=motivo_proc,
                            page=None,
                            fluxo="AGRO",
                            etapa=etapa_proc,
                            estado=estado_proc,
                            bolinha_whom=bolinha_proc,
                        )

                        _registrar_erro_agro(
                            cli,
                            num_proc,
                            sis_usado,
                            uf,
                            motivo_proc,
                            bolinha_whom=bolinha_proc,
                            etapa_err=etapa_proc,
                            estado_err=estado_proc,
                        )
                        pendentes_preparo.append({
                            "cpf_cnpj": cli["cpf_cnpj"],
                            "nome": cli["nome"],
                            "processo": num_proc or "-",
                            "uf": uf,
                            "sistema": sis_usado,
                            "etapa": etapa_proc,
                            "estado": estado_proc,
                            "motivo": motivo_proc,
                        })

                    registro_dos = {
                        "operacao": op_vinculada.get("operacao", ""),
                        "produto": op_vinculada.get("produto", ""),
                        "ajuizada": "Sim",
                        "dossie": dos.get("dossie", ""),
                        "operacao_produto": op_produto_txt or dos.get("operacao_produto", ""),
                        "tipo_acao": dos.get("tipo_acao", ""),
                        "data_distribuicao": dos.get("data_distribuicao", ""),
                        "processo": num_proc,
                        "reus": dados_sis.get("reus", ""),
                        "valor_causa": dados_sis.get("valor_causa", ""),
                        "status_numero": dados_sis.get("status_numero", ""),
                        "devedor_principal": dados_sis.get("devedor_principal") or cli["nome"],
                        "avalista": dados_sis.get("avalista", "Não consta"),
                        "garantia": dados_sis.get("garantia", "Não consta"),
                        "avaliacao_recente": dados_sis.get("avaliacao_recente", ""),
                    }
                    dossies_completos.append(registro_dos)

                    if dados_sis.get("ctr_arquivo"):
                        fila_revisao_cliente.append({
                            "cliente": cli["nome"],
                            "cpf_cnpj": cli["cpf_cnpj"],
                            "processo": num_proc,
                            "arquivo_ctr": dados_sis["ctr_arquivo"],
                            "valor_sugerido": dados_sis.get("avaliacao_recente", ""),
                            "destino_dict": registro_dos,
                        })

                todos_processos_analisados = (
                    len(dossies) > 0
                    and len(resultados_processos_cliente) == len(dossies)
                    and all(
                        r.get("estado") == "consultado" and not r.get("campos_incompletos")
                        for r in resultados_processos_cliente
                    )
                )
                cliente_sem_pendencias = (
                    not interrompido
                    and todos_processos_analisados
                    and not houve_falha_cliente
                    and not houve_nao_analisado_cliente
                    and not houve_extracao_parcial_cliente
                )

                if dossies_completos and not interrompido:
                    arq_gerado = _salvar_cliente_agro_na_hora(
                        caminho_modelo_docx,
                        cli,
                        chave_cli,
                        operacoes,
                        dossies_completos,
                        data_hoje_formatada,
                        sucessos_agro,
                        erros_agro,
                        erros_detalhados_agro=erros_detalhados_agro,
                        gravar_checkpoint=cliente_sem_pendencias,
                        filtro_uf=filtro_uf,
                    )
                    if arq_gerado:
                        reg_cli["arquivo"] = arq_gerado
                        if cliente_sem_pendencias:
                            reg_cli["status"] = "CONCLUÍDO (WORD GERADO)"
                        else:
                            reg_cli["status"] = "PENDENTE REPROCESSAMENTO (WORD PARCIAL GERADO - PROCESSOS PENDENTES)"
                    else:
                        reg_cli["status"] = "PENDENTE REPROCESSAMENTO (ERRO AO SALVAR WORD)"
                elif not interrompido and cliente_sem_pendencias:
                    salvar_checkpoint_agro(chave_cli, data_hoje_formatada)
                    reg_cli["status"] = "CONCLUÍDO SEM EXTRAÇÃO"
                else:
                    salvar_checkpoint_pendente_agro(chave_cli, data_hoje_formatada)
                    reg_cli["status"] = "PENDENTE REPROCESSAMENTO (FALHA / PROCESSO NÃO ANALISADO)"
                    print(
                        f"  [AGRO] {cli['nome']} possui processo(s) não analisado(s) ou com falha: "
                        f"pendência registrada no checkpoint."
                    )

                if fila_revisao_cliente and dossies_completos and not interrompido:
                    fila_revisao_global.extend(fila_revisao_cliente)
                    clientes_para_regerar.append({
                        "cli": cli,
                        "operacoes": operacoes,
                        "dossies_completos": dossies_completos,
                        "filtro_uf": filtro_uf,
                    })
                    print(
                        f"  [AGRO CTR] {len(fila_revisao_cliente)} CTR(s) de {cli['nome']} "
                        f"na fila de revisão final."
                    )

                _fechar_abas_whom_e_voltar_uma_tela_pcj(context, page_pcj)

                if interrompido:
                    break

                if progresso_cb:
                    progresso_cb(idx, total_cli, f"[AGRO] {cli['nome']}")

        if fila_revisao_global and revisar_ctrs_cb is not None:
            print(
                f"\n[AGRO CTR] Revisão final: {len(fila_revisao_global)} CTR(s) de "
                f"{len(clientes_para_regerar)} cliente(s) aguardando validação humana..."
            )
            try:
                valores_informados = revisar_ctrs_cb(fila_revisao_global) or {}
            except Exception as e_rev:
                print(f"  [ERRO CTR] Falha na janela de revisão: {e_rev}")
                erros_agro.append(f"Falha na revisão final de CTRs: {e_rev}")

                _salvar_diagnostico_agro(
                    sistema="CTR / REVISÃO",
                    uf="-",
                    grau="1",
                    numero_processo="-",
                    cliente="Revisão Final CTRs",
                    motivo=f"Falha na janela de revisão final de CTRs: {e_rev}",
                    page=None,
                    fluxo="AGRO",
                    etapa="coleta",
                    estado="seletor não localizado",
                    bolinha_whom="Normal / Não aplicável",
                )

                _registrar_erro_agro(
                    {"nome": "Revisão Final CTRs", "cpf_cnpj": "-"},
                    "-",
                    "CTR / REVISÃO",
                    "-",
                    f"Falha na janela de revisão final de CTRs: {e_rev}",
                    etapa_err="coleta",
                    estado_err="seletor não localizado",
                )
                valores_informados = {}

            clientes_alterados = set()
            for idx_ctr, item_ctr in enumerate(fila_revisao_global):
                novo_valor = str(valores_informados.get(idx_ctr, "") or "").strip()
                atual = str(item_ctr["destino_dict"].get("avaliacao_recente", "") or "").strip()
                if novo_valor and novo_valor != atual:
                    item_ctr["destino_dict"]["avaliacao_recente"] = novo_valor
                    clientes_alterados.add(item_ctr["cpf_cnpj"])

            for ctx_cli in clientes_para_regerar:
                cli_r = ctx_cli["cli"]
                if cli_r["cpf_cnpj"] not in clientes_alterados:
                    continue
                try:
                    arq_r = gerar_relatorio_word_agro(
                        caminho_modelo_docx,
                        cli_r,
                        ctx_cli["operacoes"],
                        ctx_cli["dossies_completos"],
                        filtro_uf=ctx_cli["filtro_uf"],
                    )
                    print(f"  [WORD ATUALIZADO COM AVALIAÇÃO] {cli_r['nome']} -> {arq_r}")
                except Exception as e_w2:
                    msg_w2 = f"Erro ao atualizar Word de {cli_r['nome']} com a avaliação: {e_w2}"
                    print(f"  [ERRO WORD] {msg_w2}")
                    erros_agro.append(msg_w2)

                    _salvar_diagnostico_agro(
                        sistema="WORD",
                        uf="-",
                        grau="1",
                        numero_processo="-",
                        cliente=cli_r["nome"],
                        motivo=f"Erro ao atualizar Word com avaliação: {e_w2}",
                        page=None,
                        fluxo="AGRO",
                        etapa="coleta",
                        estado="seletor não localizado",
                        bolinha_whom="Normal / Não aplicável",
                    )

                    _registrar_erro_agro(
                        cli_r,
                        "-",
                        "WORD",
                        "-",
                        f"Erro ao atualizar Word com avaliação: {e_w2}",
                        etapa_err="coleta",
                        estado_err="seletor não localizado",
                    )

        pasta_rel = gerar_relatorio_final_agro(
            pendentes_preparo,
            sucessos_agro,
            erros_agro,
            clientes_registrados=list(registro_clientes_agro.values()),
            erros_detalhados=erros_detalhados_agro,
            datas_filtradas=datas_filtradas,
            inicio_execucao=inicio_execucao,
            resultados_processos=resultados_processos_agro,
        )
        return {
            "interrompido": interrompido,
            "total": len(clientes_agro),
            "sucessos": {s["nome"]: s for s in sucessos_agro},
            "pendentes_preparo": pendentes_preparo,
            "clientes_registrados": list(registro_clientes_agro.values()),
            "erros_detalhados": erros_detalhados_agro,
            "resultados_processos": resultados_processos_agro,
            "caminho_relatorio": pasta_rel,
        }
    except Exception:
        print(traceback.format_exc())
        raise
    finally:
        sys.stdout = stdout_antigo