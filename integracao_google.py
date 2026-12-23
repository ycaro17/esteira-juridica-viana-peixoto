# -*- coding: utf-8 -*-
"""Integração Gemini via Vertex AI para os fluxos RJ/FL e AGRO."""

import json
import os
import sys
import threading
import time
from pathlib import Path

from google import genai
from google.genai import types
from google.oauth2 import service_account


MODELO_GEMINI = "gemini-3.5-flash-lite"
REGIAO_GEMINI = "global"
ESCOPO_VERTEX_AI = ("https://www.googleapis.com/auth/cloud-platform",)
ARQUIVO_CREDENCIAIS_PADRAO = "controladoria-teste-8e6593ededfd.json"
ARQUIVOS_CREDENCIAIS_FALLBACK = (
    ARQUIVO_CREDENCIAIS_PADRAO,
    "credenciais_google.json",
)

_cliente = None
_lock_cliente = threading.Lock()
_lock_erro_ia = threading.Lock()
_aviso_credenciais_emitido = False
_ia_habilitada = False
_CALLBACK_ERRO_IA = None


class ErroApiGeminiAbortar(RuntimeError):
    """Exceção levantada quando ocorre erro na API Gemini e o usuário opta por não seguir sem API."""


def configurar_callback_erro_ia(callback) -> None:
    global _CALLBACK_ERRO_IA
    _CALLBACK_ERRO_IA = callback


def _eh_erro_transitorio_ia(erro: Exception) -> bool:
    """Identifica falhas temporárias de rede/timeout/cota (ex.: 504 DEADLINE_EXCEEDED, 429, 503)."""
    msg = str(erro or "").upper()
    sinais = (
        "504",
        "DEADLINE_EXCEEDED",
        "DEADLINE EXPIRED",
        "503",
        "UNAVAILABLE",
        "429",
        "RESOURCE_EXHAUSTED",
        "500",
        "INTERNAL",
        "TIMEOUT",
        "TIMED OUT",
        "CONNECTION",
        "REMOTEDISCONNECTED",
        "RESET",
    )
    return any(s in msg for s in sinais)


def confirmar_fallback_sem_api(etapa: str, erro: Exception) -> bool:
    """Registra erro da API Gemini; em falha temporária usa fallback pontual sem travar a esteira.

    Em falhas persistentes (credencial/permissão/projeto inválido), pergunta ao usuário.
    Retorna True se deve seguir com fallback local, ou levanta ErroApiGeminiAbortar se cancelar.
    """
    msg_erro = str(erro or "Erro desconhecido na API Gemini").strip()
    if _eh_erro_transitorio_ia(erro):
        print(
            f"  [IA GEMINI AVISO - {etapa}] Falha temporária ({msg_erro[:200]}); "
            "usando fallback local neste item e mantendo a IA ativa."
        )
        return True

    print(f"  [ERRO IA GEMINI - {etapa}] {msg_erro}")
    with _lock_erro_ia:
        if not ia_disponivel():
            return True
        cb = _CALLBACK_ERRO_IA
        if callable(cb):
            seguir_sem_api = bool(cb(etapa, msg_erro))
            if seguir_sem_api:
                configurar_ia_habilitada(False)
                print("  [IA GEMINI] Usuário optou por seguir sem API; usando fallback local.")
                return True
            raise ErroApiGeminiAbortar(
                f"Execução interrompida pelo usuário após erro na API Gemini ({etapa}): {msg_erro}"
            )
        return True


def _caminho_credenciais() -> Path:
    caminho_configurado = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS", "").strip()
    if caminho_configurado:
        caminho_env = Path(caminho_configurado).expanduser()
        if caminho_env.is_file():
            return caminho_env

    pasta_base = Path(__file__).resolve().parent
    for nome_arquivo in ARQUIVOS_CREDENCIAIS_FALLBACK:
        candidato = pasta_base / nome_arquivo
        if candidato.is_file():
            return candidato
    return pasta_base / ARQUIVO_CREDENCIAIS_PADRAO


def configurar_ia_habilitada(habilitada: bool) -> None:
    global _ia_habilitada, _aviso_credenciais_emitido, _cliente
    _ia_habilitada = bool(habilitada)
    _aviso_credenciais_emitido = False
    _cliente = None


def ia_disponivel() -> bool:
    global _aviso_credenciais_emitido
    if not _ia_habilitada:
        if not _aviso_credenciais_emitido:
            print("[IA GEMINI] Desativada na interface; a execução seguirá sem IA.")
            _aviso_credenciais_emitido = True
        return False

    caminho = _caminho_credenciais()
    if caminho.is_file():
        if not _aviso_credenciais_emitido:
            print(
                f"[IA GEMINI] Ativa | modelo={MODELO_GEMINI} | regiao={REGIAO_GEMINI} "
                f"| credencial={caminho.name}"
            )
            _aviso_credenciais_emitido = True
        return True
    if not _aviso_credenciais_emitido:
        print(f"[IA GEMINI] Credenciais Google não encontradas em: {caminho}")
        _aviso_credenciais_emitido = True
    return False


def _obter_cliente():
    global _cliente
    if not _ia_habilitada:
        raise RuntimeError("A integração Gemini está desativada para esta execução.")
    if _cliente is not None:
        return _cliente

    with _lock_cliente:
        if _cliente is not None:
            return _cliente

        caminho = _caminho_credenciais()
        if not caminho.is_file():
            raise FileNotFoundError(f"Arquivo de credenciais Google não encontrado: {caminho}")

        credenciais = service_account.Credentials.from_service_account_file(
            str(caminho),
            scopes=ESCOPO_VERTEX_AI,
        )
        projeto = credenciais.project_id
        if not projeto:
            raise ValueError(f"O arquivo de credenciais não informa o project_id: {caminho}")

        _cliente = genai.Client(
            vertexai=True,
            project=projeto,
            location=REGIAO_GEMINI,
            credentials=credenciais,
            http_options=types.HttpOptions(timeout=60000),
        )
        return _cliente


def _gerar_json(prompt: str, schema: dict, conteudo=None) -> dict:
    cliente = _obter_cliente()
    mod_auto = sys.modules.get("automacao")
    ultimo_erro = None
    for tentativa in range(1, 4):
        if mod_auto is not None and hasattr(mod_auto, "pulsar_watchdog_progresso"):
            try:
                mod_auto.pulsar_watchdog_progresso("Consultando API Gemini")
            except Exception:
                pass
        try:
            resposta = cliente.models.generate_content(
                model=MODELO_GEMINI,
                contents=conteudo if conteudo is not None else prompt,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=schema,
                ),
            )
            break
        except Exception as err:
            ultimo_erro = err
            if tentativa < 3 and _eh_erro_transitorio_ia(err):
                espera = 1.5 * tentativa
                print(
                    f"  [IA GEMINI RETRY {tentativa}/2] Erro temporário ({str(err)[:120]}); "
                    f"tentando novamente em {espera:.1f}s..."
                )
                time.sleep(espera)
                continue
            raise
    else:
        if ultimo_erro is not None:
            raise ultimo_erro
    texto = (resposta.text or "").strip()
    if not texto:
        raise ValueError(f"O Gemini retornou resposta vazia usando {MODELO_GEMINI}.")
    try:
        dados = json.loads(texto)
    except json.JSONDecodeError as erro:
        raise ValueError(f"O Gemini retornou JSON inválido: {erro}") from erro
    if not isinstance(dados, dict):
        raise ValueError("A resposta estruturada do Gemini não é um objeto JSON.")
    return dados


def identificar_documentos_timeline_ia(itens_timeline: list) -> dict:
    candidatos = []
    ids_validos = set()
    for item in itens_timeline or []:
        if not isinstance(item, dict):
            continue
        id_doc = str(item.get("id") or "").strip()
        if not id_doc:
            continue
        ids_validos.add(id_doc)
        candidatos.append({
            "id": id_doc,
            "data": str(item.get("data") or ""),
            "nome_doc": str(item.get("nome_doc") or ""),
            "descricao": str(item.get("descricao") or ""),
        })

    if not candidatos:
        return {"ids_inicial": [], "ids_ctr": []}

    schema = {
        "type": "OBJECT",
        "properties": {
            "ids_inicial": {"type": "ARRAY", "items": {"type": "STRING"}},
            "ids_ctr": {"type": "ARRAY", "items": {"type": "STRING"}},
        },
        "required": ["ids_inicial", "ids_ctr"],
    }
    prompt = (
        "Analise a lista de documentos judiciais e selecione somente IDs que aparecem nela. "
        "Identifique a petição inicial da execução/ação e documentos de cédula, contrato, "
        "garantia ou CTR. Não invente IDs. Se não houver correspondência clara, devolva "
        "uma lista vazia para a categoria. Responda somente no JSON solicitado.\n"
        f"Documentos: {json.dumps(candidatos, ensure_ascii=False)}"
    )
    resposta = _gerar_json(prompt, schema)

    def filtrar_ids(chave):
        valores = resposta.get(chave) or []
        if not isinstance(valores, list):
            return []
        return list(dict.fromkeys(
            str(valor).strip()
            for valor in valores
            if str(valor).strip() in ids_validos
        ))

    return {
        "ids_inicial": filtrar_ids("ids_inicial"),
        "ids_ctr": filtrar_ids("ids_ctr"),
    }


def extrair_dados_iniciais_agro_ia(
    texto_inicial: str,
    texto_ctr: str = "",
    nome_cliente: str = "",
) -> dict:
    schema = {
        "type": "OBJECT",
        "properties": {
            "devedor_principal": {"type": "STRING"},
            "avalista": {"type": "STRING"},
            "garantia": {"type": "STRING"},
            "avaliacao_recente": {"type": "STRING"},
            "valor_causa": {"type": "STRING"},
        },
        "required": [
            "devedor_principal",
            "avalista",
            "garantia",
            "avaliacao_recente",
            "valor_causa",
        ],
    }
    prompt = (
        "Extraia exclusivamente informações explícitas dos documentos judiciais abaixo. "
        "Não infira dados ausentes; nesses campos use 'Não consta'. Preserve valores "
        "monetários e nomes como escritos. O cliente informado pode ser usado como "
        "devedor principal somente se o documento não indicar outro.\n"
        f"Cliente de referência: {nome_cliente}\n"
        f"PETIÇÃO INICIAL:\n{texto_inicial or '(sem texto)'}\n\n"
        f"CTR / GARANTIA:\n{texto_ctr or '(sem texto)'}"
    )
    resposta = _gerar_json(prompt, schema)
    return {
        campo: str(resposta.get(campo) or "").strip()
        for campo in (
            "devedor_principal",
            "avalista",
            "garantia",
            "avaliacao_recente",
            "valor_causa",
        )
    }


_INSTRUCAO_PADRAO_RESUMO_JURIDICO = (
    "Você é um advogado redator de relatórios jurídicos (Recuperação Judicial, Falência e Execuções) "
    "do escritório que representa o Banco Santander.\n"
    "Resuma o ato/documento no padrão exato abaixo:\n"
    "1. FORMATO: Comece diretamente pelo ATOR ou TIPO DE ATO seguido de travessão (–) e do resumo objetivo em 1 a 3 frases curtas, SEM colocar data no início.\n"
    "   Exemplos de início: 'DECISÃO – ...', 'DESPACHO – ...', 'SENTENÇA – ...', 'ACÓRDÃO – ...', "
    "'Santander – ...', 'AJ – ...', 'MP – ...', 'Recuperanda – ...', 'Executados – ...', "
    "'Citação positiva – ...', 'Citação negativa – ...', 'EDITAL – ...'.\n"
    "2. O QUE SEMPRE INCLUIR (quando constar no texto): desfecho concreto "
    "(DEFIRO, INDEFIRO, JULGO PROCEDENTE/IMPROCEDENTE, CONVOLO EM FALÊNCIA, REJEITO, EXTINTO), "
    "valores monetários (R$ ...), classe do crédito (quirografário, extraconcursal, garantia real, etc.), "
    "prazos exatos (ex.: prazo de 05 dias), datas-chave (stay period, 1ª/2ª convocação de AGC), "
    "medidas constritivas/pesquisas (SISBAJUD, RENAJUD, INFOJUD, arresto, penhora, exclusão de avalistas/sócios) "
    "e trecho curto literal entre aspas apenas se for decisivo.\n"
    "3. O QUE NUNCA INCLUIR: saudações ('EXCELENTÍSSIMO SENHOR...'), qualificação/endereços das partes, "
    "rodapés de assinatura digital ('Assinado digitalmente...', 'Para conferir o original...'), "
    "contadores de página ('1 de 3') ou anexos meramente burocráticos (CNH, procuração, comprovante de endereço).\n"
    "4. FIDELIDADE: Nunca invente fatos, números ou datas que não estejam no documento."
)


def _recortar_texto_para_ia(texto: str, limite_chars: int = 36000) -> str:
    txt = str(texto or "").strip()
    if len(txt) <= limite_chars:
        return txt
    inicio = int(limite_chars * 0.55)
    fim = limite_chars - inicio
    return txt[:inicio] + "\n\n[... trecho intermediário omitido ...]\n\n" + txt[-fim:]


_CACHE_PERTINENCIA: dict = {}
_CACHE_ANALISE_IA: dict = {}
_lock_cache_ia = threading.Lock()


def analisar_e_resumir_documento_ia(
    texto: str,
    tipo_doc: str = "",
    modulo: str = "",
    nome_empresa: str = "",
) -> dict:
    """Analisa pertinência e resume o documento em UMA única chamada à API Gemini.

    Retorna {'pertinente': bool, 'motivo': str, 'resumo_andamento': str, 'indica_encerramento': bool}
    e alimenta o cache de pertinência tanto para o texto original quanto para o resumo gerado.
    """
    txt = _recortar_texto_para_ia(texto, limite_chars=36000)
    if not txt:
        return {
            "pertinente": False,
            "motivo": "Texto vazio",
            "resumo_andamento": "",
            "indica_encerramento": False,
        }

    mod_norm = str(modulo or "RJ/FL").strip().upper()
    chave_analise = (mod_norm, str(tipo_doc or "").strip().lower(), hash(txt))
    with _lock_cache_ia:
        if chave_analise in _CACHE_ANALISE_IA:
            return _CACHE_ANALISE_IA[chave_analise]

    schema = {
        "type": "OBJECT",
        "properties": {
            "pertinente": {"type": "BOOLEAN"},
            "motivo": {"type": "STRING"},
            "resumo_andamento": {"type": "STRING"},
            "indica_encerramento": {"type": "BOOLEAN"},
        },
        "required": ["pertinente", "motivo", "resumo_andamento", "indica_encerramento"],
    }
    prompt = (
        f"{_INSTRUCAO_PADRAO_RESUMO_JURIDICO}\n\n"
        "Além de preencher 'resumo_andamento' no padrão acima, classifique:\n"
        "- 'pertinente': true se o ato/documento DEVE entrar no relatório jurídico (decisões, despachos, "
        "sentenças, acórdãos, stay period, convolação em falência, extinção, SISBAJUD/RENAJUD/INFOJUD, "
        "arresto/penhora, habilitação/impugnação de crédito, AGC, manifestações do Santander/AJ/MP ou "
        "pedidos relevantes da Recuperanda/Executados, editais, citações); false se for ato meramente "
        "burocrático (procuração, substabelecimento, CNH, comprovante de endereço, guias/boletos, "
        "certidão de publicação/DJEN/remessa/decurso de rotina, ou cópia de outro processo juntada como 'Documento de Comprovação').\n"
        "- 'motivo': justificativa curta (1 frase) da classificação.\n"
        "- 'indica_encerramento': true apenas se o documento decretar/homologar extinção, arquivamento definitivo, "
        "baixa definitiva ou encerramento da RJ/falência.\n\n"
        f"Fluxo/Módulo: {mod_norm}\n"
        f"Tipo de documento informado: {tipo_doc or 'Não especificado'}\n"
        f"Cliente/Empresa: {nome_empresa or 'Não informada'}\n\n"
        f"TEXTO DO DOCUMENTO:\n{txt}"
    )
    dados = _gerar_json(prompt, schema)
    resultado = {
        "pertinente": bool(dados.get("pertinente", False)),
        "motivo": str(dados.get("motivo") or "").strip(),
        "resumo_andamento": str(dados.get("resumo_andamento") or "").strip(),
        "indica_encerramento": bool(dados.get("indica_encerramento", False)),
    }
    info_pert = {"pertinente": resultado["pertinente"], "motivo": resultado["motivo"]}
    txt_24k = _recortar_texto_para_ia(texto, limite_chars=24000) if resultado["resumo_andamento"] else ""
    with _lock_cache_ia:
        if len(_CACHE_ANALISE_IA) > 1500:
            _CACHE_ANALISE_IA.clear()
        _CACHE_ANALISE_IA[chave_analise] = resultado
        if len(_CACHE_PERTINENCIA) > 2000:
            _CACHE_PERTINENCIA.clear()
        _CACHE_PERTINENCIA[(mod_norm, hash(txt))] = info_pert
        if resultado["resumo_andamento"]:
            _CACHE_PERTINENCIA[(mod_norm, hash(resultado["resumo_andamento"]))] = info_pert
            if txt_24k:
                _CACHE_PERTINENCIA[(mod_norm, hash(txt_24k))] = info_pert
    return resultado


def resumir_texto_juridico_ia(
    texto: str,
    tipo_doc: str = "",
    modulo: str = "",
    nome_empresa: str = "",
) -> str:
    analise = analisar_e_resumir_documento_ia(
        texto,
        tipo_doc=tipo_doc,
        modulo=modulo,
        nome_empresa=nome_empresa,
    )
    return analise.get("resumo_andamento") or ""


def gerar_resumo_executivo_dia_ia(dados_execucao: dict, modulo: str = "") -> str:
    """Gera um resumo executivo curto (3 a 5 linhas) ao final da execução."""
    if not isinstance(dados_execucao, dict) or not ia_disponivel():
        return ""
    schema = {
        "type": "OBJECT",
        "properties": {
            "resumo_executivo": {"type": "STRING"},
        },
        "required": ["resumo_executivo"],
    }
    resumo_input = {
        "modulo": modulo or "RJ",
        "total_processos": dados_execucao.get("total", 0),
        "clientes_atualizados": list((dados_execucao.get("sucessos") or {}).keys())[:30],
        "pastas_nao_encontradas": len(dados_execucao.get("pastas_nao_encontradas") or []),
        "total_erros": len(dados_execucao.get("erros_detalhados") or []),
    }
    prompt = (
        "Gere um resumo executivo objetivo em português (3 a 5 linhas, pronto para enviar à diretoria do escritório) "
        "com base nos números da execução da esteira jurídica abaixo. Não invente dados.\n"
        f"Dados: {json.dumps(resumo_input, ensure_ascii=False)}"
    )
    dados = _gerar_json(prompt, schema)
    return str(dados.get("resumo_executivo") or "").strip()


def analisar_imagem_documento_ia(
    imagem_bytes: bytes,
    tipo_doc: str = "",
    modulo: str = "",
    nome_empresa: str = "",
) -> dict:
    """Lê captura de tela (PNG) de documento exibido no navegador via Gemini Vision.

    Usado quando o portal impede download binário do PDF, evitando envio para tratamento manual.
    """
    if not imagem_bytes:
        return {"pertinente": False, "motivo": "Imagem vazia", "resumo_andamento": "", "data_ato": ""}
    mod_norm = str(modulo or "RJ/FL").strip().upper()
    schema = {
        "type": "OBJECT",
        "properties": {
            "pertinente": {"type": "BOOLEAN"},
            "motivo": {"type": "STRING"},
            "resumo_andamento": {"type": "STRING"},
            "data_ato": {"type": "STRING"},
        },
        "required": ["pertinente", "motivo", "resumo_andamento", "data_ato"],
    }
    prompt = (
        f"{_INSTRUCAO_PADRAO_RESUMO_JURIDICO}\n\n"
        "A imagem anexada é uma captura da tela do portal judicial exibindo um documento/ato processual "
        "(ignore menus laterais, barras de ferramentas ou botões do navegador e foque apenas no conteúdo do documento).\n"
        "Preencha:\n"
        "- 'resumo_andamento': resumo objetivo do documento no padrão acima (ou string vazia se não houver documento visível).\n"
        "- 'pertinente': true se juridicamente relevante para o relatório; false se for apenas burocrático.\n"
        "- 'motivo': justificativa curta.\n"
        "- 'data_ato': DD/MM/AAAA se visível no documento (senão string vazia).\n\n"
        f"Fluxo/Módulo: {mod_norm}\n"
        f"Tipo informado: {tipo_doc or 'Não especificado'}\n"
        f"Empresa: {nome_empresa or 'Não informada'}"
    )
    conteudo = [
        prompt,
        types.Part.from_bytes(data=imagem_bytes, mime_type="image/png"),
    ]
    dados = _gerar_json(prompt, schema, conteudo=conteudo)
    resultado = {
        "pertinente": bool(dados.get("pertinente", False)),
        "motivo": str(dados.get("motivo") or "").strip(),
        "resumo_andamento": str(dados.get("resumo_andamento") or "").strip(),
        "data_ato": str(dados.get("data_ato") or "").strip(),
    }
    if resultado["resumo_andamento"]:
        with _lock_cache_ia:
            if len(_CACHE_PERTINENCIA) > 2000:
                _CACHE_PERTINENCIA.clear()
            _CACHE_PERTINENCIA[(mod_norm, hash(resultado["resumo_andamento"]))] = {
                "pertinente": resultado["pertinente"],
                "motivo": resultado["motivo"],
            }
    return resultado


def classificar_pertinencia_ia(
    texto: str,
    modulo: str = "",
    tipo_doc: str = "",
) -> dict:
    """Classifica se uma movimentação/documento é juridicamente pertinente para o relatório.

    Retorna {'pertinente': bool, 'motivo': str}. Usa cache em memória por
    (modulo, texto) para evitar chamadas repetidas no mesmo texto.
    """
    txt = _recortar_texto_para_ia(texto, limite_chars=24000)
    if not txt:
        return {"pertinente": False, "motivo": "Texto vazio"}

    mod_norm = str(modulo or "RJ/FL").strip().upper()
    chave_cache = (mod_norm, hash(txt))
    with _lock_cache_ia:
        if chave_cache in _CACHE_PERTINENCIA:
            return _CACHE_PERTINENCIA[chave_cache]

    schema = {
        "type": "OBJECT",
        "properties": {
            "pertinente": {"type": "BOOLEAN"},
            "motivo": {"type": "STRING"},
        },
        "required": ["pertinente", "motivo"],
    }
    prompt = (
        "Você é um advogado sênior do time jurídico do Banco Santander avaliando se um andamento/documento "
        "judicial DEVE entrar no relatório jurídico do cliente (pertinente = true) ou se é apenas ato "
        "burocrático/rotineiro sem relevância jurídica (pertinente = false).\n\n"
        "CONSIDERE PERTINENTE (true):\n"
        "- Decisões, decisões monocráticas, despachos, atos ordinatórios, sentenças ou acórdãos relevantes "
        "(deferimento/indeferimento de RJ, prorrogação ou fim de stay period, convolação em falência, extinção, "
        "homologação de PRJ/QGC, julgamento de habilitação/impugnação de crédito, SISBAJUD, RENAJUD, INFOJUD, "
        "arresto, penhora, exclusão de avalistas/sócios, designação/adiamento de AGC).\n"
        "- Manifestações do Banco Santander, Administrador Judicial (AJ), Ministério Público (MP), "
        "ou da Recuperanda/Executados com pedidos de mérito/processuais relevantes (ex.: exceção de "
        "pré-executividade, pedido de stay period, plano de RJ, lista de credores, ata da AGC).\n"
        "- Editais relevantes (1º/2º edital de credores, convocação de AGC) e mandados/certidões de "
        "citação ou intimação com resultado (citação positiva, citação negativa, diligência de oficial).\n\n"
        "Se o andamento/documento NÃO se enquadrar nos critérios acima de PERTINENTE, considere NÃO PERTINENTE (false).\n\n"
        f"Fluxo/Módulo: {mod_norm}\n"
        f"Tipo de documento informado: {tipo_doc or 'Não especificado'}\n\n"
        f"CONTEÚDO A AVALIAR:\n{txt}"
    )
    dados = _gerar_json(prompt, schema)
    resultado = {
        "pertinente": bool(dados.get("pertinente", False)),
        "motivo": str(dados.get("motivo") or "").strip(),
    }
    with _lock_cache_ia:
        if len(_CACHE_PERTINENCIA) > 2000:
            _CACHE_PERTINENCIA.clear()
        _CACHE_PERTINENCIA[chave_cache] = resultado
    return resultado


def analisar_pdf_scan_rj_fl(
    pdf_bytes: bytes,
    tipo_processo: str = "",
    nome_empresa: str = "",
) -> dict:
    if not pdf_bytes or b"%PDF" not in pdf_bytes[:2048]:
        return {"resumo_andamento": "", "tipo_documento": "", "data_deferimento_ou_decretacao": "", "administrador_judicial": "", "menciona_santander": False, "data_ato": ""}

    # Se o PDF for muito grande (>12 MB), reduz para as primeiras 12 páginas para evitar 400 INVALID_ARGUMENT.
    if len(pdf_bytes) > 12 * 1024 * 1024:
        try:
            import io
            import pypdf
            leitor = pypdf.PdfReader(io.BytesIO(pdf_bytes))
            escritor = pypdf.PdfWriter()
            for pag in leitor.pages[:12]:
                escritor.add_page(pag)
            buf_reduzido = io.BytesIO()
            escritor.write(buf_reduzido)
            pdf_reduzido = buf_reduzido.getvalue()
            if pdf_reduzido:
                pdf_bytes = pdf_reduzido
        except Exception:
            pass
    if len(pdf_bytes) > 18 * 1024 * 1024:
        return {"resumo_andamento": "", "tipo_documento": "", "data_deferimento_ou_decretacao": "", "administrador_judicial": "", "menciona_santander": False, "data_ato": ""}

    schema = {
        "type": "OBJECT",
        "properties": {
            "resumo_andamento": {"type": "STRING"},
            "tipo_documento": {"type": "STRING"},
            "data_deferimento_ou_decretacao": {"type": "STRING"},
            "administrador_judicial": {"type": "STRING"},
            "menciona_santander": {"type": "BOOLEAN"},
            "data_ato": {"type": "STRING"},
        },
        "required": [
            "resumo_andamento",
            "tipo_documento",
            "data_deferimento_ou_decretacao",
            "administrador_judicial",
            "menciona_santander",
            "data_ato",
        ],
    }
    prompt = (
        f"{_INSTRUCAO_PADRAO_RESUMO_JURIDICO}\n\n"
        "Leia o PDF judicial anexado (inclusive se for documento escaneado/imagem) e preencha "
        "'resumo_andamento' no padrão acima. Informe também 'tipo_documento', 'data_ato' (DD/MM/AAAA se constar), "
        "eventual 'data_deferimento_ou_decretacao', 'administrador_judicial' e 'menciona_santander'. "
        "Quando não constar, use string vazia; 'menciona_santander' deve ser false se não houver menção explícita.\n"
        f"Fluxo: {tipo_processo or 'RJ/FL'}\n"
        f"Empresa: {nome_empresa or 'Não informada'}"
    )
    conteudo = [
        prompt,
        types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf"),
    ]
    return _gerar_json(prompt, schema, conteudo=conteudo)


def corrigir_data_futura_ia(
    data_errada: str,
    contexto_word: str = "",
    hoje_str: str = "",
) -> str:
    """Usa o Gemini para inferir a data real (<= hoje) quando há erro de digitação futura no Word."""
    schema = {
        "type": "OBJECT",
        "properties": {
            "data_corrigida": {"type": "STRING"},
            "motivo": {"type": "STRING"},
        },
        "required": ["data_corrigida", "motivo"],
    }
    prompt = (
        "Você está corrigindo um erro de digitação de data em um relatório jurídico Word.\n"
        f"Data inválida encontrada no Word (no futuro): {data_errada}\n"
        f"Data real de hoje: {hoje_str}\n\n"
        "Regras:\n"
        "- A data corrigida DEVE estar no formato DD/MM/AAAA e NÃO pode ser posterior à data de hoje.\n"
        "- Se o erro for de ano (ex.: 11/08/2028 quando as movimentações são de 2026), ajuste para o ano correto.\n"
        "- Se for um dia à frente por erro de digitação (ex.: 19/12/2026 quando hoje é 18/12/2026), ajuste para a data coerente.\n\n"
        f"Contexto do processo no Word:\n{str(contexto_word or '')[:2000]}"
    )
    res = _gerar_json(prompt, schema)
    return str(res.get("data_corrigida") or "").strip()
