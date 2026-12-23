# -*- coding: utf-8 -*-
"""Implementações compartilhadas de consulta ao PJe.

O módulo recebe um provedor de serviços para funções transversais; regras de fluxo
RJ/FL permanecem nos orquestradores. O AGRO continua com sua consulta especializada.
"""

import io
import os
import re
import time
import unicodedata
import urllib.parse
from concurrent.futures import ThreadPoolExecutor

try:
    import pypdf
except ImportError:
    pypdf = None

from filtro_movimentacoes import motivo_data_corte_invalida, parse_data_movimentacao
import captcha_compartilhado as _modulo_captcha

# Ícone de imprimir da movimentação mais recente da timeline do PJe
# (informado pelo operador; os demais usam a mesma estrutura/classe no card).
XPATH_BTN_IMPRIMIR_PJE = (
    "/html/body/div[1]/div[2]/div[2]/table/tbody/tr[2]/td/table/tbody/tr/td/"
    "form[1]/div[2]/div[1]/div[4]/div[2]/div[2]/i[2]"
)

TIMEOUT_CAPTCHA_PADRAO_SEG = 180.0
TIMEOUT_RESULTADOS_PJE_SEG = 45.0
TIMEOUT_RESULTADOS_PJE_2G_SEG = 45.0
TIMEOUT_CARREGAMENTO_CONSULTA_PJE_SEG = 120.0
TIMEOUT_CARREGAMENTO_TIMELINE_PJE_SEG = 45.0
TIMEOUT_TROCA_PAINEL_PJE_SEG = 15.0
_SERVICOS = None

BASE_XPATH_NUM = "/html/body/div[1]/div/div/div/div[2]/form/div[1]/div/div/div[5]/div/div/div[2]"
SEL_CAMPOS_NUM = 'input[type="text"][id^="fPP:numeroProcesso:"]:not([disabled]):not([readonly])'
XPATHS_CAMPOS_NUM_ABSOLUTOS = (
    "/html/body/div[1]/div/div/div/div[2]/form/div[1]/div/div/div[5]/div/div/div[2]/input[1]",
    "/html/body/div[1]/div/div/div/div[2]/form/div[1]/div/div/div[5]/div/div/div[2]/input[2]",
    "/html/body/div[1]/div/div/div/div[2]/form/div[1]/div/div/div[5]/div/div/div[2]/input[3]",
    "/html/body/div[1]/div/div/div/div[2]/form/div[1]/div/div/div[5]/div/div/div[2]/input[4]",
    "/html/body/div[1]/div/div/div/div[2]/form/div[1]/div/div/div[5]/div/div/div[2]/input[5]",
    "/html/body/div[1]/div/div/div/div[2]/form/div[1]/div/div/div[5]/div/div/div[2]/input[6]",
)
SEL_BTN_LIMPAR_PJE = (
    "input[id*='clearButtonProcessos'], input[name*='clearButtonProcessos'], "
    "input[id*='btnLimpar'], input[id*='limpar'], "
    "input[value='Limpar'], input[value='LIMPAR'], "
    "button:has-text('Limpar'), button:has-text('LIMPAR')"
)

def configurar_servicos(servicos) -> None:
    global _SERVICOS
    if servicos is None:
        raise ValueError("O módulo PJe precisa de um provedor de serviços.")
    _SERVICOS = servicos

def _svc():
    if _SERVICOS is None:
        raise RuntimeError("Provedor de serviços do PJe ainda não configurado.")
    return _SERVICOS


def preencher_numero_receita_pje(page, elemento, digitos: str, numero_processo: str) -> None:
    """Preenche o número CNJ nos seis campos da ação PREENCHER_PJE_6."""
    form_pai = elemento.locator("xpath=ancestor::form[1]")
    inputs_pje = form_pai.locator('input[type="text"]:not([disabled]):not([readonly])').locator("visible=true")
    if inputs_pje.count() >= 6:
        preencher_campos_numero_pje(page, inputs_pje, digitos)
    else:
        elemento.fill(numero_processo)
    page.wait_for_timeout(200)


def preencher_campos_numero_pje(
    page,
    campos,
    digitos: str,
    stop_event=None,
) -> bool:
    """Preenche e valida os seis segmentos do número CNJ."""
    digitos = re.sub(r"\D", "", str(digitos or ""))
    if len(digitos) != 20:
        raise ValueError(f"Número CNJ inválido: esperados 20 dígitos, recebidos {len(digitos)}.")

    partes = [
        digitos[0:7],
        digitos[7:9],
        digitos[9:13],
        digitos[13:14],
        digitos[14:16],
        digitos[16:20],
    ]
    quantidade = campos.count()
    if quantidade < 6:
        raise ValueError(f"Campos CNJ insuficientes: encontrados {quantidade}, necessários 6.")

    campos_alvo = [campos.nth(indice) for indice in range(6)]
    indices_a_preencher = []
    for indice, (campo, parte) in enumerate(zip(campos_alvo, partes)):
        if stop_event and stop_event.is_set():
            return False
        try:
            valor_atual = (campo.input_value() or "").strip()
        except Exception as erro_leitura:
            raise RuntimeError(f"Não foi possível ler o campo CNJ {indice + 1}: {erro_leitura}") from erro_leitura
        if valor_atual == parte:
            continue

        try:
            editavel = campo.is_editable()
        except Exception as erro_estado:
            raise RuntimeError(f"Não foi possível verificar o campo CNJ {indice + 1}: {erro_estado}") from erro_estado
        if not editavel:
            raise RuntimeError(
                f"Campo CNJ {indice + 1} não é editável e contém '{valor_atual}'."
            )
        indices_a_preencher.append(indice)

    for indice in indices_a_preencher:
        if stop_event and stop_event.is_set():
            return False
        campo = campos_alvo[indice]
        erro_limpeza_direta = None
        try:
            campo.fill("", timeout=4000)
        except Exception as erro:
            erro_limpeza_direta = erro

        try:
            valor_atual = (campo.input_value(timeout=4000) or "").strip()
        except Exception as erro_leitura:
            valor_atual = None
            erro_limpeza_direta = erro_limpeza_direta or erro_leitura

        if valor_atual is None or valor_atual:
            try:
                campo.click(force=True, timeout=4000)
                campo.press("Control+A")
                campo.press("Backspace")
                page.wait_for_timeout(100)
                valor_atual = (campo.input_value(timeout=4000) or "").strip()
            except Exception as erro_teclado:
                detalhe_direto = f"; limpeza direta: {erro_limpeza_direta}" if erro_limpeza_direta else ""
                raise RuntimeError(
                    f"Não foi possível limpar o campo CNJ {indice + 1}{detalhe_direto}; "
                    f"falha na limpeza por teclado: {erro_teclado}"
                ) from erro_teclado

        if valor_atual is None or valor_atual:
            detalhe = f" ({erro_limpeza_direta})" if erro_limpeza_direta else ""
            raise RuntimeError(
                f"Campo CNJ {indice + 1} não ficou vazio após as tentativas de limpeza{detalhe}."
            )

    for indice in indices_a_preencher:
        if stop_event and stop_event.is_set():
            return False

        parte = partes[indice]
        campo = campos_alvo[indice]
        ultimo_erro = None
        preenchido = False
        for tentativa in range(3):
            try:
                campo.click(force=True, timeout=4000)
                if tentativa:
                    campo.fill("", timeout=4000)
                campo.press_sequentially(parte, delay=25 if tentativa < 2 else 35)
                page.wait_for_timeout(120)
                if (campo.input_value(timeout=4000) or "").strip() == parte:
                    preenchido = True
                    break
            except Exception as erro_preenchimento:
                ultimo_erro = erro_preenchimento

        if not preenchido:
            valor_final = ""
            try:
                valor_final = (campo.input_value() or "").strip()
            except Exception:
                pass
            detalhe = f" ({ultimo_erro})" if ultimo_erro else ""
            raise RuntimeError(
                f"Campo CNJ {indice + 1} ficou '{valor_final}', esperado '{parte}' após 3 tentativas{detalhe}."
            )

    if stop_event and stop_event.is_set():
        return False

    page.wait_for_timeout(150)
    valores = [(campos.nth(indice).input_value() or "").strip() for indice in range(6)]
    if valores != partes:
        raise RuntimeError(f"Número CNJ divergente nos campos: esperado {partes}, preenchido {valores}.")
    return True


def obter_url_consulta_direta_pje(url_atual: str) -> str:
    try:
        u = urllib.parse.urlparse(url_atual)
        seg = [x for x in u.path.split("/") if x]
        if u.scheme in ("http", "https") and seg and "sso" not in u.netloc.lower():
            return f"{u.scheme}://{u.netloc}/{seg[0]}/Processo/ConsultaProcesso/listView.seam"
    except Exception:
        pass
    return None


def _frames_seguros_pje(pagina, permitir_viewer: bool = False, apenas_mesma_origem: bool = True) -> list:
    """Retorna apenas frames seguros para evaluate/locator, ignorando frames vazios, about:blank e CAPTCHAs terceiros."""
    if pagina is None:
        return []
    try:
        if pagina.is_closed():
            return []
    except Exception:
        return []
    try:
        main_fr = pagina.main_frame
    except Exception:
        return [pagina]
    url_base = str(getattr(pagina, "url", "") or "").strip()
    host_base = ""
    try:
        host_base = urllib.parse.urlparse(url_base).netloc.lower()
    except Exception:
        host_base = ""
    terceiros_ignorar = (
        "recaptcha",
        "google.com",
        "gstatic.com",
        "hcaptcha.com",
        "cloudflare.com",
        "ntp.msn.com",
    )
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


def localizar_campos_numero_pje(page):
    seletores_container = (
        f"xpath={BASE_XPATH_NUM}/input",
        'input[type="text"][id^="fPP:numeroProcesso:"]',
        "xpath=/html/body/div[5]/div/div/div/div[2]/form/div[1]/div/div/div[5]/div/div/div[2]/input",
        "xpath=//form//div[5]/div/div/div[2]/input[@type='text']",
    )
    for frame in _frames_seguros_pje(page):
        try:
            loc_abs = frame.locator("xpath=" + " | ".join(XPATHS_CAMPOS_NUM_ABSOLUTOS))
            if loc_abs.count() == 6 and loc_abs.first.is_visible():
                return loc_abs, frame
        except Exception:
            pass

        for sel in seletores_container:
            try:
                loc = frame.locator(sel)
                if loc.count() >= 6 and loc.first.is_visible():
                    return loc, frame
            except Exception:
                continue
    return None, None


def fechar_modal_certificado_pje(page, timeout_seg: float = 2.0) -> None:
    fim_modal = time.time() + timeout_seg
    tentativas_fechar = 0
    while time.time() < fim_modal and tentativas_fechar < 3:
        fechou_nesta_rodada = False
        for frame in _frames_seguros_pje(page):
            try:
                btn_ma = frame.locator(
                    "xpath=/html/body/div[7]/div[2]/div/div[2]/div/form/span/i | "
                    "/html/body/div[7]/div[2]/div/div[2]/div/form/span"
                ).locator("visible=true").first
                if btn_ma.count() > 0:
                    print("  [PJE] Modal detectado (PJe MA / aviso). Fechando...")
                    btn_ma.click(force=True, timeout=2000)
                    page.wait_for_timeout(450)
                    fechou_nesta_rodada = True
                    tentativas_fechar += 1
                    break

                aviso = frame.locator(
                    "text=/certificado.*expirar/i, text=/certificado.*pr[oó]ximo/i, "
                    ".rich-mpnl-text:has-text('certificado'), .ui-dialog:has-text('certificado'), "
                    ".modal:has-text('certificado')"
                )
                if aviso.count() == 0:
                    continue
                btn_close = frame.locator(
                    "button:has-text('OK'), input[value='OK'], input[value='Ok'], a:has-text('OK'), "
                    "button:has-text('Fechar'), input[value='Fechar'], "
                    "span.btn-fechar, span.btn-fechar i.icon-fechar, .rich-mpnl-controls a, button.close"
                ).locator("visible=true").first
                if btn_close.count() > 0:
                    print("  [PJE] Modal de certificado detectado. Clicando em OK/Fechar...")
                    btn_close.click(force=True, timeout=2000)
                    page.wait_for_timeout(450)
                    fechou_nesta_rodada = True
                    tentativas_fechar += 1
                    break
            except Exception:
                continue
        if fechou_nesta_rodada:
            continue
        page.wait_for_timeout(200)


def _esta_em_cloudflare(page) -> bool:
    try:
        url = (page.url or "").lower()
        titulo = (page.title() or "").lower()
        txt = (page.locator("body").inner_text(timeout=800) or "").lower()
        marcadores = (
            "verificando se você não é um bot",
            "verificando se você é humano", "executando verificação de segurança",
            "verifique que você é humano", "verifique se você é humano",
            "checking your browser", "verify you are human", "just a moment",
            "enable javascript and cookies to continue",
        )
        return "challenges.cloudflare.com" in url or any(
            m in txt or m in titulo for m in marcadores
        )
    except Exception:
        return False


def _token_captcha_ja_resolvido(page) -> bool:
    """Retorna True se algum campo oculto ou API JS do CAPTCHA já tiver token preenchido."""
    for fr in _frames_seguros_pje(page, permitir_viewer=False, apenas_mesma_origem=False):
        try:
            url_fr = (getattr(fr, "url", "") or "").lower()
            if any(k in url_fr for k in ("viewer.html", ".pdf", "binario", "download", "blob:")):
                continue
            nomes_tokens = list(_svc()._NOMES_TOKENS_CAPTCHA) + list(_TOKENS_CAPTCHA_TENCENT_PJE)
            if fr.evaluate(
                """(nomes) => {
                    for (const n of nomes) {
                        const els = Array.from(document.getElementsByName(n));
                        const porId = document.getElementById(n);
                        if (porId && !els.includes(porId)) els.push(porId);
                        for (const el of els) {
                            if ((el.value || '').trim().length > 10) return true;
                        }
                    }
                    if (window.grecaptcha && typeof window.grecaptcha.getResponse === 'function') {
                        try {
                            const r = window.grecaptcha.getResponse();
                            if (r && String(r).trim().length > 10) return true;
                        } catch (_) {}
                    }
                    if (window.hcaptcha && typeof window.hcaptcha.getResponse === 'function') {
                        try {
                            const rh = window.hcaptcha.getResponse();
                            if (rh && String(rh).trim().length > 10) return true;
                        } catch (_) {}
                    }
                    return false;
                }""",
                nomes_tokens,
            ):
                return True
        except Exception:
            continue
    return False


_TEXTOS_DESAFIO_SLIDER_PJE = (
    "arraste a peca",
    "arraste a peca de quebra cabeca",
    "arraste a peca para o local correto",
    "encaixe a peca",
    "deslize a peca",
    "deslize para completar",
    "arraste para verificar",
    "drag the puzzle piece",
    "drag the piece to the correct",
    "slide the puzzle",
    "slide to complete",
    "slide to verify",
    "complete the puzzle",
)

# Campos ocultos que o widget TCaptcha (Tencent) do PJe preenche quando o
# desafio é validado. O iframe do widget NÃO é removido da página: fica apenas
# invisível/fora da tela, então o token é o sinal mais confiável de sucesso.
_TOKENS_CAPTCHA_TENCENT_PJE = (
    "fPP:tencentCaptchaTicket",
    "fPP:tencentCaptchaRandStr",
)


def _normalizar_texto_desafio_pje(texto: str) -> str:
    texto = unicodedata.normalize("NFKD", str(texto or "").lower())
    texto = "".join(char for char in texto if not unicodedata.combining(char))
    texto = re.sub(r"[^a-z0-9]+", " ", texto)
    return " ".join(texto.split())


def _ha_captcha_formulario_pje(page) -> bool:
    """
    Seção B4:
    Detecta CAPTCHA embutido no formulário do PJe, incluindo desafios visuais
    de slider, considerando iframes, texto visível, widgets e tokens.
    Se o token já estiver resolvido, não bloqueia.
    """
    if page is None:
        return False
    try:
        if page.is_closed():
            return False
    except Exception:
        return False

    if _token_captcha_ja_resolvido(page):
        return False

    return _modulo_captcha.ha_captcha(
        page,
        tokens=list(_svc()._NOMES_TOKENS_CAPTCHA) + list(_TOKENS_CAPTCHA_TENCENT_PJE),
        textos=_TEXTOS_DESAFIO_SLIDER_PJE,
    )


def tratar_cloudflare_se_presente(
    page,
    uf: str,
    grau: str = "1",
    numero_processo: str = "",
    cliente: str = "",
    stop_event=None,
    retomar_event=None,
    aguardar_retomada_cb=None,
    timeout_espera: float = TIMEOUT_CAPTCHA_PADRAO_SEG,
) -> str:
    """
    Seção B3:
    Em modo PAUSAR, pausa em qualquer UF (não apenas SE/BA), traz o Edge para frente,
    notifica a GUI quando houver callback, respeita stop_event / retomar_event e devolve
    "TIMEOUT" se estourar o tempo limite. Em modo PULAR, mantém o comportamento atual.
    """
    if not _esta_em_cloudflare(page):
        return "OK"

    print(f"  [CLOUDFLARE] Verificacao detectada em {uf} {grau}ºG. Aguardando ate 12s...")
    fim_auto = time.time() + 12
    while time.time() < fim_auto:
        if stop_event and stop_event.is_set():
            return "PULADO"
        time.sleep(0.6)
        if not _esta_em_cloudflare(page):
            print("  [CLOUDFLARE] Verificacao concluida automaticamente!")
            try:
                page.wait_for_load_state("domcontentloaded", timeout=8000)
            except Exception:
                pass
            return "OK"

    if _svc().MODO_CLOUDFLARE.upper() == "PAUSAR":
        try:
            if not page.is_closed():
                page.bring_to_front()
        except Exception:
            pass

        print(f"\a  [CLOUDFLARE - PAUSA] Clique na caixinha de verificacao no Edge ({uf} {grau}ºG) (limite: {int(timeout_espera)}s)...")
        print("  [CLOUDFLARE - PAUSA] O robo retomara automaticamente assim que o PJe carregar ou ao clicar em Retomar...")

        if aguardar_retomada_cb is not None:
            try:
                aguardar_retomada_cb(
                    f"Resolva o desafio Cloudflare no Edge ({uf} {grau}ºG) e clique em Retomar (ou aguarde liberar)."
                )
            except Exception as e_cb:
                print(f"  [CLOUDFLARE AVISO] Falha ao notificar callback da GUI: {e_cb}")

        fim_pausa = time.time() + float(timeout_espera)
        while time.time() < fim_pausa:
            if stop_event and stop_event.is_set():
                return "PULADO"
            try:
                if page.is_closed():
                    return "PULADO"
            except Exception:
                return "PULADO"

            if retomar_event is not None and retomar_event.is_set():
                retomar_event.clear()
                print("  [CLOUDFLARE] Retomada confirmada via retomar_event! Prosseguindo...")
                try:
                    page.wait_for_load_state("domcontentloaded", timeout=10000)
                except Exception:
                    pass
                return "OK"

            if not _esta_em_cloudflare(page):
                print("  [CLOUDFLARE] Liberacao detectada! Retomando automacao...")
                try:
                    page.wait_for_load_state("domcontentloaded", timeout=10000)
                except Exception:
                    pass
                return "OK"

            time.sleep(0.7)

        motivo_to = f"Tempo limite ({int(timeout_espera)}s) esgotado aguardando Cloudflare em {uf} {grau}ºG."
        print(f"  [CLOUDFLARE TIMEOUT] {motivo_to}")
        _svc().registrar_falha_localizacao_extracao("pje", uf, grau, numero_processo, cliente, motivo_to, page=page)
        return "TIMEOUT"

    motivo = f"Bloqueio Cloudflare exigiu verificacao humana em {uf} {grau}ºG."
    print(f"  [CLOUDFLARE] {motivo}")
    _svc().registrar_falha_localizacao_extracao("pje", uf, grau, numero_processo, cliente, motivo, page=page)
    return "PULADO"


# ---------------------------------------------------------------------------
# CAPTCHA Tencent (slider) do PJe BA.
#
# O solver automático arrasta a peça do quebra-cabeça (TCaptcha) assim que o
# iframe do widget aparece, igual ao fluxo homologado no TJBA. O widget, porém,
# NÃO remove o iframe após o desafio ser validado: ele o esconde (opacidade 0 /
# fora da tela) e preenche os campos ocultos fPP:tencentCaptchaTicket e
# fPP:tencentCaptchaRandStr. Por isso a checagem de "captcha ativo" considera a
# visibilidade real do iframe e os tokens preenchidos.
# ---------------------------------------------------------------------------
CAPTCHA_BA_MODO_AUTOMATICO = True
MAX_TENTATIVAS_SOLVER_BA = 3
_SOLVER_TENCENT_BA = None
_SOLVER_TENCENT_BA_INDISPONIVEL = False
_CONTEXTOS_SOLVER_BA = set()


def _obter_solver_tencent_ba():
    """Instância única do solver Tencent, ou None se as dependências (opencv/numpy) faltarem."""
    global _SOLVER_TENCENT_BA, _SOLVER_TENCENT_BA_INDISPONIVEL
    if _SOLVER_TENCENT_BA_INDISPONIVEL:
        return None
    if _SOLVER_TENCENT_BA is None:
        try:
            from solver_captcha_tencent import SolverCaptchaTencent
            import cv2  # noqa: F401
            import numpy  # noqa: F401
            _SOLVER_TENCENT_BA = SolverCaptchaTencent(
                log_fn=lambda msg: print(f"  [CAPTCHA TENCENT BA] {msg}")
            )
        except Exception as erro_import:
            _SOLVER_TENCENT_BA_INDISPONIVEL = True
            print(
                "  [CAPTCHA TENCENT BA] Solver automático indisponível "
                f"({erro_import}). Instale: pip install opencv-python numpy. "
                "O fluxo manual anterior será usado."
            )
            return None
    return _SOLVER_TENCENT_BA


def _preparar_solver_tencent_ba(page, uf: str):
    """Instala (uma vez por contexto do Edge) o grampo de rede do solver e zera as imagens capturadas.

    Deve ser chamado ANTES de clicar em Pesquisar, pois as imagens do puzzle são baixadas quando o
    CAPTCHA abre. O grampo é no contexto, para valer também para a aba de detalhes. Só atua na BA.
    """
    if str(uf or "").strip().upper() != "BA" or not CAPTCHA_BA_MODO_AUTOMATICO:
        return None
    solver = _obter_solver_tencent_ba()
    if solver is None:
        return None
    try:
        contexto = page.context
        if id(contexto) not in _CONTEXTOS_SOLVER_BA:
            solver.instalar(contexto)
            _CONTEXTOS_SOLVER_BA.add(id(contexto))
        else:
            solver.reset()
    except Exception as erro_instalar:
        print(f"  [CAPTCHA TENCENT BA] Não foi possível instalar o interceptador: {erro_instalar}")
        return None
    return solver


def _resolver_tencent_ba(page, solver, tentativa: int) -> bool:
    """Uma tentativa do solver; True se o CAPTCHA deixou de estar ativo depois do arraste."""
    print(f"  [CAPTCHA TENCENT BA] Solver automático: tentativa {tentativa}/{MAX_TENTATIVAS_SOLVER_BA}.")
    try:
        solver.resolver(page)
    except Exception as erro_solver:
        print(f"  [CAPTCHA TENCENT BA] Erro no solver: {erro_solver}")
    try:
        # O resolver já aguarda 4s após soltar o mouse; confirma por mais alguns
        # instantes caso o PJe demore a preencher o token/esconder o iframe.
        fim = time.time() + 3.0
        while time.time() < fim:
            if not solver.iframe_presente(page):
                return True
            page.wait_for_timeout(300)
        return False
    except Exception:
        return False


def _captcha_formulario_ativo_para_uf(uf: str) -> bool:
    # RN, PA (TJPA), MG (TJMG) e MT (TJMT) não possuem CAPTCHA no fluxo de detalhes após abrir o processo.
    return str(uf or "").strip().upper() not in ("RN", "PA", "MG", "MT")


def _captcha_esperado_apos_consultar(uf: str) -> bool:
    """Só a BA exibe CAPTCHA logo após clicar em Consultar/Pesquisar.

    Em todos os outros tribunais o CAPTCHA (quando existe) só aparece depois de
    clicar no número do processo. Aguardar CAPTCHA antes disso fazia, por
    exemplo, o PJe PA parar fora do momento e perder tempo.
    """
    return str(uf or "").strip().upper() == "BA"


def tratar_captcha_formulario_pje(
    page,
    uf: str,
    grau: str = "1",
    stop_event=None,
    retomar_event=None,
    aguardar_retomada_cb=None,
    timeout_espera: float = TIMEOUT_CAPTCHA_PADRAO_SEG,
    forcar: bool = False,
):
    """
    Seção B1:
    Pausa de verdade ao detectar CAPTCHA no formulário do PJe.
    Retornos:
      - True: resolvido / ausente / retomado manualmente
      - "TIMEOUT": estourou o tempo limite (nunca devolve True no estouro)
      - False: interrompido por stop_event ou página fechada
    """
    if not _captcha_formulario_ativo_para_uf(uf) and not forcar:
        return True

    if not _ha_captcha_formulario_pje(page):
        return True

    try:
        if not page.is_closed():
            page.bring_to_front()
    except Exception:
        pass

    eh_ba = str(uf or "").strip().upper() == "BA"
    if eh_ba and CAPTCHA_BA_MODO_AUTOMATICO:
        solver_ba = _obter_solver_tencent_ba()
        if solver_ba is not None:
            # BA: resolve sozinho, sem popup. Se não conseguir, devolve TIMEOUT (a esteira registra e segue).
            for tentativa_ba in range(1, MAX_TENTATIVAS_SOLVER_BA + 1):
                if stop_event and stop_event.is_set():
                    return False
                if _resolver_tencent_ba(page, solver_ba, tentativa_ba):
                    return True
            return True if not (solver_ba.iframe_presente(page) or _ha_captcha_formulario_pje(page)) else "TIMEOUT"
    print(f"\a  [CAPTCHA PJE] Resolva o CAPTCHA no formulario ({uf} {grau}ºG) no Edge (limite: {int(timeout_espera)}s)...")
    if eh_ba:
        print("  [CAPTCHA PJE BA] Resolva manualmente o desafio visual (inclusive slider, se exibido), clique em 'Avançar' no portal e depois em 'Retomar' na automação.")
    else:
        print("  [CAPTCHA PJE] A esteira retomara automaticamente assim que validar ou ao clicar em Retomar...")

    if aguardar_retomada_cb is not None:
        try:
            instrucao = (
                f"PJe BA ({grau}ºG): conclua manualmente o desafio visual, clique em 'Avançar' no portal e depois em Retomar."
                if eh_ba else
                f"Resolva o CAPTCHA no formulário do PJe ({uf} {grau}ºG) no Edge e clique em Retomar (ou aguarde resolução)."
            )
            aguardar_retomada_cb(instrucao)
        except Exception as e_cb:
            print(f"  [CAPTCHA PJE AVISO] Falha ao notificar callback da GUI: {e_cb}")

    fim = time.time() + float(timeout_espera)
    while time.time() < fim:
        if stop_event and stop_event.is_set():
            return False
        try:
            if page.is_closed():
                return False
        except Exception:
            return False

        if retomar_event is not None and retomar_event.is_set():
            retomar_event.clear()
            if str(uf or "").strip().upper() == "BA":
                print("  [CAPTCHA PJE BA] Retomada manual confirmada após avanço no portal.")
                page.wait_for_timeout(300)
                return True
            else:
                print("  [CAPTCHA PJE] Retomada confirmada via retomar_event! Prosseguindo...")
                page.wait_for_timeout(300)
                return True

        if not _ha_captcha_formulario_pje(page):
            if eh_ba:
                # BA não retoma automaticamente: aguarda o clique manual em Retomar,
                # que deve ocorrer após o operador resolver e avançar no portal.
                # Ha captcha ausente -> desafio considerado resolvido; segue o fluxo.
                print("  [CAPTCHA PJE BA] Desafio nao detectado apos retomada; retomando execucao...")
                page.wait_for_timeout(400)
                return True
            print("  [CAPTCHA PJE] CAPTCHA resolvido! Retomando...")
            page.wait_for_timeout(400)
            return True

        try:
            if not page.is_closed():
                page.bring_to_front()
        except Exception:
            pass

        time.sleep(0.6)

    print(f"  [CAPTCHA PJE TIMEOUT] Tempo limite ({int(timeout_espera)}s) atingido aguardando CAPTCHA em {uf} {grau}ºG.")
    return "TIMEOUT"


def _registrar_falha_captcha_ou_cf(
    sistema: str,
    uf: str,
    grau: str,
    numero_processo: str,
    cliente: str,
    status_str: str,
    page=None,
    erros_detalhados: list = None,
) -> str:
    """
    Registra ocorrência de TIMEOUT / PULAR no diagnóstico em disco e em erros_detalhados
    sem derrubar a esteira, devolvendo "TIMEOUT" ou "PULAR".
    """
    status_normalizado = "PULADO" if status_str in ("PULAR", "PULADO") else status_str
    rotulo = "Timeout de CAPTCHA/Cloudflare" if status_normalizado == "TIMEOUT" else "Bloqueio/CAPTCHA pulado"
    motivo = f"{rotulo} em {sistema.upper()} {uf} {grau}ºG no processo {numero_processo}."
    evidencia = _svc().registrar_falha_localizacao_extracao(
        sistema, uf, grau, numero_processo, cliente, motivo, page=page
    )
    if isinstance(erros_detalhados, list):
        erros_detalhados.append({
            "sistema": sistema.upper(),
            "uf": str(uf or "-").upper(),
            "grau": grau,
            "cliente": cliente,
            "numero_processo": numero_processo,
            "motivo": motivo,
            "acao_humana": f"Registrado automaticamente ({status_normalizado}) e seguido para o próximo",
            "anotacao": "",
            "evidencia_txt": (evidencia or {}).get("txt", ""),
            "evidencia_print": (evidencia or {}).get("png", ""),
        })
    return status_normalizado


def preparar_tela_consulta_pje(
    page,
    uf: str,
    grau: str = "1",
    numero_processo: str = "",
    cliente: str = "",
    stop_event=None,
    retomar_event=None,
    aguardar_retomada_cb=None,
    timeout_captcha: float = TIMEOUT_CAPTCHA_PADRAO_SEG,
    erros_detalhados: list = None,
):
    """
    Seção B2:
    Retorna:
      - True: tela pronta
      - "TIMEOUT" ou "PULAR": falha registrada no diagnóstico para seguir ao próximo processo
      - False: não carregou ou interrompido

    O CAPTCHA do formulário é tratado somente depois de enviar a pesquisa.
    """
    st_cf = tratar_cloudflare_se_presente(
        page,
        uf,
        grau,
        numero_processo,
        cliente,
        stop_event=stop_event,
        retomar_event=retomar_event,
        aguardar_retomada_cb=aguardar_retomada_cb,
        timeout_espera=timeout_captcha,
    )
    if st_cf in ("PULADO", "TIMEOUT"):
        return _registrar_falha_captcha_ou_cf(
            "pje", uf, grau, numero_processo, cliente, st_cf, page=page, erros_detalhados=erros_detalhados
        )

    fechar_modal_certificado_pje(page, timeout_seg=2.0)

    campos, _ = localizar_campos_numero_pje(page)
    if campos is not None:
        return True

    print(f"  [PJE {grau}ºG] Navegando ate a tela de consulta de processos...")
    if uf not in ("PE", "BA"):
        try:
            btn_painel = page.locator("input[name*='j_id'][value*='Painel'], input[value='Painel do usuário'], input[value*='Painel']").first
            if btn_painel.count() > 0 and btn_painel.is_visible():
                btn_painel.click(force=True)
                page.wait_for_load_state("domcontentloaded")
                page.wait_for_timeout(600)
        except Exception:
            pass

    try:
        aba_consulta = page.locator("#tabConsultaProcesso_lbl, td:has-text('Consulta processos'), .abaConsultaProcesso").first
        if aba_consulta.count() > 0 and aba_consulta.is_visible():
            aba_consulta.click(force=True)
            page.wait_for_timeout(800)
    except Exception:
        pass

    fim_espera = time.time() + 4
    while time.time() < fim_espera:
        if _esta_em_cloudflare(page):
            st_cf2 = tratar_cloudflare_se_presente(
                page,
                uf,
                grau,
                numero_processo,
                cliente,
                stop_event=stop_event,
                retomar_event=retomar_event,
                aguardar_retomada_cb=aguardar_retomada_cb,
                timeout_espera=timeout_captcha,
            )
            if st_cf2 in ("PULADO", "TIMEOUT"):
                return _registrar_falha_captcha_ou_cf(
                    "pje", uf, grau, numero_processo, cliente, st_cf2, page=page, erros_detalhados=erros_detalhados
                )
        fechar_modal_certificado_pje(page, timeout_seg=0.5)
        campos, _ = localizar_campos_numero_pje(page)
        if campos is not None:
            return True
        page.wait_for_timeout(250)

    url_inicial_low = str(page.url or "").lower()
    if "sso.cloud.pje" in url_inicial_low or "/login.seam" in url_inicial_low:
        print(f"  [PJE {grau}ºG] Sessão expirada na tela de login/SSO; reautenticação necessária.")
        return False

    url_direta = obter_url_consulta_direta_pje(page.url)
    if url_direta:
        print(f"  [PJE] Acessando URL direta de consulta: {url_direta[:65]}...")
        try:
            page.goto(
                url_direta,
                wait_until="domcontentloaded",
                timeout=int(TIMEOUT_CARREGAMENTO_CONSULTA_PJE_SEG * 1000),
            )
            st_cf3 = tratar_cloudflare_se_presente(
                page,
                uf,
                grau,
                numero_processo,
                cliente,
                stop_event=stop_event,
                retomar_event=retomar_event,
                aguardar_retomada_cb=aguardar_retomada_cb,
                timeout_espera=timeout_captcha,
            )
            if st_cf3 in ("PULADO", "TIMEOUT"):
                return _registrar_falha_captcha_ou_cf(
                    "pje", uf, grau, numero_processo, cliente, st_cf3, page=page, erros_detalhados=erros_detalhados
                )
            fechar_modal_certificado_pje(page, timeout_seg=2.0)
            print(
                f"  [PJE {grau}ºG] Aguardando até "
                f"{int(TIMEOUT_CARREGAMENTO_CONSULTA_PJE_SEG)}s pelos campos da consulta."
            )
            inicio_direto = time.time()
            fim_direto = inicio_direto + TIMEOUT_CARREGAMENTO_CONSULTA_PJE_SEG
            while time.time() < fim_direto:
                url_loop_low = str(page.url or "").lower()
                if "sso.cloud.pje" in url_loop_low or "/login.seam" in url_loop_low:
                    print(f"  [PJE {grau}ºG] Redirecionado para tela de login/SSO; reautenticação necessária.")
                    return False
                campos, _ = localizar_campos_numero_pje(page)
                if campos is not None:
                    print(
                        f"  [PJE {grau}ºG] Formulário de consulta carregado após "
                        f"{time.time() - inicio_direto:.1f}s."
                    )
                    return True
                page.wait_for_timeout(250)
            print(
                f"  [PJE {grau}ºG] Campos da consulta não apareceram em "
                f"{int(TIMEOUT_CARREGAMENTO_CONSULTA_PJE_SEG)}s; a busca não será iniciada."
            )
        except Exception as e_navegacao:
            print(
                f"  [PJE {grau}ºG] Falha ao carregar a tela de consulta; "
                f"a busca não será iniciada: {e_navegacao}"
            )
    return False


def _data_pje_para_comparacao(valor: str):
    return parse_data_movimentacao(valor)


def _movimentacoes_ate_id_salvo(
    movimentacoes: list,
    ultimo_id_word: str = None,
    ultima_data_word: str = None,
    ids_checkpoint: list = None,
) -> list:
    id_salvo = str(ultimo_id_word or "").strip()
    data_corte = _data_pje_para_comparacao(ultima_data_word)
    ids_vistos = {str(item or "").strip() for item in (ids_checkpoint or [])}
    ids_vistos.discard("")

    indice_id_salvo = None
    if id_salvo:
        indice_id_salvo = next(
            (
                indice
                for indice, movimentacao in enumerate(movimentacoes)
                if str(movimentacao.get("id") or "").strip() == id_salvo
            ),
            None,
        )

    novas = []
    for indice, movimentacao in enumerate(movimentacoes):
        id_movimentacao = str(movimentacao.get("id") or "").strip()
        data_movimentacao = _data_pje_para_comparacao(movimentacao.get("data"))

        if indice_id_salvo is not None:
            eh_nova = indice < indice_id_salvo
            id_num_mov = int(id_movimentacao) if id_movimentacao.isdigit() else None
            id_num_salvo = int(id_salvo) if id_salvo.isdigit() else None
            id_estritamente_maior = (
                id_num_mov is not None and id_num_salvo is not None and id_num_mov > id_num_salvo
            )
            if eh_nova and data_corte and data_movimentacao and data_movimentacao < data_corte and not id_estritamente_maior:
                eh_nova = False
        elif data_corte:
            eh_nova = bool(data_movimentacao and data_movimentacao >= data_corte)
        else:
            eh_nova = True

        if id_movimentacao and id_movimentacao in ids_vistos:
            eh_nova = False

        movimentacao["_pje_nova"] = eh_nova
        if eh_nova:
            novas.append(movimentacao)
    return novas


# Limite diário de consultas a processos de terceiros (modal do tribunal):
# UF+data em que o limite foi atingido; processos dessa UF não são acessíveis
# no dia, então as consultas seguintes são puladas sem erro.
_LIMITE_DIARIO_PJE_ATINGIDO = set()
_LIMITE_DIARIO_PJE_ARQ = os.path.join(
    os.environ.get("APPDATA") or os.path.expanduser("~"),
    "VianaEsteira",
    "limite_diario_pje.json",
)


def _chave_limite_diario_pje(uf: str) -> tuple:
    return (str(uf or "").strip().upper(), time.strftime("%Y-%m-%d"))


def _carregar_limites_diarios_hoje() -> set:
    hoje = time.strftime("%Y-%m-%d")
    try:
        if os.path.exists(_LIMITE_DIARIO_PJE_ARQ):
            with open(_LIMITE_DIARIO_PJE_ARQ, "r", encoding="utf-8") as arq:
                dados = json.load(arq) or {}
            ufs_hoje = dados.get(hoje) or []
            return {(str(u).strip().upper(), hoje) for u in ufs_hoje if str(u).strip()}
    except Exception:
        pass
    return set()


def _salvar_limites_diarios_hoje() -> None:
    hoje = time.strftime("%Y-%m-%d")
    try:
        os.makedirs(os.path.dirname(_LIMITE_DIARIO_PJE_ARQ), exist_ok=True)
        ufs_hoje = sorted({u for (u, d) in _LIMITE_DIARIO_PJE_ATINGIDO if d == hoje and u})
        with open(_LIMITE_DIARIO_PJE_ARQ, "w", encoding="utf-8") as arq:
            json.dump({hoje: ufs_hoje}, arq, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _limite_diario_pje_atingido(uf: str) -> bool:
    chave = _chave_limite_diario_pje(uf)
    if chave in _LIMITE_DIARIO_PJE_ATINGIDO:
        return True
    carregadas = _carregar_limites_diarios_hoje()
    if carregadas:
        _LIMITE_DIARIO_PJE_ATINGIDO.update(carregadas)
    return chave in _LIMITE_DIARIO_PJE_ATINGIDO


def _registrar_limite_diario_pje(uf: str) -> None:
    chave = _chave_limite_diario_pje(uf)
    if chave[0] and chave not in _LIMITE_DIARIO_PJE_ATINGIDO:
        _LIMITE_DIARIO_PJE_ATINGIDO.add(chave)
        _salvar_limites_diarios_hoje()
        print(f"  [PJE LIMITE DIARIO] Limite de consultas a processos de terceiros excedido no PJe {chave[0]}; processos dessa UF serão pulados hoje e mantidos no checkpoint para amanhã.")


def _fechar_modal_limite_diario_pje(frame, uf: str) -> bool:
    """
    Detecta o modal "limite diário de consultas a processos de terceiros
    excedido", clica no X da caixa e registra a UF no dia.
    Retorna True se o modal apareceu (processo inacessível hoje).
    """
    if frame is None:
        return False
    try:
        txt_tela = frame.locator("body").inner_text(timeout=800) or ""
    except Exception:
        return False
    txt_norm = _normalizar_texto_desafio_pje(txt_tela)
    if "limite diario de consultas" not in txt_norm and not (
        "processos de terceiros" in txt_norm and "exced" in txt_norm
    ):
        return False
    clicou_fechar = False
    try:
        clicou_fechar = bool(
            frame.evaluate(
                r"""() => {
                    const norm = (s) => (s || '').toLowerCase();
                    const alvos = Array.from(document.querySelectorAll('div, span, p, td'))
                        .filter(el => {
                            const t = norm(el.innerText || '');
                            return t.includes('limite diário de consultas') || t.includes('limite diario de consultas')
                                || (t.includes('processos de terceiros') && t.includes('exced'));
                        })
                        .sort((a, b) => (a.innerText || '').length - (b.innerText || '').length);
                    const alvo = alvos[0];
                    if (!alvo) return false;
                    let cont = alvo;
                    let candidatoX = null;
                    for (let n = 0; n < 7 && cont; n++) {
                        const btnTitulo = cont.querySelector(
                            "button.ui-dialog-titlebar-close, a.ui-dialog-titlebar-close, .ui-dialog-titlebar-close, button.close, a.close, [aria-label='Close'], [aria-label='Fechar']"
                        );
                        if (btnTitulo) { btnTitulo.click(); return true; }
                        if (!candidatoX) {
                            candidatoX = Array.from(cont.querySelectorAll('button, a, span')).find(el => {
                                const t = (el.innerText || '').trim();
                                const aria = (el.getAttribute('aria-label') || '').toLowerCase();
                                return t === '×' || t === 'X' || aria.includes('fechar') || aria.includes('close');
                            });
                        }
                        cont = cont.parentElement;
                    }
                    if (candidatoX) { candidatoX.click(); return true; }
                    return false;
                }"""
            )
        )
    except Exception:
        clicou_fechar = False
    print(
        "  [PJE LIMITE DIARIO] Modal de limite diário detectado"
        + ("; X clicado." if clicou_fechar else "; X não localizado (seguindo mesmo assim).")
    )
    _registrar_limite_diario_pje(uf)
    return True


TEMPO_VAZIO_CONFIRMA_AUSENCIA_SEG = 15.0


def _tela_resultados_vazia_layout_novo(page) -> bool:
    """True se a tela mostra a tabela de resultados do PJe (layout novo) sem nenhum resultado.

    Assinatura: cabeçalho da tabela (Polo ativo / Última moviment.), o rótulo "resultados encontrados"
    sem número antes (ou com 0) e nenhum link de processo na tabela. Se houver número > 0, retorna False.
    """
    try:
        texto = _modulo_captcha.le_texto_tela(page, timeout=2.0) or ""
    except Exception:
        return False
    norm = _normalizar_texto_desafio_pje(texto)
    if "resultados encontrados" not in norm and "resultado encontrado" not in norm:
        return False
    if "polo ativo" not in norm or "ultima moviment" not in norm:
        return False
    if re.search(r"\b[1-9]\d*\s+resultados?\s+encontrados?", norm):
        return False
    return True


def _aguardar_resultados_pje(
    page,
    target_frame,
    uf: str,
    grau: str,
    numero_processo: str,
    cliente: str,
    digitos: str,
    partes: list,
    anotar,
    somente_validar: bool = False,
    timeout_resultados: float = TIMEOUT_RESULTADOS_PJE_SEG,
    stop_event=None,
    retomar_event=None,
    aguardar_retomada_cb=None,
    timeout_captcha: float = TIMEOUT_CAPTCHA_PADRAO_SEG,
    erros_detalhados: list = None,
    detalhes: list = None,
) -> dict:
    """
    Aguarda o resultado da pesquisa no PJe via loop centralizado de resultados.

    Retorna dict com:
      - status: "OK" | "FALHA" | "NAO_ENCONTRADO_CONFIRMADA" | "INTERROMPIDO" |
               "TIMEOUT_CAPTCHA" | "LOOP_EXPIRADO"
      - link: locator do resultado encontrado (quando status == "OK")
      - inicio_busca: timestamp de inicio da espera
      - resultado: mensagem de encerramento (quando aplicavel)
      - txt_mensagem: texto da mensagem de ausência (quando aplicável)
    """
    inicio_busca = time.time()
    fim_busca = time.time() + timeout_resultados
    link = None
    captcha_erro_tratado = False
    proxima_verif_limite = 0.0
    proxima_verif_vazio = 0.0
    vazio_desde = None
    solver_ba = (
        _obter_solver_tencent_ba()
        if CAPTCHA_BA_MODO_AUTOMATICO and str(uf or "").strip().upper() == "BA"
        else None
    )
    tentativas_solver_ba = 0

    def _ausencia_layout_novo(trecho: str) -> dict:
        """Ausência confirmada pela tabela vazia do layout novo do PJe (sem número em 'resultados encontrados')."""
        anotar(f"Tabela de resultados vazia no layout novo do PJe ({trecho}); ausência confirmada.")
        if (
            not somente_validar
            and _svc().processo_ja_encontrado_em_outro_sistema(numero_processo, uf, cliente)
        ):
            return {
                "status": "NAO_ENCONTRADO_CONFIRMADA",
                "link": None,
                "inicio_busca": inicio_busca,
                "resultado": f"Processo encontrado em outro sistema; não é não-localizado no PJe {uf} {grau}ºG.",
                "txt_mensagem": trecho,
            }
        return {
            "status": "NAO_ENCONTRADO_CONFIRMADA",
            "link": None,
            "inicio_busca": inicio_busca,
            "resultado": f"Processo não encontrado no PJe {uf} {grau}ºG: tabela de resultados vazia.",
            "txt_mensagem": trecho,
        }

    while time.time() < fim_busca:
        if getattr(_svc(), "watchdog_ativo_expirou", lambda: False)():
            raise RuntimeError("TIMEOUT_PROCESSO_60S")
        if solver_ba is not None and solver_ba.iframe_presente(page):
            if tentativas_solver_ba >= MAX_TENTATIVAS_SOLVER_BA:
                anotar("CAPTCHA Tencent (BA) persistiu após as tentativas do solver automático.")
                _svc().registrar_falha_captcha_ou_cf(
                    "pje", uf, grau, numero_processo, cliente, "PULAR", page=page, erros_detalhados=erros_detalhados
                )
                return {
                    "status": "TIMEOUT_CAPTCHA",
                    "link": None,
                    "inicio_busca": inicio_busca,
                    "resultado": "CAPTCHA Tencent da BA não foi resolvido automaticamente.",
                }
            tentativas_solver_ba += 1
            anotar(f"CAPTCHA Tencent (BA) detectado; solver automático, tentativa {tentativas_solver_ba}/{MAX_TENTATIVAS_SOLVER_BA}.")
            _resolver_tencent_ba(page, solver_ba, tentativas_solver_ba)
            fim_busca = max(fim_busca, time.time() + 20)
            continue
        if (
            _captcha_esperado_apos_consultar(uf)
            and _captcha_formulario_ativo_para_uf(uf)
            and _ha_captcha_formulario_pje(page)
            and solver_ba is None
        ):
            anotar("CAPTCHA detectado durante a espera pelos resultados (após Consultar).")
            st_cap_loop = tratar_captcha_formulario_pje(
                page,
                uf,
                grau,
                stop_event=stop_event,
                retomar_event=retomar_event,
                aguardar_retomada_cb=aguardar_retomada_cb,
                timeout_espera=timeout_captcha,
            )
            if st_cap_loop == "TIMEOUT":
                _svc().registrar_falha_captcha_ou_cf(
                    "pje", uf, grau, numero_processo, cliente, "TIMEOUT", page=page, erros_detalhados=erros_detalhados
                )
                return {
                    "status": "TIMEOUT_CAPTCHA",
                    "link": None,
                    "inicio_busca": inicio_busca,
                    "resultado": "Timeout de CAPTCHA durante a espera pelos resultados.",
                }
            if not st_cap_loop:
                return {
                    "status": "INTERROMPIDO",
                    "link": None,
                    "inicio_busca": inicio_busca,
                    "resultado": "Espera pelos resultados interrompida durante o CAPTCHA.",
                }
            fim_busca = max(fim_busca, time.time() + 8)

        # Modal de limite diário (PJe MT): fecha no X e encerra sem erro.
        if time.time() >= proxima_verif_limite:
            proxima_verif_limite = time.time() + 1.0
            if _fechar_modal_limite_diario_pje(target_frame, uf):
                return {
                    "status": "LIMITE_DIARIO",
                    "link": None,
                    "inicio_busca": inicio_busca,
                    "resultado": (
                        f"Limite diário de consultas a processos de terceiros excedido "
                        f"no PJe {uf} {grau}ºG; processo não acessível hoje (modal fechado)."
                    ),
                }

        link = target_frame.locator(
            f"xpath=//a[contains(translate(normalize-space(.), '.-/ ', ''), '{digitos}')]"
        ).first
        if link.count() == 0:
            candidatos_link = target_frame.locator(
                f"a.btn-link:has-text('{partes[0]}'), "
                f"a[id*='processosTable']:has-text('{partes[0]}'), "
                f"a[title*='{partes[0]}']"
            )
            for idx_link in range(candidatos_link.count()):
                candidato = candidatos_link.nth(idx_link)
                try:
                    texto_candidato = candidato.inner_text() or ""
                    titulo_candidato = candidato.get_attribute("title") or ""
                    if (
                        _svc().extrair_apenas_digitos(texto_candidato) == digitos
                        or _svc().extrair_apenas_digitos(titulo_candidato) == digitos
                    ):
                        link = candidato
                        anotar(
                            "Resultado localizado pelo seletor alternativo e validado pelo número completo."
                        )
                        break
                except Exception as e_candidato:
                    anotar(f"Não foi possível validar candidato de resultado {idx_link}: {e_candidato}.")
        if link.count() == 0 and _modulo_captcha.detectar_erro_ou_falha(page):
            txt_tela_erro = _modulo_captcha.le_texto_tela(page)
            txt_norm_erro = _normalizar_texto_desafio_pje(txt_tela_erro)
            if not str(txt_tela_erro or "").strip() or not re.search(
                r"\b(erro|falha|indisponivel|negad[oa]|excedid[oa]|invalido|expirad[oa]|captcha|quebra|502|503|504|bloque|limite)\b",
                txt_norm_erro,
            ):
                # Releitura sem texto ou apenas menu/cabeçalho = página em re-render/navegação; não é erro real do portal.
                anotar("Erro/falha sinalizado, mas a releitura da tela trouxe apenas menu/vazio (página recarregando); mantendo a espera pelos resultados.")
                page.wait_for_timeout(500)
                continue
            anotar(f"Mensagem de erro/falha detectada na tela durante a espera pelos resultados: {txt_tela_erro[:200]!r}.")
            # CAPTCHA (ex.: TCaptcha da BA) também pode aparecer como texto de
            # "falha" na tela sem o detector de widget acusar: nesse caso, pausa
            # para resolução manual (popup) em vez de falhar direto.
            txt_norm_erro = _normalizar_texto_desafio_pje(txt_tela_erro)
            marcadores_captcha_norm = [
                _normalizar_texto_desafio_pje(m) for m in _TEXTOS_DESAFIO_SLIDER_PJE
            ] + ["tcaptcha", "quebra cabeca"]
            if (
                solver_ba is not None
                and any(m and m in txt_norm_erro for m in marcadores_captcha_norm)
                and tentativas_solver_ba < MAX_TENTATIVAS_SOLVER_BA
            ):
                tentativas_solver_ba += 1
                anotar(f"Texto de CAPTCHA/slider na tela (BA); solver automático, tentativa {tentativas_solver_ba}/{MAX_TENTATIVAS_SOLVER_BA}.")
                _resolver_tencent_ba(page, solver_ba, tentativas_solver_ba)
                fim_busca = max(fim_busca, time.time() + 20)
                page.wait_for_timeout(250)
                continue
            if (
                _captcha_esperado_apos_consultar(uf)
                and not captcha_erro_tratado
                and any(m and m in txt_norm_erro for m in marcadores_captcha_norm)
            ):
                captcha_erro_tratado = True
                anotar("Texto de CAPTCHA/slider detectado na tela de erro; pausando para resolução manual.")
                st_cap_erro = tratar_captcha_formulario_pje(
                    page,
                    uf,
                    grau,
                    stop_event=stop_event,
                    retomar_event=retomar_event,
                    aguardar_retomada_cb=aguardar_retomada_cb,
                    timeout_espera=timeout_captcha,
                    forcar=True,
                )
                if st_cap_erro == "TIMEOUT":
                    _svc().registrar_falha_captcha_ou_cf(
                        "pje", uf, grau, numero_processo, cliente, "TIMEOUT", page=page, erros_detalhados=erros_detalhados
                    )
                    return {
                        "status": "TIMEOUT_CAPTCHA",
                        "link": None,
                        "inicio_busca": inicio_busca,
                        "resultado": "Timeout de CAPTCHA (texto de slider na tela) durante a espera pelos resultados.",
                    }
                if not st_cap_erro:
                    return {
                        "status": "INTERROMPIDO",
                        "link": None,
                        "inicio_busca": inicio_busca,
                        "resultado": "Espera pelos resultados interrompida durante o CAPTCHA.",
                    }
                fim_busca = max(fim_busca, time.time() + 8)
                page.wait_for_timeout(250)
                continue
            _svc().registrar_falha_localizacao_extracao(
                "pje",
                uf,
                grau,
                numero_processo,
                cliente,
                f"Erro/falha detectada na tela: {txt_tela_erro[:200]}",
                page=page,
                detalhes=detalhes,
            )
            return {
                "status": "FALHA",
                "link": None,
                "inicio_busca": inicio_busca,
                "resultado": f"Erro/falha detectada na tela no PJe {uf} {grau}ºG: {txt_tela_erro[:200]}",
            }
        if link.count() > 0 and link.is_visible():
            try:
                texto_link = " ".join((link.inner_text() or "").split())
            except Exception as e_texto_link:
                return {
                    "status": "FALHA",
                    "link": None,
                    "inicio_busca": inicio_busca,
                    "resultado": f"Resultado localizado, mas o link não pôde ser lido: {e_texto_link}",
                }
            anotar(
                f"Resultado exato encontrado após {time.time() - inicio_busca:.1f}s; "
                f"texto do link: {texto_link!r}."
            )
            return {
                "status": "OK",
                "link": link,
                "inicio_busca": inicio_busca,
                "resultado": None,
            }

        try:
            msgs = target_frame.locator(".rich-messages, .alert, .alert-warning, #mensagemAlerta, span.rich-messages-label, .ui-messages-warn, table[id*='processosTable'] tbody")
            for idx_m in range(msgs.count()):
                el_m = msgs.nth(idx_m)
                if el_m.is_visible():
                    txt_m = " ".join((el_m.inner_text() or "").split())
                    if txt_m and any(m in txt_m.lower() for m in _svc().MSGS_NAO_ENCONTRADO):
                        print(f"  [AVISO] Processo nao localizado no PJe {grau}ºG ({txt_m[:60]}).")
                        anotar(f"Portal confirmou ausência de resultados: {txt_m!r}.")
                        if (
                            not somente_validar
                            and _svc().processo_ja_encontrado_em_outro_sistema(numero_processo, uf, cliente)
                        ):
                            anotar(f"Processo {numero_processo} já encontrado em outro sistema; pulando relatório de não encontrado (falso positivo).")
                            return {
                                "status": "NAO_ENCONTRADO_CONFIRMADA",
                                "link": None,
                                "inicio_busca": inicio_busca,
                                "resultado": f"Processo encontrado em outro sistema; não é não-localizado no PJe {grau}ºG.",
                                "txt_mensagem": txt_m,
                            }
                        if not somente_validar:
                            _svc().registrar_relatorio_nao_encontrado(
                                sistema="pje",
                                estado=uf,
                                grau=grau,
                                numero_processo=numero_processo,
                                cliente=cliente,
                                classificacao="AUSÊNCIA CONFIRMADA PELO PJe",
                                motivo="O portal exibiu mensagem de ausência de resultados.",
                                evidencia=txt_m,
                                page=page,
                                detalhes=detalhes,
                            )
                        if not somente_validar:
                            return {
                                "status": "NAO_ENCONTRADO_CONFIRMADA",
                                "link": None,
                                "inicio_busca": inicio_busca,
                                "resultado": f"Processo não encontrado no PJe {uf} {grau}ºG: {txt_m}",
                                "txt_mensagem": txt_m,
                            }
                        return {
                            "status": "NAO_ENCONTRADO_CONFIRMADA",
                            "link": None,
                            "inicio_busca": inicio_busca,
                            "resultado": "Ausência de resultados confirmada pelo portal.",
                            "txt_mensagem": txt_m,
                        }
        except Exception as e_mensagem:
            anotar(f"Falha ao inspecionar mensagens/resultados do portal: {e_mensagem}.")
        # Layout novo do PJe (ex.: MT/RN/PA 2ºG): sem resultado, a tela mantém só o cabeçalho da tabela e
        # "resultados encontrados." sem número. Só confirma se o estado vazio persistir por 15s seguidos
        # (os resultados reais aparecem em ~2s), em vez de esperar os 45s inteiros.
        agora_vazio = time.time()
        if agora_vazio >= proxima_verif_vazio:
            proxima_verif_vazio = agora_vazio + 2.0
            if _tela_resultados_vazia_layout_novo(page):
                vazio_desde = vazio_desde or agora_vazio
                if agora_vazio - vazio_desde >= TEMPO_VAZIO_CONFIRMA_AUSENCIA_SEG:
                    return _ausencia_layout_novo("estado vazio estável")
            else:
                vazio_desde = None
        # Quando o portal não exibe mensagem nenhuma de ausência, se já passaram 20s (25s no 2ºG, 30s no RN)
        # sem link visível e sem AJAX em andamento, conclui sem esperar os 45s inteiros.
        uf_up_lim = str(uf or "").strip().upper()
        if uf_up_lim == "RN":
            limite_sem_ajax = 30.0
        elif str(grau or "").strip().startswith("2"):
            limite_sem_ajax = 25.0
        else:
            limite_sem_ajax = 20.0
        if (
            time.time() - inicio_busca >= limite_sem_ajax
            and not _ajax_pje_em_andamento(target_frame)
            and not _ha_captcha_formulario_pje(page)
            and (solver_ba is None or not solver_ba.iframe_presente(page))
        ):
            anotar(
                f"Pesquisa sem AJAX ativo após {time.time() - inicio_busca:.1f}s e nenhum processo exibido; "
                "encerrando espera como não localizado."
            )
            return {
                "status": "LOOP_EXPIRADO",
                "link": None,
                "inicio_busca": inicio_busca,
                "resultado": f"Processo não localizado no PJe {uf} {grau}ºG (nenhum resultado retornado após busca).",
                "txt_mensagem": None,
            }
        page.wait_for_timeout(250)

    # Verificar se tabela de resultados existe mas está vazia = não encontrado
    if _verificar_tabela_vazia_pje(target_frame):
        anotar("Tabela de resultados do PJe está vazia - processo não localizado.")
        return {
            "status": "NAO_ENCONTRADO_CONFIRMADA",
            "link": None,
            "inicio_busca": inicio_busca,
            "resultado": "Tabela de resultados vazia - processo não localizado.",
            "txt_mensagem": "Tabela vazia",
        }

    if _tela_resultados_vazia_layout_novo(page):
        return _ausencia_layout_novo("estado vazio ao expirar")

    # Somente ao expirar (45s sem link): se a tela exibe frase explícita de
    # ausência (layouts pje2/MT/RN podem não casar os seletores acima), é
    # ausência confirmada, não erro. Inclui trechos de diagnóstico nas etapas.
    try:
        txt_tela_fim = _modulo_captcha.le_texto_tela(page) or ""
    except Exception:
        txt_tela_fim = ""
    txt_norm_fim = _normalizar_texto_desafio_pje(txt_tela_fim)
    frases_ausencia = (
        "nenhum processo encontrado",
        "nenhum registro encontrado",
        "nenhum resultado encontrado",
        "nao foi encontrado",
        "nao foram encontrados",
        "processo nao localizado",
        "processo nao encontrado",
        "sem registros encontrados",
        "nenhum processo localizado",
    )
    frase_ausencia = next((f for f in frases_ausencia if f in txt_norm_fim), "")
    if frase_ausencia:
        anotar(f"Portal exibiu frase de ausência ao final da espera ({frase_ausencia!r}); ausência confirmada.")
        if (
            not somente_validar
            and _svc().processo_ja_encontrado_em_outro_sistema(numero_processo, uf, cliente)
        ):
            return {
                "status": "NAO_ENCONTRADO_CONFIRMADA",
                "link": None,
                "inicio_busca": inicio_busca,
                "resultado": f"Processo encontrado em outro sistema; não é não-localizado no PJe {uf} {grau}ºG.",
                "txt_mensagem": frase_ausencia,
            }
        return {
            "status": "NAO_ENCONTRADO_CONFIRMADA",
            "link": None,
            "inicio_busca": inicio_busca,
            "resultado": f"Processo não encontrado no PJe {uf} {grau}ºG: {frase_ausencia}",
            "txt_mensagem": frase_ausencia,
        }

    # Diagnóstico p/ próxima análise: trechos ao redor de palavras-chave
    # (resultado/captcha/ausência) no texto integral da tela (a prévia da
    # evidência só mostra o início do formulário).
    if txt_tela_fim:
        txt_lower_fim = txt_tela_fim.lower()
        vistos_snippet = set()
        for palavra in ("resultado", "nenhum", "encontrado", "verific", "captcha", "quebra", "jurisdi"):
            pos_snip = txt_lower_fim.find(palavra)
            if pos_snip >= 0 and pos_snip not in vistos_snippet:
                vistos_snippet.add(pos_snip)
                trecho = " ".join(txt_tela_fim[max(0, pos_snip - 120):pos_snip + 220].split())
                anotar(f"Trecho da tela ao expirar ({palavra}): {trecho!r}")

    return {
        "status": "LOOP_EXPIRADO",
        "link": link,
        "inicio_busca": inicio_busca,
        "resultado": f"Busca inconclusiva no PJe {uf} {grau}ºG: nenhum resultado ou mensagem de ausência foi confirmado após {int(timeout_resultados)} segundos.",
        "txt_mensagem": None,
    }


def _verificar_tabela_vazia_pje(target_frame) -> bool:
    """Verifica se a tabela de resultados do PJe existe e está vazia."""
    try:
        seletores_tabela = [
            "table[id*='processosTable'] tbody",
            "#processosTable tbody",
            "table.tabela-resultados tbody",
            "table[id*='tableProcessos'] tbody",
            ".rich-table tbody",
            # Layouts pje2 (ex.: MT/RN 2ºG) com ids/classes diferentes.
            "table[id*='processo' i] tbody",
            "table[class*='processo' i] tbody",
            "table[id*='resultado' i] tbody",
        ]
        for sel in seletores_tabela:
            tabela = target_frame.locator(sel).first
            if tabela.count() > 0 and tabela.is_visible():
                linhas = tabela.locator("tr").count()
                if linhas == 0:
                    return True
                if linhas == 1:
                    texto = (tabela.inner_text() or "").strip().lower()
                    if any(p in texto for p in ("nenhum", "não encontrado", "nao encontrado", "sem resultado", "vazio", "nenhum processo", "não foram encontrados", "nao foram encontrados", "sem registros")):
                        return True
    except Exception:
        pass
    return False


def _pasta_pdfs_pje() -> str:
    """Pasta padrão de PDFs da automação (PDFs/), onde o PDF impresso é salvo."""
    try:
        pasta = str(_svc().PASTA_PDFS or "").strip()
        if pasta:
            return pasta
    except Exception:
        pass
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "PDFs")


def _marcar_icone_imprimir_pje(
    aba_detalhes,
    id_mov: str,
    xpath_exato: str = XPATH_BTN_IMPRIMIR_PJE,
    permitir_painel: bool = False,
):
    """
    Marca com ``data-kilo-print-pje="1"`` o controle de download/impressão do
    documento ``id_mov``. Cobre os três layouts já observados no PJe:

      - <a id="detalheDocumento:download" title="Download do documento">
      - <a id="detalheDocumento:j_id..." title="Download do documento">
      - <input id="navbar:downloadProcesso" value="Download">

    O XPath exato continua servindo de fingerprint para o ícone de imprimir
    antigo. Retorna (frame, marcado); o clique deve ser feito no frame e no
    elemento marcado. ``permitir_painel`` libera o painel de detalhe mesmo sem
    o ID no texto (usado logo após abrir o documento pelo link).
    """
    for fr in _frames_seguros_pje(aba_detalhes):
        try:
            marcado = fr.evaluate(
                r"""(args) => {
                    const idMov = String(args[0] || '');
                    const xpExato = String(args[1] || '');
                    const permitirPainel = Boolean(args[2]);
                    document.querySelectorAll('[data-kilo-print-pje="1"]').forEach(
                        el => el.removeAttribute('data-kilo-print-pje')
                    );

                    const visivel = (el) => {
                        if (!el || !el.getBoundingClientRect) return false;
                        const cs = getComputedStyle(el);
                        if (cs.display === 'none' || cs.visibility === 'hidden') return false;
                        const r = el.getBoundingClientRect();
                        return r.width > 0 || r.height > 0;
                    };
                    const reCnj = /\b\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}\b/;
                    const reDocId = /\b\d{7,10}\b/;
                    const texto = (el) => [
                        el.tagName, el.id, el.className,
                        el.getAttribute('title'), el.getAttribute('name'),
                        el.getAttribute('value'), el.getAttribute('aria-label'),
                        el.getAttribute('alt'), el.getAttribute('onclick'),
                        el.innerText
                    ].map(v => String(v || '').toLowerCase()).join(' ');

                    const acaoDocumento = (t) => /(download|baixar|imprim|print|salvar|pdf|abrir documento|abrir-documento|outra aba|outra p[áa]gina)/.test(t);
                    const ehControleDocumento = (el) => {
                        const tag = String(el.tagName || '').toLowerCase();
                        if (!['a', 'button', 'input', 'i', 'span', 'img'].includes(tag)) return false;
                        const t = texto(el);
                        if (!acaoDocumento(t)) return false;
                        // navbar:downloadProcesso baixa os AUTOS completos (não o
                        // documento da movimentação); usá-lo por documento seria
                        // lento e contaminaria o resumo do Word.
                        if (/navbar|downloadprocesso|download dos autos|baixar autos/.test(t)) {
                            return false;
                        }
                        // Ícones "soltos" (ex.: fa-file-pdf-o) são apenas indicadores,
                        // não controles: exigem ação própria ou um ancestral clicável.
                        if (['i', 'span', 'img'].includes(tag) && !el.closest('a, button, input')) {
                            const acaoPropria = [
                                el.className, el.getAttribute('title'), el.getAttribute('onclick')
                            ].join(' ').toLowerCase();
                            if (!acaoDocumento(acaoPropria)) return false;
                        }
                        const txtEl = (el.innerText || '').trim();
                        if (reCnj.test(txtEl)) return false;
                        // Link do próprio documento na timeline (ex.: "1234567 - Petição").
                        // No painel, o título do documento pode abrir o PDF em outra aba.
                        if (/^\d{7,10}\s*-/.test(txtEl) && !/(abrir documento|abrir-documento|outra aba|outra p[áa]gina)/.test(t)) return false;
                        return true;
                    };
                    const alvoClicavel = (el) => {
                        let atual = el;
                        for (let i = 0; i < 5 && atual; i++, atual = atual.parentElement) {
                            const tag = String(atual.tagName || '').toLowerCase();
                            if (tag === 'a' || tag === 'button' || tag === 'input') return atual;
                        }
                        return el;
                    };
                    const prioridade = (el) => {
                        const t = texto(el);
                        let score = 0;
                        if (/detalhedocumento/.test(t)) score += 100;
                        if (/download do documento|baixar documento/.test(t)) score += 80;
                        if (/abrir documento|abrir-documento|outra aba|outra p[áa]gina/.test(t)) score += 70;
                        if (/imprim|print/.test(t)) score += 60;
                        if (/download|baixar/.test(t)) score += 50;
                        if (/documento/.test(t)) score += 20;
                        if (/navbar|autos do processo|download dos autos/.test(t)) score -= 40;
                        return score;
                    };
                    const marcar = (el) => {
                        const alvo = alvoClicavel(el);
                        if (!alvo) return false;
                        alvo.setAttribute('data-kilo-print-pje', '1');
                        return true;
                    };
                    const emPainel = (el) => !!(
                        el && el.closest(
                            '#detalheDocumento, form[id*="detalhe" i], '
                            + 'div[id*="detalheDocumento" i]'
                        )
                    );
                    const foraDeControle = (el) => {
                        if (!el) return true;
                        if (el.closest(
                            '.navbar, header, nav, #barraSuperior, .cabecalho, '
                            + 'ul.navbar-nav, ul[class*="nav"], form > span > ul, '
                            + '[id*="navbar" i], [id*="downloadProcesso" i], [id*="downloadAutos" i], '
                            + '[title*="Download dos autos" i], [title*="Baixar autos" i], '
                            + 'a[title="Download" i]'
                        )) return true;
                        if (!emPainel(el) && !el.closest('#divTimeLine, #timeline, .timeline, .media, .timeline-item')) {
                            const topoBar = document.querySelector('body > div:first-child > div:first-child');
                            if (topoBar && topoBar.contains(el)) return true;
                            const r = el.getBoundingClientRect ? el.getBoundingClientRect() : null;
                            if (r && (r.top + window.scrollY) < 115) return true;
                        }
                        return false;
                    };
                    const candidatos = (raiz) => Array.from(
                        raiz.querySelectorAll('a, button, input, i, span, img')
                    ).filter(el => visivel(el) && !foraDeControle(el) && ehControleDocumento(el))
                     .sort((a, b) => prioridade(b) - prioridade(a));

                    // O painel de detalhe usa classes como "timeline-open"; não é
                    // card da timeline e não pode ser confundido com um.
                    const cardTimelineDe = (el) => (el && !emPainel(el))
                        ? el.closest('.media, .timeline-item, li, div[class*="timeline"]')
                        : null;
                    const cardDe = (el) => cardTimelineDe(el) || (el ? el.parentElement : null);
                    const anexoDe = (el) => el
                        ? el.closest('div.anexos, .anexos, [class*="anexo" i]')
                        : null;

                    // 0) Quando já estamos no painel lateral (permitirPainel=true),
                    // prioriza o controle do próprio painel (#detalheDocumento:download)
                    // para não repetir um ícone da timeline que já falhou.
                    const paineis = Array.from(document.querySelectorAll(
                        '#detalheDocumento, form[id*="detalhe" i], '
                        + 'div[id*="detalheDocumento" i]'
                    )).filter(visivel);
                    const painel = paineis.find(p => (p.innerText || '').includes(idMov || '\u0000'))
                        || paineis[0] || null;
                    const painelCorresponde = !!(
                        painel && idMov && (painel.innerText || '').includes(idMov)
                    );
                    if (permitirPainel && painel) {
                        const candPainel = candidatos(painel);
                        if (candPainel.length && marcar(candPainel[0])) return true;
                    }

                    // 1) Card da movimentação atual.
                    // Em timelines muito extensas, achar o link por innerText em
                    // todos os <a> força reflow em cada nó e travava a execução.
                    // Filtra primeiro por textContent (barato) e só então valida.
                    let link = null;
                    if (idMov) {
                        for (const el of document.querySelectorAll('a, span.btn-link')) {
                            const conteudo = el.textContent || '';
                            if (!conteudo.includes(idMov)) continue;
                            const t = conteudo.trim();
                            if (t.length > 200) continue;
                            if (!reCnj.test(t) && visivel(el)) { link = el; break; }
                        }
                    }
                    const cardLink = link ? cardDe(link) : null;
                    const anexoLink = link ? anexoDe(link) : null;
                    if (cardLink) {
                        // Em cards com vários anexos, restringe ao mesmo bloco do link
                        // para não clicar no ícone de outro documento.
                        let cand = candidatos(cardLink).filter(el =>
                            cardDe(el) === cardLink && (!anexoLink || anexoDe(el) === anexoLink)
                        );
                        if (!cand.length && anexoLink) {
                            const anexosCard = cardLink.querySelectorAll(
                                'div.anexos, .anexos, [class*="anexo" i]'
                            );
                            if (anexosCard.length <= 1) {
                                cand = candidatos(cardLink).filter(el => cardDe(el) === cardLink);
                            }
                        }
                        if (cand.length && marcar(cand[0])) return true;
                    }

                    // 2) Painel de detalhe do documento aberto.
                    if (painel && (permitirPainel || !idMov || painelCorresponde)) {
                        const cand = candidatos(painel);
                        if (cand.length && marcar(cand[0])) return true;
                    }

                    // 3) Fallback global: controles fortes de download/impressão.
                    // Só aceita controle ligado ao documento atual (card, anexo ou
                    // painel); nunca um botão solto de outro documento.
                    // Consulta restrita por atributo: varrer a timeline inteira
                    // (milhares de nós) a cada movimentação travava a execução.
                    const seletorGlobal = [
                        'a[id*="download" i]', 'a[id*="imprimir" i]',
                        'a[title*="ownload" i]', 'a[title*="mprimir" i]',
                        'a[title*="brir documento" i]',
                        'a[aria-label*="ownload" i]', 'a[aria-label*="mprimir" i]',
                        'button[id*="download" i]', 'button[title*="ownload" i]',
                        'button[title*="mprimir" i]',
                        'input[id*="download" i]', 'input[title*="ownload" i]',
                        'i.abrir-documento-nova-aba'
                    ].join(',');
                    const global = Array.from(document.querySelectorAll(seletorGlobal))
                        .filter(el => visivel(el) && !foraDeControle(el) && ehControleDocumento(el))
                        .filter(el => {
                        if (emPainel(el)) {
                            return !!painel && painel.contains(el)
                                && (permitirPainel || !idMov || painelCorresponde);
                        }
                        const cardTimeline = cardTimelineDe(el);
                        if (cardTimeline) {
                            if (cardTimeline === cardLink) return true;
                            if (!link) return false;
                            const idCard = (cardTimeline.innerText || '').match(reDocId);
                            return !!idCard && idCard[0] === idMov;
                        }
                        if (!idMov) return true;
                        // Sem card: aceita apenas se um ancestral próximo (linha/bloco)
                        // citar o ID do documento, sem varrer a página inteira.
                        let ancestral = el.parentElement;
                        for (let i = 0; i < 3 && ancestral; i++, ancestral = ancestral.parentElement) {
                            const t = ancestral.innerText || '';
                            if (t.length > 0 && t.length <= 400 && t.includes(idMov)) return true;
                        }
                        return false;
                    });
                    if (global.length && marcar(global[0])) return true;

                    // 4) Fingerprint do XPath original (se ainda existir e fora da barra superior).
                    try {
                        const res = document.evaluate(
                            xpExato, document, null,
                            XPathResult.FIRST_ORDERED_NODE_TYPE, null
                        );
                        const exato = res.singleNodeValue;
                        if (exato && visivel(exato) && !foraDeControle(exato)) return marcar(exato);
                    } catch (e) {}
                    return false;
                }""",
                [str(id_mov), str(xpath_exato), bool(permitir_painel)],
            )
        except Exception:
            continue
        if marcado:
            return fr, True
    return None, False


def _extrair_urls_pdf_embed_pje(pagina, id_mov: str = "", exigir_id_mov: bool = False) -> list:
    """Localiza URLs de PDF embutidas em iframe/embed/object dentro da página do PJe (desembrulhando PDF.js viewer.html?file=)."""
    urls = []
    if pagina is None or pagina.is_closed():
        return urls
    base_url = str(getattr(pagina, "url", "") or "")
    try:
        main_fr = pagina.main_frame
    except Exception:
        main_fr = None
    id_str = str(id_mov or "").strip()
    for fr in _frames_seguros_pje(pagina, permitir_viewer=False, apenas_mesma_origem=True):
        try:
            encontrados = fr.evaluate(
                r"""() => {
                    const out = [];
                    for (const el of document.querySelectorAll('iframe[src], embed[src], object[data]')) {
                        const raw = (el.getAttribute('src') || el.getAttribute('data') || '').trim();
                        const abs = (el.src || el.data || raw || '').trim();
                        if (abs) out.push(abs);
                    }
                    return out;
                }"""
            ) or []
        except Exception:
            continue
        for raw_u in encontrados:
            u = str(raw_u or "").split("#")[0].strip()
            if not u or u.startswith(("about:", "chrome-extension:", "javascript:", "data:")):
                continue
            if not u.lower().startswith(("http://", "https://")) and base_url.lower().startswith(("http://", "https://")):
                u = urllib.parse.urljoin(base_url, u)
            # Desembrulha URLs do PDF.js (ex.: /pje/js/pdfjs/web/viewer.html?file=%2Fpje%2Fseam%2F...%2Fdownload%2F123)
            if "viewer.html" in u.lower() or "/pdfjs/" in u.lower():
                unwrapped = ""
                try:
                    qs_u = urllib.parse.parse_qs(urllib.parse.urlparse(u).query)
                    for k_u in ("file", "url", "src"):
                        vals_u = [v for v in (qs_u.get(k_u) or []) if str(v or "").strip() and not str(v).strip().lower().startswith("blob:")]
                        if vals_u:
                            unwrapped = str(vals_u[0]).strip()
                            break
                except Exception:
                    unwrapped = ""
                if not unwrapped:
                    continue
                u = unwrapped.split("#")[0].strip()
                if not u.lower().startswith(("http://", "https://")) and base_url.lower().startswith(("http://", "https://")):
                    u = urllib.parse.urljoin(base_url, u)
            low = u.lower()
            if not any(k in low for k in ("documento/download", "binario", "download", ".pdf")):
                continue
            if exigir_id_mov and id_str and id_str not in u:
                continue
            if u not in urls:
                urls.append(u)
        if urls and main_fr is not None and fr == main_fr:
            break
    return urls


def _gerar_pdf_pagina_print_cdp_pje(pagina) -> tuple:
    """
    Gera os bytes do PDF da página de impressão via CDP Page.printToPDF —
    equivalente automatizado ao Ctrl+P > "Salvar como PDF" do Edge, sem o
    diálogo de impressão. Retorna (pdf_bytes, erro).
    """
    import base64

    erros = []

    def _cdp_send(sessao_cdp, metodo_cdp, params_cdp):
        return sessao_cdp.send(metodo_cdp, params_cdp)

    def _tentar() -> bytes:
        sessao = pagina.context.new_cdp_session(pagina)
        emulacao_ativada = False
        try:
            try:
                _cdp_send(sessao, "Emulation.setEmulatedMedia", {"media": "print"})
                emulacao_ativada = True
            except Exception:
                pass
            resultado = _cdp_send(
                sessao,
                "Page.printToPDF",
                {
                    "printBackground": True,
                    "displayHeaderFooter": False,
                    "preferCSSPageSize": False,
                    "paperWidth": 8.27,
                    "paperHeight": 11.69,
                    "marginTop": 0.4,
                    "marginBottom": 0.4,
                    "marginLeft": 0.4,
                    "marginRight": 0.4,
                    "scale": 1,
                },
            )
            dados_b64 = resultado.get("data") if isinstance(resultado, dict) else None
            return base64.b64decode(dados_b64) if dados_b64 else b""
        finally:
            if emulacao_ativada:
                try:
                    _cdp_send(sessao, "Emulation.setEmulatedMedia", {"media": ""})
                except Exception:
                    pass
            try:
                sessao.detach()
            except Exception:
                pass

    try:
        corpo = _tentar()
        if corpo and b"%PDF" in corpo[:2048]:
            return corpo, ""
        erros.append("Page.printToPDF retornou vazio/sem PDF")
    except Exception as erro_print_cdp:
        erros.append(f"Page.printToPDF falhou: {erro_print_cdp}")
    return b"", "; ".join(erros)


def _salvar_pdf_pje(
    pdf_bytes, id_mov: str, uf: str, grau: str, rotulo: str = ""
) -> str:
    """Salva os bytes de um PDF em PASTA_PDFS (por padrão a pasta PDFs/)."""
    try:
        if not pdf_bytes or b"%PDF" not in pdf_bytes[:2048]:
            return ""
        pasta_pdf = _pasta_pdfs_pje()
        os.makedirs(pasta_pdf, exist_ok=True)
        prefixo_rotulo = f"{re.sub(r'[^0-9A-Za-z_-]', '_', str(rotulo)).upper()}_" if rotulo else ""
        nome_pdf = (
            f"PJE_{str(uf or '').upper()}{str(grau or '1')}G_{prefixo_rotulo}"
            f"{re.sub(r'[^0-9A-Za-z_-]', '_', str(id_mov))}_{int(time.time() * 1000)}.pdf"
        )
        caminho_pdf = os.path.join(pasta_pdf, nome_pdf)
        with open(caminho_pdf, "wb") as arq_pdf:
            arq_pdf.write(pdf_bytes)
        return caminho_pdf
    except Exception:
        return ""


def _ler_href_download_oculto(frame) -> str:
    """Lê o href do link oculto que o PJe preenche após o AJAX de download."""
    try:
        return str(frame.evaluate(
            r"""() => {
                const seletores = [
                    '#linkDownloadOculto',
                    'a[id*="linkDownload" i][href]'
                ];
                for (const sel of seletores) {
                    for (const el of document.querySelectorAll(sel)) {
                        const href = el.getAttribute('href') || '';
                        if (href && href !== '#' && !/^javascript:/i.test(href)) {
                            return el.href || href;
                        }
                    }
                }
                return '';
            }"""
        ) or "")
    except Exception:
        return ""


def _ajax_pje_em_andamento(frame) -> bool:
    """True enquanto o AJAX do PJe/JSF estiver processando (status ativo)."""
    try:
        return bool(frame.evaluate(
            r"""() => {
                const sels = [
                    '#_viewRoot\\:status',
                    '[id$=":status"]',
                    '.rich-mpnl-mask-div-open',
                    '.status-processando'
                ];
                for (const sel of sels) {
                    let st = null;
                    try { st = document.querySelector(sel); } catch (e) { continue; }
                    if (!st) continue;
                    const cs = getComputedStyle(st);
                    if (cs.display === 'none' || cs.visibility === 'hidden') continue;
                    const txt = (st.innerText || st.textContent || '').trim();
                    if (txt && /process|carreg|aguard|baixand|executand/i.test(txt)) return true;
                    const r = st.getBoundingClientRect();
                    if (txt && (r.width > 0 || r.height > 0)) return true;
                }
                return false;
            }"""
        ))
    except Exception:
        # Na dúvida, considera ocupado para não cortar um download em andamento.
        return True


def _pdf_de_pagina_blob_pje(pagina) -> bytes:
    """Extrai os bytes quando o visualizador abre o PDF em URL blob:."""
    return _pdf_de_blob_em_frames(
        _frames_seguros_pje(pagina, permitir_viewer=True, apenas_mesma_origem=True), pagina.url
    )


def _pdf_de_blob_em_frames(frames, url_blob: str) -> bytes:
    """Baixa um blob: a partir de qualquer frame da mesma origem que o criou."""
    import base64

    if not str(url_blob or "").startswith("blob:"):
        return b""
    script = r"""async (url) => {
        const ctrl = new AbortController();
        const timer = setTimeout(() => ctrl.abort(), 12000);
        try {
            const resp = await fetch(url, { signal: ctrl.signal });
            if (!resp.ok) return '';
            const buf = await resp.arrayBuffer();
            const bytes = new Uint8Array(buf);
            let bin = '';
            const passo = 0x8000;
            for (let i = 0; i < bytes.length; i += passo) {
                bin += String.fromCharCode.apply(null, bytes.subarray(i, i + passo));
            }
            return btoa(bin);
        } catch (e) { return ''; }
        finally { clearTimeout(timer); }
    }"""
    vistos = set()
    for fr in frames:
        try:
            if id(fr) in vistos:
                continue
            vistos.add(id(fr))
            dados_b64 = fr.evaluate(script, url_blob)
            if not dados_b64:
                continue
            corpo = base64.b64decode(dados_b64)
            if b"%PDF" in corpo[:2048]:
                return corpo
        except Exception:
            continue
    return b""


def _eh_visualizador_pdf_chrome(url: str) -> bool:
    """True quando a aba é o visualizador de PDF interno do Chromium/Edge."""
    u = str(url or "").lower()
    return (
        u.startswith("chrome-extension://mhjfbmdgcfjbbpaeojofohoefgiehjai")
        or u.startswith("chrome-extension://oemmndcbldboiebfnladdacbdfmadadm")
        or "/pdf/viewer" in u
    )


def _url_pdf_visualizador(url: str) -> str:
    """Extrai a URL real do PDF do visualizador (blob:/http) da própria aba."""
    try:
        partes = urllib.parse.urlparse(str(url or ""))
    except Exception:
        return ""
    if not partes.query:
        return ""
    params = urllib.parse.parse_qs(partes.query)
    for chave in ("file", "url", "src"):
        for valor in params.get(chave) or []:
            if valor.startswith("blob:") or valor.lower().startswith(("http://", "https://")):
                return valor
    return ""


def _texto_parece_visualizador_pdf(texto: str) -> bool:
    """Detecta o texto da interface do visualizador (não é conteúdo do documento)."""
    t = re.sub(r"\s+", " ", str(texto or "")).strip().lower()
    if not t:
        return False
    if re.fullmatch(r"\d+\s+de\s+\d+", t):
        return True
    if len(t) <= 300 and (
        "exibir assinaturas" in t
        or "não foi possível verificar algumas assinaturas" in t
        or "nao foi possivel verificar algumas assinaturas" in t
    ):
        return True
    marcas = (
        "perguntar ao copilot",
        "exibir assinaturas",
        "ajustar à página",
        "ajustar a pagina",
        "girar no sentido",
        "desenhar",
        "download de pdf",
    )
    if len(t) <= 300 and sum(1 for marca in marcas if marca in t) >= 2:
        return True
    return False


def _imprimir_e_ler_movimentacao_pje(
    aba_detalhes,
    id_mov: str,
    numero_processo: str = "",
    uf: str = "",
    grau: str = "1",
    permitir_painel: bool = False,
) -> dict:
    """
    Clica no controle de download/impressão do documento no PJe, captura a nova
    aba (ou download/link oculto), gera/baixa o PDF, salva em PASTA_PDFS e lê o
    texto localmente com pypdf. Retorna {ok, caminho_pdf, texto, data, erro}.
    """
    resultado = {
        "ok": False, "caminho_pdf": "", "texto": "", "data": "", "erro": "", "autos": False,
        "dialogos_aceitos": 0,
    }
    try:
        aba_detalhes.set_default_timeout(10000)
    except Exception:
        pass
    try:
        aba_detalhes.bring_to_front()
    except Exception:
        pass
    if permitir_painel and id_mov:
        for url_iframe_painel in _extrair_urls_pdf_embed_pje(aba_detalhes, id_mov=id_mov, exigir_id_mov=True):
            try:
                resp_dir = aba_detalhes.context.request.get(url_iframe_painel, timeout=20000)
                corpo_dir = resp_dir.body() if getattr(resp_dir, "status", 200) < 400 else b""
                if corpo_dir and len(corpo_dir) <= 25 * 1024 * 1024 and b"%PDF" in corpo_dir[:2048]:
                    texto_dir = ""
                    if pypdf is not None:
                        try:
                            leitor_dir = pypdf.PdfReader(io.BytesIO(corpo_dir))
                            total_dir = len(leitor_dir.pages)
                            idxs_dir = (
                                list(range(total_dir))
                                if total_dir <= 25
                                else sorted(set(list(range(15)) + [total_dir // 2 - 1, total_dir // 2] + list(range(max(0, total_dir - 5), total_dir))))
                            )
                            texto_dir = "\n".join(
                                (leitor_dir.pages[i].extract_text() or "").strip() for i in idxs_dir
                            ).strip()
                        except Exception:
                            texto_dir = ""
                    caminho_dir = _salvar_pdf_pje(corpo_dir, id_mov, uf, grau)
                    if caminho_dir:
                        print(f"  [PJE PRINT ID {id_mov}] PDF salvo (documento, via iframe_painel): {caminho_dir}")
                    m_dt_dir = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", texto_dir)
                    resultado["caminho_pdf"] = caminho_dir
                    resultado["texto"] = texto_dir
                    resultado["data"] = m_dt_dir.group(1) if m_dt_dir else ""
                    resultado["ok"] = bool(caminho_dir and texto_dir)
                    if resultado["ok"] or caminho_dir:
                        return resultado
            except Exception:
                pass

    frame_alvo, marcado = _marcar_icone_imprimir_pje(
        aba_detalhes, id_mov, permitir_painel=permitir_painel
    )
    if not marcado:
        resultado["erro"] = "Controle de download/impressão não localizado no card/painel do documento."
        return resultado

    # Distingue o download do processo inteiro (navbar:downloadProcesso) do
    # controle do documento: autos não podem virar resumo da movimentação.
    try:
        info_controle = frame_alvo.evaluate(
            r"""(sel) => {
                const el = document.querySelector(sel);
                if (!el) return {};
                return {
                    id: el.id || '',
                    name: el.getAttribute('name') || '',
                    value: el.getAttribute('value') || '',
                    onclick: el.getAttribute('onclick') || ''
                };
            }""",
            '[data-kilo-print-pje="1"]',
        ) or {}
    except Exception:
        info_controle = {}
    texto_controle = " ".join(str(v or "") for v in info_controle.values()).lower()
    eh_download_autos = ("navbar" in texto_controle or "downloadprocesso" in texto_controle)
    resultado["autos"] = eh_download_autos
    if eh_download_autos:
        resultado["erro"] = "Controle ignorado (download dos autos na barra superior)."
        return resultado

    context = aba_detalhes.context
    abas_antes = set(context.pages)
    href_antes = _ler_href_download_oculto(frame_alvo)
    eventos = {"pagina": None, "download": None, "link": "", "urls_download": []}

    # Alguns tribunais (ex.: TJPA, a#detalheDocumento:j_id479) pedem
    # confirmação via confirm() antes de disparar o AJAX. O Playwright descarta
    # diálogos por padrão, o que faria o confirm() retornar false e cancelar o
    # download. Aceitamos o diálogo antes de clicar.
    dialogs_aceitos = {"total": 0}
    paginas_com_dialogo = []

    def _aceitar_dialogo(dialog):
        try:
            dialog.accept()
            dialogs_aceitos["total"] += 1
            print(
                f"  [PJE DIALOG] {dialog.type} aceito: "
                f"{str(dialog.message or '')[:120]}"
            )
        except Exception:
            try:
                dialog.dismiss()
            except Exception:
                pass

    def _registrar_dialogo(pagina):
        try:
            pagina.on("dialog", _aceitar_dialogo)
            if pagina not in paginas_com_dialogo:
                paginas_com_dialogo.append(pagina)
        except Exception:
            pass

    def _on_page(nova_pagina):
        try:
            if nova_pagina is aba_detalhes or nova_pagina in abas_antes or nova_pagina.is_closed():
                return
            _registrar_dialogo(nova_pagina)
            # O download pode ser disparado na própria aba nova (ex.: PJe PI,
            # que abre /downloadAutosDigitais.seam via window.open no oncomplete
            # do AJAX, e PJe MA, via jsfcljs). Sem o listener na aba nova o
            # arquivo é baixado mas a automação não o enxerga.
            try:
                nova_pagina.on("download", _on_download)
            except Exception:
                pass
            # Guarda a URL de download mesmo que a aba se feche ao virar
            # download; permite buscá-la depois via context.request.
            try:
                nova_pagina.on(
                    "request",
                    lambda req: _registrar_url_download(req.url),
                )
            except Exception:
                pass
            try:
                nova_pagina.on(
                    "framenavigated",
                    lambda fr: _registrar_url_download(
                        fr.url if fr == nova_pagina.main_frame else ""
                    ),
                )
            except Exception:
                pass
            if eventos["pagina"] is None:
                eventos["pagina"] = nova_pagina
        except Exception:
            pass

    def _registrar_url_download(url):
        try:
            url_s = str(url or "")
            if not url_s:
                return
            low = url_s.lower()
            if any(
                chave in low
                for chave in ("download", "documento", "binario", "pdf", "autos")
            ):
                if url_s not in eventos["urls_download"]:
                    eventos["urls_download"].append(url_s)
        except Exception:
            pass

    def _on_download(download):
        if eventos["download"] is None:
            eventos["download"] = download

    try:
        context.on("page", _on_page)
    except Exception:
        pass
    try:
        aba_detalhes.on("download", _on_download)
    except Exception:
        pass

    respostas_pdf = []

    def _on_response(resp):
        try:
            url_r = str(resp.url or "")
            try:
                ct = str((resp.headers or {}).get("content-type") or "").lower()
            except Exception:
                ct = ""
            url_low = url_r.lower()
            # Tribunais como MA/PI servem o documento por endpoints que não
            # terminam em ".pdf" (ex.: /downloadAutosDigitais.seam) e às vezes
            # com Content-Type genérico. Guardamos esses candidatos e só
            # aceitamos o corpo quando os bytes começarem com %PDF.
            parece_documento = (
                "pdf" in ct
                or "octet-stream" in ct
                or "download" in ct
                or ".pdf" in url_low.split("?")[0]
                or any(
                    chave in url_low
                    for chave in (
                        "downloadautos",
                        "abrirdocumento",
                        "binario",
                    )
                )
            )
            if parece_documento:
                respostas_pdf.append(resp)
        except Exception:
            pass

    try:
        context.on("response", _on_response)
    except Exception:
        pass

    _registrar_dialogo(aba_detalhes)

    pagina_print = None
    download = None
    try:
        loc_controle = frame_alvo.locator('[data-kilo-print-pje="1"]').first
        try:
            loc_controle.click(force=True, no_wait_after=True, timeout=5000)
        except Exception as erro_clique:
            resultado["erro"] = f"Falha ao clicar no controle de download/impressão: {erro_clique}"
            return resultado

        # Espera a nova aba, o download ou o link oculto do AJAX. Isso evita
        # depender da permissão de pop-up do navegador: se a aba for bloqueada,
        # o href assinado do documento ainda é recuperado.
        fechar_modal_certificado_pje(aba_detalhes, timeout_seg=0.4)
        inicio_evento = time.time()
        fim_evento = inicio_evento + 12
        parou_por_inatividade = False
        checou_modal_meio = False
        while time.time() < fim_evento:
            if getattr(_svc(), "watchdog_ativo_expirou", lambda: False)():
                raise RuntimeError("TIMEOUT_PROCESSO_60S")
            if not checou_modal_meio and (time.time() - inicio_evento) >= 4.0:
                checou_modal_meio = True
                fechar_modal_certificado_pje(aba_detalhes, timeout_seg=0.4)
            if eventos["pagina"] is not None or eventos["download"] is not None:
                break
            href_atual = _ler_href_download_oculto(frame_alvo)
            if href_atual and href_atual != href_antes:
                eventos["link"] = href_atual
                break
            # Sem pop-up, download, link e sem AJAX em andamento não há o que
            # esperar; evita segundos parados em documentos que não baixam.
            if time.time() - inicio_evento > 5 and not _ajax_pje_em_andamento(frame_alvo):
                parou_por_inatividade = True
                break
            try:
                if aba_detalhes.is_closed():
                    break
            except Exception:
                break
            time.sleep(0.35)

        if parou_por_inatividade:
            # Pequena carência: o oncomplete do JSF pode preencher o link
            # oculto logo depois de o status do AJAX sumir.
            time.sleep(1.2)
            if eventos["pagina"] is None and eventos["download"] is None:
                href_atual = _ler_href_download_oculto(frame_alvo)
                if href_atual and href_atual != href_antes:
                    eventos["link"] = href_atual

        # Carência específica para downloads disparados na aba nova (MA/PI):
        # quando a aba aberta aponta para um endpoint de download, espera o
        # evento "download" ou a resposta PDF antes de desistir. Sem isso o
        # arquivo baixa mas a automação segue como se tivesse falhado.
        if eventos["download"] is None and eventos["pagina"] is not None:
            try:
                url_aba = str(eventos["pagina"].url or "").lower()
            except Exception:
                url_aba = ""
            if any(
                chave in url_aba
                for chave in ("download", "documento", "binario", "pdf", "autos")
            ):
                fim_carencia = time.time() + 8
                while time.time() < fim_carencia:
                    if getattr(_svc(), "watchdog_ativo_expirou", lambda: False)():
                        raise RuntimeError("TIMEOUT_PROCESSO_60S")
                    if eventos["download"] is not None or respostas_pdf:
                        break
                    try:
                        if eventos["pagina"].is_closed():
                            # Página fechou porque virou download; dá tempo de
                            # o evento chegar.
                            pass
                    except Exception:
                        pass
                    try:
                        if aba_detalhes.is_closed():
                            break
                    except Exception:
                        break
                    time.sleep(0.25)

        pagina_print = eventos["pagina"]
        download = eventos["download"]
    finally:
        try:
            context.remove_listener("page", _on_page)
        except Exception:
            pass
        try:
            aba_detalhes.remove_listener("download", _on_download)
        except Exception:
            pass
        try:
            context.remove_listener("response", _on_response)
        except Exception:
            pass
        for pagina_dialogo in list(paginas_com_dialogo):
            try:
                pagina_dialogo.remove_listener("dialog", _aceitar_dialogo)
            except Exception:
                pass
        paginas_com_dialogo.clear()
        resultado["dialogos_aceitos"] = dialogs_aceitos["total"]

    pdf_bytes = b""
    origem_pdf = ""
    pagina_para_texto = None

    try:
        # 0) Resposta de rede com PDF: pega o arquivo real nos casos em que a
        # nova aba é o visualizador (blob:/extensão) ou o download é por XHR.
        # Se o corpo ainda não estiver pronto, tenta novamente por alguns
        # instantes (respostas de download demoram a ficar disponíveis).
        tentativas_resp = 4 if respostas_pdf else 1
        for tentativa_resp in range(tentativas_resp):
            for resp_pdf in reversed(respostas_pdf):
                try:
                    if getattr(resp_pdf, "status", 200) >= 400:
                        continue
                    url_rp = str(getattr(resp_pdf, "url", "") or "").split("#")[0]
                    metodo_rp = str(getattr(getattr(resp_pdf, "request", None), "method", "") or "").upper()
                    if metodo_rp == "GET" and url_rp.lower().startswith(("http://", "https://")):
                        resp_http = context.request.get(url_rp, timeout=20000)
                        corpo_resp = resp_http.body() if getattr(resp_http, "status", 200) < 400 else b""
                    else:
                        corpo_resp = resp_pdf.body()
                except Exception:
                    continue
                if corpo_resp and b"%PDF" in corpo_resp[:2048]:
                    pdf_bytes = corpo_resp
                    origem_pdf = "resposta"
                    break
            if pdf_bytes:
                break
            if tentativa_resp + 1 < tentativas_resp:
                time.sleep(0.5)

        # 1) Download direto do navegador.
        if not pdf_bytes and download is not None:
            try:
                caminho_baixado = download.path()
                if not caminho_baixado:
                    import tempfile
                    destino = os.path.join(
                        tempfile.gettempdir(),
                        f"pje_download_{re.sub(r'[^0-9A-Za-z_-]', '_', str(id_mov))}.pdf",
                    )
                    download.save_as(destino)
                    caminho_baixado = destino
                if caminho_baixado:
                    with open(caminho_baixado, "rb") as arq_baixado:
                        dados = arq_baixado.read()
                    if b"%PDF" in dados[:2048]:
                        pdf_bytes = dados
                        origem_pdf = "download"
                    else:
                        # Documento HTML/outro formato: abre o arquivo e imprime em PDF.
                        try:
                            pagina_local = context.new_page()
                            pagina_local.goto(
                                "file:///" + str(caminho_baixado).replace("\\", "/"),
                                wait_until="domcontentloaded",
                                timeout=15000,
                            )
                            pdf_bytes, erro_cdp = _gerar_pdf_pagina_print_cdp_pje(pagina_local)
                            pagina_para_texto = pagina_local
                            if pdf_bytes:
                                origem_pdf = "html"
                            if erro_cdp and not resultado["erro"]:
                                resultado["erro"] = erro_cdp
                        except Exception as e_local:
                            if not resultado["erro"]:
                                resultado["erro"] = f"Download não era PDF e não pôde ser impresso: {e_local}"
            except Exception as e_download:
                if not resultado["erro"]:
                    resultado["erro"] = f"Falha ao ler o download do documento: {e_download}"
            finally:
                try:
                    download.delete()
                except Exception:
                    pass

        # 2) URL assinada do link oculto (normalmente .pdf, expira em ~120s).
        if not pdf_bytes and eventos["link"]:
            url_link = str(eventos["link"])
            if url_link.startswith("/"):
                try:
                    base = urllib.parse.urlparse(aba_detalhes.url)
                    url_link = f"{base.scheme}://{base.netloc}{url_link}"
                except Exception:
                    pass
            if url_link.startswith("http"):
                try:
                    resp_link = context.request.get(url_link, timeout=30000)
                    corpo_link = resp_link.body()
                    if corpo_link and b"%PDF" in corpo_link[:2048]:
                        pdf_bytes = corpo_link
                        origem_pdf = "link"
                    elif corpo_link and pagina_print is None:
                        pagina_print = context.new_page()
                        pagina_print.goto(url_link, wait_until="domcontentloaded", timeout=20000)
                except Exception as e_link:
                    if not resultado["erro"]:
                        resultado["erro"] = f"Falha ao baixar a URL do documento: {e_link}"

        # 2.5) URL de download capturada na aba nova (mesmo que ela tenha se
        # fechado ao virar download). Cobre PJe PI (/downloadAutosDigitais.seam)
        # e variações de MA que abrem o endpoint em popup.
        if not pdf_bytes and eventos["urls_download"]:
            for url_dl in reversed(list(eventos["urls_download"])):
                if not url_dl.lower().startswith(("http://", "https://")):
                    continue
                try:
                    resp_dl = context.request.get(url_dl, timeout=30000)
                    corpo_dl = resp_dl.body()
                    if corpo_dl and b"%PDF" in corpo_dl[:2048]:
                        pdf_bytes = corpo_dl
                        origem_pdf = "url_download"
                        break
                except Exception:
                    continue

        # 3) Nova aba aberta pelo clique.
        if pagina_print is None and eventos["pagina"] is not None:
            pagina_print = eventos["pagina"]

        if not pdf_bytes and pagina_print is not None and not pagina_print.is_closed():
            try:
                pagina_print.set_default_timeout(10000)
            except Exception:
                pass
            try:
                pagina_print.wait_for_load_state("domcontentloaded", timeout=15000)
            except Exception:
                pass
            # A aba pode abrir em about:blank e só depois navegar para o PDF/HTML.
            fim_url = time.time() + 8
            while time.time() < fim_url:
                url_atual = pagina_print.url or ""
                if url_atual and url_atual != "about:blank":
                    break
                pagina_print.wait_for_timeout(300)
            pagina_print.wait_for_timeout(700)
            url_print = pagina_print.url or ""
            aba_visualizador = _eh_visualizador_pdf_chrome(url_print)
            url_real = _url_pdf_visualizador(url_print)

            if url_real.startswith("blob:"):
                # O blob pertence à origem do PJe; busca nos frames da própria
                # aba de detalhes, não na página de extensão do visualizador.
                pdf_bytes = _pdf_de_blob_em_frames(
                    _frames_seguros_pje(aba_detalhes, permitir_viewer=True, apenas_mesma_origem=True)
                    + _frames_seguros_pje(pagina_print, permitir_viewer=True, apenas_mesma_origem=True),
                    url_real,
                )
                if pdf_bytes:
                    origem_pdf = "blob"
            elif url_real.lower().startswith(("http://", "https://")):
                try:
                    resp_real = context.request.get(url_real, timeout=30000)
                    corpo_real = resp_real.body()
                    if corpo_real and b"%PDF" in corpo_real[:2048]:
                        pdf_bytes = corpo_real
                        origem_pdf = "url_pdf"
                except Exception:
                    pass

            if not pdf_bytes and url_print.lower().startswith("blob:"):
                pdf_bytes = _pdf_de_pagina_blob_pje(pagina_print)
                if pdf_bytes:
                    origem_pdf = "blob"
            if not pdf_bytes and ".pdf" in url_print.lower().split("?")[0]:
                try:
                    resp_pdf = context.request.get(url_print, timeout=30000)
                    corpo_resp = resp_pdf.body()
                    if corpo_resp and b"%PDF" in corpo_resp[:2048]:
                        pdf_bytes = corpo_resp
                        origem_pdf = "url_pdf"
                except Exception:
                    pass
            if not pdf_bytes and not aba_visualizador:
                for url_ifr in _extrair_urls_pdf_embed_pje(pagina_print, id_mov=id_mov, exigir_id_mov=False):
                    try:
                        resp_ifr = context.request.get(url_ifr, timeout=20000)
                        corpo_ifr = resp_ifr.body() if getattr(resp_ifr, "status", 200) < 400 else b""
                        if corpo_ifr and len(corpo_ifr) <= 25 * 1024 * 1024 and b"%PDF" in corpo_ifr[:2048]:
                            pdf_bytes = corpo_ifr
                            origem_pdf = "iframe_pdf"
                            break
                    except Exception:
                        continue
            if not pdf_bytes and not aba_visualizador:
                pdf_bytes, erro_cdp = _gerar_pdf_pagina_print_cdp_pje(pagina_print)
                if pdf_bytes:
                    origem_pdf = "impressao"
                if erro_cdp and not resultado["erro"]:
                    resultado["erro"] = erro_cdp
            if not pdf_bytes and aba_visualizador and not resultado["erro"]:
                resultado["erro"] = (
                    "A nova aba é o visualizador de PDF do navegador e o arquivo real "
                    "não pôde ser lido; permita pop-ups/downloads para o domínio do PJe."
                )
            # Texto do visualizador nunca serve como conteúdo do documento.
            pagina_para_texto = None if aba_visualizador else pagina_print

        if not pdf_bytes:
            if not resultado["erro"]:
                resultado["erro"] = (
                    "O clique não abriu nova aba, não gerou download e não expôs "
                    "URL de PDF; verifique se o bloqueador de pop-up do navegador "
                    "está permitindo a abertura."
                )
            return resultado

        texto_bruto = ""
        if pypdf is not None:
            try:
                leitor = pypdf.PdfReader(io.BytesIO(pdf_bytes))
                total_pgs = len(leitor.pages)
                indices_pgs = (
                    list(range(total_pgs))
                    if total_pgs <= 25
                    else sorted(set(list(range(15)) + [total_pgs // 2 - 1, total_pgs // 2] + list(range(max(0, total_pgs - 5), total_pgs))))
                )
                texto_bruto = "\n".join(
                    (leitor.pages[i].extract_text() or "").strip() for i in indices_pgs
                ).strip()
            except Exception:
                texto_bruto = ""

        # Impressão do visualizador do navegador não é o documento: descarta.
        if _texto_parece_visualizador_pdf(texto_bruto):
            resultado["erro"] = (
                "O conteúdo obtido é a interface do visualizador de PDF do navegador, "
                "não o documento; nada foi salvo para não contaminar o resumo."
            )
            return resultado

        caminho_pdf = _salvar_pdf_pje(
            pdf_bytes, id_mov, uf, grau, rotulo="AUTOS" if eh_download_autos else ""
        )
        if caminho_pdf:
            resultado["caminho_pdf"] = caminho_pdf
            rotulo_log = "autos completos" if eh_download_autos else "documento"
            print(
                f"  [PJE PRINT ID {id_mov}] PDF salvo ({rotulo_log}, via {origem_pdf or '?'}): "
                f"{caminho_pdf}"
            )
        elif not resultado["erro"]:
            resultado["erro"] = "Falha ao salvar o PDF do documento na pasta PDFs."

        if len(texto_bruto) < 30 and pagina_para_texto is not None and not pagina_para_texto.is_closed():
            try:
                texto_body = pagina_para_texto.evaluate(
                    "() => document.body ? (document.body.innerText || '') : ''"
                ) or ""
                texto_body_limpo = str(texto_body).strip()
                if (
                    len(texto_body_limpo) > len(texto_bruto)
                    and not _texto_parece_visualizador_pdf(texto_body_limpo)
                ):
                    texto_bruto = texto_body_limpo
            except Exception:
                pass

        match_data = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", texto_bruto)
        resultado["texto"] = texto_bruto.strip()
        resultado["data"] = match_data.group(1) if match_data else ""
        resultado["ok"] = bool(resultado["caminho_pdf"] and resultado["texto"])
        if not resultado["ok"] and not resultado["erro"]:
            resultado["erro"] = "PDF salvo, mas sem texto extraível para triagem."
        return resultado
    except Exception as erro_print_pje:
        resultado["ok"] = False
        resultado["erro"] = f"Falha no download/impressão da movimentação: {erro_print_pje}"
        return resultado
    finally:
        for pagina_extra in (pagina_print, pagina_para_texto):
            try:
                if (
                    pagina_extra is not None
                    and pagina_extra is not aba_detalhes
                    and not pagina_extra.is_closed()
                ):
                    pagina_extra.close()
            except Exception:
                pass
        try:
            if aba_detalhes and not aba_detalhes.is_closed():
                aba_detalhes.bring_to_front()
        except Exception:
            pass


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
    apenas_abrir_movimentacoes: bool = False,
    ultima_data_word: str = None,
    ids_checkpoint: list = None,
) -> tuple:
    if somente_validar and resultado_validacao is None:
        raise ValueError("resultado_validacao é obrigatório no modo de validação.")

    try:
        if page and not page.is_closed():
            page.bring_to_front()
    except Exception:
        pass

    etapas = []

    def anotar(etapa: str) -> None:
        registro = f"{time.strftime('%H:%M:%S')} | {etapa}"
        etapas.append(registro)
        print(f"  [PJE {grau}ºG DIAG] {etapa}")

    def concluir(
        movimentacoes,
        erro: bool,
        resultado: str,
        pagina=None,
        capturar_print: bool = False,
        encontrado: bool = False,
    ) -> tuple:
        anotar(f"RESULTADO FINAL: {resultado}")
        if getattr(_svc(), "AMBIENTE_TESTE", False):
            _svc().registrar_log_consulta_pje(
                estado=uf,
                grau=grau,
                numero_processo=numero_processo,
                cliente=cliente,
                resultado=resultado,
                etapas=etapas,
                page=pagina if erro or capturar_print else None,
            )
        if somente_validar:
            if resultado_validacao is None:
                raise RuntimeError("resultado_validacao não foi inicializado.")
            resultado_validacao.update(encontrado=encontrado, motivo=resultado)
        return movimentacoes, erro

    def falhar(motivo: str, pagina=None) -> tuple:
        anotar(f"FALHA: {motivo}")
        _svc().registrar_falha_localizacao_extracao(
            "pje", uf, grau, numero_processo, cliente, motivo, page=pagina, detalhes=etapas
        )
        return concluir([], True, motivo, pagina)

    anotar(f"Iniciando consulta; URL atual: {getattr(page, 'url', '(indisponível)')}")
    digitos = _svc().extrair_apenas_digitos(numero_processo)
    if len(digitos) != 20:
        return concluir([], False, f"Número inválido: esperados 20 dígitos, recebidos {len(digitos)}.")

    if _limite_diario_pje_atingido(uf):
        return concluir(
            [],
            "LIMITE_DIARIO_PJE",
            f"Limite diário de consultas a processos de terceiros excedido no PJe {uf}; processo não acessível hoje.",
            page,
        )

    try:
        _svc().instalar_aceite_dialogo(page)
        anotar("Tratamento de diálogos do navegador instalado.")
    except Exception as e_dialogo:
        return falhar(f"Não foi possível instalar o tratamento de diálogos: {e_dialogo}", page)
    anotar("Preparando a tela de consulta e verificando bloqueios/carregamento.")
    try:
        prep = preparar_tela_consulta_pje(
            page,
            uf,
            grau,
            numero_processo,
            cliente,
            stop_event=stop_event,
            retomar_event=retomar_event,
            aguardar_retomada_cb=aguardar_retomada_cb,
            timeout_captcha=timeout_captcha,
            erros_detalhados=erros_detalhados,
        )
    except Exception as e_prep:
        return falhar(f"Exceção ao preparar a consulta: {e_prep}", page)
    anotar(f"Resultado da preparação da tela: {prep!r}; URL: {getattr(page, 'url', '(indisponível)')}")
    if prep in ("TIMEOUT", "PULAR", "PULADO"):
        return concluir([], True, f"Consulta interrompida durante preparação: {prep}.", page)
    if not prep:
        if stop_event and stop_event.is_set():
            return concluir([], False, "Execução interrompida pelo usuário durante preparação.")
        if not _esta_em_cloudflare(page):
            motivo = f"Tela de consulta do PJe {uf} {grau}ºG nao carregou."
            print(f"  [ERRO] {motivo}")
            return falhar(motivo, page)
        return concluir([], True, "Preparação encerrada com Cloudflare ainda presente.", page)

    campos, target_frame = localizar_campos_numero_pje(page)
    if campos is None or campos.count() < 6:
        quantidade = campos.count() if campos is not None else 0
        return falhar(
            f"Campos do número não localizados: encontrados {quantidade}, necessários 6.",
            page,
        )
    anotar(f"Localizados {campos.count()} campos de número na URL {getattr(target_frame, 'url', '(frame)')}.")

    partes = [digitos[0:7], digitos[7:9], digitos[9:13], digitos[13:14], digitos[14:16], digitos[16:20]]
    anotar("Preservando quadrantes corretos; somente os divergentes serão limpos e preenchidos.")

    print(f"  [PJE {grau}ºG] Digitando numero do processo: {numero_processo}...")
    try:
        preenchido = preencher_campos_numero_pje(
            page,
            campos,
            digitos,
            stop_event=stop_event,
        )
    except Exception as e_preenchimento:
        return falhar(f"Falha ao preencher/validar os seis campos CNJ: {e_preenchimento}", page)
    if not preenchido:
        return concluir([], False, "Pesquisa interrompida durante o preenchimento do número.")
    anotar(f"Número validado nos 6 campos: {partes}.")
    anotar(
        "CAPTCHA após Pesquisar será verificado apenas na BA."
        if _captcha_esperado_apos_consultar(uf)
        else f"Sem CAPTCHA esperado após Pesquisar em {uf}; eventual CAPTCHA será verificado apenas após abrir o processo."
    )

    fechar_modal_certificado_pje(page, timeout_seg=1.0)
    _preparar_solver_tencent_ba(page, uf)
    seletor_pesquisar = (
        "input[id*='searchProcessos'], input[value='Pesquisar'], "
        "input[value='PESQUISAR'], input[type='submit'][value*='Pesquisar' i], "
        "button:has-text('Pesquisar')"
    )
    botao_pesquisar = target_frame.locator(seletor_pesquisar).locator("visible=true").first
    try:
        if botao_pesquisar.count() == 0:
            botao_pesquisar = target_frame.locator(seletor_pesquisar).first
        if botao_pesquisar.count() == 0:
            return falhar("Botão Pesquisar não encontrado ou não visível.", page)
        try:
            botao_pesquisar.scroll_into_view_if_needed(timeout=2000)
        except Exception:
            pass
        if not botao_pesquisar.is_visible():
            return falhar("Botão Pesquisar não encontrado ou não visível.", page)
        botao_pesquisar.click(force=True)
        anotar("Clique em Pesquisar executado.")
    except Exception as e_pesquisar:
        return falhar(f"Falha ao clicar em Pesquisar: {e_pesquisar}", page)
    page.wait_for_timeout(600)
    if _fechar_modal_limite_diario_pje(target_frame, uf) or _fechar_modal_limite_diario_pje(page, uf):
        return concluir(
            [],
            "LIMITE_DIARIO_PJE",
            f"Limite diário de consultas a processos de terceiros excedido no PJe {uf} {grau}ºG; tribunal bloqueado por hoje.",
            page,
        )

    if _captcha_esperado_apos_consultar(uf):
        st_cap_pos = tratar_captcha_formulario_pje(
            page,
            uf,
            grau,
            stop_event=stop_event,
            retomar_event=retomar_event,
            aguardar_retomada_cb=aguardar_retomada_cb,
            timeout_espera=timeout_captcha,
        )
        if st_cap_pos == "TIMEOUT":
            anotar("CAPTCHA/bloqueio surgiu após clicar em Pesquisar e expirou.")
            _registrar_falha_captcha_ou_cf(
                "pje", uf, grau, numero_processo, cliente, "TIMEOUT", page=page, erros_detalhados=erros_detalhados
            )
            return concluir([], True, "Timeout de CAPTCHA após enviar a pesquisa.", page)
        if not st_cap_pos:
            return concluir([], False, "Pesquisa interrompida após o envio.")
    else:
        # Demais UFs: nenhum CAPTCHA é esperado logo após Consultar/Pesquisar.
        # O CAPTCHA (se houver) será verificado somente após clicar no processo.
        anotar(
            f"CAPTCHA após Consultar não se aplica em {uf}; "
            "a verificação ocorrerá após clicar no número do processo."
        )
        anotar("Verificação de CAPTCHA pós-pesquisa concluída; aguardando resposta do portal.")

    fechar_modal_certificado_pje(page, timeout_seg=1.0)

    timeout_resultados = (
        TIMEOUT_RESULTADOS_PJE_2G_SEG
        if str(grau or "").strip().startswith("2")
        else TIMEOUT_RESULTADOS_PJE_SEG
    )
    aguardo = _aguardar_resultados_pje(
        page,
        target_frame,
        uf,
        grau,
        numero_processo,
        cliente,
        digitos,
        partes,
        anotar,
        somente_validar=somente_validar,
        timeout_resultados=timeout_resultados,
        stop_event=stop_event,
        retomar_event=retomar_event,
        aguardar_retomada_cb=aguardar_retomada_cb,
        timeout_captcha=timeout_captcha,
        erros_detalhados=erros_detalhados,
        detalhes=etapas,
    )
    status_busca = aguardo.get("status")
    link = aguardo.get("link")
    inicio_busca = aguardo.get("inicio_busca", time.time())

    if status_busca == "TIMEOUT_CAPTCHA":
        return concluir(
            [], True, aguardo.get("resultado") or "Timeout de CAPTCHA durante a espera pelos resultados.", page
        )
    if status_busca == "INTERROMPIDO":
        return concluir([], False, aguardo.get("resultado") or "Espera pelos resultados interrompida durante o CAPTCHA.")
    if status_busca == "FALHA":
        return falhar(aguardo.get("resultado") or "Falha ao aguardar resultados do PJe.", page)
    if status_busca == "LIMITE_DIARIO":
        return concluir([], "LIMITE_DIARIO_PJE", aguardo.get("resultado") or "Limite diário de consultas excedido no PJe.", page)
    if status_busca == "NAO_ENCONTRADO_CONFIRMADA":
        resultado_busca = aguardo.get("resultado") or "Ausência de resultados confirmada pelo portal."
        if "outro sistema" in resultado_busca:
            return concluir([], False, resultado_busca, page)
        if somente_validar:
            return concluir([], False, resultado_busca)
        return concluir([], False, resultado_busca, page)

    if status_busca == "LOOP_EXPIRADO":
        link = None

    if not link or link.count() == 0 or not link.is_visible():
        motivo = (
            f"Processo não localizado no PJe {uf} {grau}ºG: nenhum processo retornado após a busca."
        )
        print(f"  [PJE {uf} {grau}ºG] {motivo}")
        anotar(
            f"Pesquisa aguardou {time.time() - inicio_busca:.1f}s sem resultado; tratado como não localizado."
        )
        if (
            not somente_validar
            and _svc().processo_ja_encontrado_em_outro_sistema(numero_processo, uf, cliente)
        ):
            anotar(f"Processo {numero_processo} já encontrado em outro sistema; pulando relatório de não encontrado (falso positivo).")
            return concluir([], False, f"Processo encontrado em outro sistema; não é não-localizado no PJe {grau}ºG.", page)
        if not somente_validar:
            _svc().registrar_relatorio_nao_encontrado(
                sistema="pje",
                estado=uf,
                grau=grau,
                numero_processo=numero_processo,
                cliente=cliente,
                classificacao="NAO LOCALIZADO",
                motivo=motivo,
                page=page,
                detalhes=etapas,
            )
        return concluir([], False, motivo, page)

    if somente_validar:
        return concluir(
            [],
            False,
            "Resultado exato do processo confirmado; validação encerrada antes de abrir o processo.",
            page,
            encontrado=True,
        )

    print(f"  [PJE {grau}ºG] Abrindo detalhes do processo na timeline...")
    anotar("Clicando no link exato do processo para abrir os detalhes.")
    url_antes_clique = ""
    try:
        url_antes_clique = str(page.url or "")
    except Exception:
        pass
    abas_antes = list(page.context.pages)
    aba_detalhes = None
    try:
        with page.context.expect_page(timeout=12000) as popup_info:
            link.evaluate("el => el.click()")
        aba_detalhes = popup_info.value
        anotar(f"Link abriu nova aba: {getattr(aba_detalhes, 'url', '(URL indisponível)')}.")
    except Exception as e_popup:
        if getattr(_svc(), "watchdog_ativo_expirou", lambda: False)():
            raise RuntimeError("TIMEOUT_PROCESSO_60S")
        anotar(f"Não houve nova aba via JS click ({e_popup}); verificando abas abertas e tentando fallback.")
        page.wait_for_timeout(500)
        abas_novas = [
            aba
            for aba in page.context.pages
            if not any(aba is anterior for anterior in abas_antes) and not aba.is_closed()
        ]
        if len(abas_novas) == 1:
            aba_detalhes = abas_novas[0]
            anotar(f"Nova aba identificada após o timeout: {aba_detalhes.url}.")
        else:
            # Fallback 1: clique real (trusted user gesture) — necessário em portais como TJRO
            try:
                link.scroll_into_view_if_needed(timeout=3000)
                with page.context.expect_page(timeout=8000) as popup_real:
                    link.click(timeout=5000)
                aba_detalhes = popup_real.value
                anotar(f"Link abriu nova aba via clique real do Playwright: {getattr(aba_detalhes, 'url', '')}.")
            except Exception:
                if getattr(_svc(), "watchdog_ativo_expirou", lambda: False)():
                    raise RuntimeError("TIMEOUT_PROCESSO_60S")
                # Fallback 2: verifica se o portal navegou na mesma aba
                try:
                    url_pos = str(page.url or "")
                except Exception:
                    url_pos = ""
                if url_pos and url_pos != url_antes_clique and any(
                    k in url_pos.lower() for k in ("autos-digitais", "detalhe", "listprocesso")
                ):
                    anotar(f"Link navegou na mesma aba ({url_pos}); isolando em nova aba.")
                    try:
                        aba_detalhes = page.context.new_page()
                        aba_detalhes.goto(url_pos, wait_until="domcontentloaded", timeout=15000)
                        try:
                            page.go_back(wait_until="domcontentloaded", timeout=10000)
                        except Exception:
                            pass
                    except Exception:
                        aba_detalhes = None
                else:
                    # Fallback 3: Ctrl+Click para abrir nova aba
                    try:
                        with page.context.expect_page(timeout=6000) as popup_ctrl:
                            link.click(modifiers=["Control"], timeout=4000)
                        aba_detalhes = popup_ctrl.value
                        anotar(f"Link abriu nova aba via Ctrl+Click: {getattr(aba_detalhes, 'url', '')}.")
                    except Exception:
                        pass
            if aba_detalhes is None:
                abas_novas_fim = [
                    aba
                    for aba in page.context.pages
                    if not any(aba is anterior for anterior in abas_antes) and not aba.is_closed()
                ]
                if len(abas_novas_fim) == 1:
                    aba_detalhes = abas_novas_fim[0]
                else:
                    motivo = (
                        "O clique no processo não abriu uma nova aba; consulta interrompida "
                        "sem procurar na aba de pesquisa."
                    )
                    anotar(f"{motivo} Abas novas encontradas: {len(abas_novas_fim)}.")
                    return falhar(motivo, page)

    if aba_detalhes is page:
        motivo = "A nova aba do processo não foi identificada; consulta interrompida sem usar a aba de pesquisa."
        anotar(motivo)
        return falhar(motivo, page)
    anotar(f"Extração direcionada exclusivamente à nova aba: {aba_detalhes.url}.")

    _svc().instalar_aceite_dialogo(aba_detalhes)
    aba_detalhes.set_default_timeout(15000)
    aba_detalhes.bring_to_front()
    try:
        aba_detalhes.wait_for_load_state("domcontentloaded", timeout=10000)
        anotar(f"DOM de detalhes carregado: {aba_detalhes.url}.")
    except Exception as e_load:
        anotar(f"DOM de detalhes não confirmou carregamento em 10s: {e_load}.")

    try:
        url_det = (aba_detalhes.url or "").lower()
        txt_det = (aba_detalhes.locator("body").inner_text(timeout=5000) or "").strip().lower()
        if url_det in ("", "about:blank") or "chrome-extension://" in url_det or txt_det in ("", "whom.doc9", "whom.doc"):
            print("  [PJE] Aba de detalhes abriu em branco/Whom, recarregando...")
            anotar(f"Conteúdo de detalhes parece em branco/Whom (URL={url_det!r}, texto={txt_det[:160]!r}); recarregando.")
            aba_detalhes.reload(wait_until="domcontentloaded", timeout=12000)
            time.sleep(2.0)
            anotar(f"Após reload, URL={aba_detalhes.url!r}.")
    except Exception as e_det:
        print(f"  [AVISO] Aba de detalhes nao respondeu ({e_det}). Fechando para nao travar...")
        anotar(f"Falha ao validar/recarregar aba de detalhes: {e_det}.")
        if aba_detalhes != page and not aba_detalhes.is_closed():
            try:
                aba_detalhes.close()
            except Exception:
                pass
            page.bring_to_front()
        return falhar(f"Aba de detalhes não respondeu: {e_det}", page)

    st_cf_det = tratar_cloudflare_se_presente(
        aba_detalhes,
        uf,
        grau,
        numero_processo,
        cliente,
        stop_event=stop_event,
        retomar_event=retomar_event,
        aguardar_retomada_cb=aguardar_retomada_cb,
        timeout_espera=timeout_captcha,
    )
    anotar(f"Resultado da verificação Cloudflare nos detalhes: {st_cf_det!r}.")
    if st_cf_det in ("PULADO", "TIMEOUT"):
        if st_cf_det == "TIMEOUT":
            _registrar_falha_captcha_ou_cf(
                "pje", uf, grau, numero_processo, cliente, "TIMEOUT", page=aba_detalhes, erros_detalhados=erros_detalhados
            )
        retorno = concluir([], True, f"Detalhes bloqueados por Cloudflare/CAPTCHA: {st_cf_det}.", aba_detalhes)
        if aba_detalhes != page and not aba_detalhes.is_closed():
            try:
                aba_detalhes.close()
            except Exception:
                pass
        return retorno

    timeline_ja_carregada = False
    try:
        timeline_ja_carregada = (
            aba_detalhes.locator(".media, .timeline-item, #detalheDocumento").count() > 0
        )
    except Exception:
        timeline_ja_carregada = False

    if str(uf or "").strip().upper() in ("PA", "RN", "MG", "MT") or (
        timeline_ja_carregada and str(uf or "").strip().upper() != "BA"
    ):
        st_cap_det = True
    else:
        st_cap_det = tratar_captcha_formulario_pje(
            aba_detalhes,
            uf,
            grau,
            stop_event=stop_event,
            retomar_event=retomar_event,
            aguardar_retomada_cb=aguardar_retomada_cb,
            timeout_espera=timeout_captcha,
        )
    anotar(f"Resultado do tratamento de CAPTCHA nos detalhes: {st_cap_det!r}.")
    if st_cap_det == "TIMEOUT":
        _registrar_falha_captcha_ou_cf(
            "pje", uf, grau, numero_processo, cliente, "TIMEOUT", page=aba_detalhes, erros_detalhados=erros_detalhados
        )
        retorno = concluir([], True, f"Detalhes bloqueados por CAPTCHA após clique no processo: {st_cap_det}.", aba_detalhes)
        if aba_detalhes != page and not aba_detalhes.is_closed():
            try:
                aba_detalhes.close()
            except Exception:
                pass
        return retorno
    if not st_cap_det:
        return concluir([], False, "Extração interrompida pelo usuário durante o CAPTCHA nos detalhes.")

    print("  [PJE] Aguardando timeline carregar...")
    anotar(
        "Aguardando elemento visível de timeline "
        f"(limite {int(TIMEOUT_CARREGAMENTO_TIMELINE_PJE_SEG)}s)."
    )
    try:
        aba_detalhes.locator(
            "#divTimeLine span.data-interna:visible, #divTimeLine .data-interna:visible, "
            "#divTimeLine span.texto-movimento:visible, #divTimeLine div.media:visible, "
            "#divTimeLine div.timeline-item:visible, #timeline div.media:visible, "
            ".timeline div.media:visible, span.data-interna:visible, .data-interna:visible, "
            "span.texto-movimento:visible, div.timeline-item:visible"
        ).first.wait_for(
            state="visible",
            timeout=int(TIMEOUT_CARREGAMENTO_TIMELINE_PJE_SEG * 1000),
        )
        anotar("Ao menos um elemento de timeline está visível.")
    except Exception as e_timeline:
        motivo = (
            f"Timeline do PJe {uf} {grau}ºG não carregou em "
            f"{int(TIMEOUT_CARREGAMENTO_TIMELINE_PJE_SEG)} segundos; extração interrompida."
        )
        anotar(f"{motivo} Detalhe: {e_timeline}.")
        retorno = falhar(motivo, aba_detalhes)
        if aba_detalhes != page and not aba_detalhes.is_closed():
            try:
                aba_detalhes.close()
            except Exception:
                pass
            page.bring_to_front()
        return retorno

    if apenas_abrir_movimentacoes:
        return concluir(
            [],
            False,
            "Processo aberto na lista de movimentações; nenhuma movimentação ou documento foi extraído.",
            aba_detalhes,
            encontrado=True,
        )

    contagens_timeline = {}
    for seletor in (".media", ".timeline-item", "tr.linha-movimentacao", ".texto-movimento", "a"):
        try:
            contagens_timeline[seletor] = aba_detalhes.locator(seletor).count()
        except Exception as e_contagem:
            contagens_timeline[seletor] = f"erro: {e_contagem}"
    anotar(f"Contagem de elementos relacionados à timeline no DOM: {contagens_timeline!r}.")

    js_extrator_timeline = r"""
    () => {
        const meses = {'jan':'01','fev':'02','mar':'03','abr':'04','mai':'05','jun':'06','jul':'07','ago':'08','set':'09','out':'10','nov':'11','dez':'12'};
        const reCnj = /\b\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}\b/;
        function estaVisivel(el) {
            if (!el) return false;
            return !!(el.offsetWidth || el.offsetHeight || el.getClientRects().length);
        }

        const seletoresRaizTimeline = '#divTimeLine, #timeline, .timeline, [id*="TimeLine" i]';
        const raizTimeline = Array.from(document.querySelectorAll(seletoresRaizTimeline)).find(estaVisivel) || document;

        function estaForaDaTimeline(el) {
            if (!el || !el.closest) return true;
            return Boolean(
                el.closest(
                    'header, nav, .navbar, #barraSuperior, .cabecalho, ' +
                    '#maisDetalhes, [id*="maisDetalhes" i], [id*="detalheDocumento" i], ' +
                    '[id*="polo" i], [id*="parte" i], [id*="dadosProcesso" i]'
                )
            );
        }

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

        function buscarDataNaArvoreTimeline(elOrigem) {
            const cardPai = elOrigem.closest('.media, .timeline-item, li, div[class*="timeline"]') || elOrigem.parentElement;
            if (cardPai) {
                const dCard = extrairDataFormatada(cardPai.textContent);
                if (dCard) return dCard;
                let cursor = cardPai;
                for (let n = 0; n < 3 && cursor; n++) {
                    let irmao = cursor.previousElementSibling;
                    let passos = 0;
                    while (irmao && passos < 30) {
                        const dIrmao = extrairDataFormatada(irmao.textContent);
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
        for (const elLink of raizTimeline.querySelectorAll('a, span.btn-link, .media a, .timeline-item a')) {
            if (!estaVisivel(elLink) || estaForaDaTimeline(elLink)) continue;
            const txtLink = (elLink.textContent || '').replace(/\s+/g, ' ').trim();
            if (reCnj.test(txtLink)) continue;
            const mDoc = txtLink.match(/^(\d{7,10})\s*-\s*(.+)/);
            if (mDoc) {
                const idDoc = mDoc[1], nomeDoc = mDoc[2];
                const cardPai = elLink.closest('.media, .timeline-item, li, div[class*="timeline"]') || elLink.parentElement;
                let tituloMov = '';
                if (cardPai) {
                    const elTit = cardPai.querySelector('span.texto-movimento, .texto-movimento, strong, b, h4');
                    if (elTit && !(elTit.textContent || '').includes(idDoc)) tituloMov = (elTit.textContent || '').replace(/\s+/g, ' ').trim();
                }
                itens.push({
                    id: idDoc, data: buscarDataNaArvoreTimeline(elLink), nome_doc: nomeDoc,
                    descricao: tituloMov ? `${tituloMov} (${nomeDoc})` : nomeDoc
                });
            }
        }
        if (itens.length > 0) return itens;

        for (const el of raizTimeline.querySelectorAll('div.media, div.timeline-item, tr.linha-movimentacao')) {
            if (!estaVisivel(el) || estaForaDaTimeline(el)) continue;
            const txt = (el.textContent || '').replace(/\s+/g, ' ').trim();
            if (/^\d{1,2}\s+[a-z]{3}\.?\s+\d{4}$/i.test(txt)) continue;
            const txtSemCnj = txt.replace(reCnj, '');
            const data = buscarDataNaArvoreTimeline(el);
            const mId = txtSemCnj.match(/\b\d{7,10}\b/);
            const elDesc = el.querySelector('span.texto-movimento, .texto-movimento') || el;
            const desc = (elDesc.textContent || '').replace(/\s+/g, ' ').trim();
            if (desc && (data || mId)) itens.push({id: mId ? mId[0] : '', data, descricao: desc, nome_doc: ''});
        }
        return itens;
    }
    """
    # Modal de limite diário pode surgir ao abrir o processo (timeline):
    # fecha no X e encerra sem erro (processo inacessível hoje).
    if _fechar_modal_limite_diario_pje(aba_detalhes, uf):
        motivo_limite_timeline = (
            f"Limite diário de consultas a processos de terceiros excedido no PJe {uf} {grau}ºG; "
            "processo não acessível hoje (modal fechado)."
        )
        anotar(motivo_limite_timeline)
        if aba_detalhes != page and not aba_detalhes.is_closed():
            try:
                aba_detalhes.close()
            except Exception:
                pass
            page.bring_to_front()
        return concluir([], "LIMITE_DIARIO_PJE", motivo_limite_timeline, page)

    try:
        texto_corpo = aba_detalhes.locator("body").inner_text(timeout=5000)
        anotar(
            f"Texto do body disponível ({len(texto_corpo)} caracteres); "
            f"prévia: {' '.join(texto_corpo.split())[:1200]!r}."
        )
        movimentacoes = aba_detalhes.evaluate(js_extrator_timeline)
    except Exception as e_eval:
        print(f"  [AVISO] Timeout ao ler timeline do PJe {uf} {grau}ºG ({e_eval}). Pulando sem travar...")
        anotar(f"Falha ao extrair a timeline via JavaScript: {e_eval}.")
        retorno = falhar(f"Falha ao ler/extrair timeline: {e_eval}", aba_detalhes)
        if aba_detalhes != page and not aba_detalhes.is_closed():
            try:
                aba_detalhes.close()
            except Exception:
                pass
            page.bring_to_front()
        return retorno

    if not movimentacoes:
        anotar("JavaScript executou, mas não encontrou nenhuma movimentação reconhecível.")
        retorno = falhar(
            "Timeline vazia: nenhuma movimentação/documento reconhecido pelos seletores atuais.",
            aba_detalhes,
        )
        if aba_detalhes != page and not aba_detalhes.is_closed():
            try:
                aba_detalhes.close()
            except Exception:
                pass
            page.bring_to_front()
        return retorno

    _motivo_data_futura = motivo_data_corte_invalida(ultima_data_word)
    if _motivo_data_futura and _data_pje_para_comparacao(ultima_data_word) is not None:
        retorno = falhar(f"{_motivo_data_futura} (PJe {uf} {grau}ºG)", aba_detalhes)
        if aba_detalhes != page and not aba_detalhes.is_closed():
            try:
                aba_detalhes.close()
            except Exception:
                pass
            page.bring_to_front()
        return retorno

    data_corte_word = _data_pje_para_comparacao(ultima_data_word)
    id_word_encontrado = any(
        str(item.get("id") or "").strip() == str(ultimo_id_word or "").strip()
        for item in movimentacoes
    )
    if ultima_data_word and not data_corte_word and not id_word_encontrado:
        motivo = (
            f"Data de análise no Word inválida ({ultima_data_word!r}) e "
            f"ID salvo {ultimo_id_word or '(ausente)'} não encontrado na timeline; "
            "filtro histórico interrompido para evitar abrir documentos antigos."
        )
        retorno = falhar(motivo, aba_detalhes)
        if aba_detalhes != page and not aba_detalhes.is_closed():
            try:
                aba_detalhes.close()
            except Exception:
                pass
            page.bring_to_front()
        return retorno

    dt_topo_timeline = _data_pje_para_comparacao(movimentacoes[0].get("data")) if movimentacoes else None
    id_topo_str = str(movimentacoes[0].get("id") or "").strip() if movimentacoes else ""
    id_salvo_str = str(ultimo_id_word or "").strip()
    id_topo_maior = (
        id_topo_str.isdigit() and id_salvo_str.isdigit() and int(id_topo_str) > int(id_salvo_str)
    )
    if (
        data_corte_word
        and dt_topo_timeline
        and dt_topo_timeline < data_corte_word
        and not id_word_encontrado
        and not id_topo_maior
    ):
        for item_corte in movimentacoes:
            item_corte["_pje_nova"] = False
            item_corte["_pje_checkpoint_ok"] = True
        movimentacoes_novas = []
        anotar(
            f"[PJE CORTE RÁPIDO] Última movimentação da timeline ({movimentacoes[0].get('data')!r}) "
            f"é anterior ao Word ({ultima_data_word!r}); encerrando leitura sem abrir documentos."
        )
    else:
        movimentacoes_novas = _movimentacoes_ate_id_salvo(
            movimentacoes,
            ultimo_id_word,
            ultima_data_word,
            ids_checkpoint,
        )
    data_corte = _data_pje_para_comparacao(ultima_data_word)
    data_word_invalida = bool(ultima_data_word and not data_corte)
    if data_word_invalida:
        anotar(f"AVISO: data do Word não reconhecida para corte: {ultima_data_word!r}.")
    ids_timeline = [str(item.get("id") or "").strip() for item in movimentacoes]
    ids_timeline = [item for item in ids_timeline if item]
    ids_novos = [str(item.get("id") or "").strip() for item in movimentacoes_novas]
    ids_novos = [item for item in ids_novos if item]
    ids_checkpoint_set = {str(item or "").strip() for item in (ids_checkpoint or [])}
    qtd_anteriores = sum(
        1
        for item in movimentacoes
        if data_corte
        and _data_pje_para_comparacao(item.get("data"))
        and _data_pje_para_comparacao(item.get("data")) < data_corte
    )
    qtd_checkpoint = sum(
        1
        for item in movimentacoes
        if str(item.get("id") or "").strip()
        and str(item.get("id") or "").strip() in ids_checkpoint_set
    )
    qtd_sem_data = sum(
        1
        for item in movimentacoes
        if data_corte and not id_word_encontrado
        and not _data_pje_para_comparacao(item.get("data"))
    )
    anotar(
        f"Corte Word: última data analisada={ultima_data_word or '(sem data)'}; "
        f"último ID registrado={ultimo_id_word or '(sem ID)'}. "
        f"IDs encontrados no tribunal: {ids_timeline!r}."
    )
    anotar(
        f"Filtro aplicado: {len(movimentacoes_novas)} nova(s), "
        f"{qtd_anteriores} anterior(es) à data de corte e {qtd_checkpoint} já registrada(s) "
        f"no checkpoint; {qtd_sem_data} sem data excluída(s) por não ser possível confirmar "
        f"se são posteriores; IDs novos considerados={ids_novos!r}."
    )
    for indice, item in enumerate(movimentacoes_novas, start=1):
        anotar(
            f"Movimentação {indice}: ID={item.get('id')!r}, data={item.get('data')!r}, "
            f"descrição={(item.get('descricao') or '')[:220]!r}."
        )
    def _assinatura_painel_lateral(pagina) -> tuple:
        try:
            dados = pagina.evaluate(r"""() => {
                const fontes = Array.from(document.querySelectorAll('iframe[src], embed[src], object[data]'))
                    .map(el => el.getAttribute('src') || el.getAttribute('data') || '')
                    .filter(Boolean);
                const painel = document.querySelector('#detalheDocumento, form[id*="detalhe" i], div[id*="detalhe" i], form[name*="detalhe" i]');
                const txtPainel = painel ? (painel.innerText || '').trim().slice(0, 300) : '';
                return { fontes, txtPainel };
            }""")
            return tuple(dados.get("fontes") or ()), dados.get("txtPainel") or ""
        except Exception:
            return (), ""

    def _aguardar_troca_painel_lateral(
        pagina,
        id_documento: str,
        assinatura_antes: tuple,
        timeout_seg: float = TIMEOUT_TROCA_PAINEL_PJE_SEG,
        link_el=None,
    ) -> bool:
        fim_troca = time.time() + timeout_seg
        inicio_troca = time.time()
        tentou_js_click = False
        while time.time() < fim_troca:
            if getattr(_svc(), "watchdog_ativo_expirou", lambda: False)():
                raise RuntimeError("TIMEOUT_PROCESSO_60S")
            assinatura_atual = _assinatura_painel_lateral(pagina)
            if assinatura_atual != assinatura_antes and any(assinatura_atual):
                return True
            try:
                for fr in _frames_seguros_pje(pagina):
                    try:
                        tem_id_no_painel = fr.evaluate(r"""(idDoc) => {
                            const painel = document.querySelector(
                                '#detalheDocumento, form[id*="detalhe" i], div[id*="detalhe" i], '
                                + '[id*="tituloDocumento" i], .titulo-documento, td > form:nth-of-type(2)'
                            );
                            if (painel) {
                                if ((painel.innerText || '').includes(idDoc)) return true;
                                const links = painel.querySelectorAll('iframe[src], embed[src], object[data], a[href]');
                                for (const lk of links) {
                                    const v = (lk.getAttribute('src') || lk.getAttribute('data') || lk.getAttribute('href') || '');
                                    if (v.includes(idDoc)) return true;
                                }
                            }
                            return false;
                        }""", id_documento)
                        if tem_id_no_painel:
                            return True
                    except Exception:
                        continue
            except Exception:
                pass
            if link_el is not None and (time.time() - inicio_troca) >= 1.5 and any(assinatura_atual):
                try:
                    ja_ativo = link_el.evaluate(r"""(el) => {
                        const cls = (el.className || '').toLowerCase();
                        if (cls.includes('active') || cls.includes('selecion') || el.getAttribute('aria-selected') === 'true') return true;
                        const box = el.closest('.media, li, tr');
                        if (box) {
                            const bcls = (box.className || '').toLowerCase();
                            if (bcls.includes('active') || bcls.includes('selecion')) return true;
                        }
                        return false;
                    }""")
                    if ja_ativo:
                        return True
                except Exception:
                    pass
            if not tentou_js_click and link_el is not None and (time.time() - inicio_troca) >= 5.0:
                tentou_js_click = True
                try:
                    link_el.evaluate("el => el.click()")
                except Exception:
                    pass
            pagina.wait_for_timeout(150)
        return False

    container_timeline = aba_detalhes.locator(
        "#divTimeLine:visible, #timeline:visible, .timeline:visible, [id*='TimeLine' i]:visible"
    ).first
    escopo_timeline = container_timeline if container_timeline.count() > 0 else aba_detalhes

    texto_anterior_painel = ""

    def _aplicar_leitura_pdf_pje(mov, id_mov, info_pdf) -> bool:
        """Aproveita o texto/PDF baixado; retorna True se já tratou a movimentação."""
        nonlocal texto_anterior_painel
        if info_pdf and info_pdf.get("autos"):
            if info_pdf.get("caminho_pdf"):
                mov["caminho_pdf_autos"] = info_pdf["caminho_pdf"]
            anotar(
                f"O controle do ID {id_mov} baixou os autos completos "
                f"({info_pdf.get('caminho_pdf')!r}); esse PDF não é usado como resumo "
                "da movimentação. Lendo o documento pelo painel."
            )
            return False
        if not (info_pdf and info_pdf.get("ok") and str(info_pdf.get("texto") or "").strip()):
            return False
        texto_pdf = str(info_pdf["texto"]).strip()
        data_sub = str(info_pdf.get("data") or "")
        if info_pdf.get("caminho_pdf"):
            mov["caminho_pdf"] = info_pdf["caminho_pdf"]
        if data_sub and not mov.get("data"):
            mov["data"] = data_sub
        data_pos_leitura = _data_pje_para_comparacao(mov.get("data"))
        if data_corte and data_pos_leitura and data_pos_leitura < data_corte:
            mov["_pje_nova"] = False
            mov["_pje_checkpoint_ok"] = True
            anotar(
                f"ID {id_mov} descartado após leitura do PDF: data {mov.get('data')!r} "
                f"anterior ao corte do Word ({ultima_data_word!r})."
            )
            return True
        # O texto completo fica para a triagem de palavras-chave; o resumo
        # curto é o que vai para o Word (mesma regra do painel lateral).
        tipo_doc = mov.get("nome_doc") or mov.get("descricao") or ""
        resumo = ""
        try:
            resumo_calculado = _svc().resumir_texto_documento_pje(
                texto_pdf, tipo_doc, _svc()._MODULO_ATUAL
            )
            resumo = str(resumo_calculado or "").strip()
        except Exception:
            resumo = ""
        if (
            mov.get("caminho_pdf")
            and hasattr(_svc(), "_texto_parece_corrompido")
            and _svc()._texto_parece_corrompido(texto_pdf, resumo)
        ):
            try:
                resumo_pdf_ia, data_pdf_ia = _svc().analisar_scan_pdf_com_ia(
                    caminho_pdf=mov["caminho_pdf"],
                    tipo_doc=tipo_doc,
                    modulo=_svc()._MODULO_ATUAL,
                )
                if resumo_pdf_ia:
                    resumo = resumo_pdf_ia
                    texto_pdf = resumo_pdf_ia
                    if data_pdf_ia and not mov.get("data"):
                        mov["data"] = data_pdf_ia
                    anotar(f"PDF ID {id_mov} com texto corrompido relido visualmente via Gemini.")
            except Exception:
                pass
        texto_anterior_painel = resumo
        mov["texto_documento"] = texto_pdf
        mov["conteudo_painel"] = f"{mov.get('nome_doc') or 'Documento'}: {resumo}" if resumo else ""
        mov["_pje_checkpoint_ok"] = True
        print(f"  [PJE PRINT ID {id_mov}] Resumo para o Word: {(resumo or '(sem texto relevante)')[:85]}...")
        anotar(
            f"PDF do ID {id_mov} salvo em {info_pdf.get('caminho_pdf')!r} "
            f"e resumido para o Word: {(resumo or '(sem texto relevante)')[:300]!r}."
        )
        return True

    for mov in movimentacoes_novas:
        mov["_pje_checkpoint_ok"] = not bool(mov.get("nome_doc"))

    def _deve_ignorar_documento_anexo_pje(desc_texto: str, nome_texto: str) -> bool:
        combinado = _normalizar_texto_desafio_pje(f"{desc_texto or ''} {nome_texto or ''}")
        if not combinado:
            return False
        termos_ignorar_sempre = (
            "documento de comprovacao",
            "documentos de comprovacao",
            "certidao de publicacao",
            "certidao de disponibilizacao",
            "certidao de envio",
            "certidao de decurso",
            "certidao de remessa",
            "certidao djen",
            "publicacao djen",
            "termo de juntada",
            "folha de rosto",
            "capa dos autos",
            "identidade",
            "carteira de identidade",
            "documento de identidade",
            "documento de identificacao",
            "nota fiscal",
            "notas fiscais",
            "danfe",
            "nf-e",
        )
        if any(t in combinado for t in termos_ignorar_sempre):
            return True
        termos_sempre_ler = (
            "sisbajud", "renajud", "infojud", "bloqueio", "penhora",
            "relacao de credores", "quadro geral", "plano de recuperacao",
            "certidao", "decisao", "despacho", "sentenca", "acordao",
            "oficio", "alvara", "mandado", "laudo", "parecer",
            "relatorio", "impugnacao", "habilitacao", "contestacao",
            "peticao", "manifestacao", "recurso", "agravo", "embargos",
        )
        if any(t in combinado for t in termos_sempre_ler):
            return False
        termos_anexo_ignorar = (
            "documento de identificacao",
            "comprovante de endereco",
            "comprovante de residencia",
            "procuracao",
            "substabelecimento",
            "contrato social",
            "estatuto social",
            "alteracao contratual",
            "cartao cnpj",
            "aditivo",
            "juntada de documento",
            "juntada de comprovante",
            "outros documentos",
            "documentos diversos",
            "guias de recolhimento",
            "guia de recolhimento",
            "guia de deposito",
            "boleto",
            "darf",
            "gare",
            "dare",
            "gru",
            "preparo",
            "custas",
            "comprovante de pagamento",
            "taxa judiciaria",
            "nota fiscal",
            "fatura",
            "duplicata",
            "carta de preposicao",
            "atos constitutivos",
            "contrato de honorarios",
            "comprovante de envio",
            "comprovante de protocolo",
            "extrato de conta",
        )
        return any(t in combinado for t in termos_anexo_ignorar)

    for mov in movimentacoes_novas:
        if getattr(_svc(), "watchdog_ativo_expirou", lambda: False)():
            raise RuntimeError("TIMEOUT_PROCESSO_60S")
        id_mov = str(mov.get("id") or "").strip()
        if hasattr(_svc(), "pulsar_watchdog_progresso"):
            _svc().pulsar_watchdog_progresso(f"PJe {uf} {grau}G: mov {id_mov}")
        desc_mov = mov.get("descricao") or ""
        if not id_mov or id_mov == digitos[:len(id_mov)]:
            anotar("Documento não aberto: movimentação sem ID válido de documento.")
            mov["_pje_checkpoint_ok"] = True
            continue
        if _deve_ignorar_documento_anexo_pje(desc_mov, mov.get("nome_doc") or ""):
            anotar(f"Anexo de petição/documento ignorado sem leitura (ID {id_mov}): {desc_mov[:90]!r}.")
            print(f"  [PJE ANEXO IGNORADO] ID {id_mov} ({desc_mov[:60]}) — anexo sem relevância processual.")
            mov["_pje_checkpoint_ok"] = True
            mov["_pje_ignorado_anexo"] = True
            continue
        texto_cabecalho_mov = f"{desc_mov} {mov.get('nome_doc') or ''}".strip()
        if not _svc().corresponde_lista_pertinente_local(texto_cabecalho_mov):
            anotar(f"Movimentação fora da lista de pertinentes; não aberta nem enviada à IA (ID {id_mov}): {desc_mov[:90]!r}.")
            print(f"  [PJE FORA DA LISTA] ID {id_mov} ({desc_mov[:60]}) — não pertinente na timeline; ignorado sem abrir.")
            mov["_pje_checkpoint_ok"] = True
            mov["_pje_ignorado_anexo"] = True
            continue

        print(f"  [PAINEL LATERAL] Lendo documento/PDF ID {id_mov} ({desc_mov[:45]})...")
        try:
            link_doc = escopo_timeline.locator(
                f"a:has-text('{id_mov}'), span.btn-link:has-text('{id_mov}')"
            ).first
            link_seguro = False
            if link_doc.count() > 0 and link_doc.is_visible():
                link_seguro = bool(
                    link_doc.evaluate(
                        r"""(el) => {
                            if (!el) return false;
                            if (el.closest('header, nav, .navbar, #barraSuperior, .cabecalho, #maisDetalhes, [id*="maisDetalhes" i], [id*="polo" i], [id*="parte" i]')) {
                                return false;
                            }
                            const txt = (el.innerText || '').trim();
                            return !/\b\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}\b/.test(txt);
                        }"""
                    )
                )
            if link_seguro:
                _ia_g_mt = getattr(_svc(), "ia_google", None)
                _ia_ativa_doc = _ia_g_mt is not None and _ia_g_mt.ia_disponivel()
                _pular_dl_mt = (
                    str(uf or "").strip().upper() == "MT"
                    and _ia_ativa_doc
                )
                if not _ia_ativa_doc:
                    # Sem IA ativa: tenta primeiro pelo ícone do card na timeline.
                    info_print_pje = {}
                    try:
                        info_print_pje = _imprimir_e_ler_movimentacao_pje(
                            aba_detalhes, id_mov,
                            numero_processo=numero_processo, uf=uf, grau=grau,
                        ) or {}
                    except Exception as erro_imprimir_pje:
                        anotar(f"Impressão do ID {id_mov} falhou ({erro_imprimir_pje}); tentando painel lateral.")
                        info_print_pje = {}
                    if _aplicar_leitura_pdf_pje(mov, id_mov, info_print_pje):
                        continue
                    if info_print_pje:
                        anotar(
                            f"Download/impressão do ID {id_mov} sem resultado utilizável "
                            f"({info_print_pje.get('erro') or 'sem erro'}); tentando painel lateral."
                        )
                elif _pular_dl_mt:
                    anotar(f"TJMT: leitura direta na tela do painel sem baixar PDF (ID {id_mov}).")
                else:
                    anotar(f"IA ativa: abrindo painel lateral direto para ID {id_mov} (pulando tentativa lenta do card).")
                assinatura_antes = _assinatura_painel_lateral(aba_detalhes)
                try:
                    link_doc.scroll_into_view_if_needed(timeout=3000)
                except Exception:
                    pass
                try:
                    link_doc.click(timeout=5000)
                except Exception:
                    link_doc.evaluate("el => el.click()")
                if not _aguardar_troca_painel_lateral(aba_detalhes, id_mov, assinatura_antes, link_el=link_doc):
                    anotar(
                        f"Painel do ID {id_mov} não atualizou em "
                        f"{int(TIMEOUT_TROCA_PAINEL_PJE_SEG)}s; leitura ignorada para evitar conteúdo anterior."
                    )
                    continue
                # Em vários tribunais o controle de download do documento só
                # aparece no painel de detalhe (detalheDocumento:download /
                # detalheDocumento:j_id...). Tenta baixar o PDF agora que o
                # painel está no documento correto; se falhar, cai no texto.
                info_print_painel = {}
                _tem_btn_download_painel = not _pular_dl_mt
                if _tem_btn_download_painel:
                    try:
                        info_print_painel = _imprimir_e_ler_movimentacao_pje(
                            aba_detalhes, id_mov,
                            numero_processo=numero_processo, uf=uf, grau=grau,
                            permitir_painel=True,
                        ) or {}
                    except Exception as erro_print_painel:
                        anotar(
                            f"Download pelo painel do ID {id_mov} falhou "
                            f"({erro_print_painel}); lendo texto do painel."
                        )
                        info_print_painel = {}
                else:
                    anotar(
                        f"TJMT: pulando botão de download do painel (ID {id_mov}); "
                        "indo direto para leitura via IA/painel."
                    )
                if _aplicar_leitura_pdf_pje(mov, id_mov, info_print_painel):
                    continue
                if info_print_painel and info_print_painel.get("caminho_pdf"):
                    # O PDF já foi baixado e salvo (ex.: PDF escaneado sem texto extraível).
                    # Se Gemini estiver ativo, tenta ler o scan antes de marcar como leitura incompleta.
                    mov["caminho_pdf"] = info_print_painel["caminho_pdf"]
                    if info_print_painel.get("data") and not mov.get("data"):
                        mov["data"] = info_print_painel["data"]
                    resumo_scan_pje = ""
                    data_scan_pje = ""
                    try:
                        resumo_scan_pje, data_scan_pje = _svc().analisar_scan_pdf_com_ia(
                            caminho_pdf=info_print_painel["caminho_pdf"],
                            tipo_doc=mov.get("nome_doc") or desc_mov,
                        )
                    except Exception:
                        resumo_scan_pje, data_scan_pje = "", ""
                    if resumo_scan_pje:
                        mov["resumo"] = resumo_scan_pje
                        mov["texto_completo"] = resumo_scan_pje
                        mov["leitura_incompleta"] = False
                        if data_scan_pje and not mov.get("data"):
                            mov["data"] = data_scan_pje
                        anotar(
                            f"PDF escaneado do ID {id_mov} lido via Gemini: {resumo_scan_pje[:200]!r}."
                        )
                        continue
                    anotar(
                        f"PDF do ID {id_mov} já salvo pelo painel ({info_print_painel['caminho_pdf']}), "
                        "mas sem texto extraível (possível scan); seguindo sem abrir popup de XPath."
                    )
                    continue
                if info_print_painel:
                    anotar(
                        f"Download pelo painel do ID {id_mov} sem resultado utilizável "
                        f"({info_print_painel.get('erro') or 'sem erro'}); lendo texto do painel."
                    )
                tipo_ref = mov.get("nome_doc") or desc_mov
                info_painel = {}
                # Obter nome do tribunal para fila de revisao de scans
                try:
                    nome_tribunal, _, _ = _svc()._obter_parametros_acesso_whom("pje", uf, grau)
                except Exception:
                    nome_tribunal = f"TJ{uf.upper()} PJe"
                
                _pular_dl_painel = bool(
                    _pular_dl_mt
                    or (
                        getattr(_svc(), "ia_google", None) is not None
                        and _svc().ia_google.ia_disponivel()
                    )
                )
                texto_painel, data_sub = _svc().ler_conteudo_painel_lateral(
                    aba_detalhes,
                    tipo_doc=tipo_ref,
                    tipo_processo=_svc()._MODULO_ATUAL,
                    nome_empresa=cliente,
                    info_extra=info_painel,
                    cliente=cliente,
                    numero_processo=numero_processo,
                    id_mov=id_mov,
                    tribunal=nome_tribunal,
                    uf=uf,
                    grau=grau,
                    sistema="pje",
                    pular_download=_pular_dl_painel,
                )
                if texto_painel and texto_anterior_painel and texto_painel == texto_anterior_painel:
                    aba_detalhes.wait_for_timeout(1000)
                    texto_retry, data_retry = _svc().ler_conteudo_painel_lateral(
                        aba_detalhes,
                        tipo_doc=tipo_ref,
                        tipo_processo=_svc()._MODULO_ATUAL,
                        nome_empresa=cliente,
                        info_extra=info_painel,
                        cliente=cliente,
                        numero_processo=numero_processo,
                        id_mov=id_mov,
                        tribunal=nome_tribunal,
                        uf=uf,
                        grau=grau,
                        sistema="pje",
                        pular_download=_pular_dl_painel,
                    )
                    if texto_retry:
                        texto_painel = texto_retry
                    if data_retry:
                        data_sub = data_retry
                if not texto_painel and _pular_dl_painel and not _pular_dl_mt:
                    anotar(f"Painel do ID {id_mov} sem texto no DOM; tentando download/OCR de fallback.")
                    texto_dl_fb, data_dl_fb = _svc().ler_conteudo_painel_lateral(
                        aba_detalhes,
                        tipo_doc=tipo_ref,
                        tipo_processo=_svc()._MODULO_ATUAL,
                        nome_empresa=cliente,
                        info_extra=info_painel,
                        cliente=cliente,
                        numero_processo=numero_processo,
                        id_mov=id_mov,
                        tribunal=nome_tribunal,
                        uf=uf,
                        grau=grau,
                        sistema="pje",
                        pular_download=False,
                    )
                    if texto_dl_fb:
                        texto_painel = texto_dl_fb
                    if data_dl_fb and not data_sub:
                        data_sub = data_dl_fb
                if info_painel.get("caminho_pdf"):
                    mov["caminho_pdf"] = info_painel["caminho_pdf"]
                if texto_painel:
                    texto_anterior_painel = texto_painel
                if data_sub and not mov.get("data"):
                    mov["data"] = data_sub
                data_pos_leitura = _data_pje_para_comparacao(mov.get("data"))
                if data_corte and data_pos_leitura and data_pos_leitura < data_corte:
                    mov["_pje_nova"] = False
                    mov["_pje_checkpoint_ok"] = True
                    anotar(
                        f"ID {id_mov} descartado após leitura do painel: data {mov.get('data')!r} "
                        f"anterior ao corte do Word ({ultima_data_word!r})."
                    )
                    continue
                if texto_painel:
                    print(f"  [PAINEL LATERAL] Resumo extraido: {texto_painel[:85]}...")
                    mov["conteudo_painel"] = f"{mov.get('nome_doc') or 'Documento'}: {texto_painel}"
                    anotar(f"Conteúdo do painel extraído para o ID {id_mov}: {texto_painel[:300]!r}.")
                else:
                    anotar(f"Painel do ID {id_mov} aberto, mas não retornou texto; data adicional={data_sub!r}.")
                mov["_pje_checkpoint_ok"] = bool(texto_painel or data_sub)
            else:
                anotar(f"Link do documento ID {id_mov} não encontrado ou não visível; painel não aberto.")
        except Exception as e_painel:
            print(f"  [AVISO] Nao foi possivel ler o painel lateral do ID {id_mov}: {e_painel}")
            anotar(f"Falha ao abrir/ler painel lateral do ID {id_mov}: {e_painel}.")

    movimentacoes_novas = [mov for mov in movimentacoes_novas if mov.get("_pje_nova", True)]
    textos_por_idx = {}
    for idx_m, mov in enumerate(movimentacoes_novas):
        if mov.get("_pje_ignorado_anexo"):
            continue
        textos_por_idx[idx_m] = (
            mov.get("texto_documento")
            or mov.get("conteudo_painel")
            or mov.get("descricao")
            or ""
        )

    resultados_triagem = {}
    _ia_pje_obj = getattr(_svc(), "ia_google", None)
    if len(textos_por_idx) > 1 and _ia_pje_obj is not None and _ia_pje_obj.ia_disponivel():
        with ThreadPoolExecutor(max_workers=5) as _pool_tri:
            futs_tri = {
                idx_m: _pool_tri.submit(_svc().verificar_palavras_pertinentes, txt_t)
                for idx_m, txt_t in textos_por_idx.items()
            }
            for idx_m, fut_t in futs_tri.items():
                resultados_triagem[idx_m] = bool(fut_t.result())
    else:
        for idx_m, txt_t in textos_por_idx.items():
            resultados_triagem[idx_m] = bool(_svc().verificar_palavras_pertinentes(txt_t))

    quantidade_pertinente = 0
    for idx_m, mov in enumerate(movimentacoes_novas):
        id_mov = mov.get("id")
        texto_triagem = textos_por_idx.get(idx_m) or (
            mov.get("texto_documento")
            or mov.get("conteudo_painel")
            or mov.get("descricao")
            or ""
        )
        pertinente = False if mov.get("_pje_ignorado_anexo") else bool(resultados_triagem.get(idx_m, False))
        mov["_pje_pertinente"] = pertinente
        quantidade_pertinente += int(pertinente)
        anotar(
            f"Triagem de atualização para ID={id_mov or '(sem ID)'}: "
            f"{'pertinente' if pertinente else 'sem palavra-chave pertinente'}; "
            f"texto usado={(texto_triagem or '')[:220]!r}."
        )
    anotar(
        f"Resultado previsto da triagem do PJe: {quantidade_pertinente} movimentação(ões) pertinente(s) "
        f"entre {len(movimentacoes_novas)} nova(s)."
    )
    id_topo_tribunal = str(movimentacoes[0].get("id") or "").strip() if movimentacoes else ""
    id_salvo_word = str(ultimo_id_word or "").strip()
    ids_ultima_mov_identicos = bool(
        id_topo_tribunal and id_salvo_word and id_topo_tribunal == id_salvo_word
    )
    if quantidade_pertinente == 0 and not ids_ultima_mov_identicos:
        anotar("Nenhuma movimentação nova pertinente; será registrado print da timeline para revisão.")
        if movimentacoes:
            caminho_print_rev = _svc().capturar_print_revisao(
                aba_detalhes, "pje", uf, grau, numero_processo, cliente
            )
            if caminho_print_rev:
                movimentacoes[0]["_caminho_print_revisao"] = caminho_print_rev
    elif quantidade_pertinente == 0 and ids_ultima_mov_identicos:
        anotar(
            f"Último ID da timeline ({id_topo_tribunal}) é idêntico ao salvo no Word; "
            "revisão manual não necessária."
        )

    retorno = concluir(
        movimentacoes,
        False,
        f"Timeline extraída com {len(movimentacoes)} movimentação(ões); "
        f"{quantidade_pertinente} pertinente(s) segundo a triagem.",
        pagina=aba_detalhes if (quantidade_pertinente == 0 and not ids_ultima_mov_identicos) else None,
        capturar_print=(quantidade_pertinente == 0 and not ids_ultima_mov_identicos),
    )

    if aba_detalhes != page and not aba_detalhes.is_closed():
        try:
            aba_detalhes.close()
            anotar("Aba auxiliar de detalhes fechada após extração.")
        except Exception:
            anotar("Não foi possível fechar a aba auxiliar de detalhes.")
        page.bring_to_front()

    return retorno
