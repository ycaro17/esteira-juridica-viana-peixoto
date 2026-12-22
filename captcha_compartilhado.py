# -*- coding: utf-8 -*-
"""Utilidades compartilhadas de deteccao e espera de CAPTCHA / verificacao humana.

Centraliza seletores, tokens e textos de desafio utilizados pelos modulos de
consulta (PJe, Eproc, Projudi, etc.) e pelo gravador de receitas, evitando
duplicacao de listas criticas de deteccao.
"""

import re
import time
import unicodedata

SELETORES_CAPTCHA_PADRAO = (
    ".cf-turnstile, iframe[src*='turnstile'], "
    ".g-recaptcha, iframe[src*='recaptcha'], "
    "textarea[name='g-recaptcha-response'], "
    "input[name='cf-turnstile-response'], "
    ".h-captcha, iframe[src*='hcaptcha'], "
    "textarea[name='h-captcha-response'], "
    "iframe[title*='captcha' i], "
    "iframe[src*='captcha' i], "
    "iframe[src*='turing' i], iframe[src*='qcloud' i], "
    "input[type='text'][id*='captcha' i], input[name*='captcha' i], "
    "iframe[src*='geetest' i], iframe[src*='slider' i], "
    "[class*='captcha-slider' i], [id*='captcha-slider' i], "
    "[class*='slidercaptcha' i], [id*='slidercaptcha' i], "
    "#cf-challenge-running, #challenge-running, #challenge-stage"
)

TOKENS_CAPTCHA_PADRAO = (
    "g-recaptcha-response",
    "cf-turnstile-response",
    "h-captcha-response",
)

TEXTOS_DESAFIO_PADRAO = (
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
    "verificacao de seguranca",
    "verificacao de segurança",
    "verificar que você é humano",
    "verificar que voce e humano",
    "confirme que você não é um robô",
    "confirme que voce nao e um robo",
    "não sou um robô",
    "nao sou um robo",
    "checking your browser before accessing",
    "just a moment...",
    "ddos-guard",
    "attention required! | cloudflare",
)


ESTADO_OK = "OK"
ESTADO_RESOLVIDO = "RESOLVIDO"
ESTADO_RETOMADO_MANUAL = "RETOMADO_MANUAL"
ESTADO_TIMEOUT = "TIMEOUT"
ESTADO_PARADO = "PARADO"
ESTADO_PULADO = "PULADO"
ESTADO_FECHADO = "FECHADO"
ESTADO_JA_PESQUISADO = "JA_PESQUISADO"


def _elemento_realmente_visivel(el) -> bool:
    """True para elemento com caixa não vazia, dentro da tela e sem ancestral oculto.

    Diferente de `is_visible()` do Playwright, considera também opacidade 0
    (usada pelo widget TCaptcha da Tencent para "esconder" o iframe já resolvido
    sem removê-lo do DOM) e posições jogadas para fora da tela (x/y = -9999).
    """
    try:
        return bool(
            el.evaluate(
                """(el) => {
                    const r = el.getBoundingClientRect();
                    if (!r || r.width < 2 || r.height < 2) return false;
                    if (r.right <= 0 || r.bottom <= 0) return false;
                    if (r.left < -2000 || r.top < -2000) return false;
                    let no = el;
                    while (no && no.nodeType === 1) {
                        const cs = getComputedStyle(no);
                        if (!cs) break;
                        if (cs.display === 'none' || cs.visibility === 'hidden') return false;
                        if (parseFloat(cs.opacity || '1') <= 0.01) return false;
                        no = no.parentElement;
                    }
                    return true;
                }"""
            )
        )
    except Exception:
        return False


def possui_token_resolvido(fr, tokens=TOKENS_CAPTCHA_PADRAO) -> bool:
    """Verifica se algum token de captcha do provider ja possui valor preenchido."""
    try:
        return bool(
            fr.evaluate(
                """(nomesTokens) => {
                    for (const nome of nomesTokens) {
                        const els = Array.from(document.getElementsByName(nome));
                        const porId = document.getElementById(nome);
                        if (porId && !els.includes(porId)) els.push(porId);
                        for (const el of els) {
                            const val = (el.value || '').trim();
                            if (val.length > 10) return true;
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
                list(tokens or TOKENS_CAPTCHA_PADRAO),
            )
        )
    except Exception:
        return False


def normalizar_texto_desafio(texto: str) -> str:
    """Normaliza texto para comparacao robusta de desafios (case/acento/pontuacao)."""
    texto = unicodedata.normalize("NFKD", str(texto or "").lower())
    texto = "".join(char for char in texto if not unicodedata.combining(char))
    texto = re.sub(r"[^a-z0-9]+", " ", texto)
    return " ".join(texto.split())


def ha_captcha(
    page,
    tokens=None,
    textos=None,
    seletores=None,
) -> bool:
    """Detecta captcha / desafio de verificacao humana em qualquer frame da pagina."""
    if page is None:
        return False
    try:
        if page.is_closed():
            return False
    except Exception:
        return False

    tokens_atuais = tokens if tokens is not None else TOKENS_CAPTCHA_PADRAO
    textos_atuais = textos if textos is not None else TEXTOS_DESAFIO_PADRAO
    seletores_atuais = seletores if seletores is not None else SELETORES_CAPTCHA_PADRAO

    frames = [page] + list(page.frames)
    for fr in frames:
        try:
            if fr is not page:
                # Frame de um iframe já "escondido" (opacidade 0 / fora da tela)
                # não deve contar como CAPTCHA ativo.
                try:
                    frame_el = fr.frame_element()
                    if frame_el is not None and not _elemento_realmente_visivel(frame_el):
                        continue
                except Exception:
                    pass
            url_fr = (getattr(fr, "url", "") or "").lower()
            if any(k in url_fr for k in ("viewer.html", ".pdf", "binario", "download", "blob:")):
                continue
            if possui_token_resolvido(fr, tokens_atuais):
                continue
            locs = fr.locator(seletores_atuais)
            for idx in range(locs.count()):
                loc = locs.nth(idx)
                try:
                    if _elemento_realmente_visivel(loc):
                        return True
                except Exception:
                    continue
            try:
                txt_body = normalizar_texto_desafio(fr.locator("body").inner_text(timeout=2000) or "")
                textos_norm = [normalizar_texto_desafio(marcador) for marcador in textos_atuais if normalizar_texto_desafio(marcador)]
                if any(marcador in txt_body for marcador in textos_norm):
                    return True
            except Exception:
                continue
        except Exception:
            continue
    return False


def le_texto_tela(page, timeout: float = 5.0) -> str:
    """Lê o texto visivel da tela (body) para deteccao de mensagens/erros."""
    if page is None:
        return ""
    frames = [page] + list(page.frames)
    textos = []
    for fr in frames:
        try:
            if fr.is_closed():
                continue
            txt = fr.locator("body").inner_text(timeout=timeout) or ""
            if txt:
                textos.append(str(txt))
        except Exception:
            try:
                txt = fr.locator("body").text_content(timeout=timeout) or ""
                if txt:
                    textos.append(str(txt))
            except Exception:
                continue
    return "\n".join(textos)


def detectar_erro_ou_falha(page) -> bool:
    """Detecta mensagens reais de erro/falha visiveis na tela (sem falso positivo em menus/combos)."""
    if page is None:
        return False
    seletores_alerta = (
        ".alert-danger, .alert-error, .rich-messages-label, "
        ".rf-msgs-err, .ui-messages-error, [role='alert']"
    )
    padrao_alerta = re.compile(
        r"\b(erro|falha|indisponivel|negad[oa]|excedid[oa]|invalido|expirad[oa]|captcha|quebra-cabeca)\b"
    )
    padrao_corpo = re.compile(
        r"(?:ocorreu um erro|erro inesperado|erro interno|erro ao\s+|"
        r"falha na\s+|falha ao\s+|falha de\s+|servico indisponivel|"
        r"502 bad gateway|503 service|504 gateway|tcaptcha|quebra-cabeca|deslize a peca)"
    )
    frames = [page] + list(page.frames)
    for fr in frames:
        try:
            if fr.is_closed():
                continue
            alertas = fr.locator(seletores_alerta)
            qtd = min(alertas.count(), 10)
            for idx in range(qtd):
                el = alertas.nth(idx)
                if el.is_visible():
                    txt_al = normalizar_texto_desafio(el.inner_text(timeout=1500) or "")
                    if txt_al and padrao_alerta.search(txt_al):
                        return True
            txt_sem_select = fr.evaluate(
                """() => {
                    if (!document.body) return '';
                    const clone = document.body.cloneNode(true);
                    clone.querySelectorAll('select, option, script, style').forEach(el => el.remove());
                    return clone.innerText || '';
                }"""
            ) or ""
            norm = normalizar_texto_desafio(txt_sem_select)
            if norm and padrao_corpo.search(norm):
                return True
        except Exception:
            continue
    return False


def aguardar_resolucao(
    page,
    motivo: str = "CAPTCHA / verificacao humana detectada no tribunal.",
    retomar_event=None,
    stop_event=None,
    timeout_seg: float = 180.0,
    textos=None,
    tokens=None,
) -> str:
    """Aguarda resolucao manual do captcha/desafio. Retorna estado da execucao."""
    if not ha_captcha(page, tokens=tokens, textos=textos):
        return ESTADO_RESOLVIDO

    print(f"  [CAPTCHA] {motivo} Aguardando ate {int(timeout_seg)}s para resolucao manual...")
    try:
        if page is not None and not page.is_closed():
            page.bring_to_front()
    except Exception:
        pass

    inicio = time.time()
    fim = inicio + float(timeout_seg)
    while time.time() < fim:
        if stop_event is not None and stop_event.is_set():
            return ESTADO_PARADO
        if retomar_event is not None and retomar_event.is_set():
            retomar_event.clear()
            return ESTADO_RETOMADO_MANUAL
        if not ha_captcha(page, tokens=tokens, textos=textos):
            print("  [CAPTCHA] Desafio resolvido / removido da tela. Retomando execucao.")
            return ESTADO_RESOLVIDO
        try:
            if page is not None and not page.is_closed():
                page.bring_to_front()
        except Exception:
            pass
        time.sleep(0.6)

    print(f"  [CAPTCHA] Tempo limite de {int(timeout_seg)}s esgotado sem resolucao.")
    return ESTADO_TIMEOUT
