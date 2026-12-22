# ==============================================================================
# core/solver_captcha_tencent.py
#
# Solver AUTÔNOMO do Captcha da Tencent (TCaptcha — puzzle de arrastar peça)
# usado pelo PJe do TJBA (pje.tjba.jus.br) e por outros tribunais que usam a
# mesma infraestrutura (turing / qcloud / gtimg).
#
# Extraído e isolado de core/sessao_pje_principal.py (classe SessaoPJe,
# métodos _resolver_tencent_captcha + route_tencent), para poder ser usado de
# forma independente da sessão de login/consulta.
#
# ── Como funciona (mesma lógica do original, "GOLDEN SOLUTION 7.0") ──────────
#
#   1. INTERCEPTAÇÃO DE REDE (Playwright route)
#      O captcha carrega 2 imagens pela rede:
#        - img_index=1 → cenário COM o buraco (background)
#        - img_index=0 → peça do puzzle com canal alfa (block/widget)
#      Capturamos os bytes crus ANTES de o navegador renderizar.
#
#   2. VISÃO COMPUTACIONAL (OpenCV — SEM OCR, SEM texto)
#      - Recorta a máscara alfa da peça ignorando as faixas falsas que a
#        Tencent injeta para quebrar bounding-box simples
#      - Mapa 1 (Dark): matchTemplate do retângulo preto mascarado (TM_SQDIFF)
#      - Mapa 2 (Edge): Canny do cenário vs silhueta Canny da peça
#      - Fusão: score = edge + (1 - dark_norm) → minMaxLoc → centro do buraco
#
#   3. ARRASTE HUMANIZADO BASEADO NO DOM
#      - JS lê posições reais (getBoundingClientRect) da imagem e da peça
#      - Distância CSS = alvo(centro do buraco) − posição atual da peça
#      - Mouse em 3 fases: arrancada → overshoot → micro-correção
#
# ── Dependências (NÃO precisa de OCR / Tesseract!) ──────────────────────────
#      playwright      (já usada pelo projeto)
#      opencv-python   (import cv2)
#      numpy
#
# ── Uso ──────────────────────────────────────────────────────────────────────
#      from core.solver_captcha_tencent import SolverCaptchaTencent
#
#      solver = SolverCaptchaTencent(log_fn=print)
#      solver.instalar(page)              # ANTES de disparar a ação que gera o captcha
#      page.locator('input[value="Pesquisar"]').click()
#      solver.monitorar_e_resolver(page, timeout_s=20)   # detecta e resolve 1x
#      solver.desinstalar(page)           # limpa o grampo de rede
#
#      Teste offline (sem site, valida cv2/numpy com imagem sintética):
#      python core/solver_captcha_tencent.py
# ==============================================================================

import re
import time
import random
import threading
import urllib.parse

# ------------------------------------------------------------------------------
# Constantes
# ------------------------------------------------------------------------------

# Seletores do iframe do captcha Tencent (TCaptcha) — em ordem de preferência.
SELETORES_IFRAME = [
    'iframe[src*="tcaptcha"]',
    'iframe[src*="turing"]',
    'iframe[src*="qcloud"]',
    'iframe#tcaptcha_iframe_dy',
]

# Seletor rápido (sem espera) usado no loop de monitoramento.
SELETOR_RAPIDO = 'iframe[src*="tcaptcha"], iframe[src*="turing"], iframe[src*="qcloud"]'

# Padrão de URL das imagens do puzzle servidas pela infra da Tencent.
PADRAO_URL_CAPTCHA = re.compile(r"(turing|qcloud|gtimg)")

# Lock global de mouse: evita que duas threads resolvam captcha ao mesmo tempo.
_mouse_lock = threading.Lock()


class SolverCaptchaTencent:
    """
    Captura + resolve o Captcha da Tencent (drag-puzzle) numa página Playwright.

    O estado (bytes das imagens interceptadas) vive nesta instância — não na
    página — então pode ser reaproveitado entre páginas da mesma execução.
    """

    def __init__(self, log_fn=None, salvar_debug: bool = False):
        """
        Args:
            log_fn:   função de log (recebe str). Default: print com prefixo.
            salvar_debug: se True, salva debug_bg.png / debug_block.png /
                          debug_piece_silhouette.png / debug_bg_edges.png no
                          diretório atual, para inspeção visual do CV.
        """
        self._log = log_fn or (lambda msg: print(f"[CAPTCHA-TENCENT] {msg}"))
        self._salvar_debug = salvar_debug
        self._captcha_images = {}   # { image_id: {"0": block_bytes, "1": bg_bytes} }
        self.bg_bytes = None        # img_index=1 → cenário com o buraco
        self.block_bytes = None     # img_index=0 → peça (widget) com canal alfa
        self._route_handler = None

    # ==========================================================================
    # 1. INTERCEPTAÇÃO DE REDE
    # ==========================================================================

    def reset(self):
        """Zera o estado das imagens capturadas (novo desafio = novas imagens)."""
        self._captcha_images = {}
        self.bg_bytes = None
        self.block_bytes = None

    def instalar(self, page):
        """
        Instala o grampo de rede (Playwright route) na página.

        Chame ANTES de disparar a ação que faz o captcha aparecer
        (ex.: clicar em "Pesquisar"), porque as imagens do puzzle são
        baixadas no momento em que o captcha abre.
        """
        self.reset()
        self._route_handler = self._route_tencent
        page.route(PADRAO_URL_CAPTCHA, self._route_handler)
        self._log("⏳ Interceptador de rede instalado (turing|qcloud|gtimg).")

    def desinstalar(self, page):
        """Remove o grampo de rede para não poluir a memória/navegação."""
        try:
            if self._route_handler:
                page.unroute(PADRAO_URL_CAPTCHA, self._route_handler)
        except Exception:
            pass
        self._route_handler = None

    def _route_tencent(self, route):
        """Handler de rota: captura os bytes das 2 imagens do puzzle."""
        try:
            url = route.request.url
            response = route.fetch()

            if "img_index=" in url and "image=" in url:
                parsed_url = urllib.parse.urlparse(url)
                params = urllib.parse.parse_qs(parsed_url.query)

                img_id = params.get("image", [""])[0]
                img_idx = params.get("img_index", [""])[0]

                if img_id and img_idx in ("0", "1"):
                    if img_id not in self._captcha_images:
                        self._captcha_images[img_id] = {}

                    self._captcha_images[img_id][img_idx] = response.body()
                    self._log(f"   ✅ Capturado img_index={img_idx} do puzzle {img_id[:6]}...")

                    # Par completo para esse puzzle → guarda como oficiais!
                    if "0" in self._captcha_images[img_id] and "1" in self._captcha_images[img_id]:
                        self.bg_bytes = self._captcha_images[img_id]["1"]   # cenário com o buraco
                        self.block_bytes = self._captcha_images[img_id]["0"]  # widget/peça
                        self._log(f"   ✅ Par de imagens completo! ({img_id[:6]})")

            route.fulfill(response=response)
        except Exception as e:
            if "Route is already handled" not in str(e):
                self._log(f"   [-] Erro no route interceptor: {e}")
            try:
                route.continue_()
            except Exception:
                pass

    # ==========================================================================
    # 2. DETECÇÃO DO CAPTCHA
    # ==========================================================================

    def _iframe_ativo(self, page):
        """Retorna (elemento, seletor) do iframe do captcha realmente visível/ativo.

        O widget da Tencent NÃO remove o iframe da página depois de resolvido:
        ele apenas o move para fora da tela (x/y = -9999) e/ou zera a opacidade
        do contêiner `.tcaptcha-transform`. `query_selector` continua achando o
        elemento, então é preciso checar a visibilidade real (caixa + cadeia de
        opacidade/display) para não tratar um captcha já resolvido como ativo.
        """
        try:
            for sel in SELETORES_IFRAME:
                for el in page.query_selector_all(sel):
                    try:
                        ativo = el.evaluate(
                            """(el) => {
                                const r = el.getBoundingClientRect();
                                if (!r || r.width < 5 || r.height < 5) return false;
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
                        if ativo:
                            return el, sel
                    except Exception:
                        continue
        except Exception:
            pass
        return None, None

    def iframe_presente(self, page) -> bool:
        """Checagem rápida (sem espera) se o iframe do captcha está ativo na tela."""
        el, _ = self._iframe_ativo(page)
        return el is not None

    def detectar(self, page, timeout_ms: int = 3000):
        """Espera ativa pelo iframe do captcha. Retorna ElementHandle ou None."""
        for sel in SELETORES_IFRAME:
            try:
                el = page.wait_for_selector(sel, timeout=timeout_ms)
                if el:
                    self._log(f"   ✅ Iframe do Captcha encontrado: {sel}")
                    return el
            except Exception:
                pass
        return None

    # ==========================================================================
    # 3. SOLVER PRINCIPAL
    # ==========================================================================

    def resolver(self, page) -> bool:
        """
        Tenta resolver o Captcha da Tencent: Network Interception + Blind Drag.

        Returns:
            True  → arraste executado (captcha estava presente).
            False → não havia captcha, ou faltou imagem interceptada.
        """
        with _mouse_lock:
            try:
                self._log("⏳ Procurando Captcha da Tencent (Debugging)...")

                iframe_element = None
                sel_encontrado = None
                inicio_busca_iframe = time.time()
                while time.time() - inicio_busca_iframe < 6:
                    iframe_element, sel_encontrado = self._iframe_ativo(page)
                    if iframe_element:
                        self._log(f"   ✅ Iframe do Captcha encontrado: {sel_encontrado}")
                        # Janela em foco para o mouse físico funcionar
                        self._trazer_janela_para_frente(page)
                        break
                    page.wait_for_timeout(250)

                if not iframe_element:
                    self._log("✅ Nenhum Captcha Tencent detectado na tela (Acesso livre).")
                    return False

                self._log("⚠️ Tencent Captcha detectado! Iniciando solver (Network Interception)...")

                # Espera o interceptador capturar as 2 imagens (até 10s)
                inicio_espera = time.time()
                while time.time() - inicio_espera < 10:
                    if self.bg_bytes and self.block_bytes:
                        break
                    page.wait_for_timeout(500)

                if not self.bg_bytes or not self.block_bytes:
                    self._log("[-] Falha ao interceptar os bytes da imagem na rede. Cancelando IA.")
                    return False

                self._log("✅ Imagens extraídas da rede com sucesso! Desenhando OpenCV...")

                bg_img, block_img = self._decodificar_imagens()
                if bg_img is None or block_img is None:
                    self._log("[-] Falha ao decodificar imagens OpenCV. Cancelando IA.")
                    return False

                hole_x = self._detectar_buraco(bg_img, block_img)
                real_width = bg_img.shape[1]
                hole_pct = hole_x / real_width  # CENTRO do buraco como % da imagem

                self._log(f"🎯 Buraco do Captcha detectado! Centro={hole_x}px de {real_width}px ({hole_pct*100:.1f}%)")

                self._arrastrar_dom(page, iframe_element, hole_pct)

                self._log("✅ Arraste concluído. Aguardando liberação do TJBA...")
                page.wait_for_timeout(4000)
                return True

            except Exception as e:
                self._log(f"⚠️ Erro no solver automático do Tencent: {e}")
                return False

    def monitorar_e_resolver(self, page, timeout_s: int = 20, intervalo_ms: int = 1000) -> bool:
        """
        Reproduz o loop "TJBA" do sessao_pje_principal.py: aguarda o iframe do
        captcha aparecer por até `timeout_s` segundos e resolve UMA vez assim
        que for detectado. Retorna True se chegou a executar o solver.
        """
        inicio = time.time()
        while time.time() - inicio < timeout_s:
            try:
                if self.iframe_presente(page):
                    self._log("🛡️ Captcha Tencent detectado! Resolvendo (arrastar peça)...")
                    self.resolver(page)
                    return True
            except Exception:
                pass
            try:
                page.wait_for_timeout(intervalo_ms)
            except Exception:
                time.sleep(intervalo_ms / 1000)
        return False

    # ==========================================================================
    # 4. APOIO — janela, decodificação
    # ==========================================================================

    def _trazer_janela_para_frente(self, page):
        """Restaura/traz a janela do Chrome para frente (CDP), para o mouse
        físico do arraste funcionar mesmo com a janela minimizada."""
        try:
            _cdp = page.context.new_cdp_session(page)
            _wid = _cdp.send("Browser.getWindowForTarget").get("windowId")
            if _wid:
                _cdp.send("Browser.setWindowBounds", {
                    "windowId": _wid,
                    "bounds": {"windowState": "normal"},
                })
            _cdp.detach()
            page.bring_to_front()
            self._log("   🗔 Janela restaurada/trazida para frente para resolver o Captcha.")
        except Exception:
            pass

    def _decodificar_imagens(self):
        """Bytes → matrizes OpenCV. bg em BGR; block preserva o canal alfa."""
        import numpy as np
        import cv2

        bg_img = cv2.imdecode(np.frombuffer(self.bg_bytes, np.uint8), cv2.IMREAD_COLOR)
        # Lê o bloco preservando o canal Alpha (transparência)
        block_img = cv2.imdecode(np.frombuffer(self.block_bytes, np.uint8), cv2.IMREAD_UNCHANGED)

        if self._salvar_debug:
            cv2.imwrite("debug_bg.png", bg_img)
            cv2.imwrite("debug_block.png", block_img)

        return bg_img, block_img

    # ==========================================================================
    # 5. VISÃO COMPUTACIONAL — GOLDEN SOLUTION 7.0 (Hybrid Dark + Edge)
    # ==========================================================================

    def _detectar_buraco(self, bg_img, block_img) -> int:
        """
        Acha o centro X do buraco no cenário.

        Híbrido que resolve tanto imagens escuras com letras (Route 66)
        quanto imagens claras com texturas complexas (casinhas coloridas):
        funde dois mapas de probabilidade em um só.

        Returns:
            hole_x em pixels (centro do buraco). Em caso de erro no OpenCV,
            retorna 60% da largura (fallback empírico do código original).
        """
        import numpy as np
        import cv2

        try:
            # 1. Preparar a máscara e silhueta da peça.
            # (A Tencent adiciona faixas falsas no alfa para quebrar bounding
            #  box simples — por isso filtramos contornos quadrados ~80x80.)
            alpha = block_img[:, :, 3]
            _, thresh = cv2.threshold(alpha, 127, 255, cv2.THRESH_BINARY)
            contours, _ = cv2.findContours(thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

            x, y, w, h = 0, 0, 0, 0
            for c in contours:
                cx, cy, cw, ch = cv2.boundingRect(c)
                # A peça legítima tem formato quadrado (~80x80)
                if 50 < cw < 150 and 50 < ch < 150 and 0.6 < (cw / ch) < 1.5:
                    x, y, w, h = cx, cy, cw, ch
                    break

            if w == 0:
                x, y, w, h = cv2.boundingRect(alpha)  # Fallback original

            piece_mask = alpha[y:y + h, x:x + w]
            piece_silhouette = cv2.Canny(piece_mask, 50, 150)

            # 2. Mapa 1: Dark Silhouette (procura a sombra exata do buraco)
            black_hole = np.zeros((h, w, 3), dtype=np.uint8)
            res_dark = cv2.matchTemplate(bg_img, black_hole, cv2.TM_SQDIFF, mask=piece_mask)
            # Normaliza para [0, 1] e inverte (1.0 = mais escuro)
            res_dark_norm = cv2.normalize(res_dark, res_dark.copy(), 0, 1, cv2.NORM_MINMAX, dtype=cv2.CV_32F)
            res_dark_inv = 1.0 - res_dark_norm

            # 3. Mapa 2: Edge Silhouette (procura a borda branca brilhante)
            bg_gray = cv2.cvtColor(bg_img, cv2.COLOR_BGR2GRAY)
            bg_blur = cv2.GaussianBlur(bg_gray, (3, 3), 0)
            bg_edges = cv2.Canny(bg_blur, 50, 150)
            res_edge = cv2.matchTemplate(bg_edges, piece_silhouette, cv2.TM_CCOEFF_NORMED)
            # res_edge já varia de [-1, 1] (maior = melhor encaixe de borda)

            # 4. Fusão matemática (híbrida):
            #    a região perfeita é MUITO ESCURA e tem a BORDA PERFEITA.
            res_combined = res_edge + res_dark_inv
            _, max_val, _, max_loc = cv2.minMaxLoc(res_combined)

            hole_x = max_loc[0] + (w // 2)
            self._log(f"   [DEBUG] Buraco (Hybrid): Centro={hole_x}, W={w}, Score={max_val:.3f}")

            if self._salvar_debug:
                cv2.imwrite("debug_piece_silhouette.png", piece_silhouette)
                cv2.imwrite("debug_bg_edges.png", bg_edges)

            return hole_x

        except Exception as e_cv:
            self._log(f"   [-] Erro no processamento OpenCV: {e_cv}")
            return int(bg_img.shape[1] * 0.6)  # Fallback: 60% da largura

    # ==========================================================================
    # 6. ARRASTE BASEADO NO DOM
    # ==========================================================================

    def _arrastrar_dom(self, page, iframe_element, hole_pct: float):
        """
        Calcula a distância CSS real do arraste perguntando ao DOM e executa
        o arraste humanizado. Fallback: coordenadas estáticas sobre o iframe.
        """
        frame = iframe_element.content_frame()
        slider_element = frame.locator(".tc-slider-normal").first

        slider_box = slider_element.bounding_box()
        iframe_box = iframe_element.bounding_box()

        if slider_box and iframe_box:
            # Pergunta ao JS: posição atual da peça e largura da imagem?
            # (getBoundingClientRect dentro do frame; usamos apenas a
            #  DIFERENÇA entre posições, que é imune ao offset do iframe.)
            dom_info = frame.evaluate('''() => {
                // Achar a imagem do cenário
                const img = document.querySelector(".tc-imgarea img")
                          || document.querySelector("img[src*='cap_union']")
                          || document.querySelector(".tc-bg img");

                // Achar a peça do puzzle
                const piece = document.querySelector(".tc-jpp-img")
                           || document.querySelector("img[id*='slideBlock']")
                           || document.querySelector(".tc-fg img");

                const imgRect = img ? img.getBoundingClientRect() : null;
                const pieceRect = piece ? piece.getBoundingClientRect() : null;

                return {
                    imgWidth: imgRect ? imgRect.width : 0,
                    imgLeft: imgRect ? imgRect.left : 0,
                    pieceLeft: pieceRect ? pieceRect.left : -1,
                    pieceWidth: pieceRect ? pieceRect.width : 0,
                    pieceCenterX: pieceRect ? (pieceRect.left + pieceRect.width / 2) : -1
                };
            }''')

            self._log(f"   [DOM] Imagem: width={dom_info['imgWidth']}, left={dom_info['imgLeft']}. "
                      f"Peça: left={dom_info['pieceLeft']}, center={dom_info['pieceCenterX']}")

            img_css_width = dom_info['imgWidth'] if dom_info['imgWidth'] > 0 else 280

            # Posição CSS alvo para o CENTRO da peça
            target_piece_center = dom_info['imgLeft'] + (hole_pct * img_css_width)

            if dom_info['pieceCenterX'] > 0:
                # Posição real da peça no DOM!
                distance_css = target_piece_center - dom_info['pieceCenterX']
                self._log(f"   [CALC] Alvo={target_piece_center:.1f}, "
                          f"Peça atual={dom_info['pieceCenterX']:.1f}, Arraste={distance_css:.1f}px")
            else:
                # Fallback: usa a porcentagem diretamente
                distance_css = hole_pct * img_css_width
                self._log(f"   [CALC] Peça não encontrada no DOM. Arraste estimado={distance_css:.1f}px")

            start_x = slider_box['x'] + (slider_box['width'] / 2)
            start_y = slider_box['y'] + (slider_box['height'] / 2)

            self._log(f"🤖 Arrastando mouse de forma HUMANIZADA de X={start_x:.1f} por {distance_css:.1f}px")

            self._arrastar_mouse_humanizado(page, start_x, start_y, distance_css)

        else:
            self._log("   [-] Botão azul não encontrado via DOM, usando coordenadas estáticas.")
            if not iframe_box:
                return
            start_x = iframe_box['x'] + 50
            start_y = iframe_box['y'] + 220

            # Fallback antigo de mouse
            page.mouse.move(start_x, start_y)
            page.wait_for_timeout(300)
            page.mouse.down()
            page.wait_for_timeout(200)
            page.mouse.move(start_x + int(hole_pct * 340) + 10, start_y)
            page.wait_for_timeout(200)
            page.mouse.up()

    def _arrastar_mouse_humanizado(self, page, start_x: float, start_y: float, distance_css: float):
        """
        Arraste em 3 fases, mimetizando um humano (para passar nas checagens
        comportamentais da Tencent — velocidade, aceleração e jitter):

          FASE 1: arrancada rápida até ~80% do caminho (com jitter no eixo Y)
          FASE 2: desaceleração e "overshoot" (passa um pouquinho do alvo)
          FASE 3: micro-correção lenta voltando ao ponto de soltura
        """
        # Início do clique
        page.mouse.move(start_x, start_y)
        page.wait_for_timeout(random.randint(250, 450))
        page.mouse.down()
        page.wait_for_timeout(random.randint(150, 250))

        # FASE 1: arrancada rápida até ~80% do caminho, com leve variação no eixo Y
        p1_x = start_x + (distance_css * random.uniform(0.75, 0.85))
        p1_y = start_y + random.randint(-3, 3)
        page.mouse.move(p1_x, p1_y, steps=random.randint(12, 18))
        page.wait_for_timeout(random.randint(20, 50))

        # FASE 2: desaceleração e "overshoot" (passa um pouquinho do alvo)
        overshoot = random.randint(3, 8)
        p2_x = start_x + distance_css + overshoot
        p2_y = start_y + random.randint(-2, 2)
        page.mouse.move(p2_x, p2_y, steps=random.randint(10, 15))
        page.wait_for_timeout(random.randint(150, 300))

        # FASE 3: micro-correção lenta voltando ao ponto de soltura.
        # ⚠ O offset -55 é calibração EMPÍRICA herdada do código original
        #   (sessao_pje_principal.py): a peça visível fica deslocada dentro do
        #   próprio <img>, então o ponto de soltura do mouse compensa esse
        #   deslocamento. NÃO alterar sem testar contra o captcha real.
        p3_x = start_x + distance_css
        p3_y = start_y + random.randint(-1, 1)
        page.mouse.move(p3_x - 55, p3_y, steps=random.randint(8, 12))

        # Solta a peça
        page.wait_for_timeout(random.randint(350, 600))
        page.mouse.up()

        # Aguarda o JS terminar a animação assíncrona
        page.wait_for_timeout(1500)


# ==============================================================================
# Teste sintético offline — valida cv2/numpy SEM precisar do captcha real:
#   python core/solver_captcha_tencent.py
# ==============================================================================

def _teste_sintetico():
    import numpy as np
    import cv2

    # Cenário 320x160: gradiente suave + buraco escuro 80x80 em x=160..240
    bg = np.tile(np.linspace(150, 200, 320, dtype=np.uint8)[None, :], (160, 1))
    bg = cv2.cvtColor(bg, cv2.COLOR_GRAY2BGR)
    bg[40:120, 160:240] = 20  # buraco escuro (centro em x=200)

    # Peça: canvas 120x120 com faixa falsa + peça legítima 80x80 no meio
    block = np.zeros((120, 120, 4), dtype=np.uint8)
    block[:, :10, 3] = 255          # faixa falsa da Tencent (deve ser ignorada)
    block[20:100, 20:100, 3] = 255  # peça legítima
    block[20:100, 20:100, :3] = 25  # peça escura

    solver = SolverCaptchaTencent(log_fn=lambda m: None, salvar_debug=False)
    hole_x = solver._detectar_buraco(bg, block)
    esperado = 200  # centro do buraco

    print(f"Buraco detectado: {hole_x}px (esperado ~{esperado}px)")
    assert abs(hole_x - esperado) <= 12, f"TESTE FALHOU: {hole_x} != ~{esperado}"
    print("✅ Teste sintético OK — OpenCV + numpy operando (SEM OCR).")


if __name__ == "__main__":
    # Console do Windows usa cp1252 por padrão — força UTF-8 para os logs com emoji.
    try:
        import sys
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    _teste_sintetico()
