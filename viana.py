# -*- coding: utf-8 -*-
"""
viana.py
Interface Gráfica (GUI) da Esteira Jurídica Automatizada (RJ / FL / AGRO).
Integra:
- automacao.py (execução RJ/FL, filtro/agrupamento por sistema, checkpoint, relatórios)
- agro.py (execução AGRO: Cluster Excel, Parceiro Santander/PCJ, PJe, CTRs, Checkpoint e Word)
- gravador_receitas.py (aprendizado visual/manual de XPaths e encerramento sem movimentações)
"""

import json
import os
import shutil
import stat
import subprocess
import tempfile
import threading
import urllib.request
import tkinter as tk
import traceback
from datetime import datetime
from tkinter import filedialog, messagebox, scrolledtext, ttk

import customtkinter as ctk
from PIL import Image

import automacao as servicos_compartilhados

from agro import (
    executar_esteira_agro,
    listar_vencimentos_cluster,
)
from extrato_gestao import executar_extrato_gestao
from automacao import (
    carregar_pastas_nao_encontradas_hoje,
    executar_esteira_fl,
    executar_esteira_rj,
    extrair_processos_por_tribunal_grau,
    limpar_arquivos_antigos_relatorios_diagnosticos,
    limpar_semana_execucao,
    limpar_todos_relatorios_diagnosticos_checkpoints,
    listar_abas_diario,
    obter_pasta_diagnostico,
    obter_pasta_relatorios_erros,
    obter_pasta_relatorios_nao_encontrados,
    obter_pasta_relatorios_execucao,
    ler_relatorio_erros_mais_recente,
    PASTA_PDFS,
)
from gravador_receitas import (
    carregar_receitas,
    salvar_receitas,
    PASTA_PDFS as PASTA_PDFS_GRAVADOR,
)

ACOES_DISPONIVEIS_RECEITA = [
    "CLICAR",
    "HOVER",
    "PREENCHER_COMPLETO",
    "PREENCHER_PJE_6",
    "PREENCHER_ESAJ_2",
    "CAPTURAR_ID",
    "CAPTURAR_FLS",
    "CLICAR_EXPANDIR",
    "ABRIR_PDF_NOVA_ABA",
    "EPROC_CAPTURAR_E_ABRIR_PDF",
    "PAUSA_2FA",
    "SEM_MAIS_MOVIMENTACAO",
]


VERSAO_ESTEIRA = "V3-1112"


class AppEsteiraJuridica:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Viana Peixoto — Esteira Jurídica Automatizada")
        self.root.geometry("1220x830")
        self.root.minsize(1040, 720)

        # Controle de threads e eventos
        self.worker_thread = None
        self.validacao_cobertura_thread = None
        self.extrato_thread = None
        self.execucao_ativa = False
        self.validacao_cobertura_ativa = False
        self.extrato_ativo = False
        self._checkpoint_cobertura_ok = True
        self._cobertura_modulo_exibido = None
        self._cobertura_checkpoint = {}
        self.stop_event = threading.Event()
        self.pause_event = threading.Event()
        self.retomar_event = threading.Event()
        self.finalizar_gravacao_event = threading.Event()

        # Variáveis de configuração (RJ / FL)
        self.var_modulo = tk.StringVar(value="RJ")
        self.var_aba_diario = tk.StringVar(value="(Automática - Dia/Quinzena Atual)")
        self.var_rodar_todos_dias = tk.BooleanVar(value=False)

        self.vars_filtro_sistemas = {s: tk.BooleanVar(value=True) for s in ("PJE", "PROJUDI", "EPROC", "ESAJ")}
        self.var_filtro_sistema = tk.StringVar(value="TODOS")  # compatibilidade com preferências antigas
        self.var_filtro_uf = tk.StringVar(value="TODOS")
        self.var_agrupar_sistema = tk.BooleanVar(value=True)

        self.var_modo_inicio = tk.StringVar(value="zero")
        self.var_ambiente_teste = tk.BooleanVar(value=False)
        self.var_um_por_estado = tk.BooleanVar(value=False)
        self.var_apagar_final = tk.BooleanVar(value=False)
        self.var_usar_ia = tk.BooleanVar(value=False)
        self.var_somente_pasta_nova = tk.BooleanVar(value=False)
        self.var_modo_cloudflare = tk.StringVar(value="PAUSAR")

        self.var_forcar_instaveis = tk.BooleanVar(value=False)

        # Variáveis exclusivas do módulo AGRO
        self.var_caminho_cluster = tk.StringVar(value="")
        self.var_caminho_modelo_agro = tk.StringVar(value="")
        self.var_vencimento_agro = tk.StringVar(value="PROXIMO (Próximo vencimento automático)")

        # Variáveis exclusivas do módulo EXTRATO (Gestão 3 em 3 dias)
        self.var_caminho_planilha_extrato = tk.StringVar(value="")
        self.var_fonte_extrato = tk.StringVar(value="AUTO (Word <=36h, senão Portal)")
        self.var_rascunho_outlook_extrato = tk.BooleanVar(value=True)
        self.var_extrato_incluir_rj_fl = tk.BooleanVar(value=True)
        self.var_extrato_incluir_gestao = tk.BooleanVar(value=True)

        self.var_status_geral = tk.StringVar(value="Pronto para iniciar.")
        self.var_status_gravacao = tk.StringVar(value="")
        self.var_kpi_progresso = tk.StringVar(value="0 / 0")
        self.var_kpi_sucessos = tk.StringVar(value="0")
        self.var_kpi_erros_proc = tk.StringVar(value="0")
        self.var_kpi_pertinentes = tk.StringVar(value="0")
        self.var_kpi_ia = tk.StringVar(value="Desativada")
        self.var_kpi_erros = tk.StringVar(value="0")
        self.var_usar_ia.trace_add("write", lambda *_: self._atualizar_kpi_ia())
        self._arquivo_prefs_ui = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config_ui.json")
        self._carregar_preferencias_ui()

        self._configurar_estilos()
        self._construir_interface()
        self._ao_trocar_modulo()
        self.root.protocol("WM_DELETE_WINDOW", self._ao_fechar_janela)
        servicos_compartilhados.configurar_callback_busca_whom(self._cb_solicitar_busca_whom)
        servicos_compartilhados.configurar_callback_portal_lento_whom(self._cb_portal_lento_whom)
        servicos_compartilhados.configurar_callback_contadores(self._atualizar_contadores)
        servicos_compartilhados.configurar_callback_coletar_xpath(self._cb_coletar_xpath_pdf)
        servicos_compartilhados.configurar_callback_pasta_cliente(self._cb_solicitar_pasta_cliente)
        ia_google = getattr(servicos_compartilhados, "ia_google", None)
        if ia_google is not None and hasattr(ia_google, "configurar_callback_erro_ia"):
            ia_google.configurar_callback_erro_ia(self._cb_erro_api_gemini)
        self._carregar_abas_async()

    def _configurar_estilos(self):
        try:
            ctk.set_appearance_mode("light")
        except Exception:
            pass
        bg_card = "#ffffff"
        borda_suave = "#e5e3dc"
        texto_escuro = "#292824"
        texto_medio = "#57554d"

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(
            "Treeview",
            background=bg_card,
            fieldbackground=bg_card,
            foreground=texto_escuro,
            rowheight=28,
            bordercolor=borda_suave,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Treeview.Heading",
            background="#faf9f6",
            foreground=texto_medio,
            font=("Segoe UI", 9, "bold"),
            padding=(8, 6),
        )
        style.map(
            "Treeview",
            background=[("selected", "#ffedd5")],
            foreground=[("selected", "#9a3412")],
        )

    def _atualizar_kpi_ia(self):
        if hasattr(self, "lbl_kpi_ia_val"):
            ativo = bool(self.var_usar_ia.get())
            self.var_kpi_ia.set("Ativa" if ativo else "Desativada")
            self.lbl_kpi_ia_val.configure(text_color="#1d4ed8" if ativo else "#64748b")

    def _selecionar_pagina(self, chave: str):
        for nome, frm in self._paginas.items():
            if nome == chave:
                frm.pack(fill=tk.BOTH, expand=True)
            else:
                frm.pack_forget()
        for nome, btn in self._nav_botoes.items():
            if nome == chave:
                btn.configure(fg_color="#c8511b", text_color="#ffffff", hover_color="#a94012")
            else:
                btn.configure(fg_color="transparent", text_color="#3d3c37", hover_color="#edeae2")

    def _construir_interface(self):
        bg_janela = "#f5f4f0"
        bg_sidebar = "#faf9f6"
        bg_card = "#ffffff"
        borda = "#e5e3dc"
        texto_escuro = "#292824"
        texto_medio = "#57554d"
        terracota = "#c8511b"
        terracota_hover = "#a94012"

        container = ctk.CTkFrame(self.root, fg_color=bg_janela, corner_radius=0)
        container.pack(fill=tk.BOTH, expand=True)

        # =====================================================================
        # SIDEBAR MODERNA (ESQUERDA)
        # =====================================================================
        sidebar = ctk.CTkFrame(container, width=238, fg_color=bg_sidebar, corner_radius=0)
        sidebar.pack(side=tk.LEFT, fill=tk.Y)
        sidebar.pack_propagate(False)

        ctk.CTkFrame(container, width=1, fg_color=borda, corner_radius=0).pack(side=tk.LEFT, fill=tk.Y)

        # Logo oficial Viana Peixoto
        self._logo_img = None
        self._logo_ctk = None
        caminho_logo = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo_viana_peixoto.png")
        box_logo = ctk.CTkFrame(sidebar, fg_color="transparent")
        box_logo.pack(fill=tk.X, padx=18, pady=(20, 14))
        if os.path.exists(caminho_logo):
            try:
                pil_logo = Image.open(caminho_logo)
                self._logo_ctk = ctk.CTkImage(light_image=pil_logo, dark_image=pil_logo, size=(186, 72))
                ctk.CTkLabel(box_logo, image=self._logo_ctk, text="").pack(anchor="w")
                img_bruta = tk.PhotoImage(file=caminho_logo)
                self._logo_img = img_bruta.subsample(9, 9)
                self.root.iconphoto(False, self._logo_img)
            except Exception:
                self._logo_ctk = None
        if self._logo_ctk is None:
            ctk.CTkLabel(
                box_logo,
                text="VIANA PEIXOTO",
                font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold"),
                text_color=texto_escuro,
            ).pack(anchor="w")

        ctk.CTkFrame(sidebar, height=1, fg_color=borda).pack(fill=tk.X, padx=16, pady=(0, 14))

        ctk.CTkLabel(
            sidebar,
            text="ESTEIRA",
            font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"),
            text_color="#8c887e",
        ).pack(anchor="w", padx=20, pady=(0, 6))

        self._nav_botoes = {}
        for chave, rotulo in (
            ("exec", "▶  Execução da Esteira"),
            ("manut", "📄  Relatórios e Words"),
            ("cobertura", "🛡️  Validador de Cobertura"),
        ):
            btn_nav = ctk.CTkButton(
                sidebar,
                text=rotulo,
                anchor="w",
                height=38,
                corner_radius=10,
                font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
                fg_color="transparent",
                text_color="#3d3c37",
                hover_color="#edeae2",
                command=lambda c=chave: self._selecionar_pagina(c),
            )
            btn_nav.pack(fill=tk.X, padx=14, pady=3)
            self._nav_botoes[chave] = btn_nav

        ctk.CTkFrame(sidebar, height=1, fg_color=borda).pack(fill=tk.X, padx=16, pady=14)

        ctk.CTkLabel(
            sidebar,
            text="FERRAMENTAS",
            font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"),
            text_color="#8c887e",
        ).pack(anchor="w", padx=20, pady=(0, 6))

        for rotulo, cmd in (
            ("📁  Pastas Mapeadas", self._abrir_gerenciador_pastas_mapeadas),
            ("⚙️  Receitas (XPaths)", self._abrir_gerenciador_receitas),
        ):
            ctk.CTkButton(
                sidebar,
                text=rotulo,
                anchor="w",
                height=34,
                corner_radius=8,
                font=ctk.CTkFont(family="Segoe UI", size=12),
                fg_color="transparent",
                text_color=texto_medio,
                hover_color="#edeae2",
                command=cmd,
            ).pack(fill=tk.X, padx=14, pady=2)

        # Rodapé da sidebar
        rodape_sb = ctk.CTkFrame(sidebar, fg_color="transparent")
        rodape_sb.pack(side=tk.BOTTOM, fill=tk.X, padx=14, pady=16)
        ctk.CTkButton(
            rodape_sb,
            text="🌐  Abrir Edge (Porta 9222)",
            height=36,
            corner_radius=10,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            fg_color="#ffffff",
            text_color=texto_escuro,
            border_width=1,
            border_color="#d6d3cb",
            hover_color="#edeae2",
            command=self._abrir_edge_depuracao,
        ).pack(fill=tk.X)

        # =====================================================================
        # ÁREA PRINCIPAL DE CONTEÚDO (DIREITA)
        # =====================================================================
        area_conteudo = ctk.CTkFrame(container, fg_color=bg_janela, corner_radius=0)
        area_conteudo.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=18, pady=16)

        aba_exec = ctk.CTkFrame(area_conteudo, fg_color="transparent")
        aba_manut = ctk.CTkFrame(area_conteudo, fg_color="transparent")
        aba_cobertura = ctk.CTkFrame(area_conteudo, fg_color="transparent")
        self._paginas = {
            "exec": aba_exec,
            "manut": aba_manut,
            "cobertura": aba_cobertura,
        }

        # =====================================================================
        # PÁGINA 1: EXECUÇÃO DA ESTEIRA
        # =====================================================================
        # KPIs no topo
        grid_kpi = ctk.CTkFrame(aba_exec, fg_color="transparent")
        grid_kpi.pack(fill=tk.X, pady=(0, 12))
        for col_k in range(5):
            grid_kpi.columnconfigure(col_k, weight=1, uniform="kpi")

        kpis_def = [
            ("Progresso", self.var_kpi_progresso, texto_escuro, None),
            ("Sucessos", self.var_kpi_sucessos, "#15803d", None),
            ("Erros", self.var_kpi_erros_proc, "#dc2626", None),
            ("IA Gemini", self.var_kpi_ia, "#64748b", "lbl_kpi_ia_val"),
            ("Pastas Pendentes", self.var_kpi_erros, "#b45309", None),
        ]
        for idx_k, (tit_k, var_k, cor_k, attr_k) in enumerate(kpis_def):
            card_k = ctk.CTkFrame(
                grid_kpi,
                fg_color=bg_card,
                corner_radius=12,
                border_width=1,
                border_color=borda,
            )
            card_k.grid(
                row=0,
                column=idx_k,
                sticky="ew",
                padx=(0 if idx_k == 0 else 6, 0 if idx_k == 3 else 6),
            )
            ctk.CTkLabel(
                card_k,
                text=tit_k,
                font=ctk.CTkFont(family="Segoe UI", size=11),
                text_color=texto_medio,
            ).pack(anchor="w", padx=14, pady=(10, 0))
            lbl_v = ctk.CTkLabel(
                card_k,
                textvariable=var_k,
                font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"),
                text_color=cor_k,
            )
            lbl_v.pack(anchor="w", padx=14, pady=(2, 10))
            if attr_k:
                setattr(self, attr_k, lbl_v)
        self._atualizar_kpi_ia()

        # Grid 2 colunas de configuração
        grid_cfg = ctk.CTkFrame(aba_exec, fg_color="transparent")
        grid_cfg.pack(fill=tk.X)
        grid_cfg.columnconfigure(0, weight=1, uniform="cfg")
        grid_cfg.columnconfigure(1, weight=1, uniform="cfg")

        # Card 1: Módulo, Diário e Sistemas
        lf_diario = ctk.CTkFrame(
            grid_cfg,
            fg_color=bg_card,
            corner_radius=14,
            border_width=1,
            border_color=borda,
        )
        lf_diario.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=(0, 10))

        ctk.CTkLabel(
            lf_diario,
            text="1. Módulo, Diário e Sistemas",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=texto_escuro,
        ).pack(anchor="w", padx=16, pady=(12, 8))

        row_m = ctk.CTkFrame(lf_diario, fg_color="transparent")
        row_m.pack(fill=tk.X, padx=16, pady=4)
        ctk.CTkLabel(row_m, text="Módulo:", text_color=texto_medio, font=ctk.CTkFont(size=12, weight="bold")).pack(side=tk.LEFT)
        for mod in ("RJ", "FL", "AGRO", "EXTRATO"):
            ctk.CTkRadioButton(
                row_m,
                text=mod,
                value=mod,
                variable=self.var_modulo,
                command=self._ao_trocar_modulo,
                fg_color=terracota,
                hover_color=terracota_hover,
                font=ctk.CTkFont(size=12, weight="bold"),
                width=65 if mod == "EXTRATO" else 55,
            ).pack(side=tk.LEFT, padx=(10, 4))

        self.chk_todas_abas = ctk.CTkCheckBox(
            row_m,
            text="Todas as abas",
            variable=self.var_rodar_todos_dias,
            fg_color=terracota,
            hover_color=terracota_hover,
            font=ctk.CTkFont(size=12),
            checkbox_width=18,
            checkbox_height=18,
        )
        self.chk_todas_abas.pack(side=tk.RIGHT)

        row_aba = ctk.CTkFrame(lf_diario, fg_color="transparent")
        row_aba.pack(fill=tk.X, padx=16, pady=6)
        ctk.CTkLabel(row_aba, text="Aba do Diário:", text_color=texto_medio, font=ctk.CTkFont(size=12)).pack(side=tk.LEFT)
        self.combo_aba = ctk.CTkComboBox(
            row_aba,
            variable=self.var_aba_diario,
            values=["(Automática - Dia/Quinzena Atual)"],
            state="readonly",
            height=30,
            corner_radius=8,
            border_color="#d6d3cb",
            button_color="#edeae2",
            button_hover_color="#dcd8ce",
        )
        self.combo_aba.pack(side=tk.LEFT, padx=8, fill=tk.X, expand=True)
        self.btn_refresh_abas = ctk.CTkButton(
            row_aba,
            text="↻",
            width=32,
            height=30,
            corner_radius=8,
            fg_color="#faf9f6",
            text_color=texto_escuro,
            border_width=1,
            border_color="#d6d3cb",
            hover_color="#edeae2",
            command=self._carregar_abas_async,
        )
        self.btn_refresh_abas.pack(side=tk.LEFT)

        row_sis = ctk.CTkFrame(lf_diario, fg_color="transparent")
        row_sis.pack(fill=tk.X, padx=16, pady=6)
        ctk.CTkLabel(row_sis, text="Sistemas:", text_color=texto_medio, font=ctk.CTkFont(size=12)).pack(side=tk.LEFT, padx=(0, 6))
        self.chk_sistemas = {}
        for sistema in ("PJE", "PROJUDI", "EPROC", "ESAJ"):
            chk = ctk.CTkCheckBox(
                row_sis,
                text=sistema,
                variable=self.vars_filtro_sistemas[sistema],
                fg_color=terracota,
                hover_color=terracota_hover,
                font=ctk.CTkFont(size=11, weight="bold"),
                checkbox_width=18,
                checkbox_height=18,
                width=68,
            )
            chk.pack(side=tk.LEFT, padx=2)
            self.chk_sistemas[sistema] = chk

        row_uf = ctk.CTkFrame(lf_diario, fg_color="transparent")
        row_uf.pack(fill=tk.X, padx=16, pady=(4, 14))
        ctk.CTkLabel(row_uf, text="Estado:", text_color=texto_medio, font=ctk.CTkFont(size=12)).pack(side=tk.LEFT)
        self.combo_filtro_uf = ctk.CTkComboBox(
            row_uf,
            variable=self.var_filtro_uf,
            values=("TODOS",) + tuple(sorted(set(servicos_compartilhados.MAPA_CNJ_UF.values()))),
            state="readonly",
            width=110,
            height=30,
            corner_radius=8,
            border_color="#d6d3cb",
            button_color="#edeae2",
            button_hover_color="#dcd8ce",
        )
        self.combo_filtro_uf.pack(side=tk.LEFT, padx=(8, 12))

        self.chk_agrupar = ctk.CTkCheckBox(
            row_uf,
            text="Agrupar por sistema",
            variable=self.var_agrupar_sistema,
            fg_color=terracota,
            hover_color=terracota_hover,
            font=ctk.CTkFont(size=12),
            checkbox_width=18,
            checkbox_height=18,
        )
        self.chk_agrupar.pack(side=tk.LEFT)

        # Card 2: Modo de Execução e IA
        lf_modo = ctk.CTkFrame(
            grid_cfg,
            fg_color=bg_card,
            corner_radius=14,
            border_width=1,
            border_color=borda,
        )
        lf_modo.grid(row=0, column=1, sticky="nsew", padx=(8, 0), pady=(0, 10))

        ctk.CTkLabel(
            lf_modo,
            text="2. Modo de Execução e IA",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=texto_escuro,
        ).pack(anchor="w", padx=16, pady=(12, 8))

        row_ini = ctk.CTkFrame(lf_modo, fg_color="transparent")
        row_ini.pack(fill=tk.X, padx=16, pady=3)
        for txt_r, val_r in (
            ("Iniciar do Zero", "zero"),
            ("Continuar Checkpoint", "checkpoint"),
            ("Reprocessar indisponíveis", "reprocessar_erros"),
        ):
            ctk.CTkRadioButton(
                row_ini,
                text=txt_r,
                value=val_r,
                variable=self.var_modo_inicio,
                fg_color=terracota,
                hover_color=terracota_hover,
                font=ctk.CTkFont(size=11),
            ).pack(side=tk.LEFT, padx=(0, 10))

        row_ini2 = ctk.CTkFrame(lf_modo, fg_color="transparent")
        row_ini2.pack(fill=tk.X, padx=16, pady=3)
        for txt_r, val_r in (
            ("Apagar Hoje e Recomeçar", "apagar_recomecar"),
            ("1ª Vez Hoje (Ignorar Words)", "primeira_vez_hoje"),
        ):
            ctk.CTkRadioButton(
                row_ini2,
                text=txt_r,
                value=val_r,
                variable=self.var_modo_inicio,
                fg_color=terracota,
                hover_color=terracota_hover,
                font=ctk.CTkFont(size=11),
            ).pack(side=tk.LEFT, padx=(0, 14))

        row_chk1 = ctk.CTkFrame(lf_modo, fg_color="transparent")
        row_chk1.pack(fill=tk.X, padx=16, pady=6)
        self.chk_ambiente_teste = ctk.CTkSwitch(
            row_chk1,
            text="Ambiente Teste",
            variable=self.var_ambiente_teste,
            progress_color=terracota,
            font=ctk.CTkFont(size=12),
        )
        self.chk_ambiente_teste.pack(side=tk.LEFT, padx=(0, 14))

        self.chk_um_por_estado = ctk.CTkSwitch(
            row_chk1,
            text="Modo 1x1",
            variable=self.var_um_por_estado,
            progress_color=terracota,
            font=ctk.CTkFont(size=12),
        )
        self.chk_um_por_estado.pack(side=tk.LEFT, padx=(0, 14))

        self.chk_forcar_xpath = ctk.CTkCheckBox(
            row_chk1,
            text="Forçar instáveis",
            variable=self.var_forcar_instaveis,
            fg_color=terracota,
            hover_color=terracota_hover,
            font=ctk.CTkFont(size=11),
            checkbox_width=18,
            checkbox_height=18,
        )
        self.chk_forcar_xpath.pack(side=tk.LEFT)

        row_cf = ctk.CTkFrame(lf_modo, fg_color="transparent")
        row_cf.pack(fill=tk.X, padx=16, pady=(2, 4))
        self.chk_usar_ia = ctk.CTkSwitch(
            row_cf,
            text="Usar IA Gemini",
            variable=self.var_usar_ia,
            progress_color="#2563eb",
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        self.chk_usar_ia.pack(side=tk.LEFT, padx=(0, 16))

        ctk.CTkLabel(row_cf, text="Cloudflare:", text_color=texto_medio, font=ctk.CTkFont(size=11)).pack(side=tk.LEFT, padx=(0, 6))
        ctk.CTkRadioButton(
            row_cf,
            text="Pausar",
            value="PAUSAR",
            variable=self.var_modo_cloudflare,
            fg_color=terracota,
            hover_color=terracota_hover,
            font=ctk.CTkFont(size=11),
            width=70,
        ).pack(side=tk.LEFT)
        ctk.CTkRadioButton(
            row_cf,
            text="Pular",
            value="PULAR",
            variable=self.var_modo_cloudflare,
            fg_color=terracota,
            hover_color=terracota_hover,
            font=ctk.CTkFont(size=11),
            width=60,
        ).pack(side=tk.LEFT)

        row_pasta_nova = ctk.CTkFrame(lf_modo, fg_color="transparent")
        row_pasta_nova.pack(fill=tk.X, padx=16, pady=(2, 12))
        self.chk_somente_pasta_nova = ctk.CTkSwitch(
            row_pasta_nova,
            text="Somente pasta nova (não altera pasta antiga)",
            variable=self.var_somente_pasta_nova,
            progress_color=terracota,
            font=ctk.CTkFont(size=12),
        )
        self.chk_somente_pasta_nova.pack(side=tk.LEFT)

        # Painel específico AGRO (exibido ao selecionar AGRO)
        self.lf_agro_arquivos = ctk.CTkFrame(
            aba_exec,
            fg_color=bg_card,
            corner_radius=14,
            border_width=1,
            border_color=borda,
        )
        ctk.CTkLabel(
            self.lf_agro_arquivos,
            text="3. Arquivos e Vencimento (Módulo AGRO)",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=texto_escuro,
        ).pack(anchor="w", padx=16, pady=(10, 6))

        r_clu = ctk.CTkFrame(self.lf_agro_arquivos, fg_color="transparent")
        r_clu.pack(fill=tk.X, padx=16, pady=3)
        ctk.CTkLabel(r_clu, text="Planilha Cluster (.xlsx):", width=165, anchor="w", text_color=texto_medio).pack(side=tk.LEFT)
        ctk.CTkEntry(r_clu, textvariable=self.var_caminho_cluster, height=30, corner_radius=8).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8)
        ctk.CTkButton(r_clu, text="Selecionar...", width=110, height=30, corner_radius=8, command=self._selecionar_cluster_agro).pack(side=tk.RIGHT)

        r_mod = ctk.CTkFrame(self.lf_agro_arquivos, fg_color="transparent")
        r_mod.pack(fill=tk.X, padx=16, pady=3)
        ctk.CTkLabel(r_mod, text="Modelo Word (.docx):", width=165, anchor="w", text_color=texto_medio).pack(side=tk.LEFT)
        ctk.CTkEntry(r_mod, textvariable=self.var_caminho_modelo_agro, height=30, corner_radius=8).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8)
        ctk.CTkButton(r_mod, text="Selecionar...", width=110, height=30, corner_radius=8, command=self._selecionar_modelo_agro).pack(side=tk.RIGHT)

        r_ven = ctk.CTkFrame(self.lf_agro_arquivos, fg_color="transparent")
        r_ven.pack(fill=tk.X, padx=16, pady=(3, 12))
        ctk.CTkLabel(r_ven, text="Filtro Prazo (Vencimento):", width=165, anchor="w", text_color=texto_medio).pack(side=tk.LEFT)
        self.combo_vencimento_agro = ctk.CTkComboBox(
            r_ven,
            variable=self.var_vencimento_agro,
            values=["PROXIMO (Próximo vencimento automático)", "TODOS_PROXIMOS (Todos >= Hoje)"],
            state="readonly",
            width=360,
            height=30,
            corner_radius=8,
        )
        self.combo_vencimento_agro.pack(side=tk.LEFT, padx=8)

        # Card condicional para EXTRATO GESTÃO (3 em 3 dias)
        self.lf_extrato_arquivos = ctk.CTkFrame(
            aba_exec, fg_color=bg_card, corner_radius=14, border_width=1, border_color=borda
        )
        ctk.CTkLabel(
            self.lf_extrato_arquivos,
            text="Configuração Extrato (3 em 3 dias — RJ & FL / Gestão)",
            text_color=texto_escuro,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
        ).pack(anchor="w", padx=16, pady=(10, 4))

        r_ext_escopo = ctk.CTkFrame(self.lf_extrato_arquivos, fg_color="transparent")
        r_ext_escopo.pack(fill=tk.X, padx=16, pady=(2, 4))
        ctk.CTkLabel(r_ext_escopo, text="Gerar:", width=165, anchor="w", text_color=texto_medio).pack(side=tk.LEFT)
        ctk.CTkCheckBox(
            r_ext_escopo,
            text="Extrato RJ e FL (Módulos RJ e FL)",
            variable=self.var_extrato_incluir_rj_fl,
            fg_color=terracota,
            hover_color=terracota_hover,
            font=ctk.CTkFont(size=12),
        ).pack(side=tk.LEFT, padx=(8, 18))
        ctk.CTkCheckBox(
            r_ext_escopo,
            text="Extrato da Gestão (Planilha RJ principal)",
            variable=self.var_extrato_incluir_gestao,
            fg_color=terracota,
            hover_color=terracota_hover,
            font=ctk.CTkFont(size=12),
        ).pack(side=tk.LEFT)

        r_ext_xlsx = ctk.CTkFrame(self.lf_extrato_arquivos, fg_color="transparent")
        r_ext_xlsx.pack(fill=tk.X, padx=16, pady=3)
        ctk.CTkLabel(r_ext_xlsx, text="Planilha Gestão (.xlsx):", width=165, anchor="w", text_color=texto_medio).pack(side=tk.LEFT)
        ctk.CTkEntry(r_ext_xlsx, textvariable=self.var_caminho_planilha_extrato, height=30, corner_radius=8).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8)
        ctk.CTkButton(r_ext_xlsx, text="Selecionar...", width=110, height=30, corner_radius=8, command=self._selecionar_planilha_extrato).pack(side=tk.RIGHT)

        r_ext_op = ctk.CTkFrame(self.lf_extrato_arquivos, fg_color="transparent")
        r_ext_op.pack(fill=tk.X, padx=16, pady=(3, 12))
        ctk.CTkLabel(r_ext_op, text="Fonte dos Dados:", width=165, anchor="w", text_color=texto_medio).pack(side=tk.LEFT)
        self.combo_fonte_extrato = ctk.CTkComboBox(
            r_ext_op,
            variable=self.var_fonte_extrato,
            values=[
                "AUTO (Word <=36h, senão Portal)",
                "PORTAL (Consultar todos no portal)",
                "WORD (Somente ler Words locais)",
            ],
            state="readonly",
            width=310,
            height=30,
            corner_radius=8,
        )
        self.combo_fonte_extrato.pack(side=tk.LEFT, padx=8)
        ctk.CTkCheckBox(
            r_ext_op,
            text="Abrir rascunho no Outlook com HTML anexado",
            variable=self.var_rascunho_outlook_extrato,
            fg_color=terracota,
            hover_color=terracota_hover,
            font=ctk.CTkFont(size=12),
        ).pack(side=tk.LEFT, padx=(14, 0))

        # Barra de Ações
        self.frame_botoes = ctk.CTkFrame(aba_exec, fg_color="transparent")
        self.frame_botoes.pack(fill=tk.X, pady=(2, 10))

        self.btn_iniciar = ctk.CTkButton(
            self.frame_botoes,
            text="▶  Iniciar Esteira",
            height=38,
            corner_radius=10,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            fg_color=terracota,
            hover_color=terracota_hover,
            text_color="#ffffff",
            command=self._iniciar_execucao,
        )
        self.btn_iniciar.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_rodar_todas_sem_agro = ctk.CTkButton(
            self.frame_botoes,
            text="▶▶ Rodar Tudo (menos AGRO)",
            height=38,
            corner_radius=10,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            fg_color="#0f766e",
            hover_color="#0d5f59",
            text_color="#ffffff",
            command=self._iniciar_todas_menos_agro,
        )
        self.btn_rodar_todas_sem_agro.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_pausar = ctk.CTkButton(
            self.frame_botoes,
            text="⏸ Pausar",
            height=36,
            corner_radius=10,
            state=tk.DISABLED,
            fg_color="#ffffff",
            text_color=texto_escuro,
            border_width=1,
            border_color="#d6d3cb",
            hover_color="#edeae2",
            command=self._alternar_pausa,
        )
        self.btn_pausar.pack(side=tk.LEFT, padx=4)

        self.btn_retomar_2fa = ctk.CTkButton(
            self.frame_botoes,
            text="✔ Retomar (2FA / Captcha)",
            height=36,
            corner_radius=10,
            state=tk.DISABLED,
            fg_color="#ffffff",
            text_color=texto_escuro,
            border_width=1,
            border_color="#d6d3cb",
            hover_color="#edeae2",
            command=self._confirmar_retomada_2fa,
        )
        self.btn_retomar_2fa.pack(side=tk.LEFT, padx=4)

        self.btn_finalizar_grav = ctk.CTkButton(
            self.frame_botoes,
            text="💾 Salvar Gravação",
            height=36,
            corner_radius=10,
            state=tk.DISABLED,
            fg_color="#ffffff",
            text_color=texto_escuro,
            border_width=1,
            border_color="#d6d3cb",
            hover_color="#edeae2",
            command=self._finalizar_gravacao_visual,
        )
        self.btn_finalizar_grav.pack(side=tk.LEFT, padx=4)

        self.btn_reprocessar_hoje = ctk.CTkButton(
            self.frame_botoes,
            text="🔄 Reprocessar Erros",
            height=36,
            corner_radius=10,
            fg_color="#ffffff",
            text_color=texto_escuro,
            border_width=1,
            border_color="#d6d3cb",
            hover_color="#edeae2",
            command=self._reprocessar_erros_hoje,
        )
        self.btn_reprocessar_hoje.pack(side=tk.LEFT, padx=4)

        self.btn_limpar_semana = ctk.CTkButton(
            self.frame_botoes,
            text="🧹 Limpar Semana",
            height=36,
            corner_radius=10,
            fg_color="#ffffff",
            text_color=texto_escuro,
            border_width=1,
            border_color="#d6d3cb",
            hover_color="#edeae2",
            command=self._limpar_semana,
        )
        self.btn_limpar_semana.pack(side=tk.LEFT, padx=4)

        self.btn_parar = ctk.CTkButton(
            self.frame_botoes,
            text="⏹ Parar",
            height=36,
            width=100,
            corner_radius=10,
            state=tk.DISABLED,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            fg_color="#dc2626",
            hover_color="#b91c1c",
            text_color="#ffffff",
            command=self._parar_execucao,
        )
        self.btn_parar.pack(side=tk.RIGHT)

        # Barra de Progresso e Status
        frame_prog = ctk.CTkFrame(aba_exec, fg_color="transparent")
        frame_prog.pack(fill=tk.X, pady=(0, 8))

        self.progress = ctk.CTkProgressBar(
            frame_prog,
            height=8,
            corner_radius=4,
            fg_color="#e5e3dc",
            progress_color=terracota,
        )
        self.progress.set(0)
        self.progress.pack(fill=tk.X, pady=(0, 5))

        ctk.CTkLabel(
            frame_prog,
            textvariable=self.var_status_geral,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=texto_medio,
        ).pack(side=tk.LEFT)

        ctk.CTkButton(
            frame_prog,
            text="⬇ Ir ao fim do log",
            width=125,
            height=26,
            corner_radius=8,
            fg_color="#e2e8f0",
            hover_color="#cbd5e1",
            text_color="#1e293b",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            command=lambda: self.txt_log.see(tk.END),
        ).pack(side=tk.RIGHT, padx=(8, 0))

        ctk.CTkLabel(
            frame_prog,
            textvariable=self.var_status_gravacao,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color="#b91c1c",
        ).pack(side=tk.RIGHT)

        # Console de Logs
        self.txt_log = ctk.CTkTextbox(
            aba_exec,
            wrap=tk.WORD,
            font=ctk.CTkFont(family="Consolas", size=11),
            fg_color="#0f172a",
            text_color="#e2e8f0",
            corner_radius=12,
            border_width=1,
            border_color="#1e293b",
            scrollbar_button_color="#334155",
            scrollbar_button_hover_color="#475569",
        )
        self.txt_log.pack(fill=tk.BOTH, expand=True)
        self.txt_log._textbox.tag_configure("erro", foreground="#fca5a5")
        self.txt_log._textbox.tag_configure("aviso", foreground="#fcd34d")
        self.txt_log._textbox.tag_configure("sucesso", foreground="#86efac")
        self.txt_log._textbox.tag_configure("gemini", foreground="#93c5fd")

        # =====================================================================
        # PÁGINA 2: RELATÓRIOS, DIAGNÓSTICOS E PASTAS PENDENTES
        # =====================================================================
        frame_acoes_manut = ctk.CTkFrame(
            aba_manut,
            fg_color=bg_card,
            corner_radius=14,
            border_width=1,
            border_color=borda,
        )
        frame_acoes_manut.pack(fill=tk.X, pady=(0, 10))
        ctk.CTkLabel(
            frame_acoes_manut,
            text="Acessos e Validação",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=texto_escuro,
        ).pack(anchor="w", padx=16, pady=(12, 6))

        grid_acoes = ctk.CTkFrame(frame_acoes_manut, fg_color="transparent")
        grid_acoes.pack(fill=tk.X, padx=12, pady=(0, 12))
        for coluna in range(3):
            grid_acoes.columnconfigure(coluna, weight=1, uniform="acoes_manut")

        def _btn_manut(parent, texto, cmd):
            return ctk.CTkButton(
                parent,
                text=texto,
                height=34,
                corner_radius=8,
                fg_color="#faf9f6",
                text_color=texto_escuro,
                border_width=1,
                border_color="#d6d3cb",
                hover_color="#edeae2",
                command=cmd,
            )

        _btn_manut(
            grid_acoes,
            "Abrir relatórios diários",
            lambda: self._abrir_pasta_explorer(obter_pasta_relatorios_execucao(self.var_modulo.get())),
        ).grid(row=0, column=0, sticky="ew", padx=4, pady=4)

        _btn_manut(
            grid_acoes,
            "Abrir diagnósticos (prints)",
            lambda: self._abrir_pasta_explorer(obter_pasta_diagnostico(self.var_modulo.get())),
        ).grid(row=0, column=1, sticky="ew", padx=4, pady=4)

        _btn_manut(
            grid_acoes,
            "Abrir não encontrados",
            lambda: self._abrir_pasta_explorer(obter_pasta_relatorios_nao_encontrados()),
        ).grid(row=0, column=2, sticky="ew", padx=4, pady=4)

        _btn_manut(
            grid_acoes,
            "Abrir relatórios de erros",
            lambda: self._abrir_pasta_explorer(obter_pasta_relatorios_erros()),
        ).grid(row=1, column=0, sticky="ew", padx=4, pady=4)

        _btn_manut(
            grid_acoes,
            "Atualizar pastas pendentes",
            self._atualizar_lista_pastas_faltantes,
        ).grid(row=1, column=1, sticky="ew", padx=4, pady=4)

        self.btn_validar_processos = _btn_manut(
            grid_acoes,
            "Gerar planilha para validação manual",
            self._gerar_planilha_validacao_manual,
        )
        self.btn_validar_processos.grid(row=1, column=2, sticky="ew", padx=4, pady=4)

        self.btn_carga_inicial_pastas = _btn_manut(
            grid_acoes,
            "📥 Carga Inicial (Pastas Novas)",
            self._executar_carga_inicial_pastas_novas,
        )
        self.btn_carga_inicial_pastas.grid(row=2, column=0, sticky="ew", padx=4, pady=4)

        frame_limpeza_antigos = ctk.CTkFrame(
            aba_manut,
            fg_color=bg_card,
            corner_radius=14,
            border_width=1,
            border_color=borda,
        )
        frame_limpeza_antigos.pack(fill=tk.X, pady=(0, 10))
        ctk.CTkLabel(
            frame_limpeza_antigos,
            text="Limpeza (preserva Word)",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=texto_escuro,
        ).pack(anchor="w", padx=16, pady=(10, 6))

        grid_limp = ctk.CTkFrame(frame_limpeza_antigos, fg_color="transparent")
        grid_limp.pack(fill=tk.X, padx=12, pady=(0, 12))
        grid_limp.columnconfigure(0, weight=1, uniform="limpeza_manut")
        grid_limp.columnconfigure(1, weight=1, uniform="limpeza_manut")

        _btn_manut(
            grid_limp,
            "Limpar todos os controles (preserva Word)",
            self._limpar_arquivos_controle,
        ).grid(row=0, column=0, sticky="ew", padx=4, pady=4)

        _btn_manut(
            grid_limp,
            "Limpar relatórios/diagnósticos >48 h (preserva Word)",
            self._limpar_arquivos_antigos,
        ).grid(row=0, column=1, sticky="ew", padx=4, pady=4)

        _btn_manut(
            grid_limp,
            "Limpar semana completa (checkpoints + cache Extrato)",
            self._limpar_semana,
        ).grid(row=1, column=0, columnspan=2, sticky="ew", padx=4, pady=(2, 4))

        ctk.CTkLabel(
            aba_manut,
            text="Pastas de clientes não encontradas hoje (corrija na rede e rode 'Continuar Checkpoint'):",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=texto_medio,
        ).pack(anchor="w", pady=(2, 4))

        self.txt_pastas_faltantes = ctk.CTkTextbox(
            aba_manut,
            wrap=tk.WORD,
            font=ctk.CTkFont(family="Consolas", size=11),
            fg_color=bg_card,
            text_color=texto_escuro,
            corner_radius=12,
            border_width=1,
            border_color=borda,
            height=110,
        )
        self.txt_pastas_faltantes.pack(fill=tk.X, pady=(0, 10))

        cab_words = ctk.CTkFrame(aba_manut, fg_color="transparent")
        cab_words.pack(fill=tk.X, pady=(2, 6))
        ctk.CTkLabel(
            cab_words,
            text="Words criados hoje (dê dois cliques para abrir e conferir):",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=texto_medio,
        ).pack(side=tk.LEFT)
        _btn_manut(cab_words, "Atualizar lista de Words", self._atualizar_lista_words_criados).pack(side=tk.RIGHT)

        frame_words = ctk.CTkFrame(
            aba_manut,
            fg_color=bg_card,
            corner_radius=12,
            border_width=1,
            border_color=borda,
        )
        frame_words.pack(fill=tk.BOTH, expand=True)
        inner_words = ttk.Frame(frame_words)
        inner_words.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        self.tree_words_criados = ttk.Treeview(
            inner_words,
            columns=("modulo", "arquivo", "caminho"),
            show="headings",
            height=10,
        )
        self.tree_words_criados.heading("modulo", text="Módulo")
        self.tree_words_criados.heading("arquivo", text="Arquivo Word")
        self.tree_words_criados.heading("caminho", text="Caminho completo")
        self.tree_words_criados.column("modulo", width=90, minwidth=70, stretch=False)
        self.tree_words_criados.column("arquivo", width=340, minwidth=200, stretch=False)
        self.tree_words_criados.column("caminho", width=480, minwidth=250, stretch=True)

        scroll_words_y = ttk.Scrollbar(inner_words, orient=tk.VERTICAL, command=self.tree_words_criados.yview)
        self.tree_words_criados.configure(yscrollcommand=scroll_words_y.set)
        self.tree_words_criados.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_words_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_words_criados.bind("<Double-1>", self._abrir_word_selecionado)

        self._atualizar_lista_pastas_faltantes()
        self._atualizar_lista_words_criados()
        self._construir_aba_cobertura(aba_cobertura)
        self._carregar_checkpoint_cobertura()
        self._atualizar_estado_edicao_cobertura()
        self._selecionar_pagina("exec")

    def _construir_aba_cobertura(self, aba):
        self.aba_cobertura = aba
        ctk.CTkLabel(
            aba,
            text=(
                "Uma linha por tribunal, estado e grau. Resultados confirmados são salvos "
                "automaticamente e reaproveitados na próxima execução."
            ),
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color="#57554d",
        ).pack(anchor=tk.W, pady=(0, 6))

        self.var_status_cobertura = tk.StringVar(value="")
        ctk.CTkLabel(
            aba,
            textvariable=self.var_status_cobertura,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color="#292824",
        ).pack(anchor=tk.W, pady=(0, 8))

        card_tab = ctk.CTkFrame(
            aba,
            fg_color="#ffffff",
            corner_radius=12,
            border_width=1,
            border_color="#e5e3dc",
        )
        card_tab.pack(fill=tk.BOTH, expand=True)

        frame_tabela = ttk.Frame(card_tab)
        frame_tabela.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        frame_tabela.rowconfigure(0, weight=1)
        frame_tabela.columnconfigure(0, weight=1)

        colunas = ("uf", "sistema", "grau", "status", "processo", "cliente")
        self.tree_cobertura = ttk.Treeview(
            frame_tabela,
            columns=colunas,
            show="headings",
            selectmode="extended",
        )
        cabecalhos = {
            "uf": ("UF", 55, tk.CENTER),
            "sistema": ("Tribunal", 115, tk.CENTER),
            "grau": ("Grau", 75, tk.CENTER),
            "status": ("Status", 105, tk.CENTER),
            "processo": ("Número do Processo", 220, tk.CENTER),
            "cliente": ("Cliente", 300, tk.W),
        }
        for coluna, (titulo, largura, ancora) in cabecalhos.items():
            self.tree_cobertura.heading(coluna, text=titulo)
            self.tree_cobertura.column(coluna, width=largura, anchor=ancora)

        barra_vertical = ttk.Scrollbar(
            frame_tabela,
            orient=tk.VERTICAL,
            command=self.tree_cobertura.yview,
        )
        barra_horizontal = ttk.Scrollbar(
            frame_tabela,
            orient=tk.HORIZONTAL,
            command=self.tree_cobertura.xview,
        )
        self.tree_cobertura.configure(
            yscrollcommand=barra_vertical.set,
            xscrollcommand=barra_horizontal.set,
        )
        self.tree_cobertura.grid(row=0, column=0, sticky="nsew")
        barra_vertical.grid(row=0, column=1, sticky="ns")
        barra_horizontal.grid(row=1, column=0, sticky="ew")
        self.tree_cobertura.bind("<Delete>", self._limpar_resultado_cobertura_selecionado)

        frame_botoes = ctk.CTkFrame(aba, fg_color="transparent")
        frame_botoes.pack(side=tk.BOTTOM, fill=tk.X, pady=(10, 0))
        self.btn_limpar_cobertura = ctk.CTkButton(
            frame_botoes,
            text="Limpar validação selecionada",
            height=34,
            corner_radius=8,
            fg_color="#ffffff",
            text_color="#292824",
            border_width=1,
            border_color="#d6d3cb",
            hover_color="#edeae2",
            command=self._limpar_resultado_cobertura_selecionado,
        )
        self.btn_limpar_cobertura.pack(side=tk.LEFT)
        self.btn_exportar_cobertura = ctk.CTkButton(
            frame_botoes,
            text="Exportar para Excel",
            height=34,
            corner_radius=8,
            fg_color="#c8511b",
            hover_color="#a94012",
            text_color="#ffffff",
            command=self._exportar_cobertura_excel,
        )
        self.btn_exportar_cobertura.pack(side=tk.LEFT, padx=(8, 0))

    def _carregar_checkpoint_cobertura(self):
        modulo = self.var_modulo.get()
        try:
            registros = servicos_compartilhados.carregar_checkpoint_cobertura(
                modulo,
                self.var_ambiente_teste.get(),
            )
        except Exception as erro:
            self._checkpoint_cobertura_ok = False
            self._cobertura_modulo_exibido = modulo
            if hasattr(self, "tree_cobertura"):
                self._cobertura_checkpoint = {}
                self._renderizar_checkpoint_cobertura()
            messagebox.showerror(
                "Erro no checkpoint de cobertura",
                f"Não foi possível carregar o checkpoint de {modulo}:\n{erro}",
                parent=self.root,
            )
            self._atualizar_estado_edicao_cobertura()
            return

        self._checkpoint_cobertura_ok = True
        self._cobertura_modulo_exibido = modulo
        self._cobertura_checkpoint = {
            (item["uf"], item["sistema"], item["grau"]): dict(item)
            for item in registros
        }
        self._renderizar_checkpoint_cobertura()
        self._atualizar_estado_edicao_cobertura()

    def _renderizar_checkpoint_cobertura(self):
        if not hasattr(self, "tree_cobertura"):
            return
        for item_id in self.tree_cobertura.get_children():
            self.tree_cobertura.delete(item_id)

        total_validado = 0
        for chave in sorted(self._cobertura_checkpoint):
            registro = self._cobertura_checkpoint[chave]
            validado = bool(registro.get("encontrado") and registro.get("processo"))
            total_validado += int(validado)
            self.tree_cobertura.insert(
                "",
                tk.END,
                iid="|".join(chave),
                values=(
                    registro["uf"],
                    registro["sistema"],
                    f"{registro['grau']}ºG",
                    "Validado" if validado else "Em branco",
                    registro.get("processo", ""),
                    registro.get("cliente", ""),
                ),
            )
        self.var_status_cobertura.set(
            f"Módulo {self._cobertura_modulo_exibido or self.var_modulo.get()} — "
            f"{total_validado}/{len(self._cobertura_checkpoint)} combinações validadas"
        )

    def _atualizar_estado_edicao_cobertura(self):
        ocupado = self.execucao_ativa or self.validacao_cobertura_ativa
        estado_edicao = (
            tk.NORMAL
            if self._checkpoint_cobertura_ok and not ocupado
            else tk.DISABLED
        )
        for nome_botao in ("btn_limpar_cobertura", "btn_exportar_cobertura"):
            botao = getattr(self, nome_botao, None)
            if botao:
                botao.configure(state=estado_edicao)

        botao_validar = getattr(self, "btn_validar_processos", None)
        if botao_validar and not self.validacao_cobertura_ativa:
            botao_validar.configure(
                state=tk.NORMAL if not ocupado else tk.DISABLED,
                text="Gerar planilha para validação manual",
            )

    def _registrar_resultado_cobertura(self, modulo, registro):
        if modulo != self._cobertura_modulo_exibido:
            return
        chave = (registro["uf"], registro["sistema"], registro["grau"])
        self._cobertura_checkpoint[chave] = dict(registro)
        self._renderizar_checkpoint_cobertura()

    def _limpar_resultado_cobertura_selecionado(self, _evento=None):
        if self.execucao_ativa or self.validacao_cobertura_ativa:
            return "break"
        selecionados = self.tree_cobertura.selection()
        if not selecionados:
            messagebox.showinfo(
                "Selecione uma combinação",
                "Selecione uma ou mais linhas para limpar a validação.",
                parent=self.root,
            )
            return "break"
        if not messagebox.askyesno(
            "Limpar validação",
            f"Limpar o resultado de {len(selecionados)} combinação(ões)? "
            "Elas serão verificadas novamente na próxima execução.",
            parent=self.root,
        ):
            return "break"

        atualizados = {
            chave: dict(registro)
            for chave, registro in self._cobertura_checkpoint.items()
        }
        for item_id in selecionados:
            uf, sistema, grau = item_id.split("|", 2)
            registro = atualizados[(uf, sistema, grau)]
            registro.update({
                "processo": "",
                "cliente": "",
                "encontrado": False,
                "motivo": "",
            })

        try:
            servicos_compartilhados.salvar_checkpoint_cobertura(
                self._cobertura_modulo_exibido,
                list(atualizados.values()),
                self.var_ambiente_teste.get(),
            )
        except Exception as erro:
            messagebox.showerror(
                "Erro ao salvar checkpoint",
                f"A validação não foi limpa porque o checkpoint não pôde ser salvo:\n{erro}",
                parent=self.root,
            )
            return "break"

        self._cobertura_checkpoint = atualizados
        self._renderizar_checkpoint_cobertura()
        return "break"

    def _exportar_cobertura_excel(self):
        caminho = filedialog.asksaveasfilename(
            parent=self.root,
            title="Exportar checkpoint de cobertura",
            defaultextension=".xlsx",
            initialfile=f"cobertura_tribunais_{self._cobertura_modulo_exibido or 'RJ'}.xlsx",
            filetypes=[("Planilha Excel", "*.xlsx")],
        )
        if not caminho:
            return

        linhas = []
        for chave in sorted(self._cobertura_checkpoint):
            registro = self._cobertura_checkpoint[chave]
            validado = bool(registro.get("encontrado") and registro.get("processo"))
            linhas.append({
                "UF": registro["uf"],
                "Tribunal": registro["sistema"],
                "Grau": f"{registro['grau']}ºG",
                "Status": "Validado" if validado else "Em branco",
                "Número do Processo": str(registro.get("processo", "")),
                "Cliente": registro.get("cliente", ""),
            })

        try:
            servicos_compartilhados.pd.DataFrame(linhas).to_excel(
                caminho,
                index=False,
                engine="openpyxl",
            )
        except Exception as erro:
            messagebox.showerror(
                "Erro ao exportar Excel",
                f"Não foi possível exportar a tabela:\n{erro}",
                parent=self.root,
            )
            return
        messagebox.showinfo(
            "Exportação concluída",
            f"Tabela exportada para:\n{caminho}",
            parent=self.root,
        )

    # =========================================================================
    # CONTROLE DO MÓDULO AGRO NA INTERFACE
    # =========================================================================
    def _ao_trocar_modulo(self):
        modulo = self.var_modulo.get()
        if modulo == "AGRO":
            self.lf_extrato_arquivos.pack_forget()
            self.lf_agro_arquivos.pack(fill=tk.X, before=self.frame_botoes, pady=(0, 6))
            # Desabilita controles exclusivos do RJ/FL que não se aplicam ao AGRO
            self.combo_aba.configure(state=tk.DISABLED)
            self.btn_refresh_abas.configure(state=tk.DISABLED)
            self.chk_todas_abas.configure(state=tk.DISABLED)
            self.chk_agrupar.configure(state=tk.DISABLED)
            self.chk_um_por_estado.configure(state=tk.DISABLED)
            self.chk_forcar_xpath.configure(state=tk.DISABLED)
        elif modulo == "EXTRATO":
            self.lf_agro_arquivos.pack_forget()
            self.lf_extrato_arquivos.pack(fill=tk.X, before=self.frame_botoes, pady=(0, 6))
            self.combo_aba.configure(state=tk.DISABLED)
            self.btn_refresh_abas.configure(state=tk.DISABLED)
            self.chk_todas_abas.configure(state=tk.DISABLED)
            self.chk_agrupar.configure(state=tk.DISABLED)
            self.chk_um_por_estado.configure(state=tk.DISABLED)
            self.chk_forcar_xpath.configure(state=tk.DISABLED)
        else:
            self.lf_agro_arquivos.pack_forget()
            self.lf_extrato_arquivos.pack_forget()
            # Reabilita controles para RJ / FL
            self.combo_aba.configure(state="readonly")
            self.btn_refresh_abas.configure(state=tk.NORMAL)
            self.chk_todas_abas.configure(state=tk.NORMAL)
            self.chk_agrupar.configure(state=tk.NORMAL)
            self.chk_um_por_estado.configure(state=tk.NORMAL)
            self.chk_forcar_xpath.configure(state=tk.NORMAL)
            self._carregar_abas_async()
        self._carregar_checkpoint_cobertura()

    def _selecionar_cluster_agro(self):
        arq = filedialog.askopenfilename(
            title="Selecione a planilha Força Tarefa Clusters",
            filetypes=[("Planilhas Excel", "*.xlsx *.xls")],
        )
        if not arq:
            return
        self.var_caminho_cluster.set(arq)
        try:
            datas = listar_vencimentos_cluster(arq)
            opcoes = [
                "PROXIMO (Próximo vencimento automático)",
                "TODOS_PROXIMOS (Todos >= Hoje)",
            ] + datas
            self.combo_vencimento_agro.configure(values=opcoes)
            self.var_vencimento_agro.set(opcoes[0])
            self._log(f"[AGRO] Cluster carregado: {os.path.basename(arq)} ({len(datas)} data(s) AGRO encontrada(s)).")
        except Exception as e:
            self._log(f"[AVISO AGRO] Falha ao ler datas do Cluster: {e}")

    def _selecionar_modelo_agro(self):
        arq = filedialog.askopenfilename(
            title="Selecione o arquivo Modelo Word do AGRO",
            filetypes=[("Documentos Word", "*.docx")],
        )
        if arq:
            self.var_caminho_modelo_agro.set(arq)
            self._log(f"[AGRO] Modelo Word selecionado: {os.path.basename(arq)}")

    def _selecionar_planilha_extrato(self):
        arq = filedialog.askopenfilename(
            title="Selecione a planilha da Gestão (Principal RJ/FL)",
            filetypes=[("Planilhas Excel", "*.xlsx *.xls")],
        )
        if arq:
            self.var_caminho_planilha_extrato.set(arq)
            self._log(f"[EXTRATO GESTÃO] Planilha selecionada: {os.path.basename(arq)}")

    def _cb_revisar_ctrs_agro(self, fila_ctrs: list) -> dict:
        valores_resultado = {}
        ev = threading.Event()

        def _abrir_revisao():
            dlg = tk.Toplevel(self.root)
            dlg.title(f"Revisão de CTRs — Avaliação Recente ({len(fila_ctrs)} documento(s))")
            dlg.geometry("780x540")
            dlg.transient(self.root)
            dlg.grab_set()

            try:
                self.root.bell()
            except Exception:
                pass

            topo = ttk.Frame(dlg, padding=10)
            topo.pack(fill=tk.X)
            ttk.Label(
                topo,
                text="Analise os CTRs baixados e informe a Avaliação Recente (Campo 6):",
                style="Titulo.TLabel",
            ).pack(anchor="w")

            canvas = tk.Canvas(dlg, highlightthickness=0)
            sb = ttk.Scrollbar(dlg, orient="vertical", command=canvas.yview)
            frame_lista = ttk.Frame(canvas, padding=10)
            frame_lista.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
            canvas.create_window((0, 0), window=frame_lista, anchor="nw")
            canvas.configure(yscrollcommand=sb.set)
            canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            sb.pack(side=tk.RIGHT, fill=tk.Y)

            vars_inputs = []
            for idx, item in enumerate(fila_ctrs):
                card = ttk.LabelFrame(
                    frame_lista,
                    text=f" {idx + 1:02d}. {item['cliente']} | CPF/CNPJ: {item['cpf_cnpj']} | Proc: {item['processo']} ",
                    padding=8,
                )
                card.pack(fill=tk.X, pady=4)

                var_v = tk.StringVar(value=item.get("valor_sugerido", ""))
                vars_inputs.append(var_v)

                def _abrir_ctr(caminho=item["arquivo_ctr"]):
                    if caminho and os.path.exists(caminho):
                        os.startfile(caminho)
                    else:
                        messagebox.showwarning("Arquivo não encontrado", f"Arquivo CTR não localizado:\n{caminho}", parent=dlg)

                ttk.Button(
                    card,
                    text="📄 Abrir CTR (PDF / Imagem)",
                    command=_abrir_ctr,
                ).pack(side=tk.LEFT, padx=(0, 12))

                ttk.Label(card, text="Avaliação Recente (R$):").pack(side=tk.LEFT)
                ttk.Entry(card, textvariable=var_v, width=28).pack(side=tk.LEFT, padx=6)

            rodape = ttk.Frame(dlg, padding=10)
            rodape.pack(fill=tk.X, side=tk.BOTTOM)

            def _concluir():
                for i, v in enumerate(vars_inputs):
                    valores_resultado[i] = v.get().strip()
                dlg.destroy()
                ev.set()

            ttk.Button(
                rodape,
                text="✔ Salvar Valores e Gerar Relatórios Word",
                style="Iniciar.TButton",
                command=_concluir,
            ).pack(side=tk.RIGHT)
            dlg.protocol("WM_DELETE_WINDOW", _concluir)

        self.root.after(0, _abrir_revisao)
        ev.wait()
        return valores_resultado

    def _cb_revisar_pdf_rj_fl(self, fila_pdfs: list) -> dict:
        """
        Janela de validação de PDFs para RJ/FL, similar ao validador de CTRs do AGRO.
        Mostra o resumo gerado e o caminho do PDF para o operador validar.
        """
        valores_resultado = {}
        ev = threading.Event()

        def _abrir_revisao():
            dlg = tk.Toplevel(self.root)
            dlg.title(f"Validação de PDFs — RJ/FL ({len(fila_pdfs)} documento(s))")
            dlg.geometry("900x600")
            dlg.transient(self.root)
            dlg.grab_set()

            try:
                self.root.bell()
            except Exception:
                pass

            topo = ttk.Frame(dlg, padding=10)
            topo.pack(fill=tk.X)
            ttk.Label(
                topo,
                text="Revise os PDFs baixados e confirme o resumo antes de gravar no Word:",
                style="Titulo.TLabel",
            ).pack(anchor="w")

            canvas = tk.Canvas(dlg, highlightthickness=0)
            sb = ttk.Scrollbar(dlg, orient="vertical", command=canvas.yview)
            frame_lista = ttk.Frame(canvas, padding=10)
            frame_lista.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
            canvas.create_window((0, 0), window=frame_lista, anchor="nw")
            canvas.configure(yscrollcommand=sb.set)
            canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            sb.pack(side=tk.RIGHT, fill=tk.Y)

            vars_resumo = []
            for idx, item in enumerate(fila_pdfs):
                card = ttk.LabelFrame(
                    frame_lista,
                    text=f" {idx + 1:02d}. {item.get('cliente', '-')} | Proc: {item.get('processo', '-')} | {item.get('sistema', '-')} {item.get('uf', '-')} {item.get('grau', '')}ºG ",
                    padding=8,
                )
                card.pack(fill=tk.X, pady=4)

                var_res = tk.StringVar(value=item.get("resumo", ""))
                vars_resumo.append(var_res)

                def _abrir_pdf(caminho=item.get("caminho_pdf", "")):
                    if caminho and os.path.exists(caminho):
                        os.startfile(caminho)
                    else:
                        messagebox.showwarning("Arquivo não encontrado", f"PDF não localizado:\n{caminho}", parent=dlg)

                ttk.Button(
                    card,
                    text="📄 Abrir PDF",
                    command=_abrir_pdf,
                ).pack(side=tk.LEFT, padx=(0, 12))

                ttk.Label(card, text="Resumo:").pack(side=tk.LEFT)
                txt_res = tk.Text(card, height=3, width=80, font=("Consolas", 9))
                txt_res.insert("1.0", var_res.get())
                txt_res.pack(side=tk.LEFT, padx=6, fill=tk.X, expand=True)

                # Sincroniza o texto com a variável
                def _on_text_change(t=txt_res, v=var_res):
                    v.set(t.get("1.0", "end-1c"))
                txt_res.bind("<KeyRelease>", lambda e: _on_text_change())

            rodape = ttk.Frame(dlg, padding=10)
            rodape.pack(fill=tk.X, side=tk.BOTTOM)

            def _concluir():
                for i, v in enumerate(vars_resumo):
                    valores_resultado[i] = v.get().strip()
                dlg.destroy()
                ev.set()

            ttk.Button(
                rodape,
                text="✔ Confirmar Resumos e Gravar no Word",
                style="Iniciar.TButton",
                command=_concluir,
            ).pack(side=tk.RIGHT)
            dlg.protocol("WM_DELETE_WINDOW", _concluir)

        self.root.after(0, _abrir_revisao)
        ev.wait()
        return valores_resultado

    def _cb_revisar_scans(self, fila_scans: list) -> dict:
        """
        Janela de revisão de PDFs escaneados (sem texto extraível).
        Mostra o caminho do PDF para o operador abrir manualmente e classificar.
        """
        ev = threading.Event()

        def _abrir_revisao():
            dlg = tk.Toplevel(self.root)
            dlg.title(f"Revisão Manual — PDFs Escaneados ({len(fila_scans)} documento(s))")
            dlg.geometry("950x600")
            dlg.transient(self.root)
            dlg.grab_set()

            try:
                self.root.bell()
            except Exception:
                pass

            topo = ttk.Frame(dlg, padding=10)
            topo.pack(fill=tk.X)
            ttk.Label(
                topo,
                text=(
                    "Os PDFs abaixo não tiveram texto extraível (são scans/imagens).\n"
                    "Abra cada PDF manualmente, leia o conteúdo e classifique:"
                ),
                style="Titulo.TLabel",
            ).pack(anchor="w")

            canvas = tk.Canvas(dlg, highlightthickness=0)
            sb = ttk.Scrollbar(dlg, orient="vertical", command=canvas.yview)
            frame_lista = ttk.Frame(canvas, padding=10)
            frame_lista.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
            canvas.create_window((0, 0), window=frame_lista, anchor="nw")
            canvas.configure(yscrollcommand=sb.set)
            canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            sb.pack(side=tk.RIGHT, fill=tk.Y)

            vars_classificacao = []
            vars_resumo_manual = []
            
            for idx, item in enumerate(fila_scans):
                card = ttk.LabelFrame(
                    frame_lista,
                    text=f" {idx + 1:02d}. {item.get('cliente', '-')} | Proc: {item.get('numero_processo', '-')} | {item.get('tribunal', '-')} {item.get('uf', '-')} {item.get('grau', '')}ºG | Módulo: {item.get('modulo', '-')}",
                    padding=8,
                )
                card.pack(fill=tk.X, pady=4)

                info_frame = ttk.Frame(card)
                info_frame.pack(fill=tk.X, pady=(0, 4))
                ttk.Label(info_frame, text=f"ID Mov: {item.get('id_mov', '-')} | Tipo: {item.get('descricao', '-')}").pack(side=tk.LEFT)

                def _abrir_pdf(caminho=item.get("caminho_pdf", "")):
                    if caminho and os.path.exists(caminho):
                        os.startfile(caminho)
                    else:
                        messagebox.showwarning("Arquivo não encontrado", f"PDF não localizado:\n{caminho}", parent=dlg)

                ttk.Button(
                    info_frame,
                    text="📄 Abrir PDF",
                    command=_abrir_pdf,
                ).pack(side=tk.RIGHT, padx=(0, 12))

                # Classificação
                class_frame = ttk.Frame(card)
                class_frame.pack(fill=tk.X, pady=2)
                ttk.Label(class_frame, text="Classificação:").pack(side=tk.LEFT)
                
                var_class = tk.StringVar(value="PENDENTE")
                vars_classificacao.append(var_class)
                combo_class = ttk.Combobox(
                    class_frame,
                    textvariable=var_class,
                    values=["PERTINENTE", "NÃO PERTINENTE", "DÚVIDA", "PENDENTE"],
                    state="readonly",
                    width=18,
                )
                combo_class.pack(side=tk.LEFT, padx=6)

                # Resumo manual
                ttk.Label(card, text="Resumo manual (opcional):").pack(anchor="w", pady=(4, 0))
                var_res = tk.StringVar()
                vars_resumo_manual.append(var_res)
                txt_res = tk.Text(card, height=3, width=80, font=("Consolas", 9))
                txt_res.pack(fill=tk.X, pady=2)
                txt_res.bind("<KeyRelease>", lambda e, t=txt_res, v=var_res: v.set(t.get("1.0", "end-1c")))

            rodape = ttk.Frame(dlg, padding=10)
            rodape.pack(fill=tk.X, side=tk.BOTTOM)

            def _concluir():
                resultado = {}
                for i, item in enumerate(fila_scans):
                    proc_key = f"{item.get('cliente', '')}_{item.get('numero_processo', '')}_{item.get('id_mov', '')}"
                    resultado[proc_key] = {
                        "classificacao": vars_classificacao[i].get(),
                        "resumo_manual": vars_resumo_manual[i].get(),
                    }
                dlg.destroy()
                ev.set()
                return resultado

            ttk.Button(
                rodape,
                text="✔ Concluir Revisão",
                style="Iniciar.TButton",
                command=_concluir,
            ).pack(side=tk.RIGHT)
            dlg.protocol("WM_DELETE_WINDOW", _concluir)

        self.root.after(0, _abrir_revisao)
        ev.wait()
        return {}

    # =========================================================================
    # AUXILIARES DE INTERFACE E THREADS
    # =========================================================================
    def _log(self, texto: str):
        def _append():
            try:
                _, fim_visivel = self.txt_log._textbox.yview()
                estava_no_fim = fim_visivel >= 0.995
            except Exception:
                estava_no_fim = True
            txt_u = str(texto or "").upper()
            tag = None
            if "[ERRO" in txt_u or "FALHA" in txt_u:
                tag = "erro"
            elif "[AVISO" in txt_u or "[CHECKPOINT]" in txt_u:
                tag = "aviso"
            elif "[WORD SALVO]" in txt_u or "[WORD ->" in txt_u or "[OK]" in txt_u:
                tag = "sucesso"
            elif "GEMINI" in txt_u:
                tag = "gemini"
            if tag:
                self.txt_log._textbox.insert(tk.END, f"{texto}\n", tag)
            else:
                self.txt_log._textbox.insert(tk.END, f"{texto}\n")
            if estava_no_fim:
                self.txt_log.see(tk.END)

        self.root.after(0, _append)

    def _atualizar_progresso(self, atual: int, total: int, texto: str):
        def _upd():
            tot_seg = max(total, 1)
            self.progress.set(min(max(atual / tot_seg, 0.0), 1.0))
            self.var_kpi_progresso.set(f"{atual} / {total}")
            self.var_status_geral.set(f"Progresso: {atual}/{total} — {texto}")

        self.root.after(0, _upd)

    def _atualizar_contadores(self, sucessos: int, erros: int):
        def _upd():
            self.var_kpi_sucessos.set(str(sucessos))
            self.var_kpi_erros_proc.set(str(erros))

        self.root.after(0, _upd)

    def _carregar_abas_async(self):
        if self.var_modulo.get() == "AGRO":
            return

        def _worker():
            try:
                abas = listar_abas_diario(modulo=self.var_modulo.get())
                opcoes = ["(Automática - Dia/Quinzena Atual)"] + abas
                self.root.after(0, lambda: self.combo_aba.configure(values=opcoes))
            except Exception as e:
                self._log(f"[AVISO] Não foi possível listar abas do Diário: {e}")

        threading.Thread(target=_worker, daemon=True).start()

    def _abrir_edge_depuracao(self):
        caminhos_edge = [
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        ]
        exe = next((c for c in caminhos_edge if os.path.exists(c)), "msedge.exe")
        perfil_temp = os.path.join(os.path.dirname(os.path.abspath(__file__)), "edge_robo_profile")
        os.makedirs(perfil_temp, exist_ok=True)
        try:
            subprocess.Popen([
                exe,
                "--remote-debugging-port=9222",
                f"--user-data-dir={perfil_temp}",
            ])
            self._log("[EDGE] Microsoft Edge iniciado na porta de depuração 9222.")
        except Exception as e:
            messagebox.showerror("Erro ao abrir Edge", f"Não foi possível iniciar o Edge:\n{e}")

    def _abrir_pasta_explorer(self, caminho: str):
        os.makedirs(caminho, exist_ok=True)
        try:
            os.startfile(caminho)
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao abrir pasta:\n{e}")

    def _atualizar_lista_pastas_faltantes(self):
        data_hoje = datetime.now().strftime("%d/%m/%Y")
        faltantes = carregar_pastas_nao_encontradas_hoje(data_hoje)
        self.txt_pastas_faltantes.delete("1.0", tk.END)
        if not faltantes:
            self.txt_pastas_faltantes.insert(tk.END, "Nenhuma pasta pendente registrada hoje.\n")
        else:
            for item in faltantes:
                self.txt_pastas_faltantes.insert(tk.END, f"• {item}\n")

    def _atualizar_lista_words_criados(self):
        """Carrega os caminhos dos Words gerados hoje (checkpoints/*_gerados_DD-MM-YYYY.txt)."""
        if not hasattr(self, "tree_words_criados"):
            return
        for item_id in self.tree_words_criados.get_children():
            self.tree_words_criados.delete(item_id)

        data_hoje = datetime.now().strftime("%d-%m-%Y")
        base_dir = os.path.dirname(os.path.abspath(__file__))
        pastas_cp = (
            os.path.join(base_dir, "checkpoints"),
            os.path.join(base_dir, "checkpoints (TESTE)"),
        )
        vistos = set()
        for pasta_cp in pastas_cp:
            if not os.path.isdir(pasta_cp):
                continue
            try:
                nomes = sorted(os.listdir(pasta_cp))
            except OSError:
                continue
            eh_teste = "(TESTE)" in os.path.basename(pasta_cp).upper()
            for nome in nomes:
                if f"_gerados_{data_hoje}.txt" not in nome.lower():
                    continue
                modulo_tag = nome.split("_gerados_")[0].replace("TESTE - ", "").upper()
                if eh_teste:
                    modulo_tag = f"{modulo_tag} (TESTE)"
                arq_path = os.path.join(pasta_cp, nome)
                try:
                    with open(arq_path, "r", encoding="utf-8", errors="replace") as f:
                        for linha in f:
                            caminho_word = linha.strip()
                            if not caminho_word or caminho_word in vistos:
                                continue
                            vistos.add(caminho_word)
                            nome_arq = os.path.basename(caminho_word)
                            self.tree_words_criados.insert(
                                "",
                                tk.END,
                                values=(modulo_tag, nome_arq, caminho_word),
                            )
                except OSError:
                    continue

    def _abrir_word_selecionado(self, event=None):
        """Abre o Word selecionado com duplo clique."""
        sel = self.tree_words_criados.selection()
        if not sel:
            return
        valores = self.tree_words_criados.item(sel[0], "values") or ()
        if len(valores) < 3:
            return
        caminho_word = str(valores[2]).strip()
        if not caminho_word:
            return
        if not os.path.exists(caminho_word):
            messagebox.showwarning(
                "Arquivo não encontrado",
                f"O arquivo Word não foi localizado no caminho:\n{caminho_word}",
                parent=self.root,
            )
            return
        try:
            os.startfile(caminho_word)
        except Exception as e:
            messagebox.showerror(
                "Erro ao abrir Word",
                f"Não foi possível abrir o arquivo:\n{caminho_word}\n\nDetalhe: {e}",
                parent=self.root,
            )

    def _gerar_planilha_validacao_manual(self):
        """Gera uma planilha local de processos por estado para validação manual."""
        if self.execucao_ativa or (self.worker_thread and self.worker_thread.is_alive()):
            messagebox.showwarning(
                "Execução em andamento",
                "Aguarde a esteira terminar antes de gerar a planilha.",
                parent=self.root,
            )
            return

        if self.validacao_cobertura_ativa:
            return

        if self.extrato_ativo:
            return

        from automacao import gerar_planilha_validacao_manual

        modulo = self.var_modulo.get()
        self.validacao_cobertura_ativa = True
        self.btn_validar_processos.configure(state=tk.DISABLED, text="Gerando planilha...")
        self.btn_iniciar.configure(state=tk.DISABLED)
        self._atualizar_estado_edicao_cobertura()
        self.var_status_geral.set(f"Montando lista de processos para validação manual ({modulo})...")

        def _worker():
            try:
                resultado = gerar_planilha_validacao_manual(
                    modulo=modulo,
                    log_cb=self._log,
                    ambiente_teste=self.var_ambiente_teste.get(),
                )
            except Exception as exc:
                self.root.after(
                    0,
                    lambda erro=exc: self._finalizar_geracao_planilha_validacao(
                        erro=erro,
                    ),
                )
                return

            self.root.after(
                0,
                lambda resultado=resultado: self._finalizar_geracao_planilha_validacao(
                    resultado=resultado,
                ),
            )

        self.validacao_cobertura_thread = threading.Thread(target=_worker, daemon=True)
        self.validacao_cobertura_thread.start()

    def _finalizar_geracao_planilha_validacao(
        self,
        resultado=None,
        erro: Exception = None,
    ):
        self.validacao_cobertura_thread = None
        self.validacao_cobertura_ativa = False
        self.btn_iniciar.configure(state=tk.NORMAL if not self.execucao_ativa else tk.DISABLED)
        self._atualizar_estado_edicao_cobertura()

        if erro is not None:
            self.var_status_geral.set("Falha ao gerar a planilha de validação manual.")
            messagebox.showerror("Erro ao gerar planilha", str(erro), parent=self.root)
            return

        resultado = resultado or {}
        caminho_planilha = resultado.get("caminho_planilha", "")
        total_processos = resultado.get("total_processos", 0)
        total_estados = resultado.get("total_estados", 0)
        total_avisos = resultado.get("total_avisos", 0)

        if not caminho_planilha:
            self.var_status_geral.set("Nenhum processo encontrado para a planilha.")
            messagebox.showinfo(
                "Planilha de validação manual",
                "Nenhum processo foi encontrado nas abas do Diário ou nos relatórios.",
                parent=self.root,
            )
            return

        self.var_status_geral.set("Planilha para validação manual pronta.")
        mensagem = (
            f"{total_processos} processo(s) em {total_estados} aba(s) de estado.\n"
            "A planilha estima o sistema pela UF e não acessa os tribunais."
        )
        if total_avisos:
            mensagem += f"\n\nAtenção: {total_avisos} ocorrência(s) de origem não puderam ser lidas; confira o log."
        mensagem += f"\n\nArquivo: {caminho_planilha}"
        messagebox.showinfo("Planilha pronta", mensagem, parent=self.root)

    def _gerar_extrato_rj_fl(self):
        """Gera o extrato RJ/FL a partir dos relatórios de execução DE HOJE."""
        if self.execucao_ativa or (self.worker_thread and self.worker_thread.is_alive()):
            messagebox.showwarning(
                "Execução em andamento",
                "Aguarde a esteira terminar antes de gerar o extrato.",
                parent=self.root,
            )
            return
        if self.validacao_cobertura_ativa:
            messagebox.showwarning(
                "Geração em andamento",
                "Aguarde a planilha de validação terminar antes de gerar o extrato.",
                parent=self.root,
            )
            return
        if self.extrato_ativo:
            return

        from automacao import gerar_extrato_rj_fl_da_execucao

        ambiente_teste = self.var_ambiente_teste.get()
        self.extrato_ativo = True
        self.btn_extrato_rj_fl.configure(state=tk.DISABLED, text="Gerando extrato...")
        self.var_status_geral.set("Gerando extrato RJ/FL (execução de hoje)...")
        self._log("[EXTRATO] Iniciando geração do extrato RJ/FL da execução de hoje...")

        def _worker():
            try:
                resultado = gerar_extrato_rj_fl_da_execucao(
                    modulos=["RJ", "FL"],
                    log_cb=self._log,
                    ambiente_teste=ambiente_teste,
                )
            except Exception as exc:
                self.root.after(
                    0,
                    lambda erro=exc: self._finalizar_extrato_rj_fl(erro=erro),
                )
                return

            self.root.after(
                0,
                lambda resultado=resultado: self._finalizar_extrato_rj_fl(
                    resultado=resultado
                ),
            )

        self.extrato_thread = threading.Thread(target=_worker, daemon=True)
        self.extrato_thread.start()

    def _finalizar_extrato_rj_fl(self, resultado=None, erro: Exception = None):
        self.extrato_thread = None
        self.extrato_ativo = False
        self.btn_extrato_rj_fl.configure(
            state=tk.NORMAL, text="Gerar extrato RJ/FL (movimentações)"
        )

        if erro is not None:
            self.var_status_geral.set("Falha ao gerar o extrato RJ/FL.")
            self._log(f"[EXTRATO ERRO] {erro}")
            messagebox.showerror("Erro ao gerar extrato", str(erro), parent=self.root)
            return

        resultado = resultado or {}
        caminho = resultado.get("caminho", "")
        if not caminho:
            self.var_status_geral.set("Extrato RJ/FL gerado, mas não foi salvo.")
            messagebox.showinfo(
                "Extrato RJ/FL",
                "O extrato foi gerado, mas não foi possível salvar o arquivo.",
                parent=self.root,
            )
            return

        self.var_status_geral.set("Extrato RJ/FL pronto.")
        self._log(f"[EXTRATO] Arquivo salvo em: {caminho}")
        if messagebox.askyesno(
            "Extrato RJ/FL pronto",
            f"Extrato gerado com sucesso.\n\nArquivo: {caminho}\n\nDeseja abrir a pasta?",
            parent=self.root,
        ):
            self._abrir_pasta_explorer(os.path.dirname(caminho))

    def _limpar_arquivos_controle(self):
        if self.execucao_ativa or self.validacao_cobertura_ativa:
            messagebox.showwarning(
                "Execução em andamento",
                "Aguarde a execução terminar antes de limpar os checkpoints.",
                parent=self.root,
            )
            return
        if not messagebox.askyesno(
            "Confirmar Limpeza",
            "Deseja remover relatórios, evidências de erros e checkpoints de todos os dias?\n\n"
            "Os documentos Word dos clientes serão preservados.",
        ):
            return
        res = limpar_todos_relatorios_diagnosticos_checkpoints()
        self._atualizar_lista_pastas_faltantes()
        self._carregar_checkpoint_cobertura()
        falhas = res.get("falhas") or []
        mensagem = f"{res.get('removidos', 0)} arquivo(s) removido(s)."
        if falhas:
            mensagem += f"\n\n{len(falhas)} arquivo(s) não puderam ser removidos; consulte o log."
            for falha in falhas:
                self._log(f"[LIMPEZA ERRO] {falha['arquivo']}: {falha['erro']}")
            messagebox.showwarning("Limpeza Parcial", mensagem)
        else:
            messagebox.showinfo("Limpeza Concluída", mensagem)

    def _limpar_semana(self):
        if self.execucao_ativa or self.validacao_cobertura_ativa or (self.worker_thread and self.worker_thread.is_alive()):
            messagebox.showwarning(
                "Execução em andamento",
                "Aguarde a execução terminar antes de limpar os dados da semana.",
                parent=self.root,
            )
            return
        if not messagebox.askyesno(
            "Limpar Semana — Começar do Zero",
            "Deseja zerar todos os dados da semana para rodar tudo como 1ª vez?\n\n"
            "Será removido:\n"
            "• Checkpoints e snapshots (RJ, FL e Extrato)\n"
            "• Gravações e cache consolidado do Extrato\n"
            "• Relatórios, logs de erro e diagnósticos\n\n"
            "Preservados: documentos Word dos clientes, pastas mapeadas, receitas, "
            "cache de 2º grau e configurações do Whom.",
            parent=self.root,
        ):
            return
        res = limpar_semana_execucao()
        self.var_modo_inicio.set("zero")
        self._atualizar_lista_pastas_faltantes()
        self._carregar_checkpoint_cobertura()
        falhas = res.get("falhas") or []
        removidos = int(res.get("removidos", 0))
        self.var_status_geral.set("Semana limpa — pronto para rodar do zero.")
        self._log(f"[LIMPAR SEMANA] {removidos} arquivo(s) removido(s); modo ajustado para 'Iniciar do Zero'.")
        mensagem = f"Semana zerada com sucesso ({removidos} arquivo(s) removido(s)).\nModo ajustado para 'Iniciar do Zero'."
        if falhas:
            mensagem += f"\n\n{len(falhas)} arquivo(s) não puderam ser removidos; consulte o log."
            for falha in falhas:
                self._log(f"[LIMPEZA SEMANA ERRO] {falha['arquivo']}: {falha['erro']}")
            messagebox.showwarning("Limpeza Parcial", mensagem, parent=self.root)
        else:
            messagebox.showinfo("Semana Limpa", mensagem, parent=self.root)

    def _limpar_arquivos_antigos(self):
        if not messagebox.askyesno(
            "Confirmar Limpeza de Arquivos Antigos",
            "Remover arquivos com mais de 48 horas das pastas de relatórios e diagnósticos "
            "(incluindo as pastas de teste)?\n\n"
            "Arquivos Word, arquivos recentes, checkpoints e documentos dos clientes serão preservados.",
        ):
            return

        res = limpar_arquivos_antigos_relatorios_diagnosticos()
        mensagem = (
            f"{res.get('removidos', 0)} arquivo(s) antigo(s) removido(s).\n"
            f"{res.get('preservados_word', 0)} arquivo(s) Word preservado(s).\n"
            f"Limite: {res.get('limite', '-')}"
        )
        falhas = res.get("falhas") or []
        if falhas:
            mensagem += f"\n\n{len(falhas)} item(ns) não puderam ser processados; consulte o log."
            for falha in falhas:
                self._log(f"[LIMPEZA ERRO] {falha['arquivo']}: {falha['erro']}")
            messagebox.showwarning("Limpeza Parcial", mensagem)
        else:
            messagebox.showinfo("Limpeza Concluída", mensagem)

    # =========================================================================
    # CALLBACKS INTERATIVOS (THREAD-SAFE VIA EVENTOS)
    # =========================================================================
    def _cb_perguntar_pular_word(self, empresa: str, caminho_rel: str) -> bool:
        resultado = {"pular": True}
        ev = threading.Event()

        def _perguntar():
            resp = messagebox.askretrycancel(
                "Arquivo Word Aberto / Bloqueado",
                f"O relatório do cliente '{empresa}' está aberto por outro usuário.\n\n"
                f"Pasta: {caminho_rel}\n\n"
                "Clique em 'Repetir' após fechar o Word ou 'Cancelar' para pular este cliente.",
            )
            resultado["pular"] = not bool(resp)
            ev.set()

        self.root.after(0, _perguntar)
        ev.wait()
        return resultado["pular"]

    def _cb_aguardar_retomada_2fa(self, mensagem: str):
        if not getattr(self, "_pausa_wd_2fa_ativa", False):
            self._pausa_wd_2fa_ativa = True
            automacao.definir_pausa_humana_watchdog(True)

        def _habilitar():
            self.var_status_geral.set(f"AGUARDANDO 2FA/CAPTCHA: {mensagem}")
            self.btn_retomar_2fa.configure(state=tk.NORMAL)
            try:
                self.root.bell()
            except Exception:
                pass
            popup = getattr(self, "_popup_retomada_2fa", None)
            if popup is not None and popup.winfo_exists():
                popup.lift()
                self._texto_retomada_2fa.configure(text=mensagem)
                return

            popup = tk.Toplevel(self.root)
            popup.title("Intervenção humana necessária")
            popup.resizable(False, False)
            popup.transient(self.root)
            self._popup_retomada_2fa = popup

            ttk.Label(
                popup,
                text=mensagem,
                wraplength=520,
                justify=tk.LEFT,
                padding=16,
            ).pack(fill=tk.X)
            self._texto_retomada_2fa = popup.winfo_children()[0]
            ttk.Button(
                popup,
                text="Retomar automação",
                command=self._confirmar_retomada_2fa,
            ).pack(pady=(0, 14))
            popup.protocol("WM_DELETE_WINDOW", popup.withdraw)

        self.root.after(0, _habilitar)

    def _cb_status_gravacao(self, ativo: bool, chave: str, qtd: int, texto: str):
        def _upd():
            if ativo:
                self.var_status_gravacao.set(f"● {texto}")
                self.btn_finalizar_grav.configure(state=tk.NORMAL)
            else:
                self.var_status_gravacao.set("")
                self.btn_finalizar_grav.configure(state=tk.DISABLED)

        self.root.after(0, _upd)

    def _cb_erro_api_gemini(self, etapa: str, erro: str) -> bool:
        """Exibe erro da API Gemini e pergunta se o usuário deseja seguir sem API."""
        resultado = {"seguir": False}
        ev = threading.Event()

        def _abrir_popup():
            dlg = tk.Toplevel(self.root)
            dlg.title("Erro na API Gemini — Fallback")
            dlg.geometry("660x270")
            dlg.minsize(640, 260)
            dlg.transient(self.root)
            dlg.grab_set()

            try:
                self.root.bell()
            except Exception:
                pass

            corpo = ttk.Frame(dlg, padding=14)
            corpo.pack(fill=tk.BOTH, expand=True)

            ttk.Label(
                corpo,
                text=f"Erro na API Gemini ({etapa})",
                style="Titulo.TLabel",
            ).pack(anchor="w")

            ttk.Label(
                corpo,
                text=(
                    f"Ocorreu uma falha ao consultar a API Gemini:\n{erro[:450]}\n\n"
                    "Deseja seguir a execução sem a API Gemini (usando resumo e palavras-chave locais)?"
                ),
                wraplength=560,
                justify=tk.LEFT,
            ).pack(anchor="w", pady=(8, 14))

            def _responder(seguir: bool):
                resultado["seguir"] = seguir
                if seguir:
                    self.var_usar_ia.set(False)
                elif getattr(self, "stop_event", None) is not None:
                    self.stop_event.set()
                try:
                    dlg.destroy()
                except Exception:
                    pass
                ev.set()

            botoes = ttk.Frame(corpo)
            botoes.pack(fill=tk.X, side=tk.BOTTOM)

            ttk.Button(
                botoes,
                text="Sim, seguir sem API",
                style="Iniciar.TButton",
                command=lambda: _responder(True),
            ).pack(side=tk.LEFT)

            ttk.Button(
                botoes,
                text="Não, parar execução",
                style="Perigo.TButton",
                command=lambda: _responder(False),
            ).pack(side=tk.RIGHT)

            dlg.protocol("WM_DELETE_WINDOW", lambda: _responder(False))

        self.root.after(0, _abrir_popup)
        with automacao.pausar_watchdog_humano():
            ev.wait()
        return resultado["seguir"]

    def _cb_portal_lento_whom(self, dados: dict) -> bool:
        """Pergunta se o usuário deseja continuar aguardando um tribunal lento ou pular para o próximo."""
        resultado = {"continuar": True}
        ev = threading.Event()
        sis = str(dados.get("sistema") or "").upper()
        uf = str(dados.get("uf") or "").upper()
        grau = str(dados.get("grau") or "")
        termo = str(dados.get("termo_busca") or f"{sis} {uf}")
        decorrido = int(dados.get("decorrido") or 60)

        def _abrir_popup():
            dlg = tk.Toplevel(self.root)
            dlg.title(f"Tribunal lento — {sis} {uf}")
            dlg.geometry("580x240")
            dlg.transient(self.root)
            dlg.grab_set()

            try:
                self.root.bell()
            except Exception:
                pass

            corpo = ttk.Frame(dlg, padding=14)
            corpo.pack(fill=tk.BOTH, expand=True)

            ttk.Label(
                corpo,
                text=f"{termo} está demorando para carregar ({decorrido}s)",
                style="Titulo.TLabel",
            ).pack(anchor="w")

            ttk.Label(
                corpo,
                text=(
                    f"O portal de {sis} {uf} ({grau}ºG) ainda não terminou de carregar.\n\n"
                    "Deseja continuar aguardando mais tempo ou pular este tribunal agora e ir para o próximo?\n"
                    "(Se pular, os processos dele ficam pendentes no checkpoint para a próxima execução.)"
                ),
                wraplength=540,
                justify=tk.LEFT,
            ).pack(anchor="w", pady=(8, 14))

            def _responder(continuar: bool):
                resultado["continuar"] = continuar
                try:
                    dlg.destroy()
                except Exception:
                    pass
                ev.set()

            botoes = ttk.Frame(corpo)
            botoes.pack(fill=tk.X, side=tk.BOTTOM)

            ttk.Button(
                botoes,
                text="Continuar aguardando (+90s)",
                style="Iniciar.TButton",
                command=lambda: _responder(True),
            ).pack(side=tk.LEFT)

            ttk.Button(
                botoes,
                text="Pular para o próximo tribunal",
                style="Perigo.TButton",
                command=lambda: _responder(False),
            ).pack(side=tk.RIGHT)

            dlg.protocol("WM_DELETE_WINDOW", lambda: _responder(True))

        self.root.after(0, _abrir_popup)
        with automacao.pausar_watchdog_humano():
            ev.wait()
        if resultado["continuar"]:
            automacao.estender_limite_watchdog_atual(95.0)
        return resultado["continuar"]

    def _cb_solicitar_busca_whom(self, info: dict) -> dict:
        resposta = {"acao": "pular", "termo": ""}
        ev = threading.Event()

        def _abrir_popup():
            sistema = str(info.get("sistema") or "-").upper()
            uf = str(info.get("uf") or "-").upper()
            grau = str(info.get("grau") or "-")
            termo_inicial = str(info.get("termo_busca") or "")
            tentativas = int(info.get("tentativas") or 6)

            dlg = tk.Toplevel(self.root)
            dlg.title("Corrigir busca do Whom")
            dlg.geometry("560x260")
            dlg.transient(self.root)
            dlg.grab_set()

            try:
                self.root.bell()
            except Exception:
                pass

            corpo = ttk.Frame(dlg, padding=14)
            corpo.pack(fill=tk.BOTH, expand=True)
            ttk.Label(
                corpo,
                text=f"{sistema} {uf} — {grau}º Grau",
                style="Titulo.TLabel",
            ).pack(anchor="w")
            ttk.Label(
                corpo,
                text=(
                    f"Nenhuma opção apareceu após {tentativas} tentativas. "
                    "Informe a grafia correta como aparece no Whom. A correção será salva para este sistema, UF e grau."
                ),
                wraplength=520,
                justify=tk.LEFT,
            ).pack(anchor="w", pady=(8, 10))

            var_termo = tk.StringVar(value=termo_inicial)
            entrada = ttk.Entry(corpo, textvariable=var_termo)
            entrada.pack(fill=tk.X, pady=(0, 12))
            entrada.focus_set()
            entrada.selection_range(0, tk.END)

            botoes = ttk.Frame(corpo)
            botoes.pack(fill=tk.X)

            def _responder(acao: str):
                termo = var_termo.get().strip()
                if acao == "salvar" and not termo:
                    messagebox.showwarning(
                        "Grafia obrigatória",
                        "Digite a grafia correta do tribunal antes de salvar.",
                        parent=dlg,
                    )
                    entrada.focus_set()
                    return
                resposta["acao"] = acao
                resposta["termo"] = termo
                dlg.destroy()
                ev.set()

            ttk.Button(
                botoes,
                text="Salvar e tentar novamente",
                style="Iniciar.TButton",
                command=lambda: _responder("salvar"),
            ).pack(side=tk.LEFT, padx=(0, 6))
            ttk.Button(
                botoes,
                text="Não tem esse tribunal",
                command=lambda: _responder("ausente"),
            ).pack(side=tk.LEFT, padx=6)
            ttk.Button(
                botoes,
                text="Pular",
                command=lambda: _responder("pular"),
            ).pack(side=tk.RIGHT)

            dlg.protocol("WM_DELETE_WINDOW", lambda: _responder("pular"))

        self.root.after(0, _abrir_popup)
        with automacao.pausar_watchdog_humano():
            ev.wait()
        return resposta

    def _cb_coletar_xpath_pdf(self, info: dict) -> dict:
        """Callback para coletar XPath do botão de download do PDF quando o padrão falha."""
        resposta = {"xpath": ""}
        ev = threading.Event()

        def _abrir_popup():
            sistema = str(info.get("sistema") or "-").upper()
            uf = str(info.get("uf") or "-").upper()
            grau = str(info.get("grau") or "-")
            cliente = info.get("cliente", "")
            num_proc = info.get("numero_processo", "")

            dlg = tk.Toplevel(self.root)
            dlg.title(f"Coletar XPath Download PDF — {sistema} {uf} ({grau}º Grau)")
            dlg.geometry("700x400")
            dlg.transient(self.root)
            dlg.grab_set()

            try:
                self.root.bell()
            except Exception:
                pass

            corpo = ttk.Frame(dlg, padding=14)
            corpo.pack(fill=tk.BOTH, expand=True)

            ttk.Label(
                corpo,
                text=f"{sistema} {uf} — {grau}º Grau",
                style="Titulo.TLabel",
            ).pack(anchor="w")

            ttk.Label(
                corpo,
                text=(
                    f"Cliente: {cliente} | Processo: {num_proc}\n\n"
                    "O XPath padrão para download do PDF falhou.\n"
                    "1. No navegador, clique com botão direito no botão/link de download do PDF\n"
                    "2. Selecione 'Inspecionar' para abrir o DevTools\n"
                    "3. No DevTools, clique com botão direito no elemento → Copy → Copy XPath (ou Copy outerHTML)\n"
                    "4. Cole o XPath ou o HTML externo abaixo (será salvo automaticamente)"
                ),
                wraplength=660,
                justify=tk.LEFT,
            ).pack(anchor="w", pady=(8, 10))

            var_xpath = tk.StringVar()
            entrada = ttk.Entry(corpo, textvariable=var_xpath)
            entrada.pack(fill=tk.X, pady=(0, 12))
            entrada.focus_set()

            botoes = ttk.Frame(corpo)
            botoes.pack(fill=tk.X)

            def _responder(acao: str):
                xpath = var_xpath.get().strip()
                if acao == "salvar" and not xpath:
                    messagebox.showwarning(
                        "XPath obrigatório",
                        "Cole o XPath do botão de download antes de salvar.",
                        parent=dlg,
                    )
                    entrada.focus_set()
                    return
                resposta["xpath"] = xpath
                dlg.destroy()
                ev.set()

            ttk.Button(
                botoes,
                text="Salvar e tentar novamente",
                style="Iniciar.TButton",
                command=lambda: _responder("salvar"),
            ).pack(side=tk.LEFT, padx=(0, 6))
            ttk.Button(
                botoes,
                text="Pular este PDF",
                command=lambda: _responder("pular"),
            ).pack(side=tk.RIGHT)

            dlg.protocol("WM_DELETE_WINDOW", lambda: _responder("pular"))

        self.root.after(0, _abrir_popup)
        with automacao.pausar_watchdog_humano():
            ev.wait()
        return resposta

    def _cb_solicitar_pasta_cliente(self, empresa: str, cnpj: str, modulo: str) -> str:
        """Popup para o usuário localizar manualmente a pasta de um cliente não encontrado na rede."""
        resultado = {"caminho": ""}
        ev = threading.Event()

        def _abrir_popup():
            dlg = tk.Toplevel(self.root)
            dlg.title(f"Pasta do Cliente Não Encontrada — {modulo}")
            dlg.geometry("620x250")
            dlg.transient(self.root)
            dlg.grab_set()

            try:
                self.root.bell()
            except Exception:
                pass

            corpo = ttk.Frame(dlg, padding=14)
            corpo.pack(fill=tk.BOTH, expand=True)

            ttk.Label(
                corpo,
                text=f"Pasta não localizada automaticamente ({modulo})",
                style="Titulo.TLabel",
            ).pack(anchor="w")

            ttk.Label(
                corpo,
                text=(
                    f"Cliente: {empresa}\n"
                    f"CPF/CNPJ: {cnpj or 'N/I'}\n\n"
                    "Selecione a pasta do cliente na rede (o caminho ficará salvo para não pedir novamente)."
                ),
                wraplength=580,
                justify=tk.LEFT,
            ).pack(anchor="w", pady=(8, 12))

            var_sel = tk.StringVar(value="")
            linha_dir = ttk.Frame(corpo)
            linha_dir.pack(fill=tk.X, pady=(0, 12))
            ttk.Entry(linha_dir, textvariable=var_sel, state="readonly").pack(
                side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6)
            )

            def _escolher():
                base_ini = servicos_compartilhados.CAMINHO_PROCESSOS_BASE
                if not base_ini or not os.path.isdir(base_ini):
                    base_ini = os.path.dirname(os.path.abspath(__file__))
                pasta = filedialog.askdirectory(
                    parent=dlg,
                    title=f"Selecione a pasta do cliente: {empresa}",
                    initialdir=base_ini,
                )
                if pasta:
                    var_sel.set(pasta)

            ttk.Button(linha_dir, text="Procurar Pasta...", command=_escolher).pack(side=tk.RIGHT)

            botoes = ttk.Frame(corpo)
            botoes.pack(fill=tk.X, pady=(4, 0))

            def _confirmar():
                caminho = var_sel.get().strip()
                if not caminho or not os.path.isdir(caminho):
                    messagebox.showwarning(
                        "Pasta obrigatória",
                        "Selecione uma pasta válida ou clique em 'Pular Cliente'.",
                        parent=dlg,
                    )
                    return
                resultado["caminho"] = caminho
                dlg.destroy()
                ev.set()

            def _pular():
                resultado["caminho"] = ""
                dlg.destroy()
                ev.set()

            ttk.Button(botoes, text="Salvar e Continuar", command=_confirmar).pack(side=tk.LEFT)
            ttk.Button(botoes, text="Pular Cliente", command=_pular).pack(side=tk.RIGHT)
            dlg.protocol("WM_DELETE_WINDOW", _pular)

        self.root.after(0, _abrir_popup)
        with automacao.pausar_watchdog_humano():
            ev.wait()
        return resultado["caminho"]

    def _carregar_preferencias_ui(self):
        if not os.path.exists(self._arquivo_prefs_ui):
            return
        try:
            with open(self._arquivo_prefs_ui, "r", encoding="utf-8") as f:
                prefs = json.load(f) or {}
            if prefs.get("modulo") in ("RJ", "FL", "AGRO", "EXTRATO"):
                self.var_modulo.set(prefs["modulo"])
            if isinstance(prefs.get("rodar_todos_dias"), bool):
                self.var_rodar_todos_dias.set(prefs["rodar_todos_dias"])
            if isinstance(prefs.get("filtros_sistemas"), dict):
                for s, var in self.vars_filtro_sistemas.items():
                    if s in prefs["filtros_sistemas"]:
                        var.set(bool(prefs["filtros_sistemas"][s]))
            if prefs.get("filtro_uf"):
                self.var_filtro_uf.set(str(prefs["filtro_uf"]))
            if isinstance(prefs.get("agrupar_sistema"), bool):
                self.var_agrupar_sistema.set(prefs["agrupar_sistema"])
            if prefs.get("modo_inicio") in ("zero", "checkpoint", "reprocessar_erros", "apagar_recomecar", "primeira_vez_hoje"):
                self.var_modo_inicio.set(prefs["modo_inicio"])
            for chave, var in (
                ("ambiente_teste", self.var_ambiente_teste),
                ("um_por_estado", self.var_um_por_estado),
                ("usar_ia", self.var_usar_ia),
                ("somente_pasta_nova", self.var_somente_pasta_nova),
                ("forcar_instaveis", self.var_forcar_instaveis),
            ):
                if isinstance(prefs.get(chave), bool):
                    var.set(prefs[chave])
            if prefs.get("modo_cloudflare") in ("PAUSAR", "PULAR"):
                self.var_modo_cloudflare.set(prefs["modo_cloudflare"])
            if prefs.get("caminho_cluster"):
                self.var_caminho_cluster.set(str(prefs["caminho_cluster"]))
            if prefs.get("caminho_modelo_agro"):
                self.var_caminho_modelo_agro.set(str(prefs["caminho_modelo_agro"]))
            if prefs.get("caminho_planilha_extrato"):
                self.var_caminho_planilha_extrato.set(str(prefs["caminho_planilha_extrato"]))
            if prefs.get("fonte_extrato"):
                self.var_fonte_extrato.set(str(prefs["fonte_extrato"]))
            if isinstance(prefs.get("rascunho_outlook_extrato"), bool):
                self.var_rascunho_outlook_extrato.set(prefs["rascunho_outlook_extrato"])
            if isinstance(prefs.get("extrato_incluir_rj_fl"), bool):
                self.var_extrato_incluir_rj_fl.set(prefs["extrato_incluir_rj_fl"])
            if isinstance(prefs.get("extrato_incluir_gestao"), bool):
                self.var_extrato_incluir_gestao.set(prefs["extrato_incluir_gestao"])
        except Exception:
            pass

    def _salvar_preferencias_ui(self):
        try:
            prefs = {
                "modulo": self.var_modulo.get(),
                "rodar_todos_dias": bool(self.var_rodar_todos_dias.get()),
                "filtros_sistemas": {s: bool(v.get()) for s, v in self.vars_filtro_sistemas.items()},
                "filtro_uf": self.var_filtro_uf.get(),
                "agrupar_sistema": bool(self.var_agrupar_sistema.get()),
                "modo_inicio": self.var_modo_inicio.get(),
                "ambiente_teste": bool(self.var_ambiente_teste.get()),
                "um_por_estado": bool(self.var_um_por_estado.get()),
                "usar_ia": bool(self.var_usar_ia.get()),
                "somente_pasta_nova": bool(self.var_somente_pasta_nova.get()),
                "forcar_instaveis": bool(self.var_forcar_instaveis.get()),
                "modo_cloudflare": self.var_modo_cloudflare.get(),
                "caminho_cluster": self.var_caminho_cluster.get(),
                "caminho_modelo_agro": self.var_caminho_modelo_agro.get(),
                "caminho_planilha_extrato": self.var_caminho_planilha_extrato.get(),
                "fonte_extrato": self.var_fonte_extrato.get(),
                "rascunho_outlook_extrato": bool(self.var_rascunho_outlook_extrato.get()),
                "extrato_incluir_rj_fl": bool(self.var_extrato_incluir_rj_fl.get()),
                "extrato_incluir_gestao": bool(self.var_extrato_incluir_gestao.get()),
            }
            with open(self._arquivo_prefs_ui, "w", encoding="utf-8") as f:
                json.dump(prefs, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _ao_fechar_janela(self):
        self._salvar_preferencias_ui()
        self.root.destroy()

    def _executar_carga_inicial_pastas_novas(self):
        if self.execucao_ativa or (self.worker_thread and self.worker_thread.is_alive()):
            messagebox.showwarning(
                "Execução em andamento",
                "Aguarde a esteira terminar antes de executar a carga inicial.",
                parent=self.root,
            )
            return
        if not messagebox.askyesno(
            "Carga Inicial — Pastas Novas",
            "Isso vai apenas COPIAR o último Word oficial de cada cliente do Diário (RJ e FL) "
            "para as novas pastas organizadas, sem alterar, mover ou apagar nada nas pastas originais.\n\n"
            "Arquivos que já existirem nas pastas novas não serão sobrescritos.\n\n"
            "Deseja continuar?",
            parent=self.root,
        ):
            return

        self.btn_carga_inicial_pastas.configure(state=tk.DISABLED, text="Copiando...")
        self.var_status_geral.set("Executando carga inicial (cópia segura) para as pastas novas...")

        def _worker():
            try:
                res = servicos_compartilhados.migrar_ultimo_word_clientes_para_pasta_organizada(
                    modulos=("RJ", "FL"),
                    sobrescrever_existente=False,
                    log_cb=self._log,
                )
                self.root.after(0, lambda r=res: _finalizar(res=r))
            except Exception as exc:
                self.root.after(0, lambda e=exc: _finalizar(erro=e))

        def _finalizar(res=None, erro=None):
            self.btn_carga_inicial_pastas.configure(state=tk.NORMAL, text="📥 Carga Inicial (Pastas Novas)")
            if erro is not None:
                self.var_status_geral.set("Falha na carga inicial.")
                messagebox.showerror("Erro na Carga Inicial", str(erro), parent=self.root)
                return
            self.var_status_geral.set(
                f"Carga inicial concluída: {res['copiados']} copiado(s), {res['ja_existentes']} já existente(s)."
            )
            messagebox.showinfo(
                "Carga Inicial Concluída",
                f"• Clientes verificados: {res['total_clientes']}\n"
                f"• Words copiados para a pasta nova: {res['copiados']}\n"
                f"• Já existentes na pasta nova (mantidos): {res['ja_existentes']}\n"
                f"• Sem pasta localizada: {res['sem_pasta']}\n"
                f"• Sem Word na pasta original: {res['sem_word']}\n"
                f"• Erros: {res['erros']}",
                parent=self.root,
            )

        threading.Thread(target=_worker, daemon=True).start()

    def _reprocessar_erros_hoje(self):
        if self.execucao_ativa or (self.worker_thread and self.worker_thread.is_alive()):
            return
        self.var_modo_inicio.set("reprocessar_erros")
        self._iniciar_execucao()

    def _iniciar_todas_menos_agro(self):
        self._iniciar_execucao(executar_todas_menos_agro=True)

    # =========================================================================
    # CONTROLE DA EXECUÇÃO
    # =========================================================================
    def _iniciar_execucao(self, executar_todas_menos_agro: bool = False):
        if self.validacao_cobertura_ativa:
            return
        if self.worker_thread and self.worker_thread.is_alive():
            return

        modulo = self.var_modulo.get()
        if executar_todas_menos_agro:
            _inc_gestao_lote = bool(self.var_extrato_incluir_gestao.get())
            _plan_ext_lote = self.var_caminho_planilha_extrato.get().strip()
            if _inc_gestao_lote:
                if not _plan_ext_lote:
                    messagebox.showwarning("Planilha Obrigatória", "Selecione a planilha da Gestão (.xlsx) para gerar também o Extrato ou desmarque 'Extrato da Gestão'.")
                    return
                if not os.path.exists(_plan_ext_lote):
                    messagebox.showwarning("Planilha Não Encontrada", f"A planilha da Gestão informada não existe:\n{_plan_ext_lote}")
                    return

        elif modulo == "AGRO":
            if not self.var_caminho_cluster.get().strip():
                messagebox.showwarning("Cluster Obrigatório", "Selecione a planilha Cluster (.xlsx) antes de iniciar o AGRO.")
                return
            if not self.var_caminho_modelo_agro.get().strip():
                messagebox.showwarning("Modelo Word Obrigatório", "Selecione o arquivo Modelo Word (.docx) antes de iniciar o AGRO.")
                return
        elif modulo == "EXTRATO":
            _inc_rj_fl = bool(self.var_extrato_incluir_rj_fl.get())
            _inc_gestao = bool(self.var_extrato_incluir_gestao.get())
            if not _inc_rj_fl and not _inc_gestao:
                messagebox.showwarning("Seleção Obrigatória", "Marque pelo menos uma opção: Extrato RJ e FL ou Extrato da Gestão.")
                return
            _plan_ext = self.var_caminho_planilha_extrato.get().strip()
            if _inc_gestao:
                if not _plan_ext:
                    messagebox.showwarning("Planilha Obrigatória", "Selecione a planilha da Gestão (.xlsx) ou desmarque 'Extrato da Gestão'.")
                    return
                if not os.path.exists(_plan_ext):
                    messagebox.showwarning("Planilha Não Encontrada", f"O arquivo informado não existe:\n{_plan_ext}")
                    return

        self.stop_event.clear()
        self.pause_event.clear()
        self.retomar_event.clear()
        self.finalizar_gravacao_event.clear()

        self.txt_log.delete("1.0", tk.END)
        self._log(f"[VERSÃO] Executando código: {VERSAO_ESTEIRA}")
        self.progress.set(0)
        self.var_kpi_progresso.set("0 / 0")
        self.var_kpi_sucessos.set("0")
        self.var_kpi_erros_proc.set("0")
        self.var_kpi_pertinentes.set("0")
        self.var_kpi_erros.set("0")
        self.var_status_geral.set(
            "Iniciando todas as esteiras (RJ → FL → Extrato)..."
            if executar_todas_menos_agro
            else f"Iniciando esteira ({modulo})..."
        )

        self._salvar_preferencias_ui()
        self._interrupcao_forcada_cliques = 0
        self.btn_iniciar.configure(state=tk.DISABLED)
        self.btn_rodar_todas_sem_agro.configure(state=tk.DISABLED)
        self.btn_reprocessar_hoje.configure(state=tk.DISABLED)
        self.btn_limpar_semana.configure(state=tk.DISABLED)
        self.btn_pausar.configure(state=tk.NORMAL, text="⏸ Pausar")
        self.btn_parar.configure(state=tk.NORMAL)
        self.execucao_ativa = True
        self._atualizar_estado_edicao_cobertura()

        aba_sel = self.var_aba_diario.get()
        aba_forcada = None if aba_sel.startswith("(Automática") else aba_sel
        usar_ia = self.var_usar_ia.get()

        kwargs = {
            "modulo": modulo,
            "aba_diario": aba_forcada,
            "modo_inicio": self.var_modo_inicio.get(),
            "ambiente_teste": self.var_ambiente_teste.get(),
            "somente_pasta_nova": self.var_somente_pasta_nova.get(),
            "um_por_estado": self.var_um_por_estado.get(),
            "apagar_ao_final": self.var_apagar_final.get(),
            "modo_cloudflare": self.var_modo_cloudflare.get(),
            "filtros_sistemas": [s for s, var in self.vars_filtro_sistemas.items() if var.get()],
            "filtro_uf": self.var_filtro_uf.get(),
            "agrupar_por_sistema": self.var_agrupar_sistema.get(),
            "stop_event": self.stop_event,
            "pause_event": self.pause_event,
            "retomar_event": self.retomar_event,
            "finalizar_gravacao_event": self.finalizar_gravacao_event,
            "log_cb": self._log,
            "progresso_cb": self._atualizar_progresso,
            "perguntar_pular_cb": self._cb_perguntar_pular_word,
            "aguardar_retomada_cb": self._cb_aguardar_retomada_2fa,
            "status_gravacao_cb": self._cb_status_gravacao,
            "forcar_indisponiveis": self.var_forcar_instaveis.get(),
            "rodar_todos_dias": self.var_rodar_todos_dias.get(),
            "revisar_pdf_cb": self._cb_revisar_pdf_rj_fl,
            "revisar_scans_cb": self._cb_revisar_scans,
        }

        def _run():
            try:
                ia_google = getattr(servicos_compartilhados, "ia_google", None)
                if ia_google is not None:
                    ia_google.configurar_ia_habilitada(usar_ia)

                if executar_todas_menos_agro:
                    self._log("\n" + "=" * 68)
                    self._log("[LOTE COMPLETO] Iniciando sequência: 1/3 RJ → 2/3 FL → 3/3 Extrato")
                    self._log("=" * 68)

                    self.root.after(0, lambda: self.var_status_geral.set("▶ [1/3] Rodando esteira RJ..."))
                    self._log("\n[ETAPA 1/3] Executando módulo RJ...")
                    res_rj = executar_esteira_rj(**{**kwargs, "modulo": "RJ", "gerar_extrato_pos": False})
                    if self.stop_event.is_set() or (res_rj or {}).get("interrompido"):
                        res = {
                            "fluxo_lote": "TODAS_MENOS_AGRO",
                            "interrompido": True,
                            "res_rj": res_rj or {},
                            "res_fl": {},
                            "res_extrato": {},
                        }
                    else:
                        self.root.after(0, lambda: self.var_status_geral.set("▶ [2/3] Rodando esteira FL..."))
                        self._log("\n[ETAPA 2/3] Executando módulo FL...")
                        res_fl = executar_esteira_fl(**{**kwargs, "modulo": "FL", "gerar_extrato_pos": False})
                        if self.stop_event.is_set() or (res_fl or {}).get("interrompido"):
                            res = {
                                "fluxo_lote": "TODAS_MENOS_AGRO",
                                "interrompido": True,
                                "res_rj": res_rj or {},
                                "res_fl": res_fl or {},
                                "res_extrato": {},
                            }
                        else:
                            self.root.after(0, lambda: self.var_status_geral.set("▶ [3/3] Gerando Extrato (RJ e FL + RJ principal)..."))
                            self._log("\n[ETAPA 3/3] Executando Extrato (RJ e FL + RJ principal)...")
                            fonte_sel = self.var_fonte_extrato.get().split(" ")[0].strip().lower()
                            plan_lote = self.var_caminho_planilha_extrato.get().strip()
                            inc_gestao_lote = bool(self.var_extrato_incluir_gestao.get() and plan_lote and os.path.exists(plan_lote))
                            res_ext = executar_extrato_gestao(
                                caminho_planilha=plan_lote if inc_gestao_lote else "",
                                fonte_modo=fonte_sel,
                                dias_janela=3,
                                horas_word_recente=72.0,
                                abrir_outlook=bool(self.var_rascunho_outlook_extrato.get()),
                                ambiente_teste=self.var_ambiente_teste.get(),
                                filtros_sistemas=[s for s, var in self.vars_filtro_sistemas.items() if var.get()],
                                filtro_uf=self.var_filtro_uf.get(),
                                incluir_rj_fl=True,
                                incluir_gestao=inc_gestao_lote,
                                modo_inicio=self.var_modo_inicio.get(),
                                stop_event=self.stop_event,
                                pause_event=self.pause_event,
                                retomar_event=self.retomar_event,
                                log_cb=self._log,
                                progresso_cb=self._atualizar_progresso,
                                aguardar_retomada_cb=self._cb_aguardar_retomada_2fa,
                                contadores_cb=self._atualizar_contadores,
                            )
                            tot_comb = (
                                int((res_rj or {}).get("total", 0))
                                + int((res_fl or {}).get("total", 0))
                                + int((res_ext or {}).get("total", 0))
                            )
                            suc_comb = {}
                            suc_comb.update((res_rj or {}).get("sucessos") or {})
                            suc_comb.update((res_fl or {}).get("sucessos") or {})
                            pastas_comb = list((res_rj or {}).get("pastas_nao_encontradas") or []) + list((res_fl or {}).get("pastas_nao_encontradas") or [])
                            res = {
                                "fluxo_lote": "TODAS_MENOS_AGRO",
                                "interrompido": bool((res_ext or {}).get("interrompido")),
                                "res_rj": res_rj or {},
                                "res_fl": res_fl or {},
                                "res_extrato": res_ext or {},
                                "total": tot_comb,
                                "sucessos": suc_comb,
                                "pastas_nao_encontradas": pastas_comb,
                                "caminho_html": (res_ext or {}).get("caminho_html", ""),
                                "caminho_xlsx": (res_ext or {}).get("caminho_xlsx", ""),
                                "caminho_relatorio": (res_rj or {}).get("caminho_relatorio") or (res_fl or {}).get("caminho_relatorio") or "",
                            }
                elif modulo == "AGRO":
                    venc_sel = self.var_vencimento_agro.get().split(" ")[0]
                    res = executar_esteira_agro(
                        caminho_cluster=self.var_caminho_cluster.get(),
                        caminho_modelo_docx=self.var_caminho_modelo_agro.get(),
                        filtro_vencimento=venc_sel,
                        modo_inicio=self.var_modo_inicio.get(),
                        ambiente_teste=self.var_ambiente_teste.get(),
                        modo_cloudflare=self.var_modo_cloudflare.get(),
                        filtros_sistemas=[s for s, var in self.vars_filtro_sistemas.items() if var.get()],
                        filtro_uf=self.var_filtro_uf.get(),
                        forcar_indisponiveis=self.var_forcar_instaveis.get(),
                        stop_event=self.stop_event,
                        pause_event=self.pause_event,
                        retomar_event=self.retomar_event,
                        log_cb=self._log,
                        progresso_cb=self._atualizar_progresso,
                        aguardar_retomada_cb=self._cb_aguardar_retomada_2fa,
                        revisar_ctrs_cb=self._cb_revisar_ctrs_agro,
                        servicos=servicos_compartilhados,
                    )
                elif modulo == "EXTRATO":
                    fonte_sel = self.var_fonte_extrato.get().split(" ")[0].strip().lower()
                    res = executar_extrato_gestao(
                        caminho_planilha=self.var_caminho_planilha_extrato.get().strip(),
                        fonte_modo=fonte_sel,
                        dias_janela=3,
                        horas_word_recente=72.0,
                        abrir_outlook=bool(self.var_rascunho_outlook_extrato.get()),
                        ambiente_teste=self.var_ambiente_teste.get(),
                        filtros_sistemas=[s for s, var in self.vars_filtro_sistemas.items() if var.get()],
                        filtro_uf=self.var_filtro_uf.get(),
                        incluir_rj_fl=bool(self.var_extrato_incluir_rj_fl.get()),
                        incluir_gestao=bool(self.var_extrato_incluir_gestao.get()),
                        modo_inicio=self.var_modo_inicio.get(),
                        stop_event=self.stop_event,
                        pause_event=self.pause_event,
                        retomar_event=self.retomar_event,
                        log_cb=self._log,
                        progresso_cb=self._atualizar_progresso,
                        aguardar_retomada_cb=self._cb_aguardar_retomada_2fa,
                        contadores_cb=self._atualizar_contadores,
                    )
                else:
                    fn = executar_esteira_fl if modulo == "FL" else executar_esteira_rj
                    res = fn(**kwargs)
                self.root.after(0, lambda: self._ao_finalizar_execucao(res))
            except Exception as e:
                descricao_erro = f"{type(e).__name__}: {e!r}"
                traceback_erro = traceback.format_exc()
                mensagem_erro = f"[ERRO FATAL] {descricao_erro}\n{traceback_erro}"
                print(mensagem_erro)
                self._log(mensagem_erro)
                self.root.after(
                    0,
                    lambda erro=descricao_erro: self._ao_finalizar_execucao({
                        "interrompido": True,
                        "erro": erro,
                    }),
                )

        self.worker_thread = threading.Thread(target=_run, daemon=True)
        self.worker_thread.start()

    def _ao_finalizar_execucao(self, resultado: dict):
        self.execucao_ativa = False
        self._interrupcao_forcada_cliques = 0
        self.btn_iniciar.configure(state=tk.NORMAL)
        self.btn_rodar_todas_sem_agro.configure(state=tk.NORMAL)
        self.btn_reprocessar_hoje.configure(state=tk.NORMAL)
        self.btn_limpar_semana.configure(state=tk.NORMAL)
        self.btn_pausar.configure(state=tk.DISABLED, text="⏸ Pausar")
        self.btn_retomar_2fa.configure(state=tk.DISABLED)
        self.btn_finalizar_grav.configure(state=tk.DISABLED)
        self.btn_parar.configure(state=tk.DISABLED)
        self.var_status_gravacao.set("")
        self._atualizar_estado_edicao_cobertura()
        self._atualizar_lista_words_criados()

        erro = resultado.get("erro")
        if erro:
            self.var_status_geral.set(f"Falha na execução: {erro}")
            messagebox.showerror(
                "Erro na execução",
                f"{erro}\n\nO traceback completo foi registrado no console e no log da interface.",
                parent=self.root,
            )
            return

        self._atualizar_lista_pastas_faltantes()

        if resultado.get("interrompido"):
            self.var_status_geral.set("Execução interrompida pelo usuário ou falha (progresso salvo no Checkpoint).")
            return

        tot = resultado.get("total", 0)
        qtd_suc = len(resultado.get("sucessos") or {})
        self.progress.set(1.0 if tot > 0 else 0.0)
        self.var_kpi_progresso.set(f"{tot} / {tot}")
        self.var_kpi_pertinentes.set(str(qtd_suc))
        self.var_kpi_erros.set(str(len(resultado.get("pastas_nao_encontradas") or [])))

        if resultado.get("fluxo_lote") == "TODAS_MENOS_AGRO":
            r_rj = resultado.get("res_rj") or {}
            r_fl = resultado.get("res_fl") or {}
            r_ex = resultado.get("res_extrato") or {}
            self.var_status_geral.set(
                f"Sequência concluída! RJ ({r_rj.get('total', 0)}) + FL ({r_fl.get('total', 0)}) + Extrato ({r_ex.get('total', 0)})."
            )
            messagebox.showinfo(
                "Todas as Esteiras Concluídas (menos AGRO)",
                f"Execução sequencial finalizada!\n\n"
                f"• RJ: {r_rj.get('total', 0)} processo(s) | {len(r_rj.get('sucessos') or {})} cliente(s) alterado(s)\n"
                f"• FL: {r_fl.get('total', 0)} processo(s) | {len(r_fl.get('sucessos') or {})} cliente(s) alterado(s)\n"
                f"• Extrato (RJ e FL + RJ principal): {r_ex.get('total', 0)} processo(s)\n\n"
                f"Extrato HTML: {resultado.get('caminho_html') or '-'}\n"
                f"Extrato Excel: {resultado.get('caminho_xlsx') or '-'}",
                parent=self.root,
            )
        elif self.var_modulo.get() == "AGRO":
            qtd_pend = len(resultado.get("pendentes_preparo") or [])
            self.var_status_geral.set(
                f"AGRO Concluído! {tot} cliente(s) | {qtd_suc} relatório(s) Word gerado(s) | {qtd_pend} pendente(s) de preparo."
            )
            messagebox.showinfo(
                "Esteira AGRO Concluída",
                f"Processamento AGRO finalizado!\n\n"
                f"• Clientes filtrados: {tot}\n"
                f"• Relatórios Word gerados: {qtd_suc}\n"
                f"• Clientes/Processos pulados p/ preparo manual: {qtd_pend}\n\n"
                f"Relatório final (CPFs, Processos e Estados) salvo em:\n{resultado.get('caminho_relatorio', '')}",
            )
        elif self.var_modulo.get() == "EXTRATO":
            caminho_html = resultado.get("caminho_html", "")
            rascunho_ok = resultado.get("rascunho_outlook", False)
            self.var_status_geral.set(
                f"Extrato Gestão Concluído! {tot} processo(s) processado(s)."
            )
            messagebox.showinfo(
                "Extrato Gestão Concluído",
                f"Extrato Gestão (últimos 3 dias) finalizado!\n\n"
                f"• Processos no extrato: {tot}\n"
                f"• Rascunho no Outlook: {'Aberto com HTML anexado' if rascunho_ok else 'Não aberto / desabilitado'}\n\n"
                f"Planilha web interativa salva em:\n{caminho_html}",
            )
        else:
            qtd_pastas = len(resultado.get("pastas_nao_encontradas") or [])
            if tot == 0:
                self.var_status_geral.set("Nenhum processo foi consultado; confira filtros, pastas e checkpoint.")
                messagebox.showwarning(
                    "Nenhum processo consultado",
                    "A execução terminou sem consultar processos.\n\n"
                    "Confira os filtros de sistema, o modo de checkpoint e as pastas dos clientes.\n"
                    f"Relatório salvo em:\n{resultado.get('caminho_relatorio', '')}",
                )
                return
            self.var_status_geral.set(
                f"Concluído! {tot} processo(s) | {qtd_suc} cliente(s) atualizado(s) | {qtd_pastas} pasta(s) pendente(s)."
            )
            resumo_ia = str(resultado.get("resumo_executivo_ia") or "").strip()
            bloco_ia = f"\n\nResumo Executivo (IA):\n{resumo_ia}" if resumo_ia else ""
            messagebox.showinfo(
                "Esteira Concluída",
                f"Processamento finalizado!\n\n"
                f"• Processos analisados: {tot}\n"
                f"• Clientes com alterações: {qtd_suc}\n"
                f"• Pastas não encontradas (pendentes p/ Checkpoint): {qtd_pastas}{bloco_ia}\n\n"
                f"Relatório salvo em:\n{resultado.get('caminho_relatorio', '')}",
            )
            revisoes = resultado.get("revisoes_sem_manifestacao") or []
            if revisoes:
                self._perguntar_revisar_sem_manifestacao(revisoes)

    def _perguntar_revisar_sem_manifestacao(self, revisoes: list):
        deseja_revisar = messagebox.askyesno(
            "Revisar processos sem manifestação",
            f"A automação encontrou {len(revisoes)} processo(s) sem manifestação pertinente.\n\n"
            "Deseja revisar agora?",
            parent=self.root,
        )
        if deseja_revisar:
            self._abrir_janela_revisao_sem_manifestacao(revisoes)

    def _abrir_janela_revisao_sem_manifestacao(self, revisoes: list):
        dlg = tk.Toplevel(self.root)
        dlg.title(f"Revisão Manual — Sem Manifestação Pertinente ({len(revisoes)} processo(s))")
        dlg.geometry("1040x640")
        dlg.minsize(820, 480)
        dlg.transient(self.root)
        dlg.grab_set()

        try:
            self.root.bell()
        except Exception:
            pass

        topo = ttk.Frame(dlg, padding=10)
        topo.pack(fill=tk.X)
        ttk.Label(
            topo,
            text="Analise o Print / PDF baixado e edite o texto que será gravado no Word:",
            style="Titulo.TLabel",
        ).pack(anchor="w")

        ttk.Label(
            topo,
            text=(
                "⚠️ ATENÇÃO: Faça todas as alterações SOMENTE nas caixas de texto abaixo "
                "(NÃO edite diretamente no arquivo Word). O botão 'Abrir Word' abre uma cópia "
                "somente leitura apenas para consulta; se abrir algum Word manualmente, "
                "feche todos antes de clicar em 'Gravar Todos no Word'."
            ),
            foreground="#b91c1c",
            wraplength=980,
            justify=tk.LEFT,
            style="Subtitulo.TLabel",
        ).pack(anchor="w", pady=(4, 2))

        status_var = tk.StringVar(value=f"{len(revisoes)} processo(s) para análise pessoal.")
        ttk.Label(topo, textvariable=status_var).pack(anchor="w", pady=(2, 0))

        canvas = tk.Canvas(dlg, highlightthickness=0)
        sb = ttk.Scrollbar(dlg, orient="vertical", command=canvas.yview)
        frame_lista = ttk.Frame(canvas, padding=10)
        frame_lista.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=frame_lista, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        itens = [dict(item) for item in revisoes]
        caixas_texto = []

        def _abrir_arquivo_local(caminho, rotulo):
            if caminho and os.path.exists(caminho):
                os.startfile(caminho)
            else:
                messagebox.showwarning("Arquivo não encontrado", f"{rotulo} não localizado:\n{caminho}", parent=dlg)

        def _abrir_word_somente_leitura(caminho_word):
            if not caminho_word or not os.path.exists(caminho_word):
                messagebox.showwarning(
                    "Arquivo não encontrado",
                    f"Arquivo Word não localizado:\n{caminho_word}",
                    parent=dlg,
                )
                return
            try:
                pasta_leitura = os.path.join(tempfile.gettempdir(), "viana_word_leitura")
                os.makedirs(pasta_leitura, exist_ok=True)
                nome_orig = os.path.basename(caminho_word)
                stamp = datetime.now().strftime("%H%M%S%f")
                caminho_temp = os.path.join(pasta_leitura, f"LEITURA_{stamp}_{nome_orig}")
                shutil.copy2(caminho_word, caminho_temp)
                os.chmod(caminho_temp, stat.S_IREAD)
                os.startfile(caminho_temp)
                status_var.set(f"Word aberto em modo somente leitura: {nome_orig}")
            except Exception as erro_word:
                messagebox.showerror(
                    "Erro ao abrir Word",
                    f"Não foi possível abrir o Word em modo somente leitura:\n{erro_word}",
                    parent=dlg,
                )

        for idx, item in enumerate(itens):
            card = ttk.LabelFrame(
                frame_lista,
                text=(
                    f" {idx + 1:02d}. {item.get('cliente', '-')} | Proc: {item.get('numero_processo', '-')} | "
                    f"{item.get('sistema', '-')} {item.get('uf', '-')} {item.get('grau', '1')}ºG "
                ),
                padding=8,
            )
            card.pack(fill=tk.X, pady=5)

            linha_btns = ttk.Frame(card)
            linha_btns.pack(fill=tk.X, pady=(0, 6))

            cam_pdf = item.get("caminho_pdf", "")
            cam_print = item.get("caminho_print", "")
            cam_word = item.get("caminho_word", "")

            if cam_pdf:
                ttk.Button(
                    linha_btns,
                    text="📄 Abrir PDF Baixado",
                    command=lambda c=cam_pdf: _abrir_arquivo_local(c, "PDF"),
                ).pack(side=tk.LEFT, padx=(0, 6))

            if cam_print:
                ttk.Button(
                    linha_btns,
                    text="🖼️ Abrir Print da Tela",
                    command=lambda c=cam_print: _abrir_arquivo_local(c, "Print"),
                ).pack(side=tk.LEFT, padx=(0, 6))

            if cam_word:
                ttk.Button(
                    linha_btns,
                    text="📝 Abrir Word (Somente Leitura)",
                    command=lambda c=cam_word: _abrir_word_somente_leitura(c),
                ).pack(side=tk.LEFT, padx=(0, 6))

            def _acessar_card(it=item, btn_ref=None):
                if btn_ref:
                    btn_ref.configure(state=tk.DISABLED)
                status_var.set(f"Abrindo {it.get('numero_processo')} no navegador...")

                def _exec():
                    try:
                        msg = servicos_compartilhados.abrir_processo_para_revisao(
                            it,
                            stop_event=self.stop_event,
                            retomar_event=self.retomar_event,
                            aguardar_retomada_cb=self._cb_aguardar_retomada_2fa,
                            forcar_indisponiveis=self.var_forcar_instaveis.get(),
                        )
                    except Exception as erro:
                        self.root.after(0, lambda m=str(erro): _fim(m, True))
                    else:
                        self.root.after(0, lambda m=msg: _fim(m, False))

                def _fim(msg, falhou):
                    if not dlg.winfo_exists():
                        return
                    if btn_ref:
                        btn_ref.configure(state=tk.NORMAL)
                    status_var.set(msg)
                    if falhou:
                        messagebox.showerror("Falha ao acessar", msg, parent=dlg)

                threading.Thread(target=_exec, daemon=True).start()

            btn_trib = ttk.Button(linha_btns, text="🌐 Abrir no Tribunal")
            btn_trib.configure(command=lambda it=item, b=btn_trib: _acessar_card(it, b))
            btn_trib.pack(side=tk.LEFT, padx=(0, 6))

            txt_box = tk.Text(card, height=3, wrap=tk.WORD, font=("Segoe UI", 9))
            txt_box.insert("1.0", item.get("anotacao_nova") or item.get("anotacao_original", ""))
            txt_box.pack(fill=tk.X, expand=True)
            caixas_texto.append((item, txt_box))

            def _marcar_nao_enc(it=item, tb=txt_box):
                ref = f"ID({it['id_registrado']})" if it.get("id_registrado") else "sem ID registrado"
                nova = (
                    f"{datetime.now().strftime('%d/%m/%Y')} – Processo não encontrado; "
                    f"{it.get('sistema')} {ref} - {it.get('grau', '1')}º Grau"
                )
                tb.delete("1.0", tk.END)
                tb.insert("1.0", nova)

            ttk.Button(
                linha_btns,
                text="✖ Processo não encontrado",
                command=_marcar_nao_enc,
            ).pack(side=tk.RIGHT)

        rodape = ttk.Frame(dlg, padding=10)
        rodape.pack(fill=tk.X, side=tk.BOTTOM)

        def _gravar_todos():
            pendentes = []
            for item, tb in caixas_texto:
                texto_digitado = tb.get("1.0", tk.END).strip()
                if texto_digitado and texto_digitado != item.get("anotacao_original", "").strip():
                    item["anotacao_nova"] = texto_digitado
                    pendentes.append(item)
            if not pendentes:
                messagebox.showinfo("Sem alterações", "Nenhum texto foi alterado.", parent=dlg)
                return
            try:
                quantidade = servicos_compartilhados.gravar_revisoes_sem_manifestacao(pendentes)
            except Exception as erro:
                messagebox.showerror("Falha ao gravar revisões", str(erro), parent=dlg)
                return
            messagebox.showinfo(
                "Revisões gravadas",
                f"{quantidade} alteração(ões) aplicada(s) aos relatórios Word.",
                parent=dlg,
            )
            dlg.destroy()

        ttk.Button(
            rodape,
            text="✔ Gravar Todos no Word",
            style="Iniciar.TButton",
            command=_gravar_todos,
        ).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(rodape, text="Cancelar", command=dlg.destroy).pack(side=tk.RIGHT)

    def _alternar_pausa(self):
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.btn_pausar.configure(text="⏸ Pausar")
            self.var_status_geral.set("Execução retomada...")
        else:
            self.pause_event.set()
            self.btn_pausar.configure(text="▶ Continuar")
            self.var_status_geral.set("Execução pausada pelo operador.")

    def _confirmar_retomada_2fa(self):
        if getattr(self, "_pausa_wd_2fa_ativa", False):
            self._pausa_wd_2fa_ativa = False
            automacao.definir_pausa_humana_watchdog(False)
        self.retomar_event.set()
        self.btn_retomar_2fa.configure(state=tk.DISABLED)
        self.var_status_geral.set("Retomando após 2FA/Captcha...")
        popup = getattr(self, "_popup_retomada_2fa", None)
        if popup is not None:
            try:
                popup.destroy()
            except Exception:
                pass
            self._popup_retomada_2fa = None

    def _finalizar_gravacao_visual(self):
        self.finalizar_gravacao_event.set()
        self.btn_finalizar_grav.configure(state=tk.DISABLED)

    def _parar_execucao(self):
        if self.stop_event.is_set():
            self._interromper_imediato()
            return
        if messagebox.askyesno("Parar Esteira", "Deseja interromper a execução atual?"):
            if getattr(self, "_pausa_wd_2fa_ativa", False):
                self._pausa_wd_2fa_ativa = False
                automacao.definir_pausa_humana_watchdog(False)
            self.stop_event.set()
            self.pause_event.clear()
            self.retomar_event.set()
            self.finalizar_gravacao_event.set()
            self.var_status_geral.set("Solicitando parada segura... (clique em Parar novamente para forçar)")

    def _interromper_imediato(self):
        self._interrupcao_forcada_cliques = getattr(self, "_interrupcao_forcada_cliques", 0) + 1
        fechar_tudo = self._interrupcao_forcada_cliques >= 2

        if getattr(self, "_pausa_wd_2fa_ativa", False):
            self._pausa_wd_2fa_ativa = False
            automacao.definir_pausa_humana_watchdog(False)
        self.stop_event.set()
        self.pause_event.clear()
        self.retomar_event.set()
        self.finalizar_gravacao_event.set()

        popup = getattr(self, "_popup_retomada_2fa", None)
        if popup is not None:
            try:
                popup.destroy()
            except Exception:
                pass
            self._popup_retomada_2fa = None

        self.var_status_geral.set("⚡ Interrompendo na hora e destravando abas...")

        def _fechar_abas_cdp():
            try:
                with urllib.request.urlopen("http://127.0.0.1:9222/json/list", timeout=1.5) as resp:
                    alvos = json.loads(resp.read().decode("utf-8", errors="ignore"))
                paginas = [a for a in alvos if a.get("type") == "page"]
                abas_para_fechar = []
                for alvo in paginas:
                    url_alvo = str(alvo.get("url") or "").lower()
                    if "sidepanel.html" in url_alvo or url_alvo.startswith("edge://"):
                        continue
                    abas_para_fechar.append(alvo)
                # Nunca fecha a última aba aberta no Edge para não encerrar a janela de depuração
                if len(abas_para_fechar) >= len(paginas) and len(abas_para_fechar) > 0:
                    abas_para_fechar = abas_para_fechar[1:]
                for alvo in abas_para_fechar:
                    id_alvo = alvo.get("id")
                    if id_alvo:
                        try:
                            urllib.request.urlopen(
                                f"http://127.0.0.1:9222/json/close/{id_alvo}",
                                timeout=1.5,
                            ).read()
                        except Exception:
                            pass
            except Exception:
                pass

        threading.Thread(target=_fechar_abas_cdp, daemon=True).start()

    def _abrir_gerenciador_pastas_mapeadas(self):
        """Permite visualizar, corrigir ou remover caminhos salvos em pastas_clientes_mapeadas.json."""
        arq_json = servicos_compartilhados.ARQUIVO_PASTAS_MAPEADAS
        win = tk.Toplevel(self.root)
        win.title("Gerenciar Pastas Mapeadas (pastas_clientes_mapeadas.json)")
        win.geometry("920x460")
        win.transient(self.root)

        frame = ttk.Frame(win, padding=10)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            frame,
            text="Se você selecionou alguma pasta errada, selecione a linha abaixo para alterar ou remover o mapeamento:",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w", pady=(0, 6))

        tree = ttk.Treeview(frame, columns=("chave", "caminho"), show="headings")
        tree.heading("chave", text="Chave (Módulo | CNPJ / Nome)")
        tree.heading("caminho", text="Pasta Salva")
        tree.column("chave", width=330)
        tree.column("caminho", width=550)
        tree.pack(fill=tk.BOTH, expand=True)

        def _carregar():
            for item in tree.get_children():
                tree.delete(item)
            dados = servicos_compartilhados._carregar_pastas_mapeadas()
            for chave, caminho in sorted(dados.items()):
                tree.insert("", tk.END, values=(chave, caminho))

        def _salvar_dados(dados: dict):
            with open(arq_json, "w", encoding="utf-8") as f:
                json.dump(dados, f, ensure_ascii=False, indent=2)
            _carregar()

        def _alterar_pasta():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("Aviso", "Selecione uma linha para alterar.", parent=win)
                return
            chave, caminho_atual = tree.item(sel[0], "values")
            base_ini = caminho_atual if os.path.isdir(caminho_atual) else servicos_compartilhados.CAMINHO_PROCESSOS_BASE
            if not base_ini or not os.path.isdir(base_ini):
                base_ini = os.path.dirname(os.path.abspath(__file__))
            nova = filedialog.askdirectory(
                parent=win,
                title=f"Nova pasta para {chave}",
                initialdir=base_ini,
            )
            if not nova:
                return
            dados = servicos_compartilhados._carregar_pastas_mapeadas()
            # Atualiza todas as chaves que apontavam para o mesmo caminho antigo
            atualizadas = 0
            for k, v in list(dados.items()):
                if k == chave or (caminho_atual and v == caminho_atual):
                    dados[k] = nova
                    atualizadas += 1
            _salvar_dados(dados)
            self._log(f"[PASTA MAPEADA] Atualizada(s) {atualizadas} chave(s) para: {nova}")

        def _remover_mapeamento():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("Aviso", "Selecione uma linha para remover.", parent=win)
                return
            chave, caminho_atual = tree.item(sel[0], "values")
            dados = servicos_compartilhados._carregar_pastas_mapeadas()
            removidas = 0
            for k, v in list(dados.items()):
                if k == chave or (caminho_atual and v == caminho_atual):
                    dados.pop(k, None)
                    removidas += 1
            _salvar_dados(dados)
            self._log(f"[PASTA MAPEADA] Removida(s) {removidas} chave(s) ({chave}).")

        btns = ttk.Frame(frame)
        btns.pack(fill=tk.X, pady=(8, 0))
        ttk.Button(btns, text="Alterar Pasta...", command=_alterar_pasta).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btns, text="Remover Mapeamento", command=_remover_mapeamento).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btns, text="Atualizar Lista", command=_carregar).pack(side=tk.LEFT)
        ttk.Button(btns, text="Fechar", command=win.destroy).pack(side=tk.RIGHT)

        _carregar()

    # =========================================================================
    # GERENCIADOR DE RECEITAS (VISUALIZAÇÃO / RESET / EXCLUSÃO)
    # =========================================================================
    def _abrir_gerenciador_receitas(self):
        win = tk.Toplevel(self.root)
        win.title("Gerenciador de Receitas por Tribunal (receitas_tribunais.json)")
        win.geometry("760x480")
        win.transient(self.root)

        frame = ttk.Frame(win, padding=10)
        frame.pack(fill=tk.BOTH, expand=True)

        cols = ("chave", "sistema", "uf", "grau", "passos", "status", "atualizado")
        tree = ttk.Treeview(frame, columns=cols, show="headings", height=15)
        for col, tit, larg in [
            ("chave", "Chave", 130),
            ("sistema", "Sistema", 85),
            ("uf", "UF", 55),
            ("grau", "Grau", 55),
            ("passos", "Passos", 65),
            ("status", "Status", 160),
            ("atualizado", "Atualizado em", 145),
        ]:
            tree.heading(col, text=tit)
            tree.column(col, width=larg, anchor="center" if col in ("uf", "grau", "passos") else "w")

        tree.pack(fill=tk.BOTH, expand=True)

        def _popular():
            for item in tree.get_children():
                tree.delete(item)
            atuais = carregar_receitas()
            for k, v in sorted(atuais.items()):
                if not isinstance(v, dict):
                    continue
                if v.get("sem_mais_movimentacao"):
                    st = "Sem mais movimentações"
                elif v.get("incompleta"):
                    st = "Incompleta (pede resto)"
                else:
                    st = "Completa"
                tree.insert(
                    "",
                    tk.END,
                    iid=k,
                    values=(
                        k,
                        v.get("sistema", ""),
                        v.get("uf", ""),
                        f"{v.get('grau', '1')}º",
                        len(v.get("passos") or []),
                        st,
                        v.get("atualizado_em", ""),
                    ),
                )

        _popular()

        botoes = ttk.Frame(frame, padding=(0, 8, 0, 0))
        botoes.pack(fill=tk.X)

        def _excluir_selecionada():
            sel = tree.selection()
            if not sel:
                return
            chave = sel[0]
            if not messagebox.askyesno("Excluir Receita", f"Remover a receita '{chave}' para gravar novamente?", parent=win):
                return
            atuais = carregar_receitas()
            if chave in atuais:
                del atuais[chave]
                salvar_receitas(atuais)
                _popular()

        ttk.Button(botoes, text="Excluir Receita Selecionada (Regravar)", command=_excluir_selecionada).pack(side=tk.LEFT)
        ttk.Button(botoes, text="Fechar", command=win.destroy).pack(side=tk.RIGHT)


if __name__ == "__main__":
    app_root = ctk.CTk()
    AppEsteiraJuridica(app_root)
    app_root.mainloop()
