# -*- coding: utf-8 -*-
"""
Portafolio de Markowitz Pro — Interfaz Gráfica en Tkinter + Matplotlib.

Replica y amplía el modelo media-varianza (Frontera Eficiente, Simulador Monte Carlo
de 5,000+ portafolios, matrices de covarianza/correlación, portafolio manual y backtest)
integrado en Finance Portfolio Suite con soporte completo para 8 idiomas.
"""

from __future__ import annotations

import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Dict, List, Optional

import matplotlib

matplotlib.use("TkAgg")
matplotlib.rcParams["font.sans-serif"] = ["Microsoft YaHei", "Yu Gothic", "Segoe UI", "DejaVu Sans"]
matplotlib.rcParams["axes.unicode_minus"] = False
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import numpy as np
import pandas as pd

from markowitz_engine import (
    PERIODS_PER_YEAR_MAP,
    MarkowitzConfig,
    MarkowitzResult,
    PortfolioPoint,
    compute_markowitz,
    export_markowitz_excel,
    list_library_tickers,
    load_benchmark_dataset,
    load_prices_from_file,
    load_prices_from_library,
    load_prices_from_yfinance,
)
from markowitz_i18n import UI_LANGUAGES, load_ui_lang_pref, save_ui_lang_pref, tr


BASE_DIR = Path(__file__).resolve().parent
LIBRARY_JSON_PATH = BASE_DIR.parent / "biblioteca_financiera" / "precios_investing_5y.json"

# Paleta corporativa alineada con Finance Portfolio Suite
BG = "#0F172A"
PANEL = "#111827"
CARD = "#1F2937"
CARD_ALT = "#162032"
TEXT = "#F8FAFC"
MUTED = "#94A3B8"
BORDER = "#334155"
ACCENT = "#2563EB"
ACCENT_HI = "#1D4ED8"
CYAN = "#38BDF8"
OK = "#10B981"
WARN = "#F59E0B"
GOLD = "#FACC15"
CORAL = "#FB7185"
PURPLE = "#A78BFA"
ERR = "#EF4444"


def _fmt_pct(val: float, decimals: int = 2) -> str:
    return f"{val * 100:,.{decimals}f}%"


def _style_ax(ax: Any, title: str = "", xlabel: str = "", ylabel: str = "") -> None:
    ax.set_facecolor(CARD)
    ax.tick_params(colors=MUTED, labelsize=8)
    for spine in ax.spines.values():
        spine.set_color(BORDER)
    ax.grid(color=BORDER, linestyle="--", linewidth=0.5, alpha=0.55)
    if title:
        ax.set_title(title, color=TEXT, fontsize=9.5, fontweight="bold", pad=8)
    if xlabel:
        ax.set_xlabel(xlabel, color=MUTED, fontsize=8.5)
    if ylabel:
        ax.set_ylabel(ylabel, color=MUTED, fontsize=8.5)


class MarkowitzApp(tk.Tk):
    """Ventana principal del módulo Portafolio de Markowitz."""

    def __init__(self) -> None:
        super().__init__()
        self.lang_name = load_ui_lang_pref(BASE_DIR)
        self.title(tr(self.lang_name, "win_title"))
        self.geometry("1420x860")
        self.minsize(1160, 720)
        self.configure(bg=BG)

        # Estado de datos y configuración
        self.prices_df, self.freq_key = load_benchmark_dataset()
        self.custom_targets: List[float] = [0.018, 0.020, 0.0225]
        self.manual_weights_override: Optional[List[float]] = None
        self.result: Optional[MarkowitzResult] = None
        self._busy = False

        # Variables de UI
        self.lang_var = tk.StringVar(value=self.lang_name)
        self.sims_var = tk.StringVar(value="5000")
        self.rf_var = tk.StringVar(value="0.33")
        self.cov_mode_var = tk.StringVar(value="pop")      # "pop" (ddof=0) | "samp" (ddof=1)
        self.ret_mode_var = tk.StringVar(value="simple")   # "simple" | "log"
        self.annualize_var = tk.BooleanVar(value=False)
        self.short_var = tk.BooleanVar(value=False)
        self.view_weights_var = tk.StringVar(value="Max Sharpe")
        self.mc_filter_var = tk.StringVar(value="top_sharpe")
        self.target_r_var = tk.StringVar(value="2.10")
        self.status_var = tk.StringVar(value="")

        # Referencias a controles dinámicos para traducción y actualización
        self._manual_sliders: List[Tuple[str, tk.DoubleVar, tk.Label]] = []
        self._kpi_labels: Dict[str, Tuple[tk.Label, tk.Label, tk.Label]] = {}

        self._configure_ttk_style()
        self._build_ui()
        self.recalculate_all()

    def _configure_ttk_style(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TFrame", background=BG)
        style.configure("Card.TFrame", background=CARD)
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            background=CARD,
            foreground=MUTED,
            padding=[14, 8],
            font=("Segoe UI", 9, "bold"),
            borderwidth=0,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", ACCENT)],
            foreground=[("selected", TEXT)],
        )
        style.configure(
            "Treeview",
            background=CARD,
            fieldbackground=CARD,
            foreground=TEXT,
            rowheight=24,
            borderwidth=0,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Treeview.Heading",
            background=PANEL,
            foreground=CYAN,
            font=("Segoe UI", 9, "bold"),
            relief="flat",
        )
        style.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", TEXT)])
        style.configure(
            "Dark.TCombobox",
            fieldbackground=CARD,
            background=CARD,
            foreground=TEXT,
            arrowcolor=CYAN,
        )
        style.configure("TCheckbutton", background=PANEL, foreground=TEXT, font=("Segoe UI", 9))
        style.map("TCheckbutton", background=[("active", PANEL)], foreground=[("active", CYAN)])

    # -----------------------------------------------------------------------
    # Construcción completa de la interfaz
    # -----------------------------------------------------------------------
    def _build_ui(self) -> None:
        for child in self.winfo_children():
            child.destroy()

        self.title(tr(self.lang_name, "win_title"))

        # 1. Encabezado superior + selector de 8 idiomas + fuentes de datos
        hdr = tk.Frame(self, bg=PANEL, padx=16, pady=10)
        hdr.pack(fill="x")

        left_hdr = tk.Frame(hdr, bg=PANEL)
        left_hdr.pack(side="left", fill="y")
        tk.Label(
            left_hdr,
            text=tr(self.lang_name, "app_title"),
            bg=PANEL,
            fg=TEXT,
            font=("Segoe UI", 15, "bold"),
        ).pack(anchor="w")
        tk.Label(
            left_hdr,
            text=tr(self.lang_name, "app_subtitle"),
            bg=PANEL,
            fg=MUTED,
            font=("Segoe UI", 9),
        ).pack(anchor="w")

        right_hdr = tk.Frame(hdr, bg=PANEL)
        right_hdr.pack(side="right")

        btn_specs = [
            ("btn_import", ACCENT, self._on_import_file),
            ("btn_library", "#0EA5E9", self._on_open_library_dialog),
            ("btn_yfinance", "#7C3AED", self._on_open_yfinance_dialog),
            ("btn_benchmark", "#334155", self._on_load_benchmark),
            ("btn_export", OK, self._on_export_excel),
        ]
        for key, color, cmd in btn_specs:
            tk.Button(
                right_hdr,
                text=tr(self.lang_name, key),
                bg=color,
                fg="#FFFFFF",
                activebackground=ACCENT_HI,
                activeforeground="#FFFFFF",
                relief="flat",
                padx=10,
                pady=6,
                font=("Segoe UI", 9, "bold"),
                cursor="hand2",
                command=cmd,
            ).pack(side="left", padx=3)

        tk.Label(
            right_hdr,
            text=tr(self.lang_name, "lbl_lang"),
            bg=PANEL,
            fg=MUTED,
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left", padx=(10, 4))

        lang_cb = ttk.Combobox(
            right_hdr,
            textvariable=self.lang_var,
            values=list(UI_LANGUAGES.keys()),
            state="readonly",
            width=11,
        )
        lang_cb.pack(side="left")
        lang_cb.bind("<<ComboboxSelected>>", self._on_language_change)

        # 2. Barra de parámetros de simulación y optimización
        params_bar = tk.Frame(self, bg=CARD_ALT, padx=16, pady=8, highlightbackground=BORDER, highlightthickness=1)
        params_bar.pack(fill="x")

        tk.Label(params_bar, text=tr(self.lang_name, "lbl_sims"), bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Combobox(
            params_bar,
            textvariable=self.sims_var,
            values=["1000", "2500", "5000", "10000", "25000"],
            width=7,
        ).pack(side="left", padx=(4, 12))

        tk.Label(params_bar, text=tr(self.lang_name, "lbl_rf"), bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        tk.Entry(
            params_bar,
            textvariable=self.rf_var,
            bg=CARD,
            fg=TEXT,
            insertbackground=TEXT,
            relief="flat",
            width=6,
            justify="right",
            font=("Consolas", 9),
        ).pack(side="left", padx=(4, 12), ipady=3)

        tk.Label(params_bar, text=tr(self.lang_name, "lbl_cov"), bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        cov_display = [tr(self.lang_name, "cov_pop"), tr(self.lang_name, "cov_samp")]
        self._cov_cb = ttk.Combobox(params_bar, values=cov_display, state="readonly", width=20)
        self._cov_cb.current(0 if self.cov_mode_var.get() == "pop" else 1)
        self._cov_cb.pack(side="left", padx=(4, 12))
        self._cov_cb.bind("<<ComboboxSelected>>", self._on_cov_mode_change)

        tk.Label(params_bar, text=tr(self.lang_name, "lbl_ret_mode"), bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        ret_display = [tr(self.lang_name, "ret_simple"), tr(self.lang_name, "ret_log")]
        self._ret_cb = ttk.Combobox(params_bar, values=ret_display, state="readonly", width=11)
        self._ret_cb.current(0 if self.ret_mode_var.get() == "simple" else 1)
        self._ret_cb.pack(side="left", padx=(4, 12))
        self._ret_cb.bind("<<ComboboxSelected>>", self._on_ret_mode_change)

        tk.Checkbutton(
            params_bar,
            text=tr(self.lang_name, "chk_annual"),
            variable=self.annualize_var,
            bg=CARD_ALT,
            fg=TEXT,
            selectcolor=CARD,
            activebackground=CARD_ALT,
            activeforeground=CYAN,
            font=("Segoe UI", 9, "bold"),
            command=self.recalculate_all,
        ).pack(side="left", padx=(2, 10))

        tk.Checkbutton(
            params_bar,
            text=tr(self.lang_name, "chk_short"),
            variable=self.short_var,
            bg=CARD_ALT,
            fg=TEXT,
            selectcolor=CARD,
            activebackground=CARD_ALT,
            activeforeground=CYAN,
            font=("Segoe UI", 9, "bold"),
            command=self.recalculate_all,
        ).pack(side="left", padx=(2, 10))

        tk.Button(
            params_bar,
            text=tr(self.lang_name, "btn_simulate"),
            bg=OK,
            fg="#0F172A",
            activebackground="#059669",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=14,
            pady=5,
            font=("Segoe UI", 9, "bold"),
            cursor="hand2",
            command=self.recalculate_all,
        ).pack(side="right")

        # 3. Tarjetas KPI superiores (5 métricas ejecutivas)
        kpi_strip = tk.Frame(self, bg=BG, padx=16, pady=8)
        kpi_strip.pack(fill="x")
        self._kpi_labels.clear()

        kpi_defs = [
            ("min_var", tr(self.lang_name, "kpi_min_var"), OK),
            ("max_sharpe", tr(self.lang_name, "kpi_max_sharpe"), GOLD),
            ("max_ret", tr(self.lang_name, "kpi_max_ret"), WARN),
            ("manual", tr(self.lang_name, "kpi_manual"), CORAL),
            ("dataset", tr(self.lang_name, "kpi_dataset"), CYAN),
        ]
        for idx, (k, title_txt, accent_col) in enumerate(kpi_defs):
            kpi_strip.columnconfigure(idx, weight=1, uniform="mkw_kpi")
            card = tk.Frame(kpi_strip, bg=CARD, padx=12, pady=8, highlightbackground=BORDER, highlightthickness=1)
            card.grid(row=0, column=idx, sticky="nsew", padx=(0 if idx == 0 else 5, 0 if idx == 4 else 5))

            tk.Frame(card, bg=accent_col, height=3).pack(fill="x", pady=(0, 5))
            tk.Label(card, text=title_txt, bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(anchor="w")
            lbl_main = tk.Label(card, text="--", bg=CARD, fg=TEXT, font=("Segoe UI", 12, "bold"))
            lbl_main.pack(anchor="w", pady=(2, 1))
            lbl_sub = tk.Label(card, text="--", bg=CARD, fg=accent_col, font=("Consolas", 8))
            lbl_sub.pack(anchor="w")
            self._kpi_labels[k] = (lbl_main, lbl_sub, card)

        # 4. Notebook con las 4 pestañas principales
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=16, pady=(2, 6))

        tab_names = tr(self.lang_name, "tabs")
        self.tab_frontier = tk.Frame(self.notebook, bg=BG)
        self.tab_mc = tk.Frame(self.notebook, bg=BG)
        self.tab_matrices = tk.Frame(self.notebook, bg=BG)
        self.tab_manual = tk.Frame(self.notebook, bg=BG)

        self.notebook.add(self.tab_frontier, text=tab_names[0])
        self.notebook.add(self.tab_mc, text=tab_names[1])
        self.notebook.add(self.tab_matrices, text=tab_names[2])
        self.notebook.add(self.tab_manual, text=tab_names[3])

        self._build_tab_frontier()
        self._build_tab_montecarlo()
        self._build_tab_matrices()
        self._build_tab_manual_backtest()

        # 5. Barra de estado inferior
        footer = tk.Frame(self, bg=PANEL, padx=16, pady=6)
        footer.pack(fill="x", side="bottom")
        tk.Label(
            footer,
            textvariable=self.status_var,
            bg=PANEL,
            fg=CYAN,
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")

    # -----------------------------------------------------------------------
    # Pestaña 1: Frontera Eficiente + Pesos + Tabla Clave
    # -----------------------------------------------------------------------
    def _build_tab_frontier(self) -> None:
        left = tk.Frame(self.tab_frontier, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        left.pack(side="left", fill="both", expand=True, padx=(0, 8), pady=6)

        self.fig_frontier = Figure(figsize=(7.6, 5.4), dpi=100, facecolor=CARD)
        self.ax_frontier = self.fig_frontier.add_subplot(111)
        self._frontier_colorbar = None
        self.canvas_frontier = FigureCanvasTkAgg(self.fig_frontier, master=left)
        self.canvas_frontier.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

        right = tk.Frame(self.tab_frontier, bg=BG, width=480)
        right.pack(side="right", fill="both", pady=6)
        right.pack_propagate(False)

        # Gráfico superior derecho: barras de composición del portafolio seleccionado
        top_r = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        top_r.pack(fill="x", pady=(0, 8))

        sel_bar = tk.Frame(top_r, bg=PANEL, padx=10, pady=6)
        sel_bar.pack(fill="x")
        tk.Label(sel_bar, text=tr(self.lang_name, "lbl_view_weights"), bg=PANEL, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        self._weights_cb = ttk.Combobox(
            sel_bar,
            textvariable=self.view_weights_var,
            values=["Min Variance", "Max Sharpe", "Max Return", "Equal Weight (1/N)", "Manual Portfolio"],
            state="readonly",
            width=22,
        )
        self._weights_cb.pack(side="right")
        self._weights_cb.bind("<<ComboboxSelected>>", lambda _e: self._draw_weights_chart())

        self.fig_weights = Figure(figsize=(4.6, 2.3), dpi=96, facecolor=CARD)
        self.ax_weights = self.fig_weights.add_subplot(111)
        self.canvas_weights = FigureCanvasTkAgg(self.fig_weights, master=top_r)
        self.canvas_weights.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

        # Panel inferior derecho: tabla de portafolios clave + calculador de r* objetivo
        bot_r = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        bot_r.pack(fill="both", expand=True)

        hdr_t = tk.Frame(bot_r, bg=PANEL, padx=10, pady=6)
        hdr_t.pack(fill="x")
        tk.Label(hdr_t, text=tr(self.lang_name, "tbl_opt_title"), bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold")).pack(side="left")

        target_bar = tk.Frame(bot_r, bg=CARD_ALT, padx=10, pady=6)
        target_bar.pack(fill="x")
        tk.Label(target_bar, text=tr(self.lang_name, "lbl_target_r"), bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        tk.Entry(
            target_bar,
            textvariable=self.target_r_var,
            bg=CARD,
            fg=TEXT,
            insertbackground=TEXT,
            relief="flat",
            width=7,
            justify="right",
            font=("Consolas", 9),
        ).pack(side="left", padx=6, ipady=2)
        tk.Button(
            target_bar,
            text=tr(self.lang_name, "btn_add_target"),
            bg=ACCENT,
            fg="#FFFFFF",
            relief="flat",
            padx=8,
            pady=3,
            font=("Segoe UI", 8, "bold"),
            cursor="hand2",
            command=self._on_add_target_return,
        ).pack(side="left")

        tbl_wrap = tk.Frame(bot_r, bg=CARD)
        tbl_wrap.pack(fill="both", expand=True, padx=4, pady=4)
        self.tree_opt = ttk.Treeview(tbl_wrap, show="headings", height=8)
        vsb_opt = ttk.Scrollbar(tbl_wrap, orient="vertical", command=self.tree_opt.yview)
        hsb_opt = ttk.Scrollbar(tbl_wrap, orient="horizontal", command=self.tree_opt.xview)
        self.tree_opt.configure(yscrollcommand=vsb_opt.set, xscrollcommand=hsb_opt.set)
        self.tree_opt.grid(row=0, column=0, sticky="nsew")
        vsb_opt.grid(row=0, column=1, sticky="ns")
        hsb_opt.grid(row=1, column=0, sticky="ew")
        tbl_wrap.rowconfigure(0, weight=1)
        tbl_wrap.columnconfigure(0, weight=1)

    # -----------------------------------------------------------------------
    # Pestaña 2: Simulador Monte Carlo (Tabla 5,000 + Histogramas)
    # -----------------------------------------------------------------------
    def _build_tab_montecarlo(self) -> None:
        left = tk.Frame(self.tab_mc, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        left.pack(side="left", fill="both", expand=True, padx=(0, 8), pady=6)

        top_bar = tk.Frame(left, bg=PANEL, padx=10, pady=6)
        top_bar.pack(fill="x")
        tk.Label(top_bar, text=tr(self.lang_name, "tbl_mc_filter"), bg=PANEL, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")

        mc_labels = [
            tr(self.lang_name, "mc_all_top"),
            tr(self.lang_name, "mc_low_risk"),
            tr(self.lang_name, "mc_high_ret"),
            tr(self.lang_name, "mc_first"),
        ]
        self._mc_filter_cb = ttk.Combobox(top_bar, values=mc_labels, state="readonly", width=22)
        self._mc_filter_cb.current(0)
        self._mc_filter_cb.pack(side="left", padx=8)
        self._mc_filter_cb.bind("<<ComboboxSelected>>", lambda _e: self._populate_mc_table())

        tk.Button(
            top_bar,
            text=tr(self.lang_name, "kpi_manual") + " ←",
            bg=CORAL,
            fg="#0F172A",
            relief="flat",
            padx=8,
            pady=3,
            font=("Segoe UI", 8, "bold"),
            cursor="hand2",
            command=self._on_apply_mc_row_to_manual,
        ).pack(side="right")

        tbl_wrap = tk.Frame(left, bg=CARD)
        tbl_wrap.pack(fill="both", expand=True, padx=4, pady=4)
        self.tree_mc = ttk.Treeview(tbl_wrap, show="headings")
        vsb = ttk.Scrollbar(tbl_wrap, orient="vertical", command=self.tree_mc.yview)
        hsb = ttk.Scrollbar(tbl_wrap, orient="horizontal", command=self.tree_mc.xview)
        self.tree_mc.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree_mc.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tbl_wrap.rowconfigure(0, weight=1)
        tbl_wrap.columnconfigure(0, weight=1)

        right = tk.Frame(self.tab_mc, bg=CARD, width=500, highlightbackground=BORDER, highlightthickness=1)
        right.pack(side="right", fill="both", pady=6)
        right.pack_propagate(False)

        self.fig_mc = Figure(figsize=(5.0, 5.4), dpi=96, facecolor=CARD)
        self.ax_mc_ret = self.fig_mc.add_subplot(211)
        self.ax_mc_vol = self.fig_mc.add_subplot(212)
        self.canvas_mc = FigureCanvasTkAgg(self.fig_mc, master=right)
        self.canvas_mc.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

    # -----------------------------------------------------------------------
    # Pestaña 3: Matrices (Covarianza / Correlación) & Estadísticas
    # -----------------------------------------------------------------------
    def _build_tab_matrices(self) -> None:
        left = tk.Frame(self.tab_matrices, bg=BG)
        left.pack(side="left", fill="both", expand=True, padx=(0, 8), pady=6)

        stats_box = tk.Frame(left, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        stats_box.pack(fill="both", expand=True, pady=(0, 8))
        tk.Label(stats_box, text=tr(self.lang_name, "tbl_stats"), bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")

        s_wrap = tk.Frame(stats_box, bg=CARD)
        s_wrap.pack(fill="both", expand=True, padx=4, pady=4)
        self.tree_stats = ttk.Treeview(s_wrap, show="headings", height=7)
        s_vsb = ttk.Scrollbar(s_wrap, orient="vertical", command=self.tree_stats.yview)
        s_hsb = ttk.Scrollbar(s_wrap, orient="horizontal", command=self.tree_stats.xview)
        self.tree_stats.configure(yscrollcommand=s_vsb.set, xscrollcommand=s_hsb.set)
        self.tree_stats.grid(row=0, column=0, sticky="nsew")
        s_vsb.grid(row=0, column=1, sticky="ns")
        s_hsb.grid(row=1, column=0, sticky="ew")
        s_wrap.rowconfigure(0, weight=1)
        s_wrap.columnconfigure(0, weight=1)

        cov_box = tk.Frame(left, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        cov_box.pack(fill="both", expand=True)
        tk.Label(cov_box, text=tr(self.lang_name, "tbl_cov"), bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")

        c_wrap = tk.Frame(cov_box, bg=CARD)
        c_wrap.pack(fill="both", expand=True, padx=4, pady=4)
        self.tree_cov = ttk.Treeview(c_wrap, show="headings", height=6)
        c_vsb = ttk.Scrollbar(c_wrap, orient="vertical", command=self.tree_cov.yview)
        c_hsb = ttk.Scrollbar(c_wrap, orient="horizontal", command=self.tree_cov.xview)
        self.tree_cov.configure(yscrollcommand=c_vsb.set, xscrollcommand=c_hsb.set)
        self.tree_cov.grid(row=0, column=0, sticky="nsew")
        c_vsb.grid(row=0, column=1, sticky="ns")
        c_hsb.grid(row=1, column=0, sticky="ew")
        c_wrap.rowconfigure(0, weight=1)
        c_wrap.columnconfigure(0, weight=1)

        right = tk.Frame(self.tab_matrices, bg=CARD, width=500, highlightbackground=BORDER, highlightthickness=1)
        right.pack(side="right", fill="both", pady=6)
        right.pack_propagate(False)

        self.fig_corr = Figure(figsize=(5.0, 5.2), dpi=96, facecolor=CARD)
        self.ax_corr = self.fig_corr.add_subplot(111)
        self.canvas_corr = FigureCanvasTkAgg(self.fig_corr, master=right)
        self.canvas_corr.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

    # -----------------------------------------------------------------------
    # Pestaña 4: Simulador Manual (Wi) + Backtest + Precios
    # -----------------------------------------------------------------------
    def _build_tab_manual_backtest(self) -> None:
        left = tk.Frame(self.tab_manual, bg=CARD, width=420, highlightbackground=BORDER, highlightthickness=1)
        left.pack(side="left", fill="y", padx=(0, 8), pady=6)
        left.pack_propagate(False)

        tk.Label(
            left,
            text=tr(self.lang_name, "manual_title"),
            bg=PANEL,
            fg=TEXT,
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=7,
            anchor="w",
        ).pack(fill="x")

        btn_grid = tk.Frame(left, bg=CARD_ALT, padx=8, pady=8)
        btn_grid.pack(fill="x")
        btn_grid.columnconfigure(0, weight=1, uniform="manual_btns")
        btn_grid.columnconfigure(1, weight=1, uniform="manual_btns")

        manual_btns = [
            ("btn_norm", ACCENT, self._on_normalize_manual_weights),
            ("btn_load_mv", OK, lambda: self._load_preset_into_manual("min_var")),
            ("btn_load_ms", GOLD, lambda: self._load_preset_into_manual("max_sharpe")),
            ("btn_load_eq", PURPLE, lambda: self._load_preset_into_manual("equal")),
        ]
        for idx, (key, bgc, cmd) in enumerate(manual_btns):
            fg_col = "#0F172A" if bgc in (OK, GOLD, PURPLE) else "#FFFFFF"
            tk.Button(
                btn_grid,
                text=tr(self.lang_name, key),
                bg=bgc,
                fg=fg_col,
                relief="flat",
                padx=8,
                pady=5,
                font=("Segoe UI", 8, "bold"),
                cursor="hand2",
                command=cmd,
            ).grid(
                row=idx // 2,
                column=idx % 2,
                sticky="ew",
                padx=3,
                pady=3,
            )

        # Pie fijo anclado abajo antes del área scrollable para que nunca se comprima
        self.lbl_manual_live = tk.Label(
            left,
            text="--",
            bg=PANEL,
            fg=CORAL,
            font=("Consolas", 9, "bold"),
            padx=10,
            pady=8,
            justify="left",
            anchor="w",
        )
        self.lbl_manual_live.pack(fill="x", side="bottom")

        # Contenedor scrollable dedicado para sliders de pesos manuales
        scroll_wrap = tk.Frame(left, bg=CARD)
        scroll_wrap.pack(fill="both", expand=True)
        canvas_w = tk.Canvas(scroll_wrap, bg=CARD, highlightthickness=0)
        vsb_w = ttk.Scrollbar(scroll_wrap, orient="vertical", command=canvas_w.yview)
        self.sliders_frame = tk.Frame(canvas_w, bg=CARD, padx=10, pady=8)
        self.sliders_win = canvas_w.create_window((0, 0), window=self.sliders_frame, anchor="nw")
        canvas_w.configure(yscrollcommand=vsb_w.set)
        vsb_w.pack(side="right", fill="y")
        canvas_w.pack(side="left", fill="both", expand=True)
        self.sliders_frame.bind("<Configure>", lambda _e: canvas_w.configure(scrollregion=canvas_w.bbox("all")))
        canvas_w.bind("<Configure>", lambda e: canvas_w.itemconfigure(self.sliders_win, width=e.width))

        right = tk.Frame(self.tab_manual, bg=BG)
        right.pack(side="right", fill="both", expand=True, pady=6)

        chart_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        chart_box.pack(fill="both", expand=True, pady=(0, 8))
        self.fig_cum = Figure(figsize=(6.8, 3.0), dpi=96, facecolor=CARD)
        self.ax_cum = self.fig_cum.add_subplot(111)
        self.canvas_cum = FigureCanvasTkAgg(self.fig_cum, master=chart_box)
        self.canvas_cum.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

        pr_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        pr_box.pack(fill="both", expand=True)
        tk.Label(pr_box, text=tr(self.lang_name, "tbl_prices"), bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")

        pr_wrap = tk.Frame(pr_box, bg=CARD)
        pr_wrap.pack(fill="both", expand=True, padx=4, pady=4)
        self.tree_prices = ttk.Treeview(pr_wrap, show="headings", height=7)
        p_vsb = ttk.Scrollbar(pr_wrap, orient="vertical", command=self.tree_prices.yview)
        p_hsb = ttk.Scrollbar(pr_wrap, orient="horizontal", command=self.tree_prices.xview)
        self.tree_prices.configure(yscrollcommand=p_vsb.set, xscrollcommand=p_hsb.set)
        self.tree_prices.grid(row=0, column=0, sticky="nsew")
        p_vsb.grid(row=0, column=1, sticky="ns")
        p_hsb.grid(row=1, column=0, sticky="ew")
        pr_wrap.rowconfigure(0, weight=1)
        pr_wrap.columnconfigure(0, weight=1)

    # -----------------------------------------------------------------------
    # Recálculo completo del motor + actualización de vistas
    # -----------------------------------------------------------------------
    def _build_config(self) -> MarkowitzConfig:
        try:
            n_sim = max(100, min(50000, int(float(self.sims_var.get()))))
        except ValueError:
            n_sim = 5000
            self.sims_var.set("5000")

        try:
            rf_pct = float(self.rf_var.get())
        except ValueError:
            rf_pct = 0.33
            self.rf_var.set("0.33")

        p_year = PERIODS_PER_YEAR_MAP.get(self.freq_key, 12.0)
        annualize = bool(self.annualize_var.get())
        rf_dec = rf_pct / 100.0
        # `MarkowitzConfig.risk_free_rate` se espera en escala del período base
        rf_base = (rf_dec / p_year) if annualize else rf_dec

        return MarkowitzConfig(
            n_simulations=n_sim,
            cov_ddof=0 if self.cov_mode_var.get() == "pop" else 1,
            std_ddof=1,
            return_type=self.ret_mode_var.get(),
            periods_per_year=p_year,
            annualize=annualize,
            risk_free_rate=rf_base,
            allow_short=bool(self.short_var.get()),
            n_frontier_points=65,
            seed=42,
            target_returns=list(self.custom_targets),
            manual_weights=self.manual_weights_override,
        )

    def recalculate_all(self) -> None:
        try:
            cfg = self._build_config()
            self.result = compute_markowitz(self.prices_df, cfg)
        except Exception as exc:
            messagebox.showerror("Markowitz Error", str(exc), parent=self)
            return

        res = self.result
        self.manual_weights_override = list(res.manual_portfolio.weights)

        self._update_kpis(res)
        self._refresh_weights_combo(res)
        self._draw_frontier_chart()
        self._draw_weights_chart()
        self._populate_opt_table(res)
        self._populate_mc_table()
        self._draw_mc_histograms(res)
        self._populate_stats_and_cov_tables(res)
        self._draw_corr_heatmap(res)
        self._rebuild_manual_sliders(res)
        self._draw_cumulative_backtest(res)
        self._populate_prices_table(res)

        self.status_var.set(
            tr(
                self.lang_name,
                "status_ready",
                n_assets=len(res.tickers),
                n_obs=len(res.returns_df),
                n_sim=len(res.mc_returns),
            )
            + f" · ({tr(self.lang_name, 'annual_tag' if cfg.annualize else 'base_tag')})"
        )

    def _update_kpis(self, res: MarkowitzResult) -> None:
        def _top_w(pt: PortfolioPoint) -> str:
            pairs = sorted(zip(res.tickers, pt.weights), key=lambda x: x[1], reverse=True)
            return " ".join(f"{t}:{w * 100:.0f}%" for t, w in pairs[:3] if abs(w) >= 0.01)

        mv = res.min_var_portfolio
        ms = res.max_sharpe_portfolio
        mr = res.max_return_portfolio
        mn = res.manual_portfolio

        self._kpi_labels["min_var"][0].configure(text=f"r {_fmt_pct(mv.expected_return)} | σ {_fmt_pct(mv.volatility)}")
        self._kpi_labels["min_var"][1].configure(text=f"Sharpe {mv.sharpe:.2f} · {_top_w(mv)}")

        self._kpi_labels["max_sharpe"][0].configure(text=f"r {_fmt_pct(ms.expected_return)} | σ {_fmt_pct(ms.volatility)}")
        self._kpi_labels["max_sharpe"][1].configure(text=f"Sharpe {ms.sharpe:.2f} · {_top_w(ms)}")

        self._kpi_labels["max_ret"][0].configure(text=f"r {_fmt_pct(mr.expected_return)} | σ {_fmt_pct(mr.volatility)}")
        self._kpi_labels["max_ret"][1].configure(text=f"Sharpe {mr.sharpe:.2f} · {_top_w(mr)}")

        self._kpi_labels["manual"][0].configure(text=f"r {_fmt_pct(mn.expected_return)} | σ {_fmt_pct(mn.volatility)}")
        self._kpi_labels["manual"][1].configure(text=f"Sharpe {mn.sharpe:.2f} · {_top_w(mn)}")

        self._kpi_labels["dataset"][0].configure(text=f"{len(res.tickers)} Activos · {len(res.returns_df)} Períodos")
        self._kpi_labels["dataset"][1].configure(text=f"MC: {len(res.mc_returns):,} · {', '.join(res.tickers[:5])}")

    def _refresh_weights_combo(self, res: MarkowitzResult) -> None:
        names = ["Min Variance", "Max Sharpe", "Max Return", "Equal Weight (1/N)", "Manual Portfolio"]
        names.extend([p.name for p in res.target_portfolios])
        self._weights_cb.configure(values=names)
        if self.view_weights_var.get() not in names:
            self.view_weights_var.set("Max Sharpe")

    # -----------------------------------------------------------------------
    # Gráficos Matplotlib
    # -----------------------------------------------------------------------
    def _draw_frontier_chart(self) -> None:
        res = self.result
        if res is None:
            return
        if self._frontier_colorbar is not None:
            try:
                self._frontier_colorbar.remove()
            except Exception:
                pass
            self._frontier_colorbar = None

        self.fig_frontier.clear()
        ax = self.fig_frontier.add_subplot(111)
        self.ax_frontier = ax

        sc = ax.scatter(
            res.mc_vols * 100.0,
            res.mc_returns * 100.0,
            c=res.mc_sharpes,
            cmap="viridis",
            s=11,
            alpha=0.55,
            edgecolors="none",
            label=tr(self.lang_name, "leg_mc", n=len(res.mc_returns)),
            zorder=2,
        )
        cbar = self.fig_frontier.colorbar(sc, ax=ax, pad=0.02, fraction=0.04)
        cbar.set_label("Sharpe Ratio", color=MUTED, fontsize=8)
        cbar.ax.tick_params(colors=MUTED, labelsize=7.5)
        self._frontier_colorbar = cbar

        # Curva de Frontera Eficiente
        ef_x = [p.volatility * 100.0 for p in res.frontier_points]
        ef_y = [p.expected_return * 100.0 for p in res.frontier_points]
        ax.plot(ef_x, ef_y, color=CYAN, linewidth=2.4, label=tr(self.lang_name, "leg_ef"), zorder=4)

        # Línea CAL (Tangente desde Rf pasando por Máx Sharpe)
        rf_plot = res.config.risk_free_rate * (res.config.periods_per_year if res.config.annualize else 1.0) * 100.0
        ms = res.max_sharpe_portfolio
        if ms.volatility > 1e-6:
            max_x = max(float(np.max(res.mc_vols)) * 100.0, float(np.max(res.asset_vols_model)) * 100.0) * 1.08
            slope = (ms.expected_return * 100.0 - rf_plot) / (ms.volatility * 100.0)
            ax.plot(
                [0.0, max_x],
                [rf_plot, rf_plot + slope * max_x],
                color=GOLD,
                linestyle="--",
                linewidth=1.2,
                alpha=0.75,
                label=tr(self.lang_name, "leg_cal"),
                zorder=3,
            )

        # Portafolios destacados
        mv = res.min_var_portfolio
        mr = res.max_return_portfolio
        eq = res.equal_weight_portfolio
        mn = res.manual_portfolio

        ax.scatter([mv.volatility * 100.0], [mv.expected_return * 100.0], marker="*", s=220, color=OK, edgecolors="#FFFFFF", linewidths=0.8, label=tr(self.lang_name, "leg_minvar"), zorder=6)
        ax.scatter([ms.volatility * 100.0], [ms.expected_return * 100.0], marker="D", s=110, color=GOLD, edgecolors="#0F172A", linewidths=1.0, label=tr(self.lang_name, "leg_sharpe"), zorder=7)
        ax.scatter([mr.volatility * 100.0], [mr.expected_return * 100.0], marker="^", s=110, color=WARN, edgecolors="#0F172A", linewidths=0.8, label=tr(self.lang_name, "leg_maxret"), zorder=6)
        ax.scatter([eq.volatility * 100.0], [eq.expected_return * 100.0], marker="s", s=80, color=PURPLE, edgecolors="#FFFFFF", linewidths=0.7, label=tr(self.lang_name, "leg_eq"), zorder=6)
        ax.scatter([mn.volatility * 100.0], [mn.expected_return * 100.0], marker="o", s=120, color=CORAL, edgecolors="#FFFFFF", linewidths=1.1, label=tr(self.lang_name, "leg_manual"), zorder=8)

        # Puntos objetivo r*
        for tp in res.target_portfolios:
            ax.scatter([tp.volatility * 100.0], [tp.expected_return * 100.0], marker="P", s=75, color="#FFFFFF", edgecolors=ACCENT, linewidths=0.9, zorder=7)

        # Activos individuales
        ax.scatter(res.asset_vols_model * 100.0, res.mean_returns * 100.0, marker="X", s=85, color="#FFFFFF", edgecolors=CYAN, linewidths=0.8, label=tr(self.lang_name, "leg_assets"), zorder=6)
        for i, ticker in enumerate(res.tickers):
            ax.annotate(
                ticker,
                (res.asset_vols_model[i] * 100.0, res.mean_returns[i] * 100.0),
                xytext=(6, 4),
                textcoords="offset points",
                color=TEXT,
                fontsize=8,
                fontweight="bold",
            )

        _style_ax(
            ax,
            title=tr(self.lang_name, "ch_frontier", n=len(res.mc_returns)),
            xlabel=tr(self.lang_name, "ax_risk") + " (%)",
            ylabel=tr(self.lang_name, "ax_ret") + " (%)",
        )
        leg = ax.legend(loc="upper left", fontsize=7.5, facecolor=PANEL, edgecolor=BORDER, labelcolor=TEXT, ncol=2)
        if leg is not None:
            leg.set_alpha(0.92)
        self.fig_frontier.tight_layout()
        self.canvas_frontier.draw_idle()

    def _find_portfolio_by_name(self, name: str) -> PortfolioPoint:
        assert self.result is not None
        res = self.result
        mapping = {
            "Min Variance": res.min_var_portfolio,
            "Max Sharpe": res.max_sharpe_portfolio,
            "Max Return": res.max_return_portfolio,
            "Equal Weight (1/N)": res.equal_weight_portfolio,
            "Manual Portfolio": res.manual_portfolio,
        }
        if name in mapping:
            return mapping[name]
        for tp in res.target_portfolios:
            if tp.name == name:
                return tp
        return res.max_sharpe_portfolio

    def _draw_weights_chart(self) -> None:
        if self.result is None:
            return
        pt = self._find_portfolio_by_name(self.view_weights_var.get())
        ax = self.ax_weights
        ax.clear()
        tickers = self.result.tickers
        vals = pt.weights * 100.0
        colors = [OK if v >= 0 else ERR for v in vals]
        y_pos = np.arange(len(tickers))

        bars = ax.barh(y_pos, vals, color=colors, height=0.6)
        ax.set_yticks(y_pos)
        ax.set_yticklabels(tickers, color=TEXT, fontsize=8.5, fontweight="bold")
        ax.invert_yaxis()
        _style_ax(ax, title=tr(self.lang_name, "ch_weights", name=pt.name))
        ax.set_xlabel("%", color=MUTED, fontsize=8)

        max_abs = max(float(np.max(np.abs(vals))), 10.0)
        ax.set_xlim(min(0.0, float(np.min(vals)) * 1.18), max_abs * 1.22)
        for bar, v in zip(bars, vals):
            x_txt = v + (max_abs * 0.02 if v >= 0 else -max_abs * 0.02)
            ha = "left" if v >= 0 else "right"
            ax.text(x_txt, bar.get_y() + bar.get_height() / 2.0, f"{v:.2f}%", va="center", ha=ha, color=TEXT, fontsize=8)

        self.fig_weights.tight_layout()
        self.canvas_weights.draw_idle()

    def _draw_mc_histograms(self, res: MarkowitzResult) -> None:
        ax1 = self.ax_mc_ret
        ax2 = self.ax_mc_vol
        ax1.clear()
        ax2.clear()

        ax1.hist(res.mc_returns * 100.0, bins=42, color=CYAN, alpha=0.72, edgecolor=BG)
        ax1.axvline(res.min_var_portfolio.expected_return * 100.0, color=OK, linestyle="--", linewidth=1.6, label=tr(self.lang_name, "leg_minvar"))
        ax1.axvline(res.max_sharpe_portfolio.expected_return * 100.0, color=GOLD, linestyle="-", linewidth=1.6, label=tr(self.lang_name, "leg_sharpe"))
        ax1.axvline(res.manual_portfolio.expected_return * 100.0, color=CORAL, linestyle="-.", linewidth=1.6, label=tr(self.lang_name, "leg_manual"))
        _style_ax(ax1, title=tr(self.lang_name, "ch_dist_ret"), xlabel=tr(self.lang_name, "ax_ret") + " (%)", ylabel=tr(self.lang_name, "ax_freq"))
        ax1.legend(fontsize=7.5, facecolor=PANEL, edgecolor=BORDER, labelcolor=TEXT)

        ax2.hist(res.mc_vols * 100.0, bins=42, color=PURPLE, alpha=0.72, edgecolor=BG)
        ax2.axvline(res.min_var_portfolio.volatility * 100.0, color=OK, linestyle="--", linewidth=1.6, label=tr(self.lang_name, "leg_minvar"))
        ax2.axvline(res.max_sharpe_portfolio.volatility * 100.0, color=GOLD, linestyle="-", linewidth=1.6, label=tr(self.lang_name, "leg_sharpe"))
        ax2.axvline(res.manual_portfolio.volatility * 100.0, color=CORAL, linestyle="-.", linewidth=1.6, label=tr(self.lang_name, "leg_manual"))
        _style_ax(ax2, title=tr(self.lang_name, "ch_dist_vol"), xlabel=tr(self.lang_name, "ax_risk") + " (%)", ylabel=tr(self.lang_name, "ax_freq"))
        ax2.legend(fontsize=7.5, facecolor=PANEL, edgecolor=BORDER, labelcolor=TEXT)

        self.fig_mc.tight_layout()
        self.canvas_mc.draw_idle()

    def _draw_corr_heatmap(self, res: MarkowitzResult) -> None:
        self.fig_corr.clear()
        ax = self.fig_corr.add_subplot(111)
        self.ax_corr = ax
        corr = res.corr_matrix
        n = len(res.tickers)

        im = ax.imshow(corr, cmap="RdYlBu", vmin=-1.0, vmax=1.0, aspect="auto")
        cbar = self.fig_corr.colorbar(im, ax=ax, fraction=0.045, pad=0.03)
        cbar.ax.tick_params(colors=MUTED, labelsize=7.5)

        ax.set_xticks(np.arange(n))
        ax.set_yticks(np.arange(n))
        ax.set_xticklabels(res.tickers, color=TEXT, fontsize=8.5, fontweight="bold", rotation=25, ha="right")
        ax.set_yticklabels(res.tickers, color=TEXT, fontsize=8.5, fontweight="bold")
        ax.set_title(tr(self.lang_name, "ch_corr"), color=TEXT, fontsize=9.5, fontweight="bold", pad=10)

        for i in range(n):
            for j in range(n):
                val = corr[i, j]
                txt_col = "#FFFFFF" if abs(val) > 0.55 else "#0F172A"
                ax.text(j, i, f"{val:.2f}", ha="center", va="center", color=txt_col, fontsize=8.5, fontweight="bold")

        self.fig_corr.tight_layout()
        self.canvas_corr.draw_idle()

    def _draw_cumulative_backtest(self, res: MarkowitzResult) -> None:
        ax = self.ax_cum
        ax.clear()
        cum = res.cumulative_df
        x = np.arange(len(cum))

        # Activos individuales con líneas finas
        for t in res.tickers:
            ax.plot(x, cum[t].to_numpy(), linewidth=1.1, alpha=0.55, linestyle=":", label=t)

        # Portafolios destacados con líneas sólidas
        ax.plot(x, cum["Min_Variance"].to_numpy(), color=OK, linewidth=2.1, label=tr(self.lang_name, "leg_minvar"))
        ax.plot(x, cum["Max_Sharpe"].to_numpy(), color=GOLD, linewidth=2.3, label=tr(self.lang_name, "leg_sharpe"))
        ax.plot(x, cum["Equal_Weight"].to_numpy(), color=PURPLE, linewidth=1.7, label=tr(self.lang_name, "leg_eq"))
        ax.plot(x, cum["Manual"].to_numpy(), color=CORAL, linewidth=2.1, linestyle="--", label=tr(self.lang_name, "leg_manual"))

        n_dates = len(res.dates)
        step = max(1, n_dates // 7)
        tick_idx = list(range(0, n_dates, step))
        ax.set_xticks(tick_idx)
        ax.set_xticklabels([res.dates[i][:7] for i in tick_idx], rotation=20, ha="right", color=MUTED, fontsize=8)
        _style_ax(ax, title=tr(self.lang_name, "ch_cum"), xlabel=tr(self.lang_name, "ax_date"), ylabel=tr(self.lang_name, "ax_base100"))
        ax.legend(loc="upper left", fontsize=7.5, facecolor=PANEL, edgecolor=BORDER, labelcolor=TEXT, ncol=2)
        self.fig_cum.tight_layout()
        self.canvas_cum.draw_idle()

    # -----------------------------------------------------------------------
    # Poblado de tablas Treeview
    # -----------------------------------------------------------------------
    def _configure_tree(self, tree: ttk.Treeview, cols: List[str], col_widths: Optional[Dict[str, int]] = None) -> None:
        tree.delete(*tree.get_children())
        tree["columns"] = cols
        for c in cols:
            tree.heading(c, text=c)
            w = col_widths.get(c, 88) if col_widths else 88
            anchor = "w" if c in ("Portfolio", "Ticker", "Fecha", "N°") else "e"
            tree.column(c, width=w, minwidth=65, anchor=anchor)

    def _populate_opt_table(self, res: MarkowitzResult) -> None:
        cols = ["Portfolio", "r", "σ", "Sharpe"] + [f"W({t})" for t in res.tickers]
        widths = {"Portfolio": 135, "r": 72, "σ": 72, "Sharpe": 64}
        self._configure_tree(self.tree_opt, cols, widths)

        rows = [
            res.min_var_portfolio,
            res.max_sharpe_portfolio,
            res.max_return_portfolio,
            res.equal_weight_portfolio,
            res.manual_portfolio,
        ] + res.target_portfolios

        for p in rows:
            vals = [p.name, _fmt_pct(p.expected_return), _fmt_pct(p.volatility), f"{p.sharpe:.3f}"]
            vals.extend([_fmt_pct(float(w), 1) for w in p.weights])
            self.tree_opt.insert("", "end", values=vals)

    def _populate_mc_table(self) -> None:
        res = self.result
        if res is None:
            return
        cols = ["N°", "σ", "r", "Sharpe"] + [f"W({t})" for t in res.tickers]
        widths = {"N°": 60, "σ": 82, "r": 82, "Sharpe": 74}
        self._configure_tree(self.tree_mc, cols, widths)

        idx_sel = self._mc_filter_cb.current()
        if idx_sel == 0:
            order = np.argsort(res.mc_sharpes)[::-1][:500]
        elif idx_sel == 1:
            order = np.argsort(res.mc_vols)[:500]
        elif idx_sel == 2:
            order = np.argsort(res.mc_returns)[::-1][:500]
        else:
            order = np.arange(min(1000, len(res.mc_returns)))

        for sim_i in order:
            vals = [
                int(sim_i) + 1,
                _fmt_pct(float(res.mc_vols[sim_i]), 2),
                _fmt_pct(float(res.mc_returns[sim_i]), 2),
                f"{float(res.mc_sharpes[sim_i]):.3f}",
            ] + [_fmt_pct(float(w), 2) for w in res.mc_weights[sim_i]]
            self.tree_mc.insert("", "end", iid=str(int(sim_i)), values=vals)

    def _populate_stats_and_cov_tables(self, res: MarkowitzResult) -> None:
        s_cols = ["Ticker", "r", "σ (Muestral)", "σ (Modelo)", "Sharpe", "Mín", "Máx", "Acumulado", "Asimetría", "Curtosis", "Precio"]
        self._configure_tree(self.tree_stats, s_cols, {"Ticker": 75})
        for _, row in res.asset_stats_df.iterrows():
            self.tree_stats.insert(
                "",
                "end",
                values=[
                    row["Ticker"],
                    _fmt_pct(float(row["Mean_Return"])),
                    _fmt_pct(float(row["Volatility"])),
                    _fmt_pct(float(row["Model_Vol"])),
                    f"{float(row['Sharpe']):.3f}",
                    _fmt_pct(float(row["Min_Period_Ret"])),
                    _fmt_pct(float(row["Max_Period_Ret"])),
                    _fmt_pct(float(row["Cumulative_Ret"])),
                    f"{float(row['Skewness']):.3f}",
                    f"{float(row['Excess_Kurtosis']):.3f}",
                    f"${float(row['Last_Price']):,.2f}",
                ],
            )

        cov_cols = ["Ticker"] + res.tickers
        self._configure_tree(self.tree_cov, cov_cols, {"Ticker": 85})
        for i, t in enumerate(res.tickers):
            self.tree_cov.insert("", "end", values=[t] + [f"{float(v):.6f}" for v in res.cov_matrix[i]])

    def _populate_prices_table(self, res: MarkowitzResult) -> None:
        cols = ["Fecha"] + res.tickers + [f"r({t})" for t in res.tickers]
        self._configure_tree(self.tree_prices, cols, {"Fecha": 95})
        for idx_dt, row_p in res.prices_df.iloc[::-1].iterrows():
            dt_s = str(idx_dt)[:10]
            p_vals = [f"${float(row_p[t]):,.2f}" for t in res.tickers]
            if idx_dt in res.returns_df.index:
                r_vals = [_fmt_pct(float(res.returns_df.loc[idx_dt, t])) for t in res.tickers]
            else:
                r_vals = ["--"] * len(res.tickers)
            self.tree_prices.insert("", "end", values=[dt_s] + p_vals + r_vals)

    # -----------------------------------------------------------------------
    # Simulador interactivo de Portafolio Manual (Sliders Wi)
    # -----------------------------------------------------------------------
    def _rebuild_manual_sliders(self, res: MarkowitzResult) -> None:
        for w in self.sliders_frame.winfo_children():
            w.destroy()
        self._manual_sliders.clear()

        weights = res.manual_portfolio.weights
        for i, ticker in enumerate(res.tickers):
            var = tk.DoubleVar(value=round(float(weights[i]) * 100.0, 2))
            row_f = tk.Frame(self.sliders_frame, bg=CARD, pady=5)
            row_f.pack(fill="x")

            top_l = tk.Frame(row_f, bg=CARD)
            top_l.pack(fill="x")
            tk.Label(top_l, text=ticker, bg=CARD, fg=TEXT, font=("Segoe UI", 10, "bold")).pack(side="left")
            lbl_pct = tk.Label(top_l, text=f"{var.get():.2f}%", bg=CARD, fg=CYAN, font=("Consolas", 9, "bold"))
            lbl_pct.pack(side="right")

            scale = tk.Scale(
                row_f,
                from_=-50.0 if res.config.allow_short else 0.0,
                to=100.0,
                resolution=0.5,
                orient="horizontal",
                variable=var,
                bg=CARD,
                fg=TEXT,
                troughcolor=PANEL,
                highlightthickness=0,
                activebackground=ACCENT,
                showvalue=False,
                command=lambda _v: self._on_slider_moved(),
            )
            scale.pack(fill="x")
            self._manual_sliders.append((ticker, var, lbl_pct))

        self._refresh_manual_summary_only()

    def _on_slider_moved(self) -> None:
        if self.result is None:
            return
        raw = []
        for _t, var, lbl in self._manual_sliders:
            v = float(var.get())
            lbl.configure(text=f"{v:.2f}%")
            raw.append(v / 100.0)
        s = sum(raw)
        if abs(s) < 1e-6:
            return
        w_norm = np.array(raw, dtype=float) / s
        self.manual_weights_override = list(w_norm)
        self._refresh_manual_summary_only(w_override=w_norm)

    def _refresh_manual_summary_only(self, w_override: Optional[np.ndarray] = None) -> None:
        if self.result is None:
            return
        res = self.result
        w = w_override if w_override is not None else res.manual_portfolio.weights
        rf = res.config.risk_free_rate * (res.config.periods_per_year if res.config.annualize else 1.0)
        r_p = float(w @ res.mean_returns)
        vol_p = float(np.sqrt(max(float(w @ res.cov_matrix @ w), 0.0)))
        sharpe_p = (r_p - rf) / vol_p if vol_p > 1e-12 else 0.0
        raw_sum = sum(float(v.get()) for _, v, _ in self._manual_sliders)

        res.manual_portfolio = PortfolioPoint(
            name="Manual Portfolio",
            weights=w.copy(),
            expected_return=r_p,
            volatility=vol_p,
            sharpe=sharpe_p,
        )
        self.lbl_manual_live.configure(
            text=f"Sum Raw: {raw_sum:.1f}% → Normalized\nr = {_fmt_pct(r_p)}   σ = {_fmt_pct(vol_p)}   Sharpe = {sharpe_p:.3f}"
        )
        self._update_kpis(res)
        self._draw_frontier_chart()
        if self.view_weights_var.get() == "Manual Portfolio":
            self._draw_weights_chart()

    def _on_normalize_manual_weights(self) -> None:
        if not self._manual_sliders:
            return
        raw = [float(v.get()) for _, v, _ in self._manual_sliders]
        s = sum(raw)
        if abs(s) < 1e-6:
            norm = [100.0 / len(raw)] * len(raw)
        else:
            norm = [(x / s) * 100.0 for x in raw]
        for (_t, var, lbl), val in zip(self._manual_sliders, norm):
            var.set(round(val, 2))
            lbl.configure(text=f"{val:.2f}%")
        self.manual_weights_override = [x / 100.0 for x in norm]
        self.recalculate_all()

    def _load_preset_into_manual(self, preset_key: str) -> None:
        if self.result is None:
            return
        res = self.result
        pt = {
            "min_var": res.min_var_portfolio,
            "max_sharpe": res.max_sharpe_portfolio,
            "equal": res.equal_weight_portfolio,
        }[preset_key]
        self.manual_weights_override = list(pt.weights)
        self.recalculate_all()

    def _on_apply_mc_row_to_manual(self) -> None:
        if self.result is None:
            return
        sel = self.tree_mc.selection()
        if not sel:
            return
        idx = int(sel[0])
        self.manual_weights_override = list(self.result.mc_weights[idx])
        self.recalculate_all()
        self.notebook.select(self.tab_frontier)

    # -----------------------------------------------------------------------
    # Eventos de controles e importación/exportación
    # -----------------------------------------------------------------------
    def _on_language_change(self, _event=None) -> None:
        chosen = self.lang_var.get()
        if chosen in UI_LANGUAGES and chosen != self.lang_name:
            self.lang_name = chosen
            save_ui_lang_pref(BASE_DIR, chosen)
            cur_tab = self.notebook.index("current")
            self._build_ui()
            self.notebook.select(cur_tab)
            self.recalculate_all()

    def _on_cov_mode_change(self, _event=None) -> None:
        self.cov_mode_var.set("pop" if self._cov_cb.current() == 0 else "samp")
        self.recalculate_all()

    def _on_ret_mode_change(self, _event=None) -> None:
        self.ret_mode_var.set("simple" if self._ret_cb.current() == 0 else "log")
        self.recalculate_all()

    def _on_add_target_return(self) -> None:
        try:
            r_pct = float(self.target_r_var.get())
        except ValueError:
            return
        r_val = r_pct / 100.0
        if self.annualize_var.get():
            r_val = r_val / PERIODS_PER_YEAR_MAP.get(self.freq_key, 12.0)
        if not any(abs(x - r_val) < 1e-6 for x in self.custom_targets):
            self.custom_targets.append(r_val)
        self.recalculate_all()

    def _on_load_benchmark(self) -> None:
        self.prices_df, self.freq_key = load_benchmark_dataset()
        self.custom_targets = [0.018, 0.020, 0.0225]
        self.manual_weights_override = None
        self.recalculate_all()

    def _on_import_file(self) -> None:
        fp = filedialog.askopenfilename(
            parent=self,
            title=tr(self.lang_name, "btn_import"),
            filetypes=[("Excel / CSV", "*.xlsx *.csv"), ("All files", "*.*")],
        )
        if not fp:
            return
        try:
            df, freq = load_prices_from_file(fp)
            self.prices_df = df
            self.freq_key = freq
            self.manual_weights_override = None
            # Ajustar puntos objetivo automáticamente al rango real del nuevo dataset
            ret_m = df.pct_change().dropna().mean()
            r_lo, r_hi = float(ret_m.min()), float(ret_m.max())
            if r_hi > r_lo:
                self.custom_targets = [float(x) for x in np.linspace(r_lo + 0.25 * (r_hi - r_lo), r_lo + 0.75 * (r_hi - r_lo), 3)]
            self.recalculate_all()
        except Exception as exc:
            messagebox.showerror("Import Error", str(exc), parent=self)

    def _on_open_library_dialog(self) -> None:
        tickers = list_library_tickers(LIBRARY_JSON_PATH)
        if not tickers:
            messagebox.showwarning("Library", f"No tickers found in:\n{LIBRARY_JSON_PATH}", parent=self)
            return

        dlg = tk.Toplevel(self)
        dlg.title(tr(self.lang_name, "lib_title"))
        dlg.geometry("460x500")
        dlg.configure(bg=BG)
        dlg.transient(self)
        dlg.grab_set()

        tk.Label(dlg, text=tr(self.lang_name, "lib_hint"), bg=BG, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=14, pady=10).pack(anchor="w")

        lb_wrap = tk.Frame(dlg, bg=CARD, padx=6, pady=6)
        lb_wrap.pack(fill="both", expand=True, padx=14)
        lb = tk.Listbox(
            lb_wrap,
            selectmode="multiple",
            bg=CARD,
            fg=TEXT,
            selectbackground=ACCENT,
            selectforeground=TEXT,
            font=("Consolas", 10),
            relief="flat",
        )
        sb = ttk.Scrollbar(lb_wrap, orient="vertical", command=lb.yview)
        lb.configure(yscrollcommand=sb.set)
        lb.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        defaults = {"GOOGL", "MSFT", "NVDA", "KO", "PG"}
        for idx, t in enumerate(tickers):
            lb.insert("end", t)
            if t in defaults:
                lb.selection_set(idx)

        bot = tk.Frame(dlg, bg=PANEL, padx=14, pady=10)
        bot.pack(fill="x", side="bottom")
        tk.Label(bot, text=tr(self.lang_name, "lib_freq"), bg=PANEL, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        freq_cb = ttk.Combobox(bot, values=["monthly", "weekly"], state="readonly", width=10)
        freq_cb.current(0)
        freq_cb.pack(side="left", padx=8)

        def _apply() -> None:
            sel = [lb.get(i) for i in lb.curselection()]
            if len(sel) < 2:
                messagebox.showwarning("Markowitz", tr(self.lang_name, "lib_hint"), parent=dlg)
                return
            try:
                df, fk = load_prices_from_library(LIBRARY_JSON_PATH, sel, resample_freq=freq_cb.get())
                dlg.destroy()
                self.prices_df = df
                self.freq_key = fk
                self.manual_weights_override = None
                ret_m = df.pct_change().dropna().mean()
                r_lo, r_hi = float(ret_m.min()), float(ret_m.max())
                self.custom_targets = [float(x) for x in np.linspace(r_lo + 0.25 * (r_hi - r_lo), r_lo + 0.75 * (r_hi - r_lo), 3)]
                self.recalculate_all()
            except Exception as exc:
                messagebox.showerror("Library Error", str(exc), parent=dlg)

        tk.Button(bot, text=tr(self.lang_name, "lib_load"), bg=OK, fg="#0F172A", relief="flat", padx=12, pady=5, font=("Segoe UI", 9, "bold"), cursor="hand2", command=_apply).pack(side="right")

    def _on_open_yfinance_dialog(self) -> None:
        if self._busy:
            return
        dlg = tk.Toplevel(self)
        dlg.title(tr(self.lang_name, "yf_title"))
        dlg.geometry("460x220")
        dlg.configure(bg=BG)
        dlg.transient(self)
        dlg.grab_set()

        tickers_var = tk.StringVar(value="CAT, NFLX, XOM, WMT")
        period_var = tk.StringVar(value="5y")
        interval_var = tk.StringVar(value="1mo")

        frm = tk.Frame(dlg, bg=BG, padx=16, pady=14)
        frm.pack(fill="both", expand=True)

        tk.Label(frm, text=tr(self.lang_name, "yf_tickers"), bg=BG, fg=TEXT, font=("Segoe UI", 9, "bold")).pack(anchor="w")
        tk.Entry(frm, textvariable=tickers_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", font=("Consolas", 10)).pack(fill="x", pady=(4, 12), ipady=5)

        opt_r = tk.Frame(frm, bg=BG)
        opt_r.pack(fill="x", pady=(0, 14))
        tk.Label(opt_r, text=tr(self.lang_name, "yf_period"), bg=BG, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Combobox(opt_r, textvariable=period_var, values=["1y", "2y", "3y", "5y", "10y"], state="readonly", width=7).pack(side="left", padx=(6, 16))
        tk.Label(opt_r, text=tr(self.lang_name, "yf_interval"), bg=BG, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Combobox(opt_r, textvariable=interval_var, values=["1mo", "1wk", "1d"], state="readonly", width=7).pack(side="left", padx=6)

        def _download() -> None:
            raw_list = [t.strip().upper() for t in tickers_var.get().split(",") if t.strip()]
            if len(raw_list) < 2:
                messagebox.showwarning("Yahoo Finance", tr(self.lang_name, "yf_tickers"), parent=dlg)
                return
            per = period_var.get()
            itv = interval_var.get()
            dlg.destroy()
            self._busy = True
            self.status_var.set(tr(self.lang_name, "status_loading"))

            def _worker() -> None:
                try:
                    df, fk = load_prices_from_yfinance(raw_list, period=per, interval=itv)
                    self.after(0, lambda: _on_done(df, fk, None))
                except Exception as exc:
                    self.after(0, lambda e=exc: _on_done(None, "monthly", e))

            def _on_done(df: Optional[pd.DataFrame], fk: str, err: Optional[Exception]) -> None:
                self._busy = False
                if err is not None or df is None:
                    messagebox.showerror("Yahoo Finance", str(err), parent=self)
                    self.recalculate_all()
                    return
                self.prices_df = df
                self.freq_key = fk
                self.manual_weights_override = None
                ret_m = df.pct_change().dropna().mean()
                r_lo, r_hi = float(ret_m.min()), float(ret_m.max())
                self.custom_targets = [float(x) for x in np.linspace(r_lo + 0.25 * (r_hi - r_lo), r_lo + 0.75 * (r_hi - r_lo), 3)]
                self.recalculate_all()

            threading.Thread(target=_worker, daemon=True).start()

        tk.Button(frm, text=tr(self.lang_name, "yf_go"), bg="#7C3AED", fg="#FFFFFF", relief="flat", padx=14, pady=6, font=("Segoe UI", 9, "bold"), cursor="hand2", command=_download).pack(anchor="e")

    def _on_export_excel(self) -> None:
        if self.result is None:
            return
        fp = filedialog.asksaveasfilename(
            parent=self,
            title=tr(self.lang_name, "btn_export"),
            defaultextension=".xlsx",
            initialfile="Portafolio_Markowitz_Resultados.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not fp:
            return
        try:
            saved = export_markowitz_excel(self.result, fp)
            messagebox.showinfo("Export Excel", f"Exportado correctamente:\n{saved}", parent=self)
        except Exception as exc:
            messagebox.showerror("Export Error", str(exc), parent=self)


def main() -> None:
    app = MarkowitzApp()
    app.mainloop()


if __name__ == "__main__":
    main()
