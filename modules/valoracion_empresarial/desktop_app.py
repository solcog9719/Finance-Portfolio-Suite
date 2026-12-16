# -*- coding: utf-8 -*-
"""
Valoracion Empresarial Pro — Aplicacion de Escritorio Nativa (Tkinter + ttk + Matplotlib).

Diseno corporativo alineado con Menu Maestro Pro (#0F172A, #111827, #1F2937, #2563EB).
Consume directamente el motor financiero verificado (`engine/`).
"""

from __future__ import annotations

import json
from pathlib import Path
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any

import matplotlib

matplotlib.use("TkAgg")
matplotlib.rcParams["font.sans-serif"] = ["Microsoft YaHei", "Yu Gothic", "Segoe UI", "DejaVu Sans"]
matplotlib.rcParams["axes.unicode_minus"] = False
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import numpy as np
import pandas as pd

from engine.excel_io import export_full_report_xlsx, parse_modelo_financiero_xlsx
from engine.i18n import UI_LANGUAGES, load_ui_lang_pref, save_ui_lang_pref, tr
from engine.kpi_analytics import KPI_CAT_MAP, format_kpi_value
from engine.library_connector import (
    FinancialLibraryRepository,
    apply_reference_to_inputs,
    build_simulation_reference,
)
from engine.market_data import fetch_live_market_data
from engine.outputs import (
    FullValuationModel,
    run_full_model,
    run_monte_carlo,
    run_sensitivity_grid,
)
from engine.schemas import (
    CATALOGO_PAISES,
    CargoNomina,
    ModeloFinancieroInputs,
    build_default_googl_optimista,
    build_presets,
)
from ui_kpi_dashboard import Kpi51BiTab
from ui_library_tab import LibraryHistoryTab

BASE_DIR = Path(__file__).resolve().parent
HISTORY_FILE = BASE_DIR / "outputs_history.json"

# ---------------------------------------------------------------------------
# Paleta corporativa Menu Maestro Pro
# ---------------------------------------------------------------------------
BG = "#0F172A"
PANEL = "#111827"
CARD = "#1F2937"
CARD_HI = "#273449"
TEXT = "#E5E7EB"
MUTED = "#9CA3AF"
ACCENT = "#2563EB"
ACCENT_HI = "#1D4ED8"
OK = "#10B981"
WARN = "#F59E0B"
ERR = "#EF4444"
BORDER = "#334155"
SECTION_BG = "#1E3A5F"
ROW_ALT = "#162032"


def fmt_money(val: float | None, decimals: int = 0) -> str:
    if val is None:
        return "N/A"
    if abs(val) >= 1e9:
        return f"$ {val / 1e9:,.2f} B"
    if abs(val) >= 1e6:
        return f"$ {val / 1e6:,.2f} M"
    return f"$ {val:,.{decimals}f}"


def fmt_full(val: float | None, decimals: int = 2) -> str:
    if val is None:
        return "N/A"
    return f"$ {val:,.{decimals}f}"


def fmt_pct(val: float | None, decimals: int = 2) -> str:
    if val is None:
        return "N/A"
    return f"{val * 100:,.{decimals}f}%"


def style_mpl_ax(ax: Any, title: str = "") -> None:
    ax.set_facecolor(CARD)
    ax.tick_params(colors=MUTED, labelsize=8)
    for spine in ax.spines.values():
        spine.set_color(BORDER)
    ax.grid(color=BORDER, linestyle="--", linewidth=0.5, alpha=0.55)
    if title:
        ax.set_title(title, color=TEXT, fontsize=9.5, fontweight="bold", pad=8)


class ScrollableFrame(ttk.Frame):
    """Reusable dark-themed scrollable container."""

    def __init__(self, parent: tk.Widget) -> None:
        super().__init__(parent)
        self.canvas = tk.Canvas(self, bg=BG, highlightthickness=0, borderwidth=0)
        self.vscroll = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)

        self.win_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vscroll.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.vscroll.pack(side="right", fill="y")

        self.inner.bind(
            "<Configure>",
            lambda _e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.canvas.bind(
            "<Configure>",
            lambda e: self.canvas.itemconfigure(self.win_id, width=e.width),
        )
        self.canvas.bind("<Enter>", self._bind_wheel)
        self.canvas.bind("<Leave>", self._unbind_wheel)

    def _bind_wheel(self, _e: Any) -> None:
        self.canvas.bind_all(
            "<MouseWheel>",
            lambda e: self.canvas.yview_scroll(int(-e.delta / 120), "units"),
        )

    def _unbind_wheel(self, _e: Any) -> None:
        self.canvas.unbind_all("<MouseWheel>")


def make_treeview(
    parent: tk.Widget,
    columns: list[str],
    rows: list[list[Any]],
    col_widths: dict[str, int] | None = None,
    height: int = 12,
    first_col_anchor: str = "w",
) -> ttk.Treeview:
    frame = ttk.Frame(parent)
    frame.pack(fill="both", expand=True, padx=4, pady=4)

    tree = ttk.Treeview(frame, columns=columns, show="headings", height=height)
    vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")
    frame.rowconfigure(0, weight=1)
    frame.columnconfigure(0, weight=1)

    tree.tag_configure("even", background=CARD, foreground=TEXT)
    tree.tag_configure("odd", background=ROW_ALT, foreground=TEXT)
    tree.tag_configure("total", background=SECTION_BG, foreground="#FFFFFF")

    for idx, col in enumerate(columns):
        anchor = first_col_anchor if idx == 0 else "e"
        width = (col_widths or {}).get(col, 210 if idx == 0 else 130)
        tree.heading(col, text=col, anchor=anchor)
        tree.column(col, width=width, minwidth=80, anchor=anchor)

    for r_i, row in enumerate(rows):
        label = str(row[0]) if row else ""
        is_tot = any(
            k in label.upper()
            for k in ("TOTAL", "EBITDA", "EBIT", "UDI", "UAI", "SUMAS IGUALES", "VALOR EMPRESARIAL")
        )
        tag = "total" if is_tot else ("even" if r_i % 2 == 0 else "odd")
        tree.insert("", "end", values=row, tags=(tag,))

    return tree


class CargoDialog(tk.Toplevel):
    """Modal dialog to add or edit a payroll position."""

    def __init__(self, parent: tk.Widget, initial: CargoNomina | None = None) -> None:
        super().__init__(parent)
        self.title("Cargo de Nomina")
        self.geometry("380x240")
        self.resizable(False, False)
        self.configure(bg=PANEL)
        self.transient(parent)
        self.grab_set()
        self.result: CargoNomina | None = None

        frm = ttk.Frame(self, style="Panel.TFrame", padding=16)
        frm.pack(fill="both", expand=True)

        self.var_cargo = tk.StringVar(value=initial.cargo if initial else "")
        self.var_cant = tk.StringVar(value=str(initial.cantidad if initial else 10))
        self.var_sal = tk.StringVar(value=str(initial.salario_mensual if initial else 10000))
        self.var_dpto = tk.StringVar(value=initial.departamento if initial else "administracion")

        fields = [
            ("Cargo:", ttk.Entry(frm, textvariable=self.var_cargo, width=28)),
            ("Cantidad:", ttk.Entry(frm, textvariable=self.var_cant, width=28)),
            ("Salario mensual ($):", ttk.Entry(frm, textvariable=self.var_sal, width=28)),
            (
                "Departamento:",
                ttk.Combobox(
                    frm,
                    textvariable=self.var_dpto,
                    values=["administracion", "ventas", "produccion"],
                    state="readonly",
                    width=25,
                ),
            ),
        ]
        for r, (lbl, widget) in enumerate(fields):
            ttk.Label(frm, text=lbl, style="PanelText.TLabel").grid(
                row=r, column=0, sticky="w", pady=6, padx=(0, 8)
            )
            widget.grid(row=r, column=1, sticky="ew", pady=6)

        btns = ttk.Frame(frm, style="Panel.TFrame")
        btns.grid(row=4, column=0, columnspan=2, sticky="e", pady=(14, 0))
        ttk.Button(btns, text="Cancelar", style="Ghost.TButton", command=self.destroy).pack(
            side="left", padx=(0, 8)
        )
        ttk.Button(btns, text="Guardar", style="Accent.TButton", command=self._save).pack(
            side="left"
        )
        self.wait_window(self)

    def _save(self) -> None:
        try:
            cargo = self.var_cargo.get().strip()
            if not cargo:
                raise ValueError("El nombre del cargo es obligatorio.")
            cant = int(float(self.var_cant.get()))
            sal = float(self.var_sal.get())
            dpto = self.var_dpto.get().strip()
            self.result = CargoNomina(
                cargo=cargo, cantidad=cant, salario_mensual=sal, departamento=dpto
            )
            self.destroy()
        except Exception as exc:
            messagebox.showerror("Dato invalido", str(exc), parent=self)


class ValoracionDesktopApp(tk.Tk):
    """Main desktop window integrated into Menu Maestro Pro."""

    def __init__(self) -> None:
        super().__init__()
        self.title("Valoracion Empresarial Pro — 7 Magnificas")
        self.geometry("1380x860")
        self.minsize(1120, 720)
        self.configure(bg=BG)

        self.inputs: ModeloFinancieroInputs = build_default_googl_optimista(
            modo_calculo="corregido"
        )
        self.presets = build_presets()
        self.lib_repo = FinancialLibraryRepository()
        self.model: FullValuationModel = run_full_model(self.inputs)

        self.ui_lang_name_var = tk.StringVar(value=load_ui_lang_pref(BASE_DIR))
        self.title(tr(self._lang(), "win_title"))

        self.status_var = tk.StringVar(value="Listo. Modelo GOOGL OPTIMISTA cargado.")
        self.modo_var = tk.StringVar(value="corregido")
        self.preset_var = tk.StringVar(value="GOOGL - OPTIMISTA (Original)")
        tickers_lib = self.lib_repo.unique_tickers()
        self.lib_ref_ticker_var = tk.StringVar(value="GOOGL" if "GOOGL" in tickers_lib else (tickers_lib[0] if tickers_lib else "GOOGL"))
        self.lib_ref_summary_var = tk.StringVar(value="")

        self._input_vars: dict[str, tuple[tk.Variable, str]] = {}
        self._build_style()
        self._build_layout()
        self._render_all()

    def _lang(self) -> str:
        return UI_LANGUAGES.get(self.ui_lang_name_var.get(), "es")

    # ------------------------------------------------------------------ Style
    def _build_style(self) -> None:
        s = ttk.Style(self)
        try:
            s.theme_use("clam")
        except tk.TclError:
            pass

        s.configure(".", background=BG, foreground=TEXT, font=("Segoe UI", 9))
        s.configure("TFrame", background=BG)
        s.configure("Panel.TFrame", background=PANEL)
        s.configure("Card.TFrame", background=CARD, borderwidth=1, relief="solid")
        s.configure("Header.TFrame", background=PANEL)

        s.configure("Title.TLabel", background=PANEL, foreground=TEXT, font=("Segoe UI", 15, "bold"))
        s.configure("Subtitle.TLabel", background=PANEL, foreground=MUTED, font=("Segoe UI", 9))
        s.configure("PanelText.TLabel", background=PANEL, foreground=TEXT, font=("Segoe UI", 9))
        s.configure("CardTitle.TLabel", background=CARD, foreground=MUTED, font=("Segoe UI", 8, "bold"))
        s.configure("CardVal.TLabel", background=CARD, foreground=TEXT, font=("Segoe UI", 13, "bold"))
        s.configure("CardSub.TLabel", background=CARD, foreground=MUTED, font=("Segoe UI", 8))
        s.configure("Section.TLabel", background=BG, foreground=TEXT, font=("Segoe UI", 11, "bold"))
        s.configure("GroupTitle.TLabel", background=CARD, foreground="#60A5FA", font=("Segoe UI", 10, "bold"))
        s.configure("FieldLabel.TLabel", background=CARD, foreground=TEXT, font=("Segoe UI", 9))

        s.configure(
            "Accent.TButton",
            background=ACCENT,
            foreground="white",
            font=("Segoe UI", 9, "bold"),
            borderwidth=0,
            padding=(12, 6),
        )
        s.map("Accent.TButton", background=[("active", ACCENT_HI), ("pressed", ACCENT_HI)])

        s.configure(
            "Success.TButton",
            background=OK,
            foreground="#052E16",
            font=("Segoe UI", 9, "bold"),
            borderwidth=0,
            padding=(12, 6),
        )
        s.map("Success.TButton", background=[("active", "#059669")])

        s.configure(
            "Ghost.TButton",
            background=CARD,
            foreground=TEXT,
            borderwidth=1,
            padding=(10, 5),
        )
        s.map("Ghost.TButton", background=[("active", CARD_HI)])

        s.configure(
            "TNotebook",
            background=BG,
            borderwidth=0,
        )
        s.configure(
            "TNotebook.Tab",
            background=PANEL,
            foreground=MUTED,
            padding=(14, 8),
            font=("Segoe UI", 9, "bold"),
        )
        s.map(
            "TNotebook.Tab",
            background=[("selected", ACCENT), ("active", CARD_HI)],
            foreground=[("selected", "#FFFFFF"), ("active", TEXT)],
        )

        s.configure(
            "Treeview",
            background=CARD,
            foreground=TEXT,
            fieldbackground=CARD,
            rowheight=24,
            borderwidth=0,
            font=("Segoe UI", 9),
        )
        s.configure(
            "Treeview.Heading",
            background=PANEL,
            foreground="#93C5FD",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
        )
        s.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "#FFFFFF")])

        s.configure(
            "TEntry",
            fieldbackground="#0B1220",
            foreground=TEXT,
            insertcolor=TEXT,
            bordercolor=BORDER,
        )
        s.configure(
            "TCombobox",
            fieldbackground="#0B1220",
            background=CARD,
            foreground=TEXT,
            arrowcolor=TEXT,
        )

    # ------------------------------------------------------------------ Layout
    def _build_layout(self) -> None:
        lang = self._lang()
        # Header
        header = ttk.Frame(self, style="Header.TFrame", padding=(16, 10))
        header.pack(fill="x")

        left_h = ttk.Frame(header, style="Header.TFrame")
        left_h.pack(side="left", fill="x", expand=True)
        self.lbl_app_title = ttk.Label(left_h, text=tr(lang, "app_title"), style="Title.TLabel")
        self.lbl_app_title.pack(anchor="w")
        self.lbl_app_sub = ttk.Label(left_h, text=tr(lang, "app_subtitle"), style="Subtitle.TLabel")
        self.lbl_app_sub.pack(anchor="w")

        right_h = ttk.Frame(header, style="Header.TFrame")
        right_h.pack(side="right")

        self.lbl_hdr_lang = ttk.Label(right_h, text=tr(lang, "lbl_lang"), style="PanelText.TLabel")
        self.lbl_hdr_lang.pack(side="left", padx=(0, 4))
        cb_lang = ttk.Combobox(
            right_h,
            textvariable=self.ui_lang_name_var,
            values=list(UI_LANGUAGES.keys()),
            state="readonly",
            width=11,
        )
        cb_lang.pack(side="left", padx=(0, 8))
        cb_lang.bind("<<ComboboxSelected>>", lambda _e: self._on_language_changed())

        self.lbl_hdr_scen = ttk.Label(right_h, text=tr(lang, "lbl_scenario"), style="PanelText.TLabel")
        self.lbl_hdr_scen.pack(side="left", padx=(0, 4))
        cb_preset = ttk.Combobox(
            right_h,
            textvariable=self.preset_var,
            values=list(self.presets.keys()),
            state="readonly",
            width=24,
        )
        cb_preset.pack(side="left", padx=(0, 6))
        cb_preset.bind("<<ComboboxSelected>>", lambda _e: self._apply_preset())

        self.lbl_hdr_motor = ttk.Label(right_h, text=tr(lang, "lbl_motor"), style="PanelText.TLabel")
        self.lbl_hdr_motor.pack(side="left", padx=(6, 4))
        cb_modo = ttk.Combobox(
            right_h,
            textvariable=self.modo_var,
            values=["corregido", "exacto_sheets"],
            state="readonly",
            width=13,
        )
        cb_modo.pack(side="left", padx=(0, 8))
        cb_modo.bind("<<ComboboxSelected>>", lambda _e: self._recalculate_from_form())

        self.btn_hdr_imp = ttk.Button(right_h, text=tr(lang, "btn_import"), style="Ghost.TButton", command=self._import_file)
        self.btn_hdr_imp.pack(side="left", padx=3)
        self.btn_hdr_live = ttk.Button(right_h, text=tr(lang, "btn_live"), style="Ghost.TButton", command=self._fetch_market_async)
        self.btn_hdr_live.pack(side="left", padx=3)
        self.btn_hdr_exp = ttk.Button(right_h, text=tr(lang, "btn_export"), style="Success.TButton", command=self._export_excel)
        self.btn_hdr_exp.pack(side="left", padx=(3, 0))

        ttk.Separator(self, orient="horizontal").pack(fill="x")

        # Main Notebook
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=10, pady=8)

        self.tab_dash = ttk.Frame(self.nb)
        self.tab_bi = Kpi51BiTab(
            self.nb,
            base_dir=BASE_DIR,
            history_file=HISTORY_FILE,
            get_current_kpis=lambda: self.model.kpis_51,
            on_status=lambda msg: self.status_var.set(msg),
            get_lang=self._lang,
        )
        self.tab_library = LibraryHistoryTab(
            self.nb,
            repo=self.lib_repo,
            on_apply_reference=self._apply_library_reference,
            on_status=lambda msg: self.status_var.set(msg),
            get_lang=self._lang,
        )
        self.tab_inputs = ttk.Frame(self.nb)
        self.tab_budgets = ttk.Frame(self.nb)
        self.tab_states = ttk.Frame(self.nb)
        self.tab_sens = ttk.Frame(self.nb)
        self.tab_outputs = ttk.Frame(self.nb)

        tab_lbls = tr(lang, "tabs")
        self.nb.add(self.tab_dash, text=f"  {tab_lbls[0]}  ")
        self.nb.add(self.tab_bi, text=f"  {tab_lbls[1]}  ")
        self.nb.add(self.tab_library, text=f"  {tab_lbls[2]}  ")
        self.nb.add(self.tab_inputs, text=f"  {tab_lbls[3]}  ")
        self.nb.add(self.tab_budgets, text=f"  {tab_lbls[4]}  ")
        self.nb.add(self.tab_states, text=f"  {tab_lbls[5]}  ")
        self.nb.add(self.tab_sens, text=f"  {tab_lbls[6]}  ")
        self.nb.add(self.tab_outputs, text=f"  {tab_lbls[7]}  ")

        # Footer
        footer = ttk.Frame(self, style="Panel.TFrame", padding=(14, 6))
        footer.pack(fill="x", side="bottom")
        self.lbl_footer = ttk.Label(
            footer,
            text=tr(lang, "footer_note"),
            style="Subtitle.TLabel",
        )
        self.lbl_footer.pack(side="left")
        ttk.Label(footer, textvariable=self.status_var, style="Subtitle.TLabel").pack(side="right")

        self._build_inputs_tab()
        self._build_sensitivity_tab()

    def _on_language_changed(self) -> None:
        lang_name = self.ui_lang_name_var.get()
        save_ui_lang_pref(BASE_DIR, lang_name)
        lang = self._lang()

        self.title(tr(lang, "win_title"))
        self.lbl_app_title.configure(text=tr(lang, "app_title"))
        self.lbl_app_sub.configure(text=tr(lang, "app_subtitle"))
        self.lbl_hdr_lang.configure(text=tr(lang, "lbl_lang"))
        self.lbl_hdr_scen.configure(text=tr(lang, "lbl_scenario"))
        self.lbl_hdr_motor.configure(text=tr(lang, "lbl_motor"))
        self.btn_hdr_imp.configure(text=tr(lang, "btn_import"))
        self.btn_hdr_live.configure(text=tr(lang, "btn_live"))
        self.btn_hdr_exp.configure(text=tr(lang, "btn_export"))
        self.lbl_footer.configure(text=tr(lang, "footer_note"))

        for idx, lbl in enumerate(tr(lang, "tabs")):
            self.nb.tab(idx, text=f"  {lbl}  ")

        # Update Inputs & Sensitivity labels in-place
        self.lbl_inputs_hdr.configure(text=tr(lang, "inputs_hdr"))
        self.btn_inputs_recalc.configure(text=tr(lang, "btn_recalc"))
        self.lbl_ref_hdr.configure(text=tr(lang, "lib_ref_lbl"))
        self.btn_ref_rat.configure(text=tr(lang, "btn_load_rat"))
        self.btn_ref_scale.configure(text=tr(lang, "btn_load_scale"))
        self.btn_ref_lib.configure(text=tr(lang, "btn_go_lib"))
        for g_key, g_lbl in self._group_labels.items():
            g_lbl.configure(text=tr(lang, g_key))
        self.btn_nom_add.configure(text=tr(lang, "btn_add_role"))
        self.btn_nom_edit.configure(text=tr(lang, "btn_edit"))
        self.btn_nom_del.configure(text=tr(lang, "btn_del"))

        self.lbl_sens_x.configure(text=tr(lang, "sens_x"))
        self.lbl_sens_y.configure(text=tr(lang, "sens_y"))
        self.lbl_sens_m.configure(text=tr(lang, "sens_m"))
        self.lbl_sens_sims.configure(text=tr(lang, "sens_sims"))
        self.btn_sens_mc.configure(text=tr(lang, "btn_mc"))
        if self.mc_df is None:
            self.mc_stats_var.set(tr(lang, "mc_idle"))

        self.tab_bi.apply_language(lang)
        self.tab_library.apply_language(lang)
        self._render_all()
        self.status_var.set(f"{tr(lang, 'lbl_lang')} {lang_name}")

    # ------------------------------------------------------------------ Actions
    def _apply_preset(self) -> None:
        key = self.preset_var.get()
        chosen = self.presets[key].model_copy(deep=True)
        chosen.modo_calculo = self.modo_var.get()
        self.inputs = chosen
        self._sync_vars_from_inputs()
        self.model = run_full_model(self.inputs)
        self._render_all()
        self.status_var.set(f"Escenario aplicado: {key}")

    def _refresh_lib_ref_summary(self) -> None:
        ticker = self.lib_ref_ticker_var.get()
        item = self.lib_repo.find_by_ticker(ticker)
        if not item:
            self.lib_ref_summary_var.set("Biblioteca no encontrada o sin empresas cargadas.")
            return
        ref = build_simulation_reference(self.lib_repo, item)
        px = f"$ {ref['precio_accion']:,.2f}" if ref.get("precio_accion") is not None else "N/D"
        bt = f"{ref['beta']:.2f}x" if ref.get("beta") is not None else "N/D"
        cr = f"{ref['crec_ingresos']*100:.1f}%" if ref.get("crec_ingresos") is not None else "N/D"
        mb = f"{ref['margen_bruto']*100:.1f}%" if ref.get("margen_bruto") is not None else "N/D"
        me = f"{ref['margen_ebitda']*100:.1f}%" if ref.get("margen_ebitda") is not None else "N/D"
        en = f"{ref['endeudamiento']*100:.1f}%" if ref.get("endeudamiento") is not None else "N/D"
        cd = f"{ref['costo_deuda']*100:.2f}%" if ref.get("costo_deuda") is not None else "N/D"
        tx = f"{ref['tasa_impuestos']*100:.1f}%" if ref.get("tasa_impuestos") is not None else "N/D"
        cg = f"{ref['cagr_5y']*100:.1f}%" if ref.get("cagr_5y") is not None else "N/D"
        self.lib_ref_summary_var.set(
            f"[{item.group}] {item.company_name} ({item.ticker})  |  Precio: {px}  |  Beta: {bt}  |  "
            f"Crec. Vtas: {cr}  |  Margen Bruto: {mb}  |  EBITDA: {me}  |  Endeud.: {en}  |  "
            f"Costo Deuda: {cd}  |  Impuestos: {tx}  |  CAGR 5A: {cg}"
        )

    def _apply_lib_ref_from_inputs(self, include_scale: bool) -> None:
        item = self.lib_repo.find_by_ticker(self.lib_ref_ticker_var.get())
        if not item:
            return
        ref = build_simulation_reference(self.lib_repo, item)
        self._apply_library_reference(ref, include_scale)

    def _open_ticker_in_library(self) -> None:
        self.tab_library.select_ticker(self.lib_ref_ticker_var.get())
        self.nb.select(self.tab_library)

    def _apply_library_reference(self, ref: dict[str, Any], include_scale: bool) -> None:
        updated = apply_reference_to_inputs(self.inputs, ref, incluir_escala_activos=include_scale)
        updated.modo_calculo = self.modo_var.get()
        self.inputs = updated
        self.lib_ref_ticker_var.set(updated.ticket)
        self._refresh_lib_ref_summary()
        self._sync_vars_from_inputs()
        self.model = run_full_model(self.inputs)
        self._render_all()
        self.nb.select(self.tab_inputs)
        mode_lbl = "Ratios+CAPM+Escala Real" if include_scale else "Ratios+CAPM"
        self.status_var.set(
            f"Referencias Biblioteca ({mode_lbl}) aplicadas para {updated.ticket} | "
            f"Precio Teorico: $ {self.model.flujo_y_valoracion.valor_teorico_accion:,.2f}"
        )

    def _import_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Importar MODELO_FINANCIERO (.xlsx o .json)",
            filetypes=[("Excel o JSON", "*.xlsx *.json"), ("Todos", "*.*")],
        )
        if not path:
            return
        try:
            raw = Path(path).read_bytes()
            if path.lower().endswith(".json"):
                loaded = ModeloFinancieroInputs.model_validate_json(raw.decode("utf-8"))
            else:
                loaded = parse_modelo_financiero_xlsx(raw)
            loaded.modo_calculo = self.modo_var.get()
            self.inputs = loaded
            self._sync_vars_from_inputs()
            self.model = run_full_model(self.inputs)
            self._render_all()
            self.status_var.set(f"Importado: {Path(path).name} ({loaded.ticket})")
        except Exception as exc:
            messagebox.showerror("Error al importar", str(exc), parent=self)

    def _fetch_market_async(self) -> None:
        self.status_var.set(f"Consultando Yahoo Finance para {self.inputs.ticket} y USDCOP...")

        def worker() -> None:
            snap = fetch_live_market_data(
                self.inputs.ticket,
                fallback_price=self.inputs.mercado.precio_accion_actual,
                fallback_fx=self.inputs.mercado.trm_usdcop,
            )

            def apply() -> None:
                if snap.precio_accion:
                    self.inputs.mercado.precio_accion_actual = snap.precio_accion
                if snap.trm_usdcop:
                    self.inputs.mercado.trm_usdcop = snap.trm_usdcop
                self._sync_vars_from_inputs()
                self.model = run_full_model(self.inputs)
                self._render_all()
                self.status_var.set(
                    f"Mercado ({snap.fuente}): {self.inputs.ticket} = $ {self.inputs.mercado.precio_accion_actual:,.2f} | TRM = {self.inputs.mercado.trm_usdcop:,.2f}"
                )

            self.after(0, apply)

        threading.Thread(target=worker, daemon=True).start()

    def _export_excel(self) -> None:
        default_name = f"Valoracion_{self.inputs.ticket}_{self.inputs.escenario}.xlsx"
        path = filedialog.asksaveasfilename(
            title="Guardar reporte completo Excel",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel (.xlsx)", "*.xlsx")],
        )
        if not path:
            return
        try:
            data = export_full_report_xlsx(self.model)
            Path(path).write_bytes(data)
            self.status_var.set(f"Excel exportado: {Path(path).name}")
            messagebox.showinfo("Exportacion exitosa", f"Archivo guardado en:\n{path}", parent=self)
        except Exception as exc:
            messagebox.showerror("Error al exportar", str(exc), parent=self)

    def _save_to_history(self) -> None:
        self.tab_bi.add_current_model_row()
        self._render_outputs_tab()

    # ------------------------------------------------------------------ Render All
    def _render_all(self) -> None:
        self._render_dashboard_tab()
        self._refresh_nomina_tree()
        self._render_budgets_tab()
        self._render_states_tab()
        self._render_scenario_comp()
        self._render_sensitivity_heatmap()
        self._render_outputs_tab()

    # ------------------------------------------------------------------ Tab 1: Dashboard
    def _render_dashboard_tab(self) -> None:
        for w in self.tab_dash.winfo_children():
            w.destroy()

        lang = self._lang()
        m = self.model
        inp = m.inputs
        fv = m.flujo_y_valoracion
        er = m.estado_resultados
        inv = m.inversion

        upside = (fv.valor_teorico_accion / inp.mercado.precio_accion_actual) - 1.0

        # KPI Cards Row
        cards_row = ttk.Frame(self.tab_dash)
        cards_row.pack(fill="x", padx=6, pady=(6, 4))
        for i in range(5):
            cards_row.columnconfigure(i, weight=1, uniform="kpi")

        kpis = [
            (
                tr(lang, "kpi_theo"),
                f"$ {fv.valor_teorico_accion:,.2f}",
                f"{tr(lang, 'mkt_sub')}: $ {inp.mercado.precio_accion_actual:,.2f} ({upside:+.1%})",
                OK if upside >= 0 else ERR,
            ),
            (
                tr(lang, "kpi_ev"),
                fmt_money(fv.valor_empresarial),
                f"{tr(lang, 've_sub')}: {fmt_money(fv.valor_economico)}",
                ACCENT,
            ),
            (
                tr(lang, "kpi_npv_e"),
                fmt_money(fv.valoracion_economica.van),
                f"TIR: {fmt_pct(fv.valoracion_economica.tir)} | PB: {fv.valoracion_economica.payback:.2f}"
                if fv.valoracion_economica.payback is not None
                else f"TIR: {fmt_pct(fv.valoracion_economica.tir)}",
                OK if fv.valoracion_economica.van > 0 else ERR,
            ),
            (
                tr(lang, "kpi_npv_f"),
                fmt_money(fv.valoracion_financiera.van),
                f"TIR: {fmt_pct(fv.valoracion_financiera.tir)} | BC: {fv.valoracion_financiera.bc:.2f}x"
                if fv.valoracion_financiera.bc is not None
                else f"TIR: {fmt_pct(fv.valoracion_financiera.tir)}",
                OK if fv.valoracion_financiera.van > 0 else ERR,
            ),
            (
                tr(lang, "kpi_rates"),
                f"WACC {fmt_pct(fv.wacc)}",
                f"COK: {fmt_pct(fv.cok)} | Debt: {fmt_pct(inp.financiamiento.tasa_interes_deuda)}",
                WARN,
            ),
        ]

        for col_i, (lbl, val, sub, bar_color) in enumerate(kpis):
            card = tk.Frame(cards_row, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
            card.grid(row=0, column=col_i, sticky="nsew", padx=4, pady=2)
            tk.Frame(card, bg=bar_color, height=4).pack(fill="x")
            body = tk.Frame(card, bg=CARD, padx=10, pady=8)
            body.pack(fill="both", expand=True)
            tk.Label(body, text=lbl, bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
            tk.Label(body, text=val, bg=CARD, fg=TEXT, font=("Segoe UI", 14, "bold"), anchor="w").pack(
                fill="x", pady=(2, 1)
            )
            tk.Label(body, text=sub, bg=CARD, fg=bar_color, font=("Segoe UI", 8), anchor="w").pack(fill="x")

        # Middle: 2x2 Charts
        charts_wrap = ttk.Frame(self.tab_dash)
        charts_wrap.pack(fill="both", expand=True, padx=6, pady=4)

        fig = Figure(figsize=(11.5, 5.2), dpi=96, facecolor=BG)
        fig.subplots_adjust(hspace=0.38, wspace=0.26, left=0.07, right=0.96, top=0.92, bottom=0.10)

        # 1. P&L
        ax1 = fig.add_subplot(2, 2, 1)
        style_mpl_ax(ax1, tr(lang, "ch_pl"))
        x = np.arange(len(er.anos))
        w = 0.26
        ax1.bar(x - w, [v / 1e9 for v in er.ingresos], width=w, color=ACCENT, label=tr(lang, "lbl_rev"))
        ax1.bar(x, [v / 1e9 for v in er.ebitda], width=w, color="#38BDF8", label="EBITDA")
        ax1.bar(x + w, [v / 1e9 for v in er.udi], width=w, color=OK, label="UDI")
        ax1.set_xticks(x)
        ax1.set_xticklabels([f"{tr(lang, 'year_pfx')}{a}" for a in er.anos])
        ax1.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7.5)

        # 2. Flujos de caja
        ax2 = fig.add_subplot(2, 2, 2)
        style_mpl_ax(ax2, tr(lang, "ch_cf"))
        x0 = np.arange(len(fv.anos))
        w2 = 0.25
        ax2.bar(x0 - w2, [v / 1e9 for v in fv.fco], width=w2, color="#38BDF8", label="FCO")
        ax2.bar(x0, [v / 1e9 for v in fv.fce], width=w2, color=ACCENT, label="FCE")
        ax2.bar(x0 + w2, [v / 1e9 for v in fv.fcf], width=w2, color=OK, label="FCF")
        ax2.plot(x0[1:], [v / 1e9 for v in fv.saldo_final_efectivo[1:]], color=WARN, marker="o", lw=2, label=tr(lang, "lbl_cash"))
        ax2.axhline(0, color=MUTED, linewidth=0.8)
        ax2.set_xticks(x0)
        ax2.set_xticklabels([f"{tr(lang, 'year_pfx')}{a}" for a in fv.anos])
        ax2.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7.5)

        # 3. Puente Valor Empresarial
        ax3 = fig.add_subplot(2, 2, 3)
        style_mpl_ax(ax3, tr(lang, "ch_bridge"))
        labels_b = [tr(lang, "ve_sub"), "+ Debt", f"- {tr(lang, 'lbl_cash')}", "= EV"]
        vals_b = [
            fv.valor_economico / 1e9,
            fv.deuda_inicial / 1e9,
            -fv.efectivo_inicial / 1e9,
            fv.valor_empresarial / 1e9,
        ]
        cols_b = [ACCENT, "#38BDF8", ERR, OK]
        bars = ax3.bar(labels_b, vals_b, color=cols_b, width=0.52)
        for bar, val_b in zip(bars, vals_b):
            ax3.text(
                bar.get_x() + bar.get_width() / 2,
                bar.get_height(),
                f"${val_b:,.1f}B",
                ha="center",
                va="bottom",
                color=TEXT,
                fontsize=8,
            )

        # 4. Nomina por Dpto + Inversion
        ax4 = fig.add_subplot(2, 2, 4)
        style_mpl_ax(ax4, f"{tr(lang, 'ch_nom')} ({m.costos.total_empleados:,})")
        d_keys = [k.capitalize() for k in m.costos.nomina_por_dpto_ano1.keys()]
        d_vals = [v / 1e6 for v in m.costos.nomina_por_dpto_ano1.values()]
        wedges, texts, autotexts = ax4.pie(
            d_vals,
            labels=d_keys,
            autopct="%1.1f%%",
            colors=[ACCENT, OK, WARN],
            textprops={"color": TEXT, "fontsize": 8},
            wedgeprops={"width": 0.45, "edgecolor": BG},
        )
        for at in autotexts:
            at.set_color("#FFFFFF")
            at.set_fontsize(8)

        canvas = FigureCanvasTkAgg(fig, master=charts_wrap)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

        # Bottom Verdict Table
        verdict_box = ttk.Frame(self.tab_dash)
        verdict_box.pack(fill="x", padx=6, pady=(2, 6))
        ve = fv.valoracion_economica
        vf = fv.valoracion_financiera
        make_treeview(
            verdict_box,
            ["Enfoque", "Tasa", "VAN", "TIR", "B/C", "Payback", "Decision VAN", "Decision TIR"],
            [
                [
                    "Valoracion Economica (FCE @ WACC)",
                    fmt_pct(ve.tasa_descuento),
                    fmt_full(ve.van, 0),
                    fmt_pct(ve.tir),
                    f"{ve.bc:.2f}x" if ve.bc is not None else "N/A",
                    f"{ve.payback:.2f} anos" if ve.payback is not None else "> 5 anos",
                    ve.decision_van,
                    ve.decision_tir,
                ],
                [
                    "Valoracion Financiera (FCF @ COK)",
                    fmt_pct(vf.tasa_descuento),
                    fmt_full(vf.van, 0),
                    fmt_pct(vf.tir),
                    f"{vf.bc:.2f}x" if vf.bc is not None else "N/A",
                    f"{vf.payback:.2f} anos" if vf.payback is not None else "> 5 anos",
                    vf.decision_van,
                    vf.decision_tir,
                ],
            ],
            col_widths={"Enfoque": 260, "VAN": 180},
            height=2,
        )

    # ------------------------------------------------------------------ Tab 2: Dynamic Inputs
    def _build_inputs_tab(self) -> None:
        lang = self._lang()
        top_bar = ttk.Frame(self.tab_inputs, style="Panel.TFrame", padding=(10, 8))
        top_bar.pack(fill="x")
        self.lbl_inputs_hdr = ttk.Label(
            top_bar,
            text=tr(lang, "inputs_hdr"),
            style="PanelText.TLabel",
            font=("Segoe UI", 10, "bold"),
        )
        self.lbl_inputs_hdr.pack(side="left")
        self.btn_inputs_recalc = ttk.Button(
            top_bar,
            text=tr(lang, "btn_recalc"),
            style="Success.TButton",
            command=self._recalculate_from_form,
        )
        self.btn_inputs_recalc.pack(side="right")

        # Barra de Referencia de Outputs Financieros de la Biblioteca (28 Tickers)
        ref_bar = tk.Frame(self.tab_inputs, bg=CARD, highlightbackground=ACCENT, highlightthickness=1, padx=10, pady=6)
        ref_bar.pack(fill="x", padx=6, pady=(4, 2))

        ref_top = tk.Frame(ref_bar, bg=CARD)
        ref_top.pack(fill="x")
        self.lbl_ref_hdr = tk.Label(
            ref_top,
            text=tr(lang, "lib_ref_lbl"),
            bg=CARD,
            fg="#60A5FA",
            font=("Segoe UI", 9, "bold"),
        )
        self.lbl_ref_hdr.pack(side="left", padx=(0, 6))

        cb_ref = ttk.Combobox(
            ref_top,
            textvariable=self.lib_ref_ticker_var,
            values=self.lib_repo.unique_tickers(),
            state="readonly",
            width=12,
        )
        cb_ref.pack(side="left", padx=(0, 8))
        cb_ref.bind("<<ComboboxSelected>>", lambda _e: self._refresh_lib_ref_summary())

        self.btn_ref_rat = ttk.Button(
            ref_top,
            text=tr(lang, "btn_load_rat"),
            style="Success.TButton",
            command=lambda: self._apply_lib_ref_from_inputs(False),
        )
        self.btn_ref_rat.pack(side="left", padx=3)
        self.btn_ref_scale = ttk.Button(
            ref_top,
            text=tr(lang, "btn_load_scale"),
            style="Accent.TButton",
            command=lambda: self._apply_lib_ref_from_inputs(True),
        )
        self.btn_ref_scale.pack(side="left", padx=3)
        self.btn_ref_lib = ttk.Button(
            ref_top,
            text=tr(lang, "btn_go_lib"),
            style="Ghost.TButton",
            command=self._open_ticker_in_library,
        )
        self.btn_ref_lib.pack(side="right")

        tk.Label(
            ref_bar,
            textvariable=self.lib_ref_summary_var,
            bg=CARD,
            fg=TEXT,
            font=("Segoe UI", 8),
            anchor="w",
        ).pack(fill="x", pady=(4, 0))
        self._refresh_lib_ref_summary()

        sf = ScrollableFrame(self.tab_inputs)
        sf.pack(fill="both", expand=True, padx=4, pady=4)
        grid = sf.inner
        for c in range(3):
            grid.columnconfigure(c, weight=1, uniform="inp")

        self._group_labels: dict[str, ttk.Label] = {}

        def add_group(col: int, row: int, g_key: str) -> ttk.Frame:
            box = ttk.Frame(grid, style="Card.TFrame", padding=10)
            box.grid(row=row, column=col, sticky="nsew", padx=5, pady=5)
            lbl = ttk.Label(box, text=tr(lang, g_key), style="GroupTitle.TLabel")
            lbl.pack(anchor="w", pady=(0, 6))
            self._group_labels[g_key] = lbl
            inner = ttk.Frame(box, style="Card.TFrame")
            inner.pack(fill="x")
            inner.columnconfigure(1, weight=1)
            return inner

        def add_field(parent: ttk.Frame, r: int, key: str, label: str, kind: str = "float", choices: list[str] | None = None) -> None:
            ttk.Label(parent, text=label, style="FieldLabel.TLabel").grid(
                row=r, column=0, sticky="w", pady=3, padx=(0, 8)
            )
            if kind == "bool":
                var: tk.Variable = tk.BooleanVar()
                w: tk.Widget = ttk.Checkbutton(parent, variable=var)
            elif choices:
                var = tk.StringVar()
                w = ttk.Combobox(parent, textvariable=var, values=choices, state="readonly", width=18)
            else:
                var = tk.StringVar()
                w = ttk.Entry(parent, textvariable=var, width=20)
            w.grid(row=r, column=1, sticky="ew", pady=3)
            self._input_vars[key] = (var, kind)

        # Col 0: Contexto + Inversion + Financiamiento
        g_ctx = add_group(0, 0, "grp_ctx")
        add_field(g_ctx, 0, "ticket", "Ticker / Empresa", "str")
        add_field(g_ctx, 1, "sector", "Sector", "str")
        add_field(g_ctx, 2, "escenario", "Escenario", "str")
        add_field(g_ctx, 3, "precio_accion", "Precio Actual Accion ($)", "float")
        add_field(g_ctx, 4, "trm_usdcop", "TRM USDCOP", "float")

        g_inv = add_group(0, 1, "grp_inv")
        add_field(g_inv, 0, "activos_fijos", "Activos fijos ($)", "float")
        add_field(g_inv, 1, "activos_intangibles", "Activos intangibles ($)", "float")
        add_field(g_inv, 2, "activos_diferidos", "Activos diferidos ($)", "float")
        add_field(g_inv, 3, "capital_trabajo", "Capital de trabajo ($)", "float")
        add_field(g_inv, 4, "vida_util_af", "Vida util activos fijos (anos)", "int")

        g_fin = add_group(0, 2, "grp_fin")
        add_field(g_fin, 0, "tasa_endeudamiento", "Endeudamiento (%)", "pct")
        add_field(g_fin, 1, "tasa_interes_deuda", "Tasa interes deuda (%)", "pct")
        add_field(g_fin, 2, "periodos_gracia", "Periodos de gracia", "int")
        add_field(g_fin, 3, "numero_pagos", "Numero de pagos", "int")

        # Col 1: Costo de capital + Politicas
        g_ck = add_group(1, 0, "grp_ck")
        add_field(g_ck, 0, "pais", "Pais", "str", sorted(CATALOGO_PAISES.keys()))
        add_field(g_ck, 1, "tasa_impuestos", "Impuesto renta (%)", "pct")
        add_field(g_ck, 2, "tasa_libre_riesgo", "Tasa libre riesgo Rf (%)", "pct")
        add_field(g_ck, 3, "rentabilidad_mercado", "Rentabilidad mercado Rm (%)", "pct")
        add_field(g_ck, 4, "beta", "Beta (x)", "float")
        add_field(g_ck, 5, "riesgo_pais", "Riesgo Pais (%)", "pct")
        add_field(g_ck, 6, "prima_riesgo_adicional", "Prima riesgo adicional (%)", "pct")
        add_field(g_ck, 7, "crec_perpetuo", "Crecimiento perpetuo g (%)", "pct")
        add_field(g_ck, 8, "crec_accion", "Crecimiento anual accion (%)", "pct")

        g_pol = add_group(1, 1, "grp_pol")
        add_field(g_pol, 0, "tasa_salvamento", "Salvamento activos fijos (%)", "pct")
        add_field(g_pol, 1, "vida_intangibles", "Vida util intangibles (anos)", "int")
        add_field(g_pol, 2, "vida_diferidos", "Vida util diferidos (anos)", "int")
        add_field(g_pol, 3, "reparto_div", "Reparto dividendos (%)", "pct")

        # Col 2: Ventas + Costos Variables + Costos Fijos
        g_ven = add_group(2, 0, "grp_ven")
        add_field(g_ven, 0, "demanda_anual", "Demanda anual", "float")
        add_field(g_ven, 1, "ticket_usuario", "Ticket x usuario ($)", "float")
        add_field(g_ven, 2, "crec_ticket", "Crecimiento ticket (%)", "pct")
        add_field(g_ven, 3, "crec_demanda", "Crecimiento demanda (%)", "pct")
        add_field(g_ven, 4, "ing_fin_pct", "Ingreso financiero (%)", "pct")
        add_field(g_ven, 5, "vincular_cv", "CV ligado a % del Ticket", "bool")
        add_field(g_ven, 6, "pct_cv_ticket", "% CV sobre Ticket", "pct")
        add_field(g_ven, 7, "cv_usuario", "Costo variable x usuario ($)", "float")
        add_field(g_ven, 8, "crec_cv", "Crecimiento costo variable (%)", "pct")

        g_cf = add_group(2, 1, "grp_cf")
        add_field(g_cf, 0, "alquiler", "Alquiler x local/mes ($)", "float")
        add_field(g_cf, 1, "servicios", "Servicios x local/mes ($)", "float")
        add_field(g_cf, 2, "papeleria", "Papeleria x local/mes ($)", "float")
        add_field(g_cf, 3, "locales", "Numero de locales", "int")
        add_field(g_cf, 4, "mkt_costo", "Costo campana MKT ($)", "float")
        add_field(g_cf, 5, "mkt_cant", "Campanas MKT/ano", "int")
        add_field(g_cf, 6, "id_costo", "Costo campana I&D ($)", "float")
        add_field(g_cf, 7, "id_cant", "Campanas I&D/ano", "int")
        add_field(g_cf, 8, "inflacion_cf", "Inflacion generales (%)", "pct")

        # Nomina Editor spanning full width at row 3
        nom_box = ttk.Frame(grid, style="Card.TFrame", padding=10)
        nom_box.grid(row=3, column=0, columnspan=3, sticky="nsew", padx=5, pady=5)

        nom_hdr = ttk.Frame(nom_box, style="Card.TFrame")
        nom_hdr.pack(fill="x", pady=(0, 6))
        lbl_nom = ttk.Label(nom_hdr, text=tr(lang, "grp_nom"), style="GroupTitle.TLabel")
        lbl_nom.pack(side="left")
        self._group_labels["grp_nom"] = lbl_nom

        nom_ctrl = ttk.Frame(nom_hdr, style="Card.TFrame")
        nom_ctrl.pack(side="right")
        ttk.Label(nom_ctrl, text="Factor prestacional:", style="FieldLabel.TLabel").pack(side="left", padx=(0, 4))
        var_fp = tk.StringVar()
        ttk.Entry(nom_ctrl, textvariable=var_fp, width=7).pack(side="left", padx=(0, 10))
        self._input_vars["factor_prestacional"] = (var_fp, "float")

        ttk.Label(nom_ctrl, text="Inflacion nomina (%):", style="FieldLabel.TLabel").pack(side="left", padx=(0, 4))
        var_in = tk.StringVar()
        ttk.Entry(nom_ctrl, textvariable=var_in, width=7).pack(side="left", padx=(0, 12))
        self._input_vars["inflacion_nomina"] = (var_in, "pct")

        self.btn_nom_add = ttk.Button(nom_ctrl, text=tr(lang, "btn_add_role"), style="Accent.TButton", command=self._add_cargo)
        self.btn_nom_add.pack(side="left", padx=2)
        self.btn_nom_edit = ttk.Button(nom_ctrl, text=tr(lang, "btn_edit"), style="Ghost.TButton", command=self._edit_cargo)
        self.btn_nom_edit.pack(side="left", padx=2)
        self.btn_nom_del = ttk.Button(nom_ctrl, text=tr(lang, "btn_del"), style="Ghost.TButton", command=self._del_cargo)
        self.btn_nom_del.pack(side="left", padx=2)

        self.nom_tree_container = ttk.Frame(nom_box, style="Card.TFrame")
        self.nom_tree_container.pack(fill="x")
        self.nom_tree: ttk.Treeview | None = None

        self._sync_vars_from_inputs()

    def _sync_vars_from_inputs(self) -> None:
        i = self.inputs
        mapping = {
            "ticket": i.ticket,
            "sector": i.sector,
            "escenario": i.escenario,
            "precio_accion": i.mercado.precio_accion_actual,
            "trm_usdcop": i.mercado.trm_usdcop,
            "activos_fijos": i.inversion_inicial.activos_fijos,
            "activos_intangibles": i.inversion_inicial.activos_intangibles,
            "activos_diferidos": i.inversion_inicial.activos_diferidos,
            "capital_trabajo": i.inversion_inicial.capital_trabajo,
            "vida_util_af": i.inversion_inicial.vida_util_activos_fijos,
            "tasa_endeudamiento": i.financiamiento.tasa_endeudamiento,
            "tasa_interes_deuda": i.financiamiento.tasa_interes_deuda,
            "periodos_gracia": i.financiamiento.periodos_gracia,
            "numero_pagos": i.financiamiento.numero_pagos,
            "pais": i.costo_capital.pais,
            "tasa_impuestos": i.costo_capital.tasa_impuestos,
            "tasa_libre_riesgo": i.costo_capital.tasa_libre_riesgo,
            "rentabilidad_mercado": i.costo_capital.rentabilidad_mercado,
            "beta": i.costo_capital.beta,
            "riesgo_pais": i.costo_capital.riesgo_pais,
            "prima_riesgo_adicional": i.costo_capital.prima_riesgo_adicional,
            "crec_perpetuo": i.costo_capital.tasa_crecimiento_perpetuo,
            "crec_accion": i.costo_capital.tasa_crecimiento_anual_accion,
            "tasa_salvamento": i.politicas.tasa_salvamento_activos_fijos,
            "vida_intangibles": i.politicas.vida_util_intangibles,
            "vida_diferidos": i.politicas.vida_util_diferidos,
            "reparto_div": i.politicas.tasa_reparto_dividendos,
            "demanda_anual": i.ventas.demanda_anual,
            "ticket_usuario": i.ventas.ticket_por_usuario,
            "crec_ticket": i.ventas.crecimiento_ticket,
            "crec_demanda": i.ventas.crecimiento_demanda,
            "ing_fin_pct": i.ventas.ingreso_financiero_pct,
            "vincular_cv": i.costos_variables.vincular_a_ticket_pct,
            "pct_cv_ticket": i.costos_variables.porcentaje_costo_ticket,
            "cv_usuario": i.costos_variables.costo_variable_por_usuario,
            "crec_cv": i.costos_variables.crecimiento_costo_variable,
            "alquiler": i.costos_fijos.alquiler_por_local,
            "servicios": i.costos_fijos.servicios_publicos,
            "papeleria": i.costos_fijos.papeleria_utiles,
            "locales": i.costos_fijos.numero_locales,
            "mkt_costo": i.costos_fijos.campanas_marketing,
            "mkt_cant": i.costos_fijos.campanas_mkt_por_ano,
            "id_costo": i.costos_fijos.investigacion_desarrollo,
            "id_cant": i.costos_fijos.campanas_id_por_ano,
            "inflacion_cf": i.costos_fijos.tasa_inflacion,
            "factor_prestacional": i.nomina.factor_prestacional,
            "inflacion_nomina": i.nomina.tasa_inflacion_nomina,
        }
        for key, raw_val in mapping.items():
            var, kind = self._input_vars[key]
            if kind == "bool":
                var.set(bool(raw_val))
            elif kind == "pct":
                var.set(f"{float(raw_val) * 100:.2f}")
            elif kind == "int":
                var.set(str(int(raw_val)))
            elif kind == "float":
                var.set(f"{float(raw_val):g}" if float(raw_val) < 1000 else f"{float(raw_val):.2f}".rstrip("0").rstrip("."))
            else:
                var.set(str(raw_val))

    def _recalculate_from_form(self) -> None:
        try:
            def get_val(key: str) -> Any:
                var, kind = self._input_vars[key]
                if kind == "bool":
                    return bool(var.get())
                txt = str(var.get()).replace(",", "").strip()
                if kind == "pct":
                    return float(txt) / 100.0
                if kind == "int":
                    return int(float(txt))
                if kind == "float":
                    return float(txt)
                return txt

            i = self.inputs.model_copy(deep=True)
            i.modo_calculo = self.modo_var.get()
            i.ticket = get_val("ticket").upper()
            i.sector = get_val("sector").upper()
            i.escenario = get_val("escenario").upper()
            i.mercado.precio_accion_actual = get_val("precio_accion")
            i.mercado.trm_usdcop = get_val("trm_usdcop")

            i.inversion_inicial.activos_fijos = get_val("activos_fijos")
            i.inversion_inicial.activos_intangibles = get_val("activos_intangibles")
            i.inversion_inicial.activos_diferidos = get_val("activos_diferidos")
            i.inversion_inicial.capital_trabajo = get_val("capital_trabajo")
            i.inversion_inicial.vida_util_activos_fijos = get_val("vida_util_af")

            i.financiamiento.tasa_endeudamiento = get_val("tasa_endeudamiento")
            i.financiamiento.tasa_interes_deuda = get_val("tasa_interes_deuda")
            i.financiamiento.periodos_gracia = get_val("periodos_gracia")
            i.financiamiento.numero_pagos = get_val("numero_pagos")

            i.costo_capital.pais = get_val("pais").lower()
            i.costo_capital.tasa_impuestos = get_val("tasa_impuestos")
            i.costo_capital.tasa_libre_riesgo = get_val("tasa_libre_riesgo")
            i.costo_capital.rentabilidad_mercado = get_val("rentabilidad_mercado")
            i.costo_capital.beta = get_val("beta")
            i.costo_capital.riesgo_pais = get_val("riesgo_pais")
            i.costo_capital.prima_riesgo_adicional = get_val("prima_riesgo_adicional")
            i.costo_capital.tasa_crecimiento_perpetuo = get_val("crec_perpetuo")
            i.costo_capital.tasa_crecimiento_anual_accion = get_val("crec_accion")

            i.politicas.tasa_salvamento_activos_fijos = get_val("tasa_salvamento")
            i.politicas.vida_util_intangibles = get_val("vida_intangibles")
            i.politicas.vida_util_diferidos = get_val("vida_diferidos")
            i.politicas.tasa_reparto_dividendos = get_val("reparto_div")

            i.ventas.demanda_anual = get_val("demanda_anual")
            i.ventas.ticket_por_usuario = get_val("ticket_usuario")
            i.ventas.crecimiento_ticket = get_val("crec_ticket")
            i.ventas.crecimiento_demanda = get_val("crec_demanda")
            i.ventas.ingreso_financiero_pct = get_val("ing_fin_pct")

            i.costos_variables.vincular_a_ticket_pct = get_val("vincular_cv")
            i.costos_variables.porcentaje_costo_ticket = get_val("pct_cv_ticket")
            i.costos_variables.costo_variable_por_usuario = get_val("cv_usuario")
            i.costos_variables.crecimiento_costo_variable = get_val("crec_cv")

            i.costos_fijos.alquiler_por_local = get_val("alquiler")
            i.costos_fijos.servicios_publicos = get_val("servicios")
            i.costos_fijos.papeleria_utiles = get_val("papeleria")
            i.costos_fijos.numero_locales = get_val("locales")
            i.costos_fijos.campanas_marketing = get_val("mkt_costo")
            i.costos_fijos.campanas_mkt_por_ano = get_val("mkt_cant")
            i.costos_fijos.investigacion_desarrollo = get_val("id_costo")
            i.costos_fijos.campanas_id_por_ano = get_val("id_cant")
            i.costos_fijos.tasa_inflacion = get_val("inflacion_cf")

            i.nomina.factor_prestacional = get_val("factor_prestacional")
            i.nomina.tasa_inflacion_nomina = get_val("inflacion_nomina")

            # Re-validate via pydantic
            validated = ModeloFinancieroInputs.model_validate(i.model_dump())
            self.inputs = validated
            self.model = run_full_model(self.inputs)
            self._render_all()
            self.status_var.set(
                f"Recalculado: {self.inputs.ticket} ({self.inputs.escenario}) | Precio Teorico: $ {self.model.flujo_y_valoracion.valor_teorico_accion:,.2f}"
            )
        except Exception as exc:
            messagebox.showerror("Error en parametros", str(exc), parent=self)

    def _refresh_nomina_tree(self) -> None:
        for w in self.nom_tree_container.winfo_children():
            w.destroy()
        rows = [
            [
                d["Cargo"],
                d["Area"],
                f"{d['Empleados']:,}",
                fmt_full(d["Salario Mensual"], 0),
                fmt_full(d["Costo Mensual"], 0),
                fmt_full(d["Costo Anual"], 0),
            ]
            for d in self.model.costos.nomina_detalle
        ]
        rows.append([
            "TOTAL NOMINA",
            "-",
            f"{self.model.costos.total_empleados:,}",
            "-",
            fmt_full(self.model.costos.nomina_anual_total[0] / 12.0, 0),
            fmt_full(self.model.costos.nomina_anual_total[0], 0),
        ])
        self.nom_tree = make_treeview(
            self.nom_tree_container,
            ["Cargo", "Departamento", "Cantidad", "Salario Mensual", "Costo Mensual", "Costo Anual"],
            rows,
            col_widths={"Cargo": 220, "Departamento": 130},
            height=9,
        )

    def _add_cargo(self) -> None:
        dlg = CargoDialog(self)
        if dlg.result:
            self.inputs.nomina.cargos.append(dlg.result)
            self._recalculate_from_form()

    def _edit_cargo(self) -> None:
        if not self.nom_tree:
            return
        sel = self.nom_tree.selection()
        if not sel:
            messagebox.showinfo("Seleccion", "Selecciona un cargo de la tabla para editar.", parent=self)
            return
        idx = self.nom_tree.index(sel[0])
        if idx >= len(self.inputs.nomina.cargos):
            return
        dlg = CargoDialog(self, initial=self.inputs.nomina.cargos[idx])
        if dlg.result:
            self.inputs.nomina.cargos[idx] = dlg.result
            self._recalculate_from_form()

    def _del_cargo(self) -> None:
        if not self.nom_tree:
            return
        sel = self.nom_tree.selection()
        if not sel:
            return
        idx = self.nom_tree.index(sel[0])
        if idx < len(self.inputs.nomina.cargos) and len(self.inputs.nomina.cargos) > 1:
            self.inputs.nomina.cargos.pop(idx)
            self._recalculate_from_form()

    # ------------------------------------------------------------------ Tab 3: Master Budgets
    def _render_budgets_tab(self) -> None:
        for w in self.tab_budgets.winfo_children():
            w.destroy()

        lang = self._lang()
        sub_nb = ttk.Notebook(self.tab_budgets)
        sub_nb.pack(fill="both", expand=True, padx=4, pady=4)

        b_inv = ttk.Frame(sub_nb)
        b_ven = ttk.Frame(sub_nb)
        b_cos = ttk.Frame(sub_nb)
        b_dep = ttk.Frame(sub_nb)
        b_fin = ttk.Frame(sub_nb)

        b_titles = tr(lang, "sub_budgets")
        for f, t in zip((b_inv, b_ven, b_cos, b_dep, b_fin), b_titles):
            sub_nb.add(f, text=t)

        m = self.model
        n = m.inputs.politicas.horizonte_anos
        c1n = [f"Ano {t}" for t in range(1, n + 1)]
        c0n = [f"Ano {t}" for t in range(0, n + 1)]

        # 1. Inversion
        inv = m.inversion
        make_treeview(
            b_inv,
            ["Rubro", "Importe", "Distribucion"],
            [
                ["Activos Fijos", fmt_full(inv.activos_fijos), fmt_pct(inv.distribucion["Fijo"])],
                ["Activos Diferidos e Intangibles", fmt_full(inv.activos_diferidos_total), fmt_pct(inv.distribucion["Diferido"])],
                ["Capital de Trabajo", fmt_full(inv.capital_trabajo_inicial), fmt_pct(inv.distribucion["Capital de trabajo"])],
                ["TOTAL INVERSION", fmt_full(inv.inversion_total), "100.00%"],
            ],
            col_widths={"Rubro": 260, "Importe": 200},
            height=5,
        )
        make_treeview(
            b_inv,
            ["Ano", "Saldo Capital de Trabajo", "Variacion KT (Flujo)"],
            [
                [c0n[i], fmt_full(inv.kt_saldo_anual[i]), fmt_full(inv.kt_variacion_flujo[i])]
                for i in range(n + 1)
            ],
            col_widths={"Ano": 120, "Saldo Capital de Trabajo": 220, "Variacion KT (Flujo)": 220},
            height=7,
        )

        # 2. Ventas
        v = m.ventas
        make_treeview(
            b_ven,
            ["Concepto"] + c1n,
            [
                ["Ticket x usuario"] + [fmt_full(x) for x in v.precios_unitarios],
                ["Demanda anual"] + [f"{x:,.0f}" for x in v.demandas],
                ["TOTAL INGRESOS"] + [fmt_full(x) for x in v.ingresos_anuales],
            ],
            height=4,
        )
        make_treeview(
            b_ven,
            ["Mes", "Trimestre", "Estacionalidad", "Ingreso Trimestral", "Ingreso Mensual"],
            [
                [
                    r["Mes"],
                    r["Trimestre"],
                    fmt_pct(r["Estacionalidad Trimestral"]),
                    fmt_full(r["Ingreso Trimestral"]),
                    fmt_full(r["Ingreso Mensual"]),
                ]
                for r in v.mensual_ano1
            ],
            height=12,
        )

        # 3. Costos
        cg = m.costos
        make_treeview(
            b_cos,
            ["Concepto"] + c1n,
            [
                ["CV Unitario"] + [fmt_full(x) for x in cg.costo_variable_unitario],
                ["Costos Variables Totales"] + [fmt_full(x) for x in cg.costos_variables_anuales],
                ["Nomina Anual"] + [fmt_full(x) for x in cg.nomina_anual_total],
                ["Costos Generales"] + [fmt_full(x) for x in cg.generales_anual_total],
                ["TOTAL COSTOS FIJOS"] + [fmt_full(x) for x in cg.costos_fijos_anuales],
            ],
            height=6,
        )
        make_treeview(
            b_cos,
            ["Concepto General (Ano 1)", "Cantidad", "Costo x Mes", "Costo Mensual", "Costo Anual", "Participacion"],
            [
                [
                    r["Concepto"],
                    f"{r['Cantidad']:,}",
                    fmt_full(r["Costo x Mes"], 0),
                    fmt_full(r["Costo Mensual"], 0),
                    fmt_full(r["Costo Anual"], 0),
                    fmt_pct(r["Distribucion"]),
                ]
                for r in cg.generales_detalle_ano1
            ],
            height=6,
        )

        # 4. Depreciacion
        dep = m.depreciacion
        make_treeview(
            b_dep,
            ["Concepto Valor en Libros"] + c0n,
            [
                ["Activos fijos brutos"] + [fmt_full(x) for x in dep.activos_fijos_brutos_serie],
                ["- Depreciacion acumulada"] + [fmt_full(-x) for x in dep.dep_acumulada_serie],
                ["= Activos fijos netos"] + [fmt_full(x) for x in dep.activos_fijos_netos_serie],
                ["Activos diferidos brutos"] + [fmt_full(x) for x in dep.activos_diferidos_brutos_serie],
                ["- Amortizacion acumulada"] + [fmt_full(-x) for x in dep.amort_acumulada_serie],
                ["= Activos diferidos netos"] + [fmt_full(x) for x in dep.activos_diferidos_netos_serie],
            ],
            col_widths={"Concepto Valor en Libros": 220},
            height=8,
        )

        # 5. Financiamiento
        fin = m.financiamiento
        fv = m.flujo_y_valoracion
        make_treeview(
            b_fin,
            ["Parametro Financiamiento", "Valor"],
            [
                ["Prestamo bancario", f"{fmt_full(fin.prestamo_bancario)} ({fmt_pct(fin.pct_deuda_real)})"],
                ["Aporte socios", f"{fmt_full(fin.aporte_socios)} ({fmt_pct(fin.pct_equity_real)})"],
                ["Valor a financiar (post gracia)", fmt_full(fin.valor_a_financiar)],
                ["Cuota anual fija", fmt_full(fin.cuota_anual)],
                ["WACC (Equity / Deuda)", f"{fmt_pct(fv.wacc)} ({fv.wacc_peso_equity:.0%} / {fv.wacc_peso_deuda:.0%})"],
            ],
            col_widths={"Parametro Financiamiento": 260, "Valor": 300},
            height=6,
        )
        make_treeview(
            b_fin,
            ["Ano", "Saldo Inicial", "Cuota", "Intereses", "Amortizacion", "Saldo Final"],
            [
                [
                    str(r["Año"]),
                    fmt_full(r["Saldo Inicial"]),
                    fmt_full(r["Cuota"]),
                    fmt_full(r["Intereses"]),
                    fmt_full(r["Amortizacion"]),
                    fmt_full(r["Saldo Final"]),
                ]
                for r in fin.tabla_amortizacion
            ],
            height=12,
        )

    # ------------------------------------------------------------------ Tab 4: Financial Statements
    def _render_states_tab(self) -> None:
        for w in self.tab_states.winfo_children():
            w.destroy()

        lang = self._lang()
        sub_nb = ttk.Notebook(self.tab_states)
        sub_nb.pack(fill="both", expand=True, padx=4, pady=4)

        s_er = ttk.Frame(sub_nb)
        s_bg = ttk.Frame(sub_nb)
        s_fc = ttk.Frame(sub_nb)
        s_dp = ttk.Frame(sub_nb)

        for f, t in zip((s_er, s_bg, s_fc, s_dp), tr(lang, "sub_states")):
            sub_nb.add(f, text=t)

        m = self.model
        n = m.inputs.politicas.horizonte_anos
        c1n = [f"Ano {t}" for t in range(1, n + 1)]
        c0n = [f"Ano {t}" for t in range(0, n + 1)]

        er = m.estado_resultados
        make_treeview(
            s_er,
            ["Concepto"] + c1n,
            [
                ["Ingresos"] + [fmt_full(x) for x in er.ingresos],
                ["- Costos variables"] + [fmt_full(x) for x in er.costos_variables],
                ["= Margen de contribucion"] + [fmt_full(x) for x in er.margen_contribucion],
                ["- Costos fijos"] + [fmt_full(x) for x in er.costos_fijos],
                ["= EBITDA"] + [fmt_full(x) for x in er.ebitda],
                ["- Depreciacion"] + [fmt_full(x) for x in er.depreciacion],
                ["- Amortizacion"] + [fmt_full(x) for x in er.amortizacion],
                ["= EBIT"] + [fmt_full(x) for x in er.ebit],
                ["+ Ingresos financieros"] + [fmt_full(x) for x in er.ingresos_financieros],
                ["- Gastos financieros"] + [fmt_full(x) for x in er.gastos_financieros],
                ["= UAI"] + [fmt_full(x) for x in er.uai],
                ["- Impuestos"] + [fmt_full(x) for x in er.impuestos],
                ["= UDI"] + [fmt_full(x) for x in er.udi],
                ["Margen Bruto"] + [fmt_pct(x) for x in er.margen_bruto],
                ["Margen EBITDA"] + [fmt_pct(x) for x in er.margen_ebitda],
                ["Margen UDI"] + [fmt_pct(x) for x in er.margen_udi],
            ],
            height=17,
        )

        bg = m.balance_general
        max_diff = max(abs(x) for x in bg.sumas_iguales)
        banner_color = OK if max_diff < 1e-2 else ERR
        banner_txt = (
            f"{tr(lang, 'bal_ok')} (Max SUMAS IGUALES = $ {max_diff:,.4f})"
            if max_diff < 1e-2
            else f"{tr(lang, 'bal_err')}: $ {max_diff:,.2f}"
        )
        tk.Label(
            s_bg,
            text=banner_txt,
            bg=banner_color,
            fg="#052E16" if max_diff < 1e-2 else "#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            pady=5,
        ).pack(fill="x", padx=4, pady=(4, 0))
        make_treeview(
            s_bg,
            ["Cuenta"] + c0n,
            [
                ["Efectivo"] + [fmt_full(x) for x in bg.efectivo],
                ["Inventario (KT)"] + [fmt_full(x) for x in bg.inventario],
                ["Activos Corrientes"] + [fmt_full(x) for x in bg.activos_corrientes],
                ["Activo fijo neto"] + [fmt_full(x) for x in bg.activo_fijo_neto],
                ["Activo diferido neto"] + [fmt_full(x) for x in bg.activo_diferido_neto],
                ["Activos no Corrientes"] + [fmt_full(x) for x in bg.activos_no_corrientes],
                ["TOTAL ACTIVOS"] + [fmt_full(x) for x in bg.activos_totales],
                ["Obligaciones financieras"] + [fmt_full(x) for x in bg.obligaciones_financieras],
                ["Capital social"] + [fmt_full(x) for x in bg.capital_social],
                ["Utilidad del ejercicio"] + [fmt_full(x) for x in bg.utilidad_ejercicio],
                ["Utilidades acumuladas"] + [fmt_full(x) for x in bg.utilidades_acumuladas],
                ["Patrimonio Total"] + [fmt_full(x) for x in bg.patrimonio_total],
                ["PASIVO + PATRIMONIO"] + [fmt_full(x) for x in bg.pasivo_mas_patrimonio],
                ["SUMAS IGUALES"] + [fmt_full(x) for x in bg.sumas_iguales],
            ],
            height=15,
        )

        fv = m.flujo_y_valoracion
        make_treeview(
            s_fc,
            ["Flujo de Caja"] + c0n,
            [
                ["FCO (Operativo)"] + [fmt_full(x) for x in fv.fco],
                ["FCE (Economico)"] + [fmt_full(x) for x in fv.fce],
                ["- Cuota Prestamo"] + [fmt_full(x) for x in fv.cuotas_prestamo],
                ["FCF (Financiero)"] + [fmt_full(x) for x in fv.fcf],
                ["Saldo Final Efectivo"] + [fmt_full(x) for x in fv.saldo_final_efectivo],
                ["Factor Descuento COK"] + [f"{x:.4f}" for x in fv.factores_descuento],
                ["VP Flujos FCF"] + [fmt_full(x) for x in fv.valores_presentes_fcf],
            ],
            height=8,
        )
        make_treeview(
            s_fc,
            ["CAPM Escalonado & Valoracion", "Valor"],
            [
                ["CAPM Base (Rf + Beta*(Rm - Rf))", fmt_pct(fv.capm)],
                ["+ Riesgo Pais -> CAPM Ajustado", fmt_pct(fv.capm_ajustado_pais)],
                ["+ Prima Adicional -> COK Final", fmt_pct(fv.cok)],
                ["Valor Economico (Sumatoria VP FCF A1..A5)", fmt_full(fv.valor_economico)],
                ["Valor Empresarial (+ Deuda - Efectivo)", fmt_full(fv.valor_empresarial)],
                ["Valor Teorico Accion (USD / COP)", f"$ {fv.valor_teorico_accion:,.2f}  |  COP $ {fv.valor_teorico_accion_cop:,.2f}"],
            ],
            col_widths={"CAPM Escalonado & Valoracion": 320, "Valor": 320},
            height=7,
        )

        dp = bg.dupont
        b = m.bursatiles
        make_treeview(
            s_dp,
            ["Indicador DuPont / Bursatil"] + c1n,
            [
                ["Margen neto"] + [fmt_pct(x) for x in dp["Margen neto"]],
                ["Rotacion de activos"] + [f"{x:.2f}x" for x in dp["Rotacion de activos"]],
                ["ROI"] + [fmt_pct(x) for x in dp["ROI"]],
                ["Multiplicador de capital"] + [f"{x:.2f}x" for x in dp["Multiplicador de capital"]],
                ["ROE"] + [fmt_pct(x) for x in dp["ROE"]],
                ["Precio por accion"] + [fmt_full(x) for x in b.precio_accion],
                ["UPA"] + [fmt_full(x) for x in b.upa],
                ["PER"] + [f"{x:.2f}x" for x in b.per],
                ["Precio / Ventas"] + [f"{x:.2f}x" for x in b.precio_ventas],
                ["Precio / EBITDA"] + [f"{x:.2f}x" for x in b.precio_ebitda],
                ["Precio / FCO"] + [f"{x:.2f}x" for x in b.precio_fco],
            ],
            col_widths={"Indicador DuPont / Bursatil": 240},
            height=12,
        )

    # ------------------------------------------------------------------ Tab 5: Sensitivity & Monte Carlo
    def _build_sensitivity_tab(self) -> None:
        lang = self._lang()
        top = ttk.Frame(self.tab_sens, style="Panel.TFrame", padding=(10, 8))
        top.pack(fill="x")

        self.sens_x = tk.StringVar(value="crecimiento_demanda")
        self.sens_y = tk.StringVar(value="prima_riesgo_adicional")
        self.sens_m = tk.StringVar(value="precio_teorico")
        self.mc_iters = tk.StringVar(value="300")

        self.lbl_sens_x = ttk.Label(top, text=tr(lang, "sens_x"), style="PanelText.TLabel")
        self.lbl_sens_x.pack(side="left", padx=(0, 4))
        cb_x = ttk.Combobox(
            top,
            textvariable=self.sens_x,
            values=["crecimiento_demanda", "crecimiento_ticket", "tasa_crecimiento_perpetuo"],
            state="readonly",
            width=22,
        )
        cb_x.pack(side="left", padx=(0, 8))
        cb_x.bind("<<ComboboxSelected>>", lambda _e: self._render_sensitivity_heatmap())

        self.lbl_sens_y = ttk.Label(top, text=tr(lang, "sens_y"), style="PanelText.TLabel")
        self.lbl_sens_y.pack(side="left", padx=(0, 4))
        cb_y = ttk.Combobox(
            top,
            textvariable=self.sens_y,
            values=["prima_riesgo_adicional", "tasa_crecimiento_perpetuo", "beta"],
            state="readonly",
            width=22,
        )
        cb_y.pack(side="left", padx=(0, 8))
        cb_y.bind("<<ComboboxSelected>>", lambda _e: self._render_sensitivity_heatmap())

        self.lbl_sens_m = ttk.Label(top, text=tr(lang, "sens_m"), style="PanelText.TLabel")
        self.lbl_sens_m.pack(side="left", padx=(0, 4))
        cb_m = ttk.Combobox(
            top,
            textvariable=self.sens_m,
            values=["precio_teorico", "van_economico", "van_financiero", "valor_empresarial"],
            state="readonly",
            width=18,
        )
        cb_m.pack(side="left", padx=(0, 12))
        cb_m.bind("<<ComboboxSelected>>", lambda _e: self._render_sensitivity_heatmap())

        self.lbl_sens_sims = ttk.Label(top, text=tr(lang, "sens_sims"), style="PanelText.TLabel")
        self.lbl_sens_sims.pack(side="left", padx=(0, 4))
        ttk.Entry(top, textvariable=self.mc_iters, width=6).pack(side="left", padx=(0, 8))
        self.btn_sens_mc = ttk.Button(
            top,
            text=tr(lang, "btn_mc"),
            style="Accent.TButton",
            command=self._run_mc_async,
        )
        self.btn_sens_mc.pack(side="left")

        self.sens_comp_frame = ttk.Frame(self.tab_sens)
        self.sens_comp_frame.pack(fill="x", padx=6, pady=4)

        self.sens_charts_frame = ttk.Frame(self.tab_sens)
        self.sens_charts_frame.pack(fill="both", expand=True, padx=6, pady=4)

        self.mc_stats_var = tk.StringVar(value=tr(lang, "mc_idle"))
        ttk.Label(self.tab_sens, textvariable=self.mc_stats_var, style="Section.TLabel").pack(
            anchor="w", padx=10, pady=(0, 6)
        )
        self.mc_df: pd.DataFrame | None = None

    def _render_scenario_comp(self) -> None:
        for w in self.sens_comp_frame.winfo_children():
            w.destroy()
        rows = []
        for name, p_cfg in self.presets.items():
            cfg = p_cfg.model_copy(deep=True)
            cfg.modo_calculo = self.inputs.modo_calculo
            cfg.mercado = self.inputs.mercado.model_copy()
            res = run_full_model(cfg)
            fv = res.flujo_y_valoracion
            rows.append([
                name,
                fmt_money(res.estado_resultados.ingresos[0]),
                fmt_money(res.estado_resultados.ebitda[0]),
                fmt_pct(fv.wacc),
                fmt_pct(fv.cok),
                fmt_money(fv.valoracion_economica.van),
                fmt_money(fv.valor_empresarial),
                f"$ {fv.valor_teorico_accion:,.2f}",
            ])
        make_treeview(
            self.sens_comp_frame,
            ["Escenario", "Ingreso A1", "EBITDA A1", "WACC", "COK", "VAN Econ.", "Val. Empresarial", "Precio Teorico"],
            rows,
            col_widths={"Escenario": 220},
            height=3,
        )

    def _render_sensitivity_heatmap(self) -> None:
        for w in self.sens_charts_frame.winfo_children():
            w.destroy()

        x_p = self.sens_x.get()
        y_p = self.sens_y.get()
        metric = self.sens_m.get()
        dx = [-0.04, -0.02, 0.0, 0.02, 0.04]
        dy = (
            [-0.10, -0.05, 0.0, 0.05, 0.10]
            if y_p == "prima_riesgo_adicional"
            else ([-0.2, -0.1, 0.0, 0.1, 0.2] if y_p == "beta" else [-0.02, -0.01, 0.0, 0.01, 0.02])
        )
        sens_df = run_sensitivity_grid(self.inputs, dx, dy, x_param=x_p, y_param=y_p, metric=metric)

        fig = Figure(figsize=(11.2, 3.9), dpi=96, facecolor=BG)
        fig.subplots_adjust(wspace=0.28, left=0.08, right=0.97, top=0.88, bottom=0.14)

        # Left: Heatmap
        ax1 = fig.add_subplot(1, 2, 1)
        style_mpl_ax(ax1, f"Sensibilidad 2D: {metric}")
        mat = sens_df.values
        im = ax1.imshow(mat, cmap="RdYlGn", aspect="auto")
        ax1.set_xticks(range(len(sens_df.columns)))
        ax1.set_xticklabels(sens_df.columns)
        ax1.set_yticks(range(len(sens_df.index)))
        ax1.set_yticklabels(sens_df.index)
        ax1.set_xlabel(x_p, color=MUTED, fontsize=8)
        ax1.set_ylabel(y_p, color=MUTED, fontsize=8)
        for r_i in range(mat.shape[0]):
            for c_i in range(mat.shape[1]):
                txt = f"{mat[r_i, c_i]:,.1f}" if metric == "precio_teorico" else f"{mat[r_i, c_i]/1e9:,.1f}B"
                ax1.text(c_i, r_i, txt, ha="center", va="center", color="#0F172A", fontsize=7.5, fontweight="bold")
        fig.colorbar(im, ax=ax1, fraction=0.046, pad=0.04)

        # Right: Monte Carlo histogram (if run)
        ax2 = fig.add_subplot(1, 2, 2)
        if self.mc_df is not None and not self.mc_df.empty:
            style_mpl_ax(ax2, "Montecarlo: Distribucion Precio Teorico ($)")
            ax2.hist(self.mc_df["precio_teorico"], bins=24, color=ACCENT, edgecolor=BG, alpha=0.9)
            ax2.axvline(self.inputs.mercado.precio_accion_actual, color=ERR, linestyle="--", lw=1.8, label="Mercado")
            ax2.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=8)
        else:
            style_mpl_ax(ax2, "Montecarlo (presiona 'Correr Montecarlo')")
            ax2.text(0.5, 0.5, "Sin simulacion ejecutada", transform=ax2.transAxes, ha="center", va="center", color=MUTED)

        canvas = FigureCanvasTkAgg(fig, master=self.sens_charts_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    def _run_mc_async(self) -> None:
        try:
            n_sims = max(50, min(2000, int(self.mc_iters.get())))
        except ValueError:
            n_sims = 300
        self.status_var.set(f"Ejecutando {n_sims} simulaciones Montecarlo...")

        def worker() -> None:
            df = run_monte_carlo(self.inputs, n_sims=n_sims)
            prob_e = float((df["van_economico"] > 0).mean())
            prob_f = float((df["van_financiero"] > 0).mean())
            p10, p50, p90 = df["precio_teorico"].quantile([0.10, 0.50, 0.90])

            def done() -> None:
                self.mc_df = df
                self.mc_stats_var.set(
                    f"Montecarlo ({n_sims} sims): P(VAN Econ > 0) = {prob_e:.1%} | P(VAN Fin > 0) = {prob_f:.1%} | "
                    f"Precio P50 = $ {p50:,.2f} (P10: $ {p10:,.2f} – P90: $ {p90:,.2f})"
                )
                self._render_sensitivity_heatmap()
                self.status_var.set("Simulacion Montecarlo completada.")

            self.after(0, done)

        threading.Thread(target=worker, daemon=True).start()

    # ------------------------------------------------------------------ Tab 7: Outputs (51 KPIs)
    def _render_outputs_tab(self) -> None:
        for w in self.tab_outputs.winfo_children():
            w.destroy()

        lang = self._lang()
        bar = ttk.Frame(self.tab_outputs, style="Panel.TFrame", padding=(10, 8))
        bar.pack(fill="x")
        ttk.Label(bar, text=tr(lang, "out_hdr"), style="PanelText.TLabel").pack(side="left")
        ttk.Button(bar, text=tr(lang, "out_save"), style="Accent.TButton", command=self._save_to_history).pack(
            side="right", padx=3
        )
        ttk.Button(bar, text=tr(lang, "btn_export"), style="Success.TButton", command=self._export_excel).pack(
            side="right", padx=3
        )

        # Vertical categorized 51 KPI table
        rows_v = []
        for idx, (k, v) in enumerate(self.model.kpis_51.items(), start=1):
            rows_v.append([idx, KPI_CAT_MAP.get(k, ""), k, format_kpi_value(k, v)])

        make_treeview(
            self.tab_outputs,
            ["#", "Categoria", "KPI (51 Columnas)", "Valor Actual"],
            rows_v,
            col_widths={"#": 45, "Categoria": 190, "KPI (51 Columnas)": 260, "Valor Actual": 220},
            height=13,
            first_col_anchor="center",
        )

        # History table (uses tab_bi.records)
        if self.tab_bi.records:
            cols_h = ["Fecha", "Empresa", "Sector", "ESCENARIO", "Inversion", "Ingreso", "EBITDA", "WACC", "COK", "Precio teorico", "VAN", "TIR"]
            h_rows = []
            for rec in self.tab_bi.records[:30]:
                h_rows.append([
                    rec.get("Fecha", ""),
                    rec.get("Empresa", ""),
                    rec.get("Sector", ""),
                    rec.get("ESCENARIO", ""),
                    format_kpi_value("Inversion", rec.get("Inversion")),
                    format_kpi_value("Ingreso", rec.get("Ingreso")),
                    format_kpi_value("EBITDA", rec.get("EBITDA")),
                    format_kpi_value("WACC", rec.get("WACC")),
                    format_kpi_value("COK", rec.get("COK")),
                    format_kpi_value("Precio teorico", rec.get("Precio teorico")),
                    format_kpi_value("VAN", rec.get("VAN")),
                    format_kpi_value("TIR", rec.get("TIR")),
                ])
            make_treeview(self.tab_outputs, cols_h, h_rows, height=7, first_col_anchor="center")


def main() -> None:
    app = ValoracionDesktopApp()
    app.mainloop()


if __name__ == "__main__":
    main()
