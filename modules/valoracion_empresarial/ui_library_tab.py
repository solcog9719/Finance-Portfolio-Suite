# -*- coding: utf-8 -*-
"""
Pestana Biblioteca Financiera & Historico (28 Tickers: 7 Magnificas, Marketplaces, Retail).

Integra directamente financial_cache.json y precios_investing_5y.json en modo solo lectura:
- Outputs Financieros y Estados Historicos (Datos, Horizontal, Vertical, Ratios)
- Series de Tiempo Multi-Empresa (cuentas y ratios)
- Precios 5 Anos (Investing.com) con SMA 20w y SMA 50w
- EDA, Beta y CAPM Damodaran (5 vistas graficas completas)
- Envio directo de referencias historicas al Simulador de Valoracion
"""

from __future__ import annotations

from datetime import datetime
import math
import tkinter as tk
from tkinter import ttk
from typing import Any, Callable

from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.figure import Figure
import numpy as np

from engine.i18n import tr, tr_group
from engine.library_connector import (
    BENCHMARK_INFO,
    DAMODARAN_PRESETS,
    METRICS_META,
    SERIES_COLORS,
    FinancialLibraryRepository,
    LibraryCompanyItem,
    build_benchmark_returns,
    build_simulation_reference,
    compute_company_annual_eda,
    compute_company_outputs,
    compute_correlation_matrix,
    compute_period_stats,
    ratio_definitions,
)

BG = "#0F172A"
PANEL = "#111827"
CARD = "#1F2937"
CARD_HI = "#273449"
TEXT = "#E5E7EB"
MUTED = "#9CA3AF"
ACCENT = "#2563EB"
CYAN = "#38BDF8"
OK = "#10B981"
WARN = "#F59E0B"
ERR = "#EF4444"
BORDER = "#334155"
SECTION_BG = "#1E3A5F"
ROW_ALT = "#162032"


def _fmt(v: Any, pct: bool = False, mult: bool = False, money_small: bool = False, signed: bool = False) -> str:
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return "N/D"
    f = float(v)
    if pct:
        return f"{f*100:+.2f}%" if signed else f"{f*100:.2f}%"
    if mult:
        return f"{f:.2f}x"
    if money_small:
        return f"$ {f:,.2f}"
    if abs(f) >= 1e9:
        return f"$ {f/1e9:,.2f} B"
    if abs(f) >= 1e6:
        return f"$ {f/1e6:,.2f} M"
    return f"$ {f:,.2f}"


def _style_ax(ax: Any, title: str = "") -> None:
    ax.set_facecolor(CARD)
    ax.tick_params(colors=MUTED, labelsize=7.5)
    for sp in ax.spines.values():
        sp.set_color(BORDER)
    ax.grid(True, color=BORDER, linestyle="--", linewidth=0.5, alpha=0.45)
    ax.set_axisbelow(True)
    if title:
        ax.set_title(title, color="#FFFFFF", fontsize=9, fontweight="bold", pad=8)


class LibraryHistoryTab(ttk.Frame):
    """Full Financial Library Pro module embedded inside Valoracion Empresarial Pro."""

    def __init__(
        self,
        parent: tk.Widget,
        repo: FinancialLibraryRepository,
        on_apply_reference: Callable[[dict[str, Any], bool], None],
        on_status: Callable[[str], None],
        get_lang: Callable[[], str] = lambda: "es",
    ) -> None:
        super().__init__(parent)
        self.repo = repo
        self.on_apply_reference = on_apply_reference
        self.on_status = on_status
        self.get_lang = get_lang

        groups = self.repo.groups() + ["Todas"]
        self.var_group = tk.StringVar(value=groups[0] if groups else "7 Magníficas")
        self.var_company = tk.StringVar()
        self.var_bench = tk.StringVar(value="US500 · S&P 500")
        self.var_damo = tk.StringVar(value="Hist. Geom. (1928-2025)")

        lang = self.get_lang()
        self.var_fin_view = tk.StringVar(value=tr(lang, "lib_fin_views")[0])
        self.var_series_metric = tk.StringVar(value="Ingresos operativos")
        self.var_eda_period = tk.StringVar(value=tr(lang, "lib_full"))
        self.var_eda_view = tk.StringVar(value=tr(lang, "lib_eda_views")[0])

        self.current_item: LibraryCompanyItem | None = None
        self.current_ref: dict[str, Any] = {}

        self._build_ui()
        self._on_group_changed()

    # ------------------------------------------------------------------ Helpers
    def _bench_code(self) -> str:
        return self.var_bench.get().split(" · ")[0].strip()

    def _damo_params(self) -> tuple[float, float]:
        d = DAMODARAN_PRESETS.get(self.var_damo.get(), DAMODARAN_PRESETS["Hist. Geom. (1928-2025)"])
        return d["rf"], d["rm"]

    def select_ticker(self, ticker: str) -> None:
        item = self.repo.find_by_ticker(ticker)
        if not item:
            return
        self.var_group.set(item.group)
        self._refresh_company_combo(target_label=item.label)
        self._activate_company(item)

    # ------------------------------------------------------------------ UI Layout
    def _build_ui(self) -> None:
        lang = self.get_lang()
        # Top control bar
        bar = ttk.Frame(self, style="Panel.TFrame", padding=(10, 8))
        bar.pack(fill="x", padx=4, pady=(4, 2))

        self.lbl_grp = ttk.Label(bar, text=tr(lang, "lib_grp"), style="PanelText.TLabel")
        self.lbl_grp.pack(side="left", padx=(0, 4))
        self.cb_group = ttk.Combobox(
            bar,
            textvariable=self.var_group,
            values=self.repo.groups() + ["Todas"],
            state="readonly",
            width=15,
        )
        self.cb_group.pack(side="left", padx=(0, 10))
        self.cb_group.bind("<<ComboboxSelected>>", lambda _e: self._on_group_changed())

        self.lbl_co = ttk.Label(bar, text=tr(lang, "lib_co"), style="PanelText.TLabel")
        self.lbl_co.pack(side="left", padx=(0, 4))
        self.cb_comp = ttk.Combobox(bar, textvariable=self.var_company, state="readonly", width=30)
        self.cb_comp.pack(side="left", padx=(0, 10))
        self.cb_comp.bind("<<ComboboxSelected>>", lambda _e: self._on_company_changed())

        self.lbl_bench = ttk.Label(bar, text=tr(lang, "lib_bench"), style="PanelText.TLabel")
        self.lbl_bench.pack(side="left", padx=(0, 4))
        cb_b = ttk.Combobox(
            bar,
            textvariable=self.var_bench,
            values=[f"{k} · {v}" for k, v in BENCHMARK_INFO.items()],
            state="readonly",
            width=22,
        )
        cb_b.pack(side="left", padx=(0, 10))
        cb_b.bind("<<ComboboxSelected>>", lambda _e: self._render_all())

        self.lbl_damo = ttk.Label(bar, text=tr(lang, "lib_damo"), style="PanelText.TLabel")
        self.lbl_damo.pack(side="left", padx=(0, 4))
        cb_d = ttk.Combobox(
            bar,
            textvariable=self.var_damo,
            values=list(DAMODARAN_PRESETS.keys()),
            state="readonly",
            width=24,
        )
        cb_d.pack(side="left", padx=(0, 10))
        cb_d.bind("<<ComboboxSelected>>", lambda _e: self._render_all())

        self.btn_use = ttk.Button(
            bar,
            text=tr(lang, "lib_use"),
            style="Success.TButton",
            command=lambda: self._send_to_sim(False),
        )
        self.btn_use.pack(side="right", padx=2)

        # Sub-notebook
        self.sub_nb = ttk.Notebook(self)
        self.sub_nb.pack(fill="both", expand=True, padx=4, pady=4)

        self.sub_outputs = ttk.Frame(self.sub_nb)
        self.sub_series = ttk.Frame(self.sub_nb)
        self.sub_prices = ttk.Frame(self.sub_nb)
        self.sub_eda = ttk.Frame(self.sub_nb)

        stabs = tr(lang, "lib_subtabs")
        self.sub_nb.add(self.sub_outputs, text=f"  {stabs[0]}  ")
        self.sub_nb.add(self.sub_series, text=f"  {stabs[1]}  ")
        self.sub_nb.add(self.sub_prices, text=f"  {stabs[2]}  ")
        self.sub_nb.add(self.sub_eda, text=f"  {stabs[3]}  ")

        self._build_sub_outputs()
        self._build_sub_series()
        self._build_sub_prices()
        self._build_sub_eda()

    def apply_language(self, lang_code: str) -> None:
        self.lbl_grp.configure(text=tr(lang_code, "lib_grp"))
        self.lbl_co.configure(text=tr(lang_code, "lib_co"))
        self.lbl_bench.configure(text=tr(lang_code, "lib_bench"))
        self.lbl_damo.configure(text=tr(lang_code, "lib_damo"))
        self.btn_use.configure(text=tr(lang_code, "lib_use"))

        stabs = tr(lang_code, "lib_subtabs")
        for idx, lbl in enumerate(stabs):
            self.sub_nb.tab(idx, text=f"  {lbl}  ")

        fv_idx = max(0, self.cb_fin_view.current())
        fviews = tr(lang_code, "lib_fin_views")
        self.cb_fin_view["values"] = fviews
        self.var_fin_view.set(fviews[min(fv_idx, len(fviews) - 1)])

        ev_idx = max(0, self.cb_eda_view.current())
        eviews = tr(lang_code, "lib_eda_views")
        self.cb_eda_view["values"] = eviews
        self.var_eda_view.set(eviews[min(ev_idx, len(eviews) - 1)])

        self.lbl_eda_per.configure(text=tr(lang_code, "lib_per"))
        self.lbl_eda_vis.configure(text=tr(lang_code, "lib_vista_est"))
        if self.cb_eda_per.current() <= 0:
            self.var_eda_period.set(tr(lang_code, "lib_full"))
        self._render_all()

    # ------------------------------------------------------------------ Sub-tab 1: Outputs & Statements
    def _build_sub_outputs(self) -> None:
        lang = self.get_lang()
        ctrl = ttk.Frame(self.sub_outputs, style="Panel.TFrame", padding=(10, 6))
        ctrl.pack(fill="x", padx=4, pady=4)
        ttk.Label(ctrl, text="Vista:", style="PanelText.TLabel").pack(side="left", padx=(0, 6))
        self.cb_fin_view = ttk.Combobox(
            ctrl,
            textvariable=self.var_fin_view,
            values=tr(lang, "lib_fin_views"),
            state="readonly",
            width=32,
        )
        self.cb_fin_view.pack(side="left")
        self.cb_fin_view.bind("<<ComboboxSelected>>", lambda _e: self._render_outputs())

        split = ttk.Frame(self.sub_outputs)
        split.pack(fill="both", expand=True, padx=4, pady=4)

        self.out_table_frame = ttk.Frame(split)
        self.out_table_frame.pack(side="left", fill="both", expand=True)

        self.ref_side = ttk.Frame(split, style="Panel.TFrame", padding=10, width=360)
        self.ref_side.pack(side="right", fill="y", padx=(8, 0))
        self.ref_side.pack_propagate(False)

    # ------------------------------------------------------------------ Sub-tab 2: Series
    def _build_sub_series(self) -> None:
        ctrl = ttk.Frame(self.sub_series, style="Panel.TFrame", padding=(10, 6))
        ctrl.pack(fill="x", padx=4, pady=4)

        metric_choices = [m[0] for m in METRICS_META if m[1] is not None] + [
            "Margen bruto", "Margen operativo", "Margen EBITDA", "Margen neto",
            "ROI (utilidad operativa / capital invertido)",
            "ROE (utilidad neta / patrimonio promedio)",
            "Índice de endeudamiento (pasivos / activos)",
            "Liquidez corriente",
            "Múltiplo de ventas (capitalización / ventas)",
            "Múltiplo de utilidad (capitalización / utilidad neta)",
        ]
        ttk.Label(ctrl, text="Variable a comparar en el grupo:", style="PanelText.TLabel").pack(side="left", padx=(0, 6))
        cb = ttk.Combobox(ctrl, textvariable=self.var_series_metric, values=metric_choices, state="readonly", width=44)
        cb.pack(side="left", padx=(0, 12))
        cb.bind("<<ComboboxSelected>>", lambda _e: self._render_series())

        self.series_chart_frame = ttk.Frame(self.sub_series)
        self.series_chart_frame.pack(fill="both", expand=True, padx=4, pady=4)

    # ------------------------------------------------------------------ Sub-tab 3: Prices 5Y
    def _build_sub_prices(self) -> None:
        self.px_kpi_var = tk.StringVar(value="Selecciona una empresa...")
        tk.Label(
            self.sub_prices,
            textvariable=self.px_kpi_var,
            bg=PANEL,
            fg=CYAN,
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=6,
            anchor="w",
        ).pack(fill="x", padx=4, pady=(4, 2))

        self.px_chart_frame = ttk.Frame(self.sub_prices)
        self.px_chart_frame.pack(fill="both", expand=True, padx=4, pady=2)

        self.px_table_frame = ttk.Frame(self.sub_prices)
        self.px_table_frame.pack(fill="x", padx=4, pady=(2, 4))

    # ------------------------------------------------------------------ Sub-tab 4: EDA & Beta
    def _build_sub_eda(self) -> None:
        lang = self.get_lang()
        ctrl = ttk.Frame(self.sub_eda, style="Panel.TFrame", padding=(10, 6))
        ctrl.pack(fill="x", padx=4, pady=4)

        self.lbl_eda_per = ttk.Label(ctrl, text=tr(lang, "lib_per"), style="PanelText.TLabel")
        self.lbl_eda_per.pack(side="left", padx=(0, 4))
        self.cb_eda_per = ttk.Combobox(ctrl, textvariable=self.var_eda_period, values=[tr(lang, "lib_full")], state="readonly", width=15)
        self.cb_eda_per.pack(side="left", padx=(0, 10))
        self.cb_eda_per.bind("<<ComboboxSelected>>", lambda _e: self._render_eda())

        self.lbl_eda_vis = ttk.Label(ctrl, text=tr(lang, "lib_vista_est"), style="PanelText.TLabel")
        self.lbl_eda_vis.pack(side="left", padx=(0, 4))
        self.cb_eda_view = ttk.Combobox(
            ctrl,
            textvariable=self.var_eda_view,
            values=tr(lang, "lib_eda_views"),
            state="readonly",
            width=24,
        )
        self.cb_eda_view.pack(side="left", padx=(0, 10))
        self.cb_eda_view.bind("<<ComboboxSelected>>", lambda _e: self._render_eda())

        self.eda_cards_frame = ttk.Frame(self.sub_eda)
        self.eda_cards_frame.pack(fill="x", padx=4, pady=2)

        self.eda_chart_frame = ttk.Frame(self.sub_eda)
        self.eda_chart_frame.pack(fill="both", expand=True, padx=4, pady=2)

        self.eda_table_frame = ttk.Frame(self.sub_eda)
        self.eda_table_frame.pack(fill="x", padx=4, pady=(2, 4))

    # ------------------------------------------------------------------ Events
    def _refresh_company_combo(self, target_label: str | None = None) -> None:
        items = self.repo.items_for_group(self.var_group.get())
        labels = [it.label for it in items]
        self.cb_comp["values"] = labels
        if target_label and target_label in labels:
            self.var_company.set(target_label)
        elif labels:
            self.var_company.set(labels[0])

    def _on_group_changed(self) -> None:
        self._refresh_company_combo()
        self._on_company_changed()

    def _on_company_changed(self) -> None:
        items = self.repo.items_for_group(self.var_group.get())
        lbl = self.var_company.get()
        found = next((it for it in items if it.label == lbl), items[0] if items else None)
        if found:
            self._activate_company(found)

    def _activate_company(self, item: LibraryCompanyItem) -> None:
        self.current_item = item
        self._render_all()
        self.on_status(f"Biblioteca: {item.ticker} ({item.group}) · {len(item.periods)} periodos.")

    def _send_to_sim(self, include_scale: bool) -> None:
        if not self.current_ref:
            return
        self.on_apply_reference(self.current_ref, include_scale)

    def _render_all(self) -> None:
        if not self.current_item:
            return
        self.current_ref = build_simulation_reference(
            self.repo,
            self.current_item,
            bench_code=self._bench_code(),
            damodaran_preset=self.var_damo.get(),
        )
        self._render_outputs()
        self._render_series()
        self._render_prices()
        self._render_eda()

    # ------------------------------------------------------------------ Render Outputs
    def _render_outputs(self) -> None:
        for w in self.out_table_frame.winfo_children():
            w.destroy()
        for w in self.ref_side.winfo_children():
            w.destroy()

        it = self.current_item
        if not it:
            return
        fv_idx = self.cb_fin_view.current()
        d = it.data
        periods = it.periods
        n = len(periods)

        if fv_idx <= 0:
            cols = ["Analisis", "Concepto", "Media Historica"]
            out = compute_company_outputs(it)
            rows = [
                [sec, name, _fmt(val, pct=(unit == "%"), mult=(unit == "x"))]
                for sec, name, val, unit in out
            ]
        elif fv_idx == 1:
            cols = ["Concepto"] + periods
            rows = []
            for lbl, kind in METRICS_META:
                if kind is None:
                    if lbl:
                        rows.append([lbl] + [""] * n)
                else:
                    vals = d.get(lbl, [])
                    rows.append([lbl] + [_fmt(vals[i] if i < len(vals) else None, money_small=(kind == "money_small")) for i in range(n)])
        elif fv_idx == 2:
            cols = ["Concepto (Var. YoY)"] + periods + ["Media"]
            rows = []
            for lbl, kind in METRICS_META:
                if kind is None:
                    if lbl:
                        rows.append([lbl] + [""] * (n + 1))
                    continue
                vals = d.get(lbl, [])
                row_s, nums = [], []
                for i in range(n):
                    prev = vals[i - 1] if i > 0 and i - 1 < len(vals) else None
                    cur = vals[i] if i < len(vals) else None
                    if isinstance(cur, (int, float)) and isinstance(prev, (int, float)) and prev != 0:
                        ch = cur / prev - 1.0
                        nums.append(ch)
                        row_s.append(_fmt(ch, pct=True))
                    else:
                        row_s.append("N/D")
                mean_c = sum(nums) / len(nums) if nums else None
                rows.append([lbl] + row_s + [_fmt(mean_c, pct=True)])
        elif fv_idx == 3:
            cols = ["Concepto (% Base)"] + periods + ["Media"]
            rows = []
            v_groups = {
                "Activo total": [
                    "Activos circulantes", "Activos no circulantes", "Capital contable", "Utilidades retenidas",
                    "Pasivos totales (calculado)", "Pasivos circulantes (calculado)", "Pasivos no circulantes",
                    "Deuda financiera circulante", "Deuda financiera no circulante", "Capitalización total (fila 135)",
                ],
                "Ingresos operativos": [
                    "Utilidad bruta", "Utilidad operativa", "Utilidad antes de impuestos",
                    "Utilidad neta", "Ingreso financiero", "Gastos financieros", "EBITDA",
                ],
            }
            for base, lbls in v_groups.items():
                rows.append([f"BASE: {base}"] + [""] * (n + 1))
                bvals = d.get(base, [])
                for lbl in lbls:
                    vals = d.get(lbl, [])
                    row_s, nums = [], []
                    for i in range(n):
                        v = vals[i] if i < len(vals) else None
                        b = bvals[i] if i < len(bvals) else None
                        if isinstance(v, (int, float)) and isinstance(b, (int, float)) and b != 0:
                            p = v / b
                            nums.append(p)
                            row_s.append(_fmt(p, pct=True))
                        else:
                            row_s.append("N/D")
                    rows.append([lbl] + row_s + [_fmt(sum(nums) / len(nums) if nums else None, pct=True)])
        else:
            cols = ["Ratio Financiero"] + periods + ["Media"]
            all_r = [ratio_definitions(d, i) for i in range(n)] or [ratio_definitions(d, 0)]
            rows = []
            for r_idx, (lbl, _, unit) in enumerate(all_r[0]):
                vals_r = [all_r[i][r_idx][1] for i in range(n)]
                valid = [v for v in vals_r if v is not None]
                mean_r = sum(valid) / len(valid) if valid else None
                rows.append(
                    [lbl]
                    + [_fmt(v, pct=(unit == "%"), mult=(unit == "x")) for v in vals_r]
                    + [_fmt(mean_r, pct=(unit == "%"), mult=(unit == "x"))]
                )

        # Render treeview
        tree = ttk.Treeview(self.out_table_frame, columns=cols, show="headings", height=18)
        vsb = ttk.Scrollbar(self.out_table_frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(self.out_table_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.out_table_frame.rowconfigure(0, weight=1)
        self.out_table_frame.columnconfigure(0, weight=1)

        tree.tag_configure("even", background=CARD, foreground=TEXT)
        tree.tag_configure("odd", background=ROW_ALT, foreground=TEXT)
        tree.tag_configure("sec", background=SECTION_BG, foreground="#FFFFFF")

        for i_c, c in enumerate(cols):
            anc = "w" if i_c == 0 or (fv_idx <= 0 and i_c == 1) else "e"
            tree.heading(c, text=c, anchor=anc)
            tree.column(c, width=240 if i_c == 0 else (210 if fv_idx <= 0 and i_c == 1 else 105), anchor=anc)

        for r_i, r in enumerate(rows):
            is_sec = len(r) > 1 and r[1] == ""
            tag = "sec" if is_sec else ("even" if r_i % 2 == 0 else "odd")
            tree.insert("", "end", values=r, tags=(tag,))

        # Side Reference Card for Simulator
        ref = self.current_ref
        ttk.Label(
            self.ref_side,
            text=f"Referencia Simulador · {ref.get('ticker', '')}",
            style="GroupTitle.TLabel",
        ).pack(anchor="w")
        ttk.Label(
            self.ref_side,
            text="Valores historicos promedio + mercado 5A listos para usar en Datos de Entrada:",
            style="Subtitle.TLabel",
            wraplength=330,
        ).pack(anchor="w", pady=(2, 8))

        ref_rows = [
            ("Precio Cierre Investing", _fmt(ref.get("precio_accion"), money_small=True)),
            ("Beta (vs Benchmark)", f"{ref['beta']:.2f}x" if ref.get("beta") is not None else "N/D"),
            ("Rf / Rm (Damodaran)", f"{ref['rf']*100:.2f}% / {ref['rm']*100:.2f}%"),
            ("CAPM Ke Estimado", _fmt(ref.get("capm_ke"), pct=True)),
            ("CAGR Precio 5A", _fmt(ref.get("cagr_5y"), pct=True)),
            ("Crec. Ingresos Hist.", _fmt(ref.get("crec_ingresos"), pct=True)),
            ("Margen Bruto Prom.", _fmt(ref.get("margen_bruto"), pct=True)),
            ("Margen EBITDA Prom.", _fmt(ref.get("margen_ebitda"), pct=True)),
            ("Margen Neto Prom.", _fmt(ref.get("margen_neto"), pct=True)),
            ("Endeudamiento Prom.", _fmt(ref.get("endeudamiento"), pct=True)),
            ("Costo Deuda Prom.", _fmt(ref.get("costo_deuda"), pct=True)),
            ("Ingreso Fin. % s/Vtas", _fmt(ref.get("ing_fin_pct"), pct=True)),
            ("Impuestos Ef. Prom.", _fmt(ref.get("tasa_impuestos"), pct=True)),
            ("Ultimo Ingreso Anual", _fmt(ref.get("ultimo_ingreso"))),
            ("Ult. Capital Trabajo", _fmt(ref.get("capital_trabajo"))),
        ]
        for k, v in ref_rows:
            rf_row = ttk.Frame(self.ref_side, style="Panel.TFrame")
            rf_row.pack(fill="x", pady=1)
            ttk.Label(rf_row, text=k, style="PanelText.TLabel").pack(side="left")
            ttk.Label(rf_row, text=v, style="PanelText.TLabel", font=("Segoe UI", 9, "bold")).pack(side="right")

        ttk.Separator(self.ref_side, orient="horizontal").pack(fill="x", pady=10)
        ttk.Button(
            self.ref_side,
            text="📥 Aplicar Ratios & CAPM al Simulador",
            style="Success.TButton",
            command=lambda: self._send_to_sim(False),
        ).pack(fill="x", pady=(0, 6))
        ttk.Button(
            self.ref_side,
            text="🏭 Aplicar Ratios + Escala Real (Activos/Vtas)",
            style="Accent.TButton",
            command=lambda: self._send_to_sim(True),
        ).pack(fill="x")

    # ------------------------------------------------------------------ Render Time Series
    def _render_series(self) -> None:
        for w in self.series_chart_frame.winfo_children():
            w.destroy()
        it = self.current_item
        if not it:
            return
        metric = self.var_series_metric.get()
        peers = self.repo.items_for_group(it.group)
        is_account = any(m[0] == metric and m[1] is not None for m in METRICS_META)

        fig = Figure(figsize=(11.2, 5.1), dpi=96, facecolor=BG)
        fig.subplots_adjust(left=0.07, right=0.83, top=0.90, bottom=0.14)
        ax = fig.add_subplot(111)
        _style_ax(ax, f"Series Historicas ({it.group}) — {metric}")

        unit_hint = ""
        for idx, p in enumerate(peers):
            color = SERIES_COLORS[idx % len(SERIES_COLORS)]
            lw = 2.8 if p.ticker == it.ticker else 1.5
            alpha = 1.0 if p.ticker == it.ticker else 0.72
            xs, ys = [], []
            if is_account:
                vals = p.data.get(metric, [])
                for per_i, per in enumerate(p.periods):
                    if per_i < len(vals) and isinstance(vals[per_i], (int, float)):
                        xs.append(per.replace("R_", ""))
                        v = float(vals[per_i])
                        if abs(v) > 1e7:
                            ys.append(v / 1e9)
                            unit_hint = "($ Miles de Millones)"
                        else:
                            ys.append(v)
            else:
                for per_i, per in enumerate(p.periods):
                    r_list = ratio_definitions(p.data, per_i)
                    match = next((r for r in r_list if r[0] == metric), None)
                    if match and match[1] is not None:
                        xs.append(per.replace("R_", ""))
                        if match[2] == "%":
                            ys.append(match[1] * 100.0)
                            unit_hint = "(%)"
                        elif match[2] == "$":
                            ys.append(match[1] / 1e9)
                            unit_hint = "($ B)"
                        else:
                            ys.append(match[1])
                            unit_hint = "(x)"
            if xs:
                ax.plot(xs, ys, marker="o", markersize=4, lw=lw, alpha=alpha, color=color, label=p.ticker)

        ax.set_ylabel(unit_hint, color=MUTED, fontsize=8.5)
        ax.legend(bbox_to_anchor=(1.01, 1.0), loc="upper left", facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=8)
        canvas = FigureCanvasTkAgg(fig, master=self.series_chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    # ------------------------------------------------------------------ Render 5Y Prices
    def _render_prices(self) -> None:
        for w in self.px_chart_frame.winfo_children():
            w.destroy()
        for w in self.px_table_frame.winfo_children():
            w.destroy()

        it = self.current_item
        if not it:
            return
        entry = self.repo.prices_map().get(it.ticker)
        if not entry or not entry.get("rows"):
            self.px_kpi_var.set(f"Sin precios semanales en cache para {it.ticker}")
            return

        rows = entry["rows"]
        valid = [r for r in rows if isinstance(r.get("close"), (int, float))]
        if not valid:
            return

        first_c, last_c = valid[0]["close"], valid[-1]["close"]
        ret_5y = (last_c / first_c - 1.0) if first_c else 0.0
        min_5y = min(r["close"] for r in valid)
        max_5y = max(r["close"] for r in valid)
        self.px_kpi_var.set(
            f"{entry.get('description', it.ticker)} ({entry.get('exchange', '')}:{it.ticker})  ·  "
            f"Cierre: $ {last_c:,.2f}  ·  Retorno 5A: {ret_5y*100:+.2f}%  ·  "
            f"Rango 5A: $ {min_5y:,.2f} - $ {max_5y:,.2f}  ·  {len(rows)} semanas (Act. {entry.get('updated_at', '')})"
        )

        fig = Figure(figsize=(11.0, 3.6), dpi=96, facecolor=BG)
        fig.subplots_adjust(left=0.06, right=0.97, top=0.88, bottom=0.14)
        ax = fig.add_subplot(111)
        _style_ax(ax, f"{it.ticker} — Precio Semanal 5 Anos (Investing.com)")
        dates = [datetime.strptime(r["date"], "%Y-%m-%d").date() for r in valid]
        closes = [r["close"] for r in valid]
        ax.plot(dates, closes, color=CYAN, lw=1.8, label="Cierre Semanal")
        ax.fill_between(dates, closes, min_5y * 0.96, color=CYAN, alpha=0.10)

        def _sma(vals: list[float], win: int) -> list[float | None]:
            return [sum(vals[i + 1 - win : i + 1]) / win if i + 1 >= win else None for i in range(len(vals))]

        if len(closes) >= 20:
            ax.plot(dates, _sma(closes, 20), color=WARN, lw=1.2, ls="--", label="SMA 20w")
        if len(closes) >= 50:
            ax.plot(dates, _sma(closes, 50), color=OK, lw=1.2, ls="-.", label="SMA 50w")
        ax.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=8, loc="upper left")

        canvas = FigureCanvasTkAgg(fig, master=self.px_chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

        cols = ["Fecha", "Cierre", "Apertura", "Maximo", "Minimo", "Volumen", "Var %"]
        tree = ttk.Treeview(self.px_table_frame, columns=cols, show="headings", height=6)
        vsb = ttk.Scrollbar(self.px_table_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        for i_c, c in enumerate(cols):
            tree.heading(c, text=c, anchor="w" if i_c == 0 else "e")
            tree.column(c, width=120, anchor="w" if i_c == 0 else "e")
        for r in reversed(rows[-100:]):
            chg = r.get("change_pct")
            vol = r.get("volume")
            tree.insert("", "end", values=[
                r.get("date", ""),
                _fmt(r.get("close"), money_small=True),
                _fmt(r.get("open"), money_small=True),
                _fmt(r.get("high"), money_small=True),
                _fmt(r.get("low"), money_small=True),
                f"{vol:,.0f}" if isinstance(vol, (int, float)) else "N/D",
                f"{chg:+.2f}%" if isinstance(chg, (int, float)) else "N/D",
            ])

    # ------------------------------------------------------------------ Render EDA & Beta
    def _render_eda(self) -> None:
        for w in self.eda_cards_frame.winfo_children():
            w.destroy()
        for w in self.eda_chart_frame.winfo_children():
            w.destroy()
        for w in self.eda_table_frame.winfo_children():
            w.destroy()

        it = self.current_item
        if not it:
            return

        prices_map = self.repo.prices_map()
        bench_code = self._bench_code()
        bench_ret_map, bench_label = build_benchmark_returns(prices_map, bench_code)
        rf_ann, rm_ann = self._damo_params()

        entry = prices_map.get(it.ticker, {})
        rows = entry.get("rows", [])
        annual_list = compute_company_annual_eda(rows, bench_ret_map=bench_ret_map, rf_annual=rf_ann, rm_annual=rm_ann)

        lang = self.get_lang()
        full_lbl = tr(lang, "lib_full")
        yr_opts = [full_lbl] + [lbl for lbl, _ in annual_list if not lbl.startswith("COMPLETO")]
        self.cb_eda_per["values"] = yr_opts
        if self.var_eda_period.get() not in yr_opts:
            self.var_eda_period.set(full_lbl)

        yr_sel = self.var_eda_period.get()
        yr_filter = None if (self.cb_eda_per.current() <= 0 or yr_sel == full_lbl) else yr_sel
        st = compute_period_stats(rows, bench_ret_map=bench_ret_map, year_filter=yr_filter, rf_annual=rf_ann, rm_annual=rm_ann)

        # Group records for comparison charts & table
        peers = self.repo.items_for_group(it.group)
        records = []
        for p in peers:
            p_rows = prices_map.get(p.ticker, {}).get("rows", [])
            pst = compute_period_stats(p_rows, bench_ret_map=bench_ret_map, year_filter=yr_filter, rf_annual=rf_ann, rm_annual=rm_ann)
            if pst:
                pst["ticker"] = p.ticker
                pst["empresa"] = p.company_name
                pst["sector"] = p.group
                records.append(pst)

        # 5 KPI Cards
        for i in range(5):
            self.eda_cards_frame.columnconfigure(i, weight=1, uniform="edakpi")
        if st:
            eda_cards = [
                ("BETA (β)", f"{st['beta']:.2f}x" if st.get("beta") is not None else "N/D", f"R2: {st['r2']:.2f}" if st.get("r2") is not None else "N/D", CYAN),
                ("CAPM (Ke Damodaran)", _fmt(st.get("capm_ke"), pct=True), f"Alpha Jensen: {_fmt(st.get('alpha_jensen'), pct=True, signed=True)}", WARN),
                ("RETORNO ACUM. / CAGR", _fmt(st.get("cum_return"), pct=True, signed=True), f"CAGR: {_fmt(st.get('cagr'), pct=True, signed=True)}", OK if st["cum_return"] >= 0 else ERR),
                ("VOLATILIDAD ANUAL", _fmt(st.get("vol_annual"), pct=True), f"VaR 95% sem: {_fmt(st.get('var_95'), pct=True, signed=True)}", ACCENT),
                ("SHARPE / MAX DD", f"{st['sharpe']:.2f}" if st.get("sharpe") is not None else "N/D", f"Max DD: {_fmt(st.get('max_drawdown'), pct=True)}", ERR),
            ]
            for idx, (lbl, val, sub, col) in enumerate(eda_cards):
                c = tk.Frame(self.eda_cards_frame, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
                c.grid(row=0, column=idx, sticky="nsew", padx=3, pady=2)
                tk.Frame(c, bg=col, height=3).pack(fill="x")
                b = tk.Frame(c, bg=CARD, padx=8, pady=5)
                b.pack(fill="both", expand=True)
                tk.Label(b, text=lbl, bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
                tk.Label(b, text=val, bg=CARD, fg=TEXT, font=("Segoe UI", 12, "bold"), anchor="w").pack(fill="x")
                tk.Label(b, text=sub, bg=CARD, fg=col, font=("Segoe UI", 8), anchor="w").pack(fill="x")

        # Charts
        fig = Figure(figsize=(11.4, 4.3), dpi=96, facecolor=BG)
        fig.subplots_adjust(hspace=0.42, wspace=0.26, left=0.06, right=0.96, top=0.90, bottom=0.14)
        ev_idx = self.cb_eda_view.current()

        if ev_idx <= 0:
            self._draw_eda_resumen(fig, it.ticker, yr_sel, st, annual_list, bench_label)
        elif ev_idx == 1:
            self._draw_eda_beta(fig, yr_sel, it.group, records, bench_label, it.ticker)
        elif ev_idx == 2:
            self._draw_eda_sml(fig, yr_sel, it.group, records, it.ticker, rf_ann, rm_ann)
        elif ev_idx == 3:
            self._draw_eda_boxplot(fig, it.ticker, annual_list, records, yr_sel)
        else:
            self._draw_eda_corr(fig, prices_map, records, yr_filter, bench_code, yr_sel)

        canvas = FigureCanvasTkAgg(fig, master=self.eda_chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

        # Ranking table below
        cols = ["Ticker", "Empresa", "Ret. Acum.", "CAGR", "Vol. Anual", "Sharpe", "Max DD", "Beta", "CAPM Ke", "Alpha Jensen", "R2"]
        tree = ttk.Treeview(self.eda_table_frame, columns=cols, show="headings", height=5)
        vsb = ttk.Scrollbar(self.eda_table_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        for i_c, c in enumerate(cols):
            tree.heading(c, text=c, anchor="w" if i_c < 2 else "e")
            tree.column(c, width=105 if i_c >= 2 else 115, anchor="w" if i_c < 2 else "e")
        for r in sorted(records, key=lambda x: x.get("beta") or 0.0, reverse=True):
            tree.insert("", "end", values=[
                r["ticker"],
                r["empresa"],
                _fmt(r["cum_return"], pct=True, signed=True),
                _fmt(r.get("cagr"), pct=True, signed=True),
                _fmt(r["vol_annual"], pct=True),
                f"{r['sharpe']:.2f}" if r.get("sharpe") is not None else "N/D",
                _fmt(r["max_drawdown"], pct=True),
                f"{r['beta']:.2f}" if r.get("beta") is not None else "N/D",
                _fmt(r.get("capm_ke"), pct=True),
                _fmt(r.get("alpha_jensen"), pct=True, signed=True),
                f"{r['r2']:.2f}" if r.get("r2") is not None else "N/D",
            ])
        tree.bind("<Double-1>", lambda _e: self._on_eda_dbl_click(tree))

    def _on_eda_dbl_click(self, tree: ttk.Treeview) -> None:
        sel = tree.selection()
        if not sel:
            return
        vals = tree.item(sel[0], "values")
        if vals:
            self.select_ticker(str(vals[0]))

    def _draw_eda_resumen(self, fig: Figure, sym: str, yr_sel: str, st: dict[str, Any] | None, annual_list: list, bench_label: str) -> None:
        ax1, ax2, ax3, ax4 = fig.add_subplot(221), fig.add_subplot(222), fig.add_subplot(223), fig.add_subplot(224)
        if not st:
            _style_ax(ax1, f"Sin precios para {sym}")
            return

        _style_ax(ax1, f"{sym} ({yr_sel}) · Retornos Sem. (Skew {st['skew']:+.2f}, Kurt {st['kurtosis']:+.2f})")
        rets_pct = [r * 100.0 for r in st["returns"]]
        mu_p, sd_p, var_p = st["mean_weekly"] * 100.0, st["std_weekly"] * 100.0, st["var_95"] * 100.0
        bins = min(28, max(10, int(math.sqrt(len(rets_pct)) * 1.4)))
        ax1.hist(rets_pct, bins=bins, density=True, color=CYAN, alpha=0.65, edgecolor=BG)
        if sd_p > 1e-6:
            xs = np.linspace(min(rets_pct), max(rets_pct), 120)
            pdf = (1.0 / (sd_p * math.sqrt(2.0 * math.pi))) * np.exp(-0.5 * ((xs - mu_p) / sd_p) ** 2)
            ax1.plot(xs, pdf, color=WARN, lw=1.5, label="Normal")
        ax1.axvline(mu_p, color=OK, lw=1.3, label=f"Media {mu_p:+.2f}%")
        ax1.axvline(var_p, color=ERR, ls="--", lw=1.3, label=f"VaR95 {var_p:+.2f}%")
        ax1.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7)

        _style_ax(ax2, f"Regresion de Mercado ({bench_label})")
        xm = [v * 100.0 for v in st["aligned_m"]]
        ya = [v * 100.0 for v in st["aligned_a"]]
        if xm and st["beta"] is not None:
            ax2.scatter(xm, ya, color=CYAN, alpha=0.55, s=16)
            x0, x1 = min(xm), max(xm)
            aw = (st["alpha_annual"] / 52.0) * 100.0
            ax2.plot([x0, x1], [aw + st["beta"] * x0, aw + st["beta"] * x1], color=WARN, lw=2, label=f"β={st['beta']:.2f} | R2={st['r2']:.2f}")
            ax2.axhline(0, color=BORDER, lw=0.8)
            ax2.axvline(0, color=BORDER, lw=0.8)
            ax2.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7.5)

        _style_ax(ax3, f"{sym} · Crecimiento Acumulado vs Drawdown")
        dates = [datetime.strptime(d, "%Y-%m-%d").date() for d in st["dates"]]
        ax3.plot(dates, [c * 100.0 for c in st["cum_curve"]], color=OK, lw=1.6, label=f"Acum. ({st['cum_return']*100:+.1f}%)")
        ax3.fill_between(dates, [dd * 100.0 for dd in st["dd_curve"]], 0, color=ERR, alpha=0.28, label=f"DD ({st['max_drawdown']*100:.1f}%)")
        ax3.axhline(0, color=BORDER, lw=0.8)
        ax3.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7)

        _style_ax(ax4, f"{sym} · Retorno y Volatilidad por Ano")
        yr_rows = [(lbl, s) for lbl, s in annual_list if not lbl.startswith("COMPLETO")]
        if yr_rows:
            yrs = [lbl for lbl, _ in yr_rows]
            rets_yr = [s["cum_return"] * 100.0 for _, s in yr_rows]
            vols_yr = [s["vol_annual"] * 100.0 for _, s in yr_rows]
            x = np.arange(len(yrs))
            w = 0.36
            ax4.bar(x - w / 2, rets_yr, width=w, color=[OK if v >= 0 else ERR for v in rets_yr], label="Ret %")
            ax4.bar(x + w / 2, vols_yr, width=w, color=WARN, alpha=0.85, label="Vol %")
            ax4.set_xticks(x)
            ax4.set_xticklabels(yrs, fontsize=7.5)
            ax4.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7)

    def _draw_eda_beta(self, fig: Figure, yr_sel: str, grp: str, records: list[dict], bench_label: str, sym_act: str) -> None:
        ax1, ax2 = fig.add_subplot(121), fig.add_subplot(122)
        _style_ax(ax1, f"Ranking Beta (β) vs {bench_label} · {grp} ({yr_sel})")
        _style_ax(ax2, f"Mapa Riesgo vs Retorno · {grp} ({yr_sel})")
        con_b = sorted([r for r in records if r.get("beta") is not None], key=lambda x: x["beta"])
        if not con_b:
            return
        syms = [r["ticker"] for r in con_b]
        betas = [r["beta"] for r in con_b]
        cols = ["#FFFFFF" if s == sym_act else (ERR if b > 1.2 else (WARN if b >= 0.8 else OK)) for s, b in zip(syms, betas)]
        bars = ax1.barh(syms, betas, color=cols, height=0.65)
        ax1.axvline(1.0, color=CYAN, ls="--", lw=1.3)
        for bar, b in zip(bars, betas):
            ax1.text(b + 0.02, bar.get_y() + bar.get_height() / 2, f"{b:.2f}", va="center", color=TEXT, fontsize=7)

        xs = [r["vol_annual"] * 100.0 for r in con_b]
        ys = [r["ret_ann_ref"] * 100.0 for r in con_b]
        sc = ax2.scatter(xs, ys, c=betas, cmap="coolwarm", s=65, edgecolors="#FFFFFF", lw=0.6)
        for r, x, y in zip(con_b, xs, ys):
            ax2.annotate(r["ticker"], (x, y), xytext=(4, 3), textcoords="offset points", color="#FFFFFF" if r["ticker"] == sym_act else TEXT, fontsize=7.5)
        fig.colorbar(sc, ax=ax2, pad=0.02).ax.tick_params(colors=TEXT, labelsize=7)
        ax2.set_xlabel("Volatilidad Anual (%)", color=MUTED, fontsize=8)
        ax2.set_ylabel("CAGR (%)", color=MUTED, fontsize=8)

    def _draw_eda_sml(self, fig: Figure, yr_sel: str, grp: str, records: list[dict], sym_act: str, rf: float, rm: float) -> None:
        ax1, ax2 = fig.add_subplot(121), fig.add_subplot(122)
        _style_ax(ax1, f"Security Market Line (SML) · {grp} ({yr_sel})")
        _style_ax(ax2, f"Alpha de Jensen (CAGR - CAPM Ke) · {yr_sel}")
        con_c = [r for r in records if r.get("beta") is not None and r.get("capm_ke") is not None]
        if not con_c:
            return
        betas = [r["beta"] for r in con_c]
        rets = [r["ret_ann_ref"] * 100.0 for r in con_c]
        alphas = [(r["alpha_jensen"] or 0.0) * 100.0 for r in con_c]
        ax1.scatter(betas, rets, c=[OK if a >= 0 else ERR for a in alphas], s=65, edgecolors="#FFFFFF", lw=0.7)
        b_min, b_max = min(0.0, min(betas) - 0.15), max(1.2, max(betas) + 0.25)
        erp = rm - rf
        ax1.plot([b_min, b_max], [(rf + b_min * erp) * 100.0, (rf + b_max * erp) * 100.0], color=WARN, lw=2, label=f"SML Rf={rf*100:.2f}% Rm={rm*100:.2f}%")
        for r, b, y in zip(con_c, betas, rets):
            ax1.annotate(r["ticker"], (b, y), xytext=(4, 3), textcoords="offset points", color="#FFFFFF" if r["ticker"] == sym_act else TEXT, fontsize=7.5)
        ax1.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7.5)
        ax1.set_xlabel("Beta (β)", color=MUTED, fontsize=8)
        ax1.set_ylabel("CAGR (%)", color=MUTED, fontsize=8)

        ord_a = sorted(con_c, key=lambda x: x["alpha_jensen"])
        syms_a = [r["ticker"] for r in ord_a]
        vals_a = [r["alpha_jensen"] * 100.0 for r in ord_a]
        ax2.barh(syms_a, vals_a, color=["#FFFFFF" if s == sym_act else (OK if v >= 0 else ERR) for s, v in zip(syms_a, vals_a)], height=0.65)
        ax2.axvline(0.0, color=CYAN, ls="--", lw=1.2)

    def _draw_eda_boxplot(self, fig: Figure, sym_act: str, annual_list: list, records: list[dict], yr_sel: str) -> None:
        ax1, ax2 = fig.add_subplot(121), fig.add_subplot(122)
        _style_ax(ax1, f"{sym_act} · Distribucion Semanal por Ano")
        _style_ax(ax2, f"Top 12 Sharpe · Dispersion Semanal ({yr_sel})")
        yr_rows = [(lbl, s) for lbl, s in annual_list if not lbl.startswith("COMPLETO") and s.get("returns")]
        if yr_rows:
            bp = ax1.boxplot([[r * 100.0 for r in s["returns"]] for _, s in yr_rows], tick_labels=[l for l, _ in yr_rows], patch_artist=True, medianprops={"color": "#FFFFFF", "lw": 1.6})
            for p in bp["boxes"]:
                p.set_facecolor(ACCENT)
                p.set_alpha(0.65)
            ax1.axhline(0, color=BORDER, lw=0.9)
        top_r = sorted(records, key=lambda r: r.get("sharpe") if r.get("sharpe") is not None else -999.0, reverse=True)[:12]
        if top_r:
            bp2 = ax2.boxplot([[v * 100.0 for v in r["returns"]] for r in top_r], tick_labels=[r["ticker"] for r in top_r], patch_artist=True, medianprops={"color": "#FFFFFF", "lw": 1.5})
            for p, r in zip(bp2["boxes"], top_r):
                p.set_facecolor(OK if r["ticker"] == sym_act else "#0891B2")
                p.set_alpha(0.65)
            ax2.tick_params(axis="x", rotation=30, labelsize=7)

    def _draw_eda_corr(self, fig: Figure, prices_map: dict, records: list[dict], yr_filter: str | None, bench_code: str, yr_sel: str) -> None:
        ax = fig.add_subplot(111)
        _style_ax(ax, f"Matriz de Correlacion de Retornos Semanales ({yr_sel})")
        tickers = [r["ticker"] for r in records][:16]
        labels, mat = compute_correlation_matrix(prices_map, tickers, year_filter=yr_filter, bench_code=bench_code if bench_code != "PORTFOLIO" else None)
        n = len(labels)
        if n < 2:
            return
        grid = [[mat[i][j] if mat[i][j] is not None else 0.0 for j in range(n)] for i in range(n)]
        cmap = LinearSegmentedColormap.from_list("exec_corr", ["#6B3440", "#35384B", "#1E293B", "#1E4D7A", "#0F766E"])
        im = ax.imshow(grid, cmap=cmap, vmin=-1.0, vmax=1.0, aspect="auto")
        ax.set_xticks(range(n))
        ax.set_yticks(range(n))
        ax.set_xticklabels(labels, color=TEXT, fontsize=7.5, rotation=30, ha="right")
        ax.set_yticklabels(labels, color=TEXT, fontsize=7.5)
        for i in range(n):
            for j in range(n):
                v = mat[i][j]
                ax.text(j, i, f"{v:.2f}" if v is not None else "-", ha="center", va="center", color="#F8FAFC", fontsize=7, fontweight="bold")
        fig.colorbar(im, ax=ax, pad=0.02).ax.tick_params(colors=TEXT, labelsize=7)
