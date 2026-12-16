# -*- coding: utf-8 -*-
"""
Sub-modulo BI Gerencial para los 51 KPIs de Salida (Tkinter + Matplotlib).

Provee filtros dinamicos por Empresa y Escenario, 4 vistas ejecutivas
especializadas (Valoracion/Multiplos, Rentabilidad/Unit Economics,
Crecimientos/Flujos/Capital y Explorador Libre de los 51 KPIs),
importacion de CSV/Excel y sincronizacion en vivo con el modelo activo.
"""

from __future__ import annotations

import json
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable

from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import numpy as np
import pandas as pd

from engine.i18n import tr
from engine.kpi_analytics import (
    KPI_51_NAMES,
    KPI_CAT_MAP,
    KPI_TYPE_MAP,
    NUMERIC_KPI_NAMES,
    format_kpi_value,
    get_seed_51_kpis_path,
    import_51_kpis_from_file,
    kpis_records_to_dataframe,
    load_51_kpis_dataset,
    normalize_kpi_record,
)

BG = "#0F172A"
PANEL = "#111827"
CARD = "#1F2937"
TEXT = "#E5E7EB"
MUTED = "#9CA3AF"
ACCENT = "#2563EB"
CYAN = "#38BDF8"
OK = "#10B981"
WARN = "#F59E0B"
ERR = "#EF4444"
PURPLE = "#A855F7"
BORDER = "#334155"


def _style_ax(ax: Any, title: str) -> None:
    ax.set_facecolor(CARD)
    ax.tick_params(colors=MUTED, labelsize=7.5)
    for spine in ax.spines.values():
        spine.set_color(BORDER)
    ax.grid(color=BORDER, linestyle="--", linewidth=0.5, alpha=0.5)
    ax.set_title(title, color=TEXT, fontsize=9.2, fontweight="bold", pad=8)


def _short_labels(df: pd.DataFrame) -> list[str]:
    counts: dict[str, int] = {}
    out: list[str] = []
    for _, r in df.iterrows():
        base = f"{str(r.get('Empresa', '')).strip()}\n{str(r.get('ESCENARIO', '')).strip()[:4]}"
        counts[base] = counts.get(base, 0) + 1
        if counts[base] > 1:
            out.append(f"{base} #{counts[base]}")
        else:
            out.append(base)
    return out


class Kpi51BiTab(ttk.Frame):
    """Dynamic 51-KPI Executive BI Dashboard frame."""

    def __init__(
        self,
        parent: tk.Widget,
        base_dir: Path,
        history_file: Path,
        get_current_kpis: Callable[[], dict[str, Any]],
        on_status: Callable[[str], None],
        get_lang: Callable[[], str] = lambda: "es",
    ) -> None:
        super().__init__(parent)
        self.base_dir = base_dir
        self.history_file = history_file
        self.get_current_kpis = get_current_kpis
        self.on_status = on_status
        self.get_lang = get_lang

        self.records: list[dict[str, Any]] = load_51_kpis_dataset(base_dir, history_file)
        if not self.records:
            self.records = [normalize_kpi_record(self.get_current_kpis())]

        self.var_empresa = tk.StringVar(value="Todas")
        self.var_escenario = tk.StringVar(value="Todos")
        self.var_vista = tk.StringVar(value=tr(self.get_lang(), "bi_vistas")[0])

        # Explorer variables
        self.var_exp_y1 = tk.StringVar(value="Precio teorico")
        self.var_exp_y2 = tk.StringVar(value="Precio accion")
        self.var_exp_x = tk.StringVar(value="WACC")
        self.var_exp_chart = tk.StringVar(value=tr(self.get_lang(), "bi_charts")[0])

        self._build_ui()
        self.refresh()

    # ------------------------------------------------------------------ UI
    def _build_ui(self) -> None:
        lang = self.get_lang()
        # 1. Filter & Action Bar
        bar = ttk.Frame(self, style="Panel.TFrame", padding=(10, 8))
        bar.pack(fill="x", padx=4, pady=(4, 2))

        self.lbl_emp = ttk.Label(bar, text=tr(lang, "bi_emp"), style="PanelText.TLabel")
        self.lbl_emp.pack(side="left", padx=(0, 4))
        self.cb_emp = ttk.Combobox(bar, textvariable=self.var_empresa, state="readonly", width=11)
        self.cb_emp.pack(side="left", padx=(0, 10))
        self.cb_emp.bind("<<ComboboxSelected>>", lambda _e: self._render_view())

        self.lbl_esc = ttk.Label(bar, text=tr(lang, "bi_esc"), style="PanelText.TLabel")
        self.lbl_esc.pack(side="left", padx=(0, 4))
        self.cb_esc = ttk.Combobox(bar, textvariable=self.var_escenario, state="readonly", width=14)
        self.cb_esc.pack(side="left", padx=(0, 10))
        self.cb_esc.bind("<<ComboboxSelected>>", lambda _e: self._render_view())

        self.lbl_dash = ttk.Label(bar, text=tr(lang, "bi_dash"), style="PanelText.TLabel")
        self.lbl_dash.pack(side="left", padx=(0, 4))
        self.cb_vista = ttk.Combobox(
            bar,
            textvariable=self.var_vista,
            values=tr(lang, "bi_vistas"),
            state="readonly",
            width=34,
        )
        self.cb_vista.pack(side="left", padx=(0, 10))
        self.cb_vista.bind("<<ComboboxSelected>>", lambda _e: self._render_view())

        self.btn_add = ttk.Button(
            bar,
            text=tr(lang, "bi_add"),
            style="Accent.TButton",
            command=self.add_current_model_row,
        )
        self.btn_add.pack(side="right", padx=2)
        self.btn_imp = ttk.Button(
            bar,
            text=tr(lang, "bi_imp"),
            style="Ghost.TButton",
            command=self._import_external_kpis,
        )
        self.btn_imp.pack(side="right", padx=2)
        self.btn_rest = ttk.Button(
            bar,
            text=tr(lang, "bi_rest"),
            style="Ghost.TButton",
            command=self._restore_seed,
        )
        self.btn_rest.pack(side="right", padx=2)

        # 2. Explorer Bar (visible only in Vista 4)
        self.exp_bar = ttk.Frame(self, style="Card.TFrame", padding=(10, 6))

        self.lbl_y1 = ttk.Label(self.exp_bar, text=tr(lang, "bi_y1"), style="FieldLabel.TLabel")
        self.lbl_y1.pack(side="left", padx=(0, 4))
        cb_y1 = ttk.Combobox(
            self.exp_bar, textvariable=self.var_exp_y1, values=NUMERIC_KPI_NAMES, state="readonly", width=25
        )
        cb_y1.pack(side="left", padx=(0, 10))
        cb_y1.bind("<<ComboboxSelected>>", lambda _e: self._render_view())

        self.lbl_y2 = ttk.Label(self.exp_bar, text=tr(lang, "bi_y2"), style="FieldLabel.TLabel")
        self.lbl_y2.pack(side="left", padx=(0, 4))
        self.cb_y2 = ttk.Combobox(
            self.exp_bar,
            textvariable=self.var_exp_y2,
            values=[tr(lang, "bi_none")] + NUMERIC_KPI_NAMES,
            state="readonly",
            width=22,
        )
        self.cb_y2.pack(side="left", padx=(0, 10))
        self.cb_y2.bind("<<ComboboxSelected>>", lambda _e: self._render_view())

        self.lbl_x = ttk.Label(self.exp_bar, text=tr(lang, "bi_x"), style="FieldLabel.TLabel")
        self.lbl_x.pack(side="left", padx=(0, 4))
        cb_x = ttk.Combobox(
            self.exp_bar, textvariable=self.var_exp_x, values=NUMERIC_KPI_NAMES, state="readonly", width=20
        )
        cb_x.pack(side="left", padx=(0, 10))
        cb_x.bind("<<ComboboxSelected>>", lambda _e: self._render_view())

        self.lbl_ch = ttk.Label(self.exp_bar, text=tr(lang, "bi_chart"), style="FieldLabel.TLabel")
        self.lbl_ch.pack(side="left", padx=(0, 4))
        self.cb_t = ttk.Combobox(
            self.exp_bar,
            textvariable=self.var_exp_chart,
            values=tr(lang, "bi_charts"),
            state="readonly",
            width=20,
        )
        self.cb_t.pack(side="left")
        self.cb_t.bind("<<ComboboxSelected>>", lambda _e: self._render_view())

        # 3. KPI Strip
        self.cards_frame = ttk.Frame(self)
        self.cards_frame.pack(fill="x", padx=6, pady=4)

        # 4. Charts Body
        self.body_frame = ttk.Frame(self)
        self.body_frame.pack(fill="both", expand=True, padx=6, pady=(2, 6))

    def apply_language(self, lang_code: str) -> None:
        v_idx = max(0, self.cb_vista.current())
        vistas = tr(lang_code, "bi_vistas")
        self.cb_vista["values"] = vistas
        self.var_vista.set(vistas[min(v_idx, len(vistas) - 1)])

        c_idx = max(0, self.cb_t.current())
        charts = tr(lang_code, "bi_charts")
        self.cb_t["values"] = charts
        self.var_exp_chart.set(charts[min(c_idx, len(charts) - 1)])

        y2_idx = self.cb_y2.current()
        self.cb_y2["values"] = [tr(lang_code, "bi_none")] + NUMERIC_KPI_NAMES
        if y2_idx == 0:
            self.var_exp_y2.set(tr(lang_code, "bi_none"))

        self.lbl_emp.configure(text=tr(lang_code, "bi_emp"))
        self.lbl_esc.configure(text=tr(lang_code, "bi_esc"))
        self.lbl_dash.configure(text=tr(lang_code, "bi_dash"))
        self.btn_add.configure(text=tr(lang_code, "bi_add"))
        self.btn_imp.configure(text=tr(lang_code, "bi_imp"))
        self.btn_rest.configure(text=tr(lang_code, "bi_rest"))
        self.lbl_y1.configure(text=tr(lang_code, "bi_y1"))
        self.lbl_y2.configure(text=tr(lang_code, "bi_y2"))
        self.lbl_x.configure(text=tr(lang_code, "bi_x"))
        self.lbl_ch.configure(text=tr(lang_code, "bi_chart"))
        self._render_view()

    # ------------------------------------------------------------------ Data Actions
    def reload_from_disk(self) -> None:
        self.records = load_51_kpis_dataset(self.base_dir, self.history_file)
        if not self.records:
            self.records = [normalize_kpi_record(self.get_current_kpis())]
        self.refresh()

    def add_current_model_row(self) -> None:
        rec = normalize_kpi_record(self.get_current_kpis())
        self.records.insert(0, rec)
        self._persist_records()
        self.refresh()
        self.on_status(f"Escenario {rec.get('Empresa')} {rec.get('ESCENARIO')} agregado al Dashboard 51 KPIs.")

    def _persist_records(self) -> None:
        self.history_file.write_text(
            json.dumps(self.records, indent=2, ensure_ascii=False, default=str),
            encoding="utf-8",
        )

    def _import_external_kpis(self) -> None:
        path = filedialog.askopenfilename(
            title="Importar Datos de Salida (51 KPIs)",
            filetypes=[("Excel / CSV / JSON", "*.xlsx *.xls *.csv *.json"), ("Todos", "*.*")],
        )
        if not path:
            return
        try:
            imported = import_51_kpis_from_file(Path(path))
            if not imported:
                raise ValueError("El archivo no contiene filas validas.")
            self.records = imported + self.records
            self._persist_records()
            self.refresh()
            self.on_status(f"Importadas {len(imported)} filas al Dashboard 51 KPIs.")
        except Exception as exc:
            messagebox.showerror("Error al importar 51 KPIs", str(exc), parent=self)

    def _restore_seed(self) -> None:
        seed_path = get_seed_51_kpis_path(self.base_dir)
        if not seed_path.exists():
            messagebox.showwarning("Sin base inicial", "No se encontro data/datos_salida_51kpis.json.", parent=self)
            return
        self.records = json.loads(seed_path.read_text(encoding="utf-8"))
        self._persist_records()
        self.var_empresa.set("Todas")
        self.var_escenario.set("Todos")
        self.refresh()
        self.on_status("Base restaurada: 9 registros reales de 7 Magnificas (51 KPIs).")

    # ------------------------------------------------------------------ Filtering & Rendering
    def refresh(self) -> None:
        df_all = kpis_records_to_dataframe(self.records)
        if not df_all.empty:
            emps = ["Todas"] + sorted(df_all["Empresa"].dropna().astype(str).str.strip().unique().tolist())
            escs = ["Todos"] + sorted(df_all["ESCENARIO"].dropna().astype(str).str.strip().unique().tolist())
        else:
            emps, escs = ["Todas"], ["Todos"]

        self.cb_emp["values"] = emps
        self.cb_esc["values"] = escs
        if self.var_empresa.get() not in emps:
            self.var_empresa.set("Todas")
        if self.var_escenario.get() not in escs:
            self.var_escenario.set("Todos")

        self._render_view()

    def _filtered_df(self) -> pd.DataFrame:
        df = kpis_records_to_dataframe(self.records)
        if df.empty:
            return df
        emp = self.var_empresa.get()
        esc = self.var_escenario.get()
        if emp != "Todas":
            df = df[df["Empresa"].astype(str).str.strip() == emp]
        if esc != "Todos":
            df = df[df["ESCENARIO"].astype(str).str.strip() == esc]
        return df.reset_index(drop=True)

    def _render_cards(self, df: pd.DataFrame) -> None:
        for w in self.cards_frame.winfo_children():
            w.destroy()
        for i in range(6):
            self.cards_frame.columnconfigure(i, weight=1, uniform="kpi6")

        if df.empty:
            tk.Label(self.cards_frame, text="Sin registros para los filtros seleccionados.", bg=BG, fg=WARN).pack()
            return

        avg_pt = df["Precio teorico"].mean()
        avg_pa = df["Precio accion"].mean()
        avg_up = df["Upside %"].mean()
        avg_ing = df["Ingreso"].mean()
        avg_m_eb = df["Margen EBITDA"].mean()
        avg_wacc = df["WACC"].mean()
        avg_cok = df["COK"].mean()
        avg_tir = df["TIR"].mean()
        avg_pb = df["PayBack"].mean()
        avg_tcac = df["Ratio Ticket/CAC"].mean()
        avg_emp_m = df["Costo mensual x empleado"].mean()

        cards = [
            (
                "PORTAFOLIO FILTRADO",
                f"{len(df)} Corridas",
                f"{df['Empresa'].nunique()} emp. | {df['ESCENARIO'].nunique()} esc.",
                ACCENT,
            ),
            (
                "PRECIO TEORICO PROM.",
                f"$ {avg_pt:,.2f}" if pd.notna(avg_pt) else "N/A",
                f"Mercado: $ {avg_pa:,.2f} ({avg_up:+.1%})" if pd.notna(avg_up) else "N/A",
                OK if (pd.notna(avg_up) and avg_up >= 0) else ERR,
            ),
            (
                "INGRESO / MARGEN EBITDA",
                format_kpi_value("Ingreso", avg_ing),
                f"Margen EBITDA: {avg_m_eb*100:.1f}%" if pd.notna(avg_m_eb) else "N/A",
                CYAN,
            ),
            (
                "WACC vs COK PROM.",
                f"{avg_wacc*100:.2f}%" if pd.notna(avg_wacc) else "N/A",
                f"COK: {avg_cok*100:.2f}% | Spread: {(avg_cok-avg_wacc)*100:.1f}pp" if pd.notna(avg_cok) else "N/A",
                WARN,
            ),
            (
                "TIR & PAYBACK PROM.",
                f"{avg_tir*100:.2f}%" if pd.notna(avg_tir) else "N/A",
                f"PayBack: {avg_pb:.2f} anos" if pd.notna(avg_pb) else "Sin PayBack en fila(s)",
                OK if (pd.notna(avg_tir) and pd.notna(avg_wacc) and avg_tir > avg_wacc) else WARN,
            ),
            (
                "UNIT ECON. & TALENTO",
                f"{avg_tcac:,.1f}x Ticket/CAC" if pd.notna(avg_tcac) else "N/A",
                f"Costo/emp/mes: $ {avg_emp_m:,.0f}" if pd.notna(avg_emp_m) else "N/A",
                PURPLE,
            ),
        ]

        for idx, (lbl, val, sub, color) in enumerate(cards):
            c = tk.Frame(self.cards_frame, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
            c.grid(row=0, column=idx, sticky="nsew", padx=3, pady=2)
            tk.Frame(c, bg=color, height=3).pack(fill="x")
            b = tk.Frame(c, bg=CARD, padx=8, pady=6)
            b.pack(fill="both", expand=True)
            tk.Label(b, text=lbl, bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
            tk.Label(b, text=val, bg=CARD, fg=TEXT, font=("Segoe UI", 12, "bold"), anchor="w").pack(fill="x", pady=1)
            tk.Label(b, text=sub, bg=CARD, fg=color, font=("Segoe UI", 8), anchor="w").pack(fill="x")

    def _render_view(self) -> None:
        df = self._filtered_df()
        self._render_cards(df)

        vista = self.var_vista.get()
        if vista.startswith("4."):
            self.exp_bar.pack(fill="x", padx=6, pady=(2, 2), before=self.cards_frame)
        else:
            self.exp_bar.pack_forget()

        for w in self.body_frame.winfo_children():
            w.destroy()

        if df.empty:
            return

        if vista.startswith("1."):
            self._draw_vista_1(df)
        elif vista.startswith("2."):
            self._draw_vista_2(df)
        elif vista.startswith("3."):
            self._draw_vista_3(df)
        else:
            self._draw_vista_4_explorer(df)

    # ------------------------------------------------------------------ Vista 1
    def _draw_vista_1(self, df: pd.DataFrame) -> None:
        labels = _short_labels(df)
        x = np.arange(len(df))
        fig = Figure(figsize=(11.6, 5.4), dpi=96, facecolor=BG)
        fig.subplots_adjust(hspace=0.42, wspace=0.25, left=0.06, right=0.97, top=0.92, bottom=0.14)

        # 1. Precio Mercado vs Precio Teorico
        ax1 = fig.add_subplot(2, 2, 1)
        _style_ax(ax1, "Precio Mercado vs Precio Teorico ($ USD)")
        w = 0.36
        pa = df["Precio accion"].fillna(0).values
        pt = df["Precio teorico"].fillna(0).values
        ax1.bar(x - w / 2, pa, width=w, color=MUTED, label="Precio Mercado")
        ax1.bar(x + w / 2, pt, width=w, color=ACCENT, label="Precio Teorico")
        ax1.set_xticks(x)
        ax1.set_xticklabels(labels, fontsize=7)
        ax1.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7.5)

        # 2. Upside % Ranking Horizontal
        ax2 = fig.add_subplot(2, 2, 2)
        _style_ax(ax2, "Potencial de Valoracion (Upside / Downside %)")
        up_pct = (df["Upside %"].fillna(0) * 100).values
        order = np.argsort(up_pct)
        y_pos = np.arange(len(order))
        cols_u = [OK if up_pct[i] >= 0 else ERR for i in order]
        ax2.barh(y_pos, up_pct[order], color=cols_u, height=0.6)
        ax2.axvline(0, color=TEXT, linewidth=0.9)
        ax2.set_yticks(y_pos)
        ax2.set_yticklabels([labels[i].replace("\n", " ") for i in order], fontsize=7)
        for yi, idx_o in enumerate(order):
            val = up_pct[idx_o]
            ax2.text(
                val + (0.2 if val >= 0 else -0.2),
                yi,
                f"{val:+.1f}%",
                va="center",
                ha="left" if val >= 0 else "right",
                color=TEXT,
                fontsize=7,
            )

        # 3. Riesgo vs Retorno (COK vs TIR o WACC vs Inversion)
        ax3 = fig.add_subplot(2, 2, 3)
        sub_tir = df.dropna(subset=["TIR", "COK"])
        if not sub_tir.empty:
            _style_ax(ax3, "Matriz Retorno vs Costo de Capital (COK % vs TIR %)")
            inv_sizes = np.clip((sub_tir["Inversion"].fillna(4e10) / 1e9) * 4.5, 60, 450)
            ax3.scatter(
                sub_tir["COK"] * 100,
                sub_tir["TIR"] * 100,
                s=inv_sizes,
                c=CYAN,
                alpha=0.85,
                edgecolors=TEXT,
            )
            for _, row in sub_tir.iterrows():
                ax3.annotate(
                    f"{row['Empresa']} {str(row['ESCENARIO'])[:4]}",
                    (row["COK"] * 100, row["TIR"] * 100),
                    fontsize=7,
                    color=TEXT,
                    xytext=(4, 4),
                    textcoords="offset points",
                )
            ax3.set_xlabel("COK (%)", color=MUTED, fontsize=8)
            ax3.set_ylabel("TIR Financiera (%)", color=MUTED, fontsize=8)
        else:
            _style_ax(ax3, "Inversion Inicial vs Valoracion WACC (%)")
            ax3.bar(x, df["WACC"].fillna(0) * 100, color=WARN, width=0.5)
            ax3.set_xticks(x)
            ax3.set_xticklabels(labels, fontsize=7)
            ax3.set_ylabel("WACC (%)", color=MUTED, fontsize=8)

        # 4. Multiplos Bursatiles (PER, P/Ventas, P/FCO)
        ax4 = fig.add_subplot(2, 2, 4)
        _style_ax(ax4, "Multiplos Bursatiles (PER, P/Ventas, P/FCO)")
        w3 = 0.26
        ax4.bar(x - w3, df["P/VENTAS"].fillna(0), width=w3, color=CYAN, label="P/Ventas")
        ax4.bar(x, df["P/FCO"].fillna(0), width=w3, color=OK, label="P/FCO")
        ax4.bar(x + w3, df["PER"].fillna(0), width=w3, color=WARN, label="PER")
        ax4.set_xticks(x)
        ax4.set_xticklabels(labels, fontsize=7)
        ax4.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7.5)

        canvas = FigureCanvasTkAgg(fig, master=self.body_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    # ------------------------------------------------------------------ Vista 2
    def _draw_vista_2(self, df: pd.DataFrame) -> None:
        labels = _short_labels(df)
        x = np.arange(len(df))
        fig = Figure(figsize=(11.6, 5.4), dpi=96, facecolor=BG)
        fig.subplots_adjust(hspace=0.42, wspace=0.25, left=0.06, right=0.97, top=0.92, bottom=0.14)

        # 1. Descomposicion Ingreso Ano 1 ($ B)
        ax1 = fig.add_subplot(2, 2, 1)
        _style_ax(ax1, "Estructura de Ingreso y Costos Ano 1 ($ B)")
        cv = df["Costo variable"].fillna(0).values / 1e9
        nom = df["Nomina"].fillna(0).values / 1e9
        mkt = df["Marketing, I & D, otros."].fillna(0).values / 1e9
        tax = df["Impuestos"].fillna(0).values / 1e9
        udi = df["UDI"].fillna(0).values / 1e9
        ax1.bar(x, cv, color=ERR, label="Costo Variable")
        ax1.bar(x, nom, bottom=cv, color=WARN, label="Nomina")
        ax1.bar(x, mkt, bottom=cv + nom, color=PURPLE, label="Mkt / I&D")
        ax1.bar(x, tax, bottom=cv + nom + mkt, color=MUTED, label="Impuestos")
        ax1.bar(x, udi, bottom=cv + nom + mkt + tax, color=OK, label="UDI")
        ax1.set_xticks(x)
        ax1.set_xticklabels(labels, fontsize=7)
        ax1.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=6.8, ncol=2)

        # 2. Escalera de Margenes
        ax2 = fig.add_subplot(2, 2, 2)
        _style_ax(ax2, "Escalera de Margenes (%)")
        w = 0.26
        ax2.bar(x - w, df["Margen bruto"].fillna(0) * 100, width=w, color=ACCENT, label="Bruto %")
        ax2.bar(x, df["Margen EBITDA"].fillna(0) * 100, width=w, color=CYAN, label="EBITDA %")
        ax2.bar(x + w, df["Margen neto"].fillna(0) * 100, width=w, color=OK, label="Neto %")
        ax2.set_xticks(x)
        ax2.set_xticklabels(labels, fontsize=7)
        ax2.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7.5)

        # 3. Unit Economics: Ticket vs CAC
        ax3 = fig.add_subplot(2, 2, 3)
        _style_ax(ax3, "Unit Economics: Ticket x Cliente vs CAC ($)")
        w2 = 0.36
        ax3.bar(x - w2 / 2, df["Ticket x cliente"].fillna(0), width=w2, color=OK, label="Ticket ($)")
        ax3.bar(x + w2 / 2, df["CAC"].fillna(0), width=w2, color=ERR, label="CAC ($)")
        ax3.set_xticks(x)
        ax3.set_xticklabels(labels, fontsize=7)
        ax3.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7.5)

        # 4. Productividad Laboral & GAO
        ax4 = fig.add_subplot(2, 2, 4)
        _style_ax(ax4, "Costo Anual x Empleado ($ K) y GAO (x)")
        ax4.bar(x, df["Costo anual x empleado"].fillna(0) / 1e3, color=ACCENT, width=0.48, label="Costo/Emp ($K)")
        ax4.set_xticks(x)
        ax4.set_xticklabels(labels, fontsize=7)
        ax4.set_ylabel("Miles USD / Emp.", color=MUTED, fontsize=7.5)
        ax4_r = ax4.twinx()
        ax4_r.plot(x, df["GAO"].fillna(0), color=WARN, marker="o", lw=2, label="GAO (x)")
        ax4_r.tick_params(colors=WARN, labelsize=7.5)
        ax4_r.set_ylabel("GAO (x)", color=WARN, fontsize=7.5)

        canvas = FigureCanvasTkAgg(fig, master=self.body_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    # ------------------------------------------------------------------ Vista 3
    def _draw_vista_3(self, df: pd.DataFrame) -> None:
        labels = _short_labels(df)
        x = np.arange(len(df))
        fig = Figure(figsize=(11.6, 5.4), dpi=96, facecolor=BG)
        fig.subplots_adjust(hspace=0.42, wspace=0.25, left=0.06, right=0.97, top=0.92, bottom=0.14)

        # 1. Crecimiento Operativo vs Inflacion
        ax1 = fig.add_subplot(2, 2, 1)
        _style_ax(ax1, "Crecimiento Operativo vs Inflacion de Costos (%)")
        w = 0.2
        ax1.bar(x - 1.5 * w, df["Crecimiento ingreso"].fillna(0) * 100, width=w, color=CYAN, label="Ingreso")
        ax1.bar(x - 0.5 * w, df["Crecimiento utilidad neta"].fillna(0) * 100, width=w, color=OK, label="Util. Neta")
        ax1.bar(x + 0.5 * w, df["Inflacion costo variable"].fillna(0) * 100, width=w, color=WARN, label="Inf. CV")
        ax1.bar(x + 1.5 * w, df["Inflacion costo fijo"].fillna(0) * 100, width=w, color=ERR, label="Inf. CF")
        ax1.set_xticks(x)
        ax1.set_xticklabels(labels, fontsize=7)
        ax1.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7)

        # 2. Crecimiento de Flujos de Caja
        ax2 = fig.add_subplot(2, 2, 2)
        _style_ax(ax2, "Crecimiento Anual de Flujos de Caja y Accion (%)")
        ax2.plot(x, df["Crecimiento flujo de caja operativo"].fillna(0) * 100, marker="o", color=CYAN, lw=2, label="FCO")
        ax2.plot(x, df["Crecimiento flujo de caja Economico"].fillna(0) * 100, marker="s", color=ACCENT, lw=2, label="FCE")
        ax2.plot(x, df["Crecimiento flujo de caja financiero"].fillna(0) * 100, marker="^", color=OK, lw=2, label="FCF")
        ax2.plot(x, df["Crecimiento de la accion"].fillna(0) * 100, marker="d", color=WARN, lw=1.8, ls="--", label="Accion")
        ax2.set_xticks(x)
        ax2.set_xticklabels(labels, fontsize=7)
        ax2.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7)

        # 3. Costo y Estructura de Capital
        ax3 = fig.add_subplot(2, 2, 3)
        _style_ax(ax3, "Estructura y Costo de Capital (%)")
        w3 = 0.26
        ax3.bar(x - w3, df["Endeudamiento"].fillna(0) * 100, width=w3, color=PURPLE, label="Endeudamiento")
        ax3.bar(x, df["WACC"].fillna(0) * 100, width=w3, color=ACCENT, label="WACC")
        ax3.bar(x + w3, df["COK"].fillna(0) * 100, width=w3, color=WARN, label="COK")
        ax3.set_xticks(x)
        ax3.set_xticklabels(labels, fontsize=7)
        ax3.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7.5)

        # 4. VAN (USD) & Payback
        ax4 = fig.add_subplot(2, 2, 4)
        _style_ax(ax4, "VAN Financiero ($ M USD) y PayBack (anos)")
        van_m = df["VAN"].fillna(0) / 1e6
        cols_v = [OK if v >= 0 else ERR for v in van_m]
        ax4.bar(x, van_m, color=cols_v, width=0.45, label="VAN ($M USD)")
        ax4.axhline(0, color=TEXT, lw=0.8)
        ax4.set_xticks(x)
        ax4.set_xticklabels(labels, fontsize=7)
        ax4.set_ylabel("VAN ($M USD)", color=MUTED, fontsize=7.5)
        if df["PayBack"].notna().any():
            ax4_r = ax4.twinx()
            ax4_r.plot(x, df["PayBack"], color=CYAN, marker="o", lw=2, label="PayBack (anos)")
            ax4_r.tick_params(colors=CYAN, labelsize=7.5)
            ax4_r.set_ylabel("PayBack (anos)", color=CYAN, fontsize=7.5)

        canvas = FigureCanvasTkAgg(fig, master=self.body_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    # ------------------------------------------------------------------ Vista 4 (Free Explorer)
    def _draw_vista_4_explorer(self, df: pd.DataFrame) -> None:
        y1_k = self.var_exp_y1.get()
        y2_idx = self.cb_y2.current()
        y2_k = "Ninguno" if y2_idx <= 0 else self.var_exp_y2.get()
        x_k = self.var_exp_x.get()
        c_idx = self.cb_t.current()
        chart_type = ["Barras Comparativas", "Ranking Horizontal", "Dispersion (X vs Y1)", "Lineas"][c_idx if 0 <= c_idx < 4 else 0]

        labels = _short_labels(df)
        x_idx = np.arange(len(df))

        top_split = ttk.Frame(self.body_frame)
        top_split.pack(fill="both", expand=True)

        # Chart left (72%)
        chart_box = ttk.Frame(top_split)
        chart_box.pack(side="left", fill="both", expand=True)

        fig = Figure(figsize=(8.6, 4.9), dpi=96, facecolor=BG)
        fig.subplots_adjust(left=0.09, right=0.92, top=0.90, bottom=0.18)
        ax = fig.add_subplot(1, 1, 1)

        s1 = df[y1_k].copy()
        scale1 = 100.0 if KPI_TYPE_MAP.get(y1_k) == "pct" else 1.0
        vals1 = s1.fillna(0).values * scale1

        if chart_type == "Dispersion (X vs Y1)":
            _style_ax(ax, f"{y1_k} vs {x_k}")
            sx = df[x_k].copy()
            scalex = 100.0 if KPI_TYPE_MAP.get(x_k) == "pct" else 1.0
            vx = sx.fillna(0).values * scalex
            ax.scatter(vx, vals1, s=110, c=CYAN, edgecolors=TEXT, alpha=0.9)
            for xi, yi, lbl in zip(vx, vals1, labels):
                ax.annotate(lbl.replace("\n", " "), (xi, yi), fontsize=7.5, color=TEXT, xytext=(4, 4), textcoords="offset points")
            ax.set_xlabel(x_k, color=MUTED, fontsize=8.5)
            ax.set_ylabel(y1_k, color=MUTED, fontsize=8.5)
        elif chart_type == "Ranking Horizontal":
            _style_ax(ax, f"Ranking: {y1_k}")
            order = np.argsort(vals1)
            ypos = np.arange(len(order))
            ax.barh(ypos, vals1[order], color=ACCENT, height=0.6)
            ax.set_yticks(ypos)
            ax.set_yticklabels([labels[i].replace("\n", " ") for i in order], fontsize=8)
            for yi, idx_o in enumerate(order):
                ax.text(vals1[idx_o], yi, f" {format_kpi_value(y1_k, s1.iloc[idx_o])}", va="center", color=TEXT, fontsize=7.5)
        elif chart_type == "Lineas":
            _style_ax(ax, f"Tendencia: {y1_k}" + (f" vs {y2_k}" if y2_k != "Ninguno" else ""))
            ax.plot(x_idx, vals1, marker="o", color=CYAN, lw=2.2, label=y1_k)
            if y2_k != "Ninguno":
                scale2 = 100.0 if KPI_TYPE_MAP.get(y2_k) == "pct" else 1.0
                vals2 = df[y2_k].fillna(0).values * scale2
                ax_r = ax.twinx()
                ax_r.plot(x_idx, vals2, marker="s", color=WARN, lw=2, ls="--", label=y2_k)
                ax_r.tick_params(colors=WARN, labelsize=8)
                ax_r.set_ylabel(y2_k, color=WARN, fontsize=8)
            ax.set_xticks(x_idx)
            ax.set_xticklabels(labels, fontsize=7.5)
            ax.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=8)
        else:
            _style_ax(ax, f"Comparativa: {y1_k}" + (f" vs {y2_k}" if y2_k != "Ninguno" else ""))
            if y2_k != "Ninguno" and KPI_TYPE_MAP.get(y1_k) == KPI_TYPE_MAP.get(y2_k):
                w = 0.36
                scale2 = 100.0 if KPI_TYPE_MAP.get(y2_k) == "pct" else 1.0
                vals2 = df[y2_k].fillna(0).values * scale2
                ax.bar(x_idx - w / 2, vals1, width=w, color=ACCENT, label=y1_k)
                ax.bar(x_idx + w / 2, vals2, width=w, color=OK, label=y2_k)
                ax.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=8)
            elif y2_k != "Ninguno":
                ax.bar(x_idx, vals1, width=0.48, color=ACCENT, label=y1_k)
                scale2 = 100.0 if KPI_TYPE_MAP.get(y2_k) == "pct" else 1.0
                vals2 = df[y2_k].fillna(0).values * scale2
                ax_r = ax.twinx()
                ax_r.plot(x_idx, vals2, marker="o", color=WARN, lw=2.2, label=y2_k)
                ax_r.tick_params(colors=WARN, labelsize=8)
                ax_r.set_ylabel(y2_k, color=WARN, fontsize=8)
            else:
                ax.bar(x_idx, vals1, width=0.52, color=ACCENT, label=y1_k)
            ax.set_xticks(x_idx)
            ax.set_xticklabels(labels, fontsize=7.5)

        canvas = FigureCanvasTkAgg(fig, master=chart_box)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

        # Stats & Table right (28%)
        side = ttk.Frame(top_split, style="Panel.TFrame", padding=10, width=330)
        side.pack(side="right", fill="y", padx=(6, 0))
        side.pack_propagate(False)

        ttk.Label(side, text=f"Estadisticas: {y1_k}", style="GroupTitle.TLabel").pack(anchor="w")
        ttk.Label(side, text=f"Categoria: {KPI_CAT_MAP.get(y1_k, '')}", style="Subtitle.TLabel").pack(anchor="w", pady=(0, 8))

        valid = s1.dropna()
        if not valid.empty:
            stats_rows = [
                ("Minimo", format_kpi_value(y1_k, valid.min())),
                ("Promedio", format_kpi_value(y1_k, valid.mean())),
                ("Mediana", format_kpi_value(y1_k, valid.median())),
                ("Maximo", format_kpi_value(y1_k, valid.max())),
                ("Desv. Est.", format_kpi_value(y1_k, valid.std() if len(valid) > 1 else 0.0)),
            ]
            for st_lbl, st_val in stats_rows:
                row_f = ttk.Frame(side, style="Panel.TFrame")
                row_f.pack(fill="x", pady=2)
                ttk.Label(row_f, text=st_lbl, style="PanelText.TLabel").pack(side="left")
                ttk.Label(row_f, text=st_val, style="PanelText.TLabel", font=("Segoe UI", 9, "bold")).pack(side="right")

        ttk.Separator(side, orient="horizontal").pack(fill="x", pady=10)
        ttk.Label(side, text="Detalle por Corrida", style="GroupTitle.TLabel").pack(anchor="w", pady=(0, 4))

        tree = ttk.Treeview(side, columns=["Corrida", "Y1"], show="headings", height=12)
        tree.heading("Corrida", text="Corrida", anchor="w")
        tree.heading("Y1", text=y1_k[:16], anchor="e")
        tree.column("Corrida", width=165, anchor="w")
        tree.column("Y1", width=130, anchor="e")
        for idx_r, row in df.iterrows():
            tree.insert("", "end", values=[labels[idx_r].replace("\n", " "), format_kpi_value(y1_k, row[y1_k])])
        tree.pack(fill="both", expand=True)
