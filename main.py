# -*- coding: utf-8 -*-
"""
Finance Portfolio Suite — Launcher independiente en Python y Tkinter.

Agrupa los tres módulos financieros de escritorio:
1. Biblioteca y Diagnóstico Financiero
2. Valoración y Simulación Empresarial
3. Portafolio de Markowitz & Monte Carlo

Arquitectura extensible:
Para incorporar un nuevo módulo en el futuro, basta con agregar una nueva
entrada al listado `MODULES` sin modificar la lógica de la interfaz ni del lanzador.
"""

from __future__ import annotations

import os
import subprocess
import sys
import tkinter as tk
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from tkinter import messagebox, ttk
from typing import Dict, List, Tuple

from suite_i18n import UI_LANGUAGES, load_ui_lang_pref, save_ui_lang_pref, tr, tr_module


# Directorio base del repositorio para construir rutas relativas portables
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Paleta visual corporativa (tema oscuro moderno)
THEME = {
    "bg": "#0f172a",
    "header_bg": "#111827",
    "card_bg": "#1e293b",
    "card_hover": "#273549",
    "border": "#334155",
    "border_hover": "#38bdf8",
    "text": "#f8fafc",
    "muted": "#94a3b8",
    "badge_bg": "#0f172a",
    "badge_fg": "#38bdf8",
    "accent": "#2563eb",
    "accent_hover": "#1d4ed8",
    "ok": "#10b981",
    "err": "#ef4444",
}


@dataclass(frozen=True)
class ModuleSpec:
    """Definición declarativa de un módulo ejecutable dentro de la suite."""

    key: str
    category: str
    title: str
    description: str
    bullets: Tuple[str, str, str]
    highlights: str
    rel_path: str
    accent_color: str = THEME["accent"]

    @property
    def script_path(self) -> str:
        """Retorna la ruta absoluta al script principal del módulo."""
        return os.path.normpath(os.path.join(BASE_DIR, self.rel_path))


# Catálogo modular de aplicaciones activas (3 tarjetas principales).
MODULES: List[ModuleSpec] = [
    ModuleSpec(
        key="biblioteca_financiera",
        category="DIAGNÓSTICO & DATOS",
        title="Biblioteca y Diagnóstico Financiero",
        description=(
            "Consulta estados financieros históricos, análisis horizontal/vertical "
            "y comparativos sectoriales por empresa."
        ),
        bullets=(
            "Estados financieros, ratios y diagnóstico sectorial",
            "Precios históricos 5A, EDA estadístico y cálculo de Beta",
            "Series de tiempo dinámicas con exportación a Excel",
        ),
        highlights="Horizontal · Vertical · Ratios · Series 5A",
        rel_path=os.path.join("modules", "biblioteca_financiera", "Financial_Library.py"),
        accent_color="#2563eb",
    ),
    ModuleSpec(
        key="valoracion_empresarial",
        category="VALORACIÓN & SIMULACIÓN",
        title="Valoración y Simulación Empresarial",
        description=(
            "Modela flujos de caja proyectados, presupuestos maestros y valoración "
            "corporativa bajo múltiples escenarios."
        ),
        bullets=(
            "Flujos de caja proyectados, VPN, TIR y WACC / CAPM",
            "Tablero BI con 51 KPIs financieros y punto de equilibrio",
            "Sensibilidad, escenarios y simulación Monte Carlo",
        ),
        highlights="Flujos · VPN / TIR · 51 KPIs · Escenarios",
        rel_path=os.path.join("modules", "valoracion_empresarial", "desktop_app.py"),
        accent_color="#0ea5e9",
    ),
    ModuleSpec(
        key="portafolio_markowitz",
        category="PORTAFOLIO & RIESGO",
        title="Portafolio de Markowitz",
        description=(
            "Optimiza carteras media-varianza, traza la frontera eficiente y "
            "simula portafolios en segundos."
        ),
        bullets=(
            "Simulador vectorizado de 5,000+ portafolios Monte Carlo",
            "Mínima varianza, Máximo Sharpe (CAL) y objetivos r*",
            "Covarianza, correlación, pesos Wi y backtest Base 100",
        ),
        highlights="Frontera · 5,000 MC · Máx. Sharpe · Covarianza",
        rel_path=os.path.join("modules", "portafolio_markowitz", "markowitz_app.py"),
        accent_color="#10b981",
    ),
]


class ModuleCard(tk.Frame):
    """Tarjeta interactiva con efecto hover para lanzar un módulo individual."""

    def __init__(self, parent: tk.Widget, spec: ModuleSpec, on_launch, lang_name: str = "Español") -> None:
        super().__init__(
            parent,
            bg=THEME["card_bg"],
            highlightbackground=THEME["border"],
            highlightcolor=THEME["border"],
            highlightthickness=1,
            padx=20,
            pady=16,
            cursor="hand2",
        )
        self.spec = spec
        self.lang_name = lang_name
        self._on_launch = on_launch
        self._hover_widgets: List[tk.Widget] = []

        self._build(spec)
        self._bind_hover_recursive(self)

    def _build(self, spec: ModuleSpec) -> None:
        m_loc = tr_module(self.lang_name, spec.key)
        # Badge de categoría
        badge = tk.Label(
            self,
            text=m_loc["category"],
            bg=THEME["badge_bg"],
            fg=THEME["badge_fg"],
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
        )
        badge.pack(anchor="w")

        # Título principal del módulo
        lbl_title = tk.Label(
            self,
            text=m_loc["title"],
            bg=THEME["card_bg"],
            fg=THEME["text"],
            font=("Segoe UI", 13, "bold"),
            justify="left",
            wraplength=310,
        )
        lbl_title.pack(anchor="w", pady=(10, 6))

        # Descripción corta
        lbl_desc = tk.Label(
            self,
            text=m_loc["description"],
            bg=THEME["card_bg"],
            fg=THEME["muted"],
            font=("Segoe UI", 9),
            justify="left",
            wraplength=315,
        )
        lbl_desc.pack(anchor="w", fill="x")

        # 3 viñetas cortas con funciones clave
        bullets_frame = tk.Frame(self, bg=THEME["card_bg"])
        bullets_frame.pack(anchor="w", fill="x", pady=(10, 8))
        bullet_labels: List[tk.Widget] = [bullets_frame]
        for b_text in m_loc["bullets"]:
            lbl_b = tk.Label(
                bullets_frame,
                text=f"•  {b_text}",
                bg=THEME["card_bg"],
                fg="#dbeafe",
                font=("Segoe UI", 9),
                justify="left",
                anchor="w",
                wraplength=315,
            )
            lbl_b.pack(anchor="w", fill="x", pady=2)
            bullet_labels.append(lbl_b)

        # Pie de tarjeta anclado abajo para evitar huecos irregulares
        footer = tk.Frame(self, bg=THEME["card_bg"])
        footer.pack(fill="x", side="bottom")

        sep = tk.Frame(self, bg=THEME["border"], height=1)
        sep.pack(fill="x", side="bottom", pady=(6, 12))

        # Etiqueta de capacidades incluidas en una sola línea limpia
        lbl_hi = tk.Label(
            self,
            text=m_loc["highlights"],
            bg=THEME["card_bg"],
            fg="#93c5fd",
            font=("Segoe UI", 8, "bold"),
            justify="left",
            anchor="w",
        )
        lbl_hi.pack(anchor="w", fill="x", side="bottom", pady=(4, 4))

        lbl_path = tk.Label(
            footer,
            text=os.path.basename(spec.rel_path),
            bg=THEME["card_bg"],
            fg=THEME["muted"],
            font=("Consolas", 8),
        )
        lbl_path.pack(side="left", anchor="center")

        self.btn_open = tk.Button(
            footer,
            text=tr(self.lang_name, "btn_open"),
            bg=spec.accent_color,
            fg="#ffffff",
            activebackground=THEME["accent_hover"],
            activeforeground="#ffffff",
            relief="flat",
            borderwidth=0,
            font=("Segoe UI", 10, "bold"),
            padx=14,
            pady=7,
            cursor="hand2",
            command=lambda s=spec: self._on_launch(s),
        )
        self.btn_open.pack(side="right")

        self._hover_widgets.extend([self, lbl_title, lbl_desc, lbl_hi, footer, lbl_path, *bullet_labels])

    def _bind_hover_recursive(self, widget: tk.Widget) -> None:
        widget.bind("<Enter>", self._on_enter, add="+")
        widget.bind("<Leave>", self._on_leave, add="+")
        for child in widget.winfo_children():
            if child is not self.btn_open:
                self._bind_hover_recursive(child)

    def _on_enter(self, _event=None) -> None:
        self.configure(
            bg=THEME["card_hover"],
            highlightbackground=THEME["border_hover"],
            highlightcolor=THEME["border_hover"],
        )
        for w in self._hover_widgets:
            if w is not self:
                w.configure(bg=THEME["card_hover"])

    def _on_leave(self, event=None) -> None:
        # Evita parpadeo al mover el puntero entre widgets hijos de la misma tarjeta
        if event is not None:
            x, y = self.winfo_pointerxy()
            target = self.winfo_containing(x, y)
            if target is not None and (target is self or str(target).startswith(str(self) + ".")):
                return
        self.configure(
            bg=THEME["card_bg"],
            highlightbackground=THEME["border"],
            highlightcolor=THEME["border"],
        )
        for w in self._hover_widgets:
            if w is not self:
                w.configure(bg=THEME["card_bg"])


class FinancePortfolioSuiteApp(tk.Tk):
    """Ventana principal del launcher independiente Finance Portfolio Suite."""

    def __init__(self, modules: List[ModuleSpec] | None = None) -> None:
        super().__init__()
        self.modules = modules if modules is not None else MODULES
        self.active_processes: Dict[str, subprocess.Popen] = {}
        self.cards: Dict[str, ModuleCard] = {}
        self.base_path = Path(BASE_DIR)
        self.lang_name = load_ui_lang_pref(self.base_path)
        self.lang_var = tk.StringVar(value=self.lang_name)

        self.geometry("1160x510")
        self.minsize(1040, 470)
        self.configure(bg=THEME["bg"])

        self.status_var = tk.StringVar(value=tr(self.lang_name, "status_ready"))
        self._build_ui()

    def _on_language_change(self, _event=None) -> None:
        chosen = self.lang_var.get()
        if chosen in UI_LANGUAGES and chosen != self.lang_name:
            self.lang_name = chosen
            save_ui_lang_pref(self.base_path, chosen)
            self.status_var.set(tr(self.lang_name, "status_ready"))
            self._build_ui()

    def _build_ui(self) -> None:
        for child in self.winfo_children():
            child.destroy()
        self.cards.clear()

        self.title(tr(self.lang_name, "win_title"))

        # --- Encabezado ---
        header = tk.Frame(self, bg=THEME["header_bg"], padx=28, pady=16)
        header.pack(fill="x")

        title_row = tk.Frame(header, bg=THEME["header_bg"])
        title_row.pack(fill="x")

        tk.Label(
            title_row,
            text=tr(self.lang_name, "header_title"),
            bg=THEME["header_bg"],
            fg=THEME["text"],
            font=("Segoe UI", 20, "bold"),
        ).pack(side="left")

        right_controls = tk.Frame(title_row, bg=THEME["header_bg"])
        right_controls.pack(side="right", pady=4)

        tk.Label(
            right_controls,
            text=tr(self.lang_name, "lbl_lang"),
            bg=THEME["header_bg"],
            fg=THEME["muted"],
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left", padx=(0, 6))

        lang_cb = ttk.Combobox(
            right_controls,
            textvariable=self.lang_var,
            values=list(UI_LANGUAGES.keys()),
            state="readonly",
            width=11,
        )
        lang_cb.pack(side="left", padx=(0, 12))
        lang_cb.bind("<<ComboboxSelected>>", self._on_language_change)

        tk.Label(
            right_controls,
            text=tr(self.lang_name, "active_badge", n=len(self.modules)),
            bg="#1e293b",
            fg=THEME["badge_fg"],
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
        ).pack(side="left")

        tk.Label(
            header,
            text=tr(self.lang_name, "header_subtitle"),
            bg=THEME["header_bg"],
            fg=THEME["muted"],
            font=("Segoe UI", 10),
        ).pack(anchor="w", pady=(4, 0))

        tk.Frame(self, bg=THEME["border"], height=1).pack(fill="x")

        # --- Contenedor central de tarjetas ---
        body = tk.Frame(self, bg=THEME["bg"], padx=28, pady=18)
        body.pack(fill="both", expand=True)

        tk.Label(
            body,
            text=tr(self.lang_name, "section_available"),
            bg=THEME["bg"],
            fg="#cbd5e1",
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w", pady=(0, 10))

        cards_grid = tk.Frame(body, bg=THEME["bg"])
        cards_grid.pack(fill="both", expand=True)

        # Renderizado dinámico en columnas para facilitar futuras extensiones en MODULES
        cols = 2 if len(self.modules) <= 2 else 3
        for col in range(cols):
            cards_grid.columnconfigure(col, weight=1, uniform="suite_cards")

        for idx, spec in enumerate(self.modules):
            card = ModuleCard(cards_grid, spec, on_launch=self.launch_module, lang_name=self.lang_name)
            card.grid(
                row=idx // cols,
                column=idx % cols,
                sticky="nsew",
                padx=(0 if idx % cols == 0 else 10, 0 if idx % cols == cols - 1 else 10),
                pady=6,
            )
            cards_grid.rowconfigure(idx // cols, weight=1)
            self.cards[spec.key] = card

        # --- Barra de estado inferior ---
        tk.Frame(self, bg=THEME["border"], height=1).pack(fill="x", side="bottom")
        footer = tk.Frame(self, bg=THEME["header_bg"], padx=28, pady=10)
        footer.pack(fill="x", side="bottom")

        tk.Label(
            footer,
            text=tr(self.lang_name, "footer_note"),
            bg=THEME["header_bg"],
            fg=THEME["muted"],
            font=("Segoe UI", 9),
        ).pack(side="left")

        self.lbl_status = tk.Label(
            footer,
            textvariable=self.status_var,
            bg=THEME["header_bg"],
            fg=THEME["ok"],
            font=("Segoe UI", 9, "bold"),
        )
        self.lbl_status.pack(side="right")

    def launch_module(self, spec: ModuleSpec) -> subprocess.Popen | None:
        """Valida la existencia del script y lo ejecuta en un proceso aislado."""
        mod_title = tr_module(self.lang_name, spec.key)["title"]
        ruta_script = spec.script_path
        if not os.path.exists(ruta_script):
            msg = tr(self.lang_name, "err_missing_body", title=mod_title, path=ruta_script)
            self.lbl_status.configure(fg=THEME["err"])
            self.status_var.set(tr(self.lang_name, "status_missing", fname=os.path.basename(ruta_script)))
            messagebox.showerror(tr(self.lang_name, "err_missing_title"), msg, parent=self)
            return None

        try:
            # Aislamiento de procesos Tk() y resolución correcta de rutas relativas en cwd
            proc = subprocess.Popen(
                [sys.executable, ruta_script],
                cwd=os.path.dirname(ruta_script),
            )
            self.active_processes[spec.key] = proc
            hora = datetime.now().strftime("%H:%M:%S")
            self.lbl_status.configure(fg=THEME["ok"])
            self.status_var.set(tr(self.lang_name, "status_opened", hora=hora, title=mod_title, pid=proc.pid))
            return proc
        except Exception as exc:
            msg = tr(self.lang_name, "err_launch_body", title=mod_title, err=exc)
            self.lbl_status.configure(fg=THEME["err"])
            self.status_var.set(tr(self.lang_name, "status_launch_err", title=mod_title))
            messagebox.showerror(tr(self.lang_name, "err_launch_title"), msg, parent=self)
            return None


def main() -> None:
    app = FinancePortfolioSuiteApp()
    app.mainloop()


if __name__ == "__main__":
    main()
