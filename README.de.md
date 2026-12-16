# Finance Portfolio Suite

[English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

Eine modulare Desktop-Finanzsuite in Python und Tkinter (`main.py`) für Bilanzdiagnose, Unternehmensbewertung und Markowitz-Portfoliooptimierung — mit Live-Umschaltung zwischen **8 Sprachen** sowohl im Launcher als auch in jedem enthaltenen Modul.

## Projektziel

**Finance Portfolio Suite** bündelt drei spezialisierte Finanzanwendungen in einem modernen Dark-Mode-Launcher. Jedes Modul läuft über `subprocess.Popen` in einem eigenen isolierten Prozess mit lokalem Arbeitsverzeichnis, sodass JSON-Caches, mathematische Modelle und Matplotlib-Charts sauber entkoppelt bleiben.

## Hauptfunktionen

* **8-Sprachen-Launcher (`main.py` + `suite_i18n.py`):** Dunkles Design (`#0f172a` / `#1e293b`) mit interaktiven Modulkarten, Funktionsübersicht und Sprachauswahl (`Español`, `English`, `Português`, `Français`, `Deutsch`, `Italiano`, `日本語`, `简体中文`), gespeichert in `.suite_ui_prefs.json`.
* **Modul 1 — Finanzbibliothek & Diagnose (`Financial_Library.py`):** Historische Abschlüsse (`financial_cache.json`), Horizontal-/Vertikalanalysen und Kennzahlen, Branchenvergleiche, dynamische Zeitreihen, 5-Jahres-Wochenkurse (`precios_investing_5y.json`), quantitative EDA, Beta/CAPM und Ollama-Chatguide.
* **Modul 2 — Unternehmensbewertung & Simulation (`desktop_app.py`):** Operative Budgets, projizierte Cashflows, Kapitalwert (NPV), IRR, WACC/CAPM, Break-Even-Analyse, **BI-Dashboard mit 51 KPIs**, Sensitivitätsmatrizen, Szenarien und Monte-Carlo-Bewertung.
* **Modul 3 — Markowitz-Portfolio (`markowitz_app.py`):** Mean-Variance-Optimierer (`numpy` KKT-ADMM + analytischer Leerverkauf-Solver), **5.000+ vektorisierte Monte-Carlo-Portfolios**, Effizienzgrenze & CAL-Tangente (Max. Sharpe), globale Minimum-Varianz, Zielrenditen `r*`, `Wi`-Gewichtungsregler, Basis-100-Backtest und `.xlsx`-Export.

## Projektstruktur

```text
portafolio/
├── main.py                                       # 8-Sprachen-Tkinter-Launcher (3 Modulkarten)
├── suite_i18n.py                                 # Übersetzungen & Einstellungen des Launchers
├── run_suite.bat                                 # Windows-Schnellstartskript
├── requirements.txt                              # Gemeinsame Python-Abhängigkeiten
├── .gitignore                                    # Schließt .venv, __pycache__, UI-Prefs & Exporte aus
├── README.md                                     # Dokumentation (English)
├── README.es.md                                  # Dokumentation (Español)
├── README.pt.md                                  # Dokumentation (Português)
├── README.fr.md                                  # Dokumentation (Français)
├── README.de.md                                  # Dokumentation (Deutsch)
├── README.it.md                                  # Dokumentation (Italiano)
├── README.ja.md                                  # Dokumentation (日本語)
├── README.zh.md                                  # Dokumentation (简体中文)
└── modules/
    ├── biblioteca_financiera/
    ├── valoracion_empresarial/
    └── portafolio_markowitz/
```

## Architektur

```mermaid
flowchart LR
    U["Benutzer (8-Sprachen-UI)"] --> L["main.py - FinancePortfolioSuiteApp"]
    L --> I18N["suite_i18n.py"]
    L -->|"subprocess.Popen (cwd)"| M1["Financial_Library.py"]
    L -->|"subprocess.Popen (cwd)"| M2["desktop_app.py + engine/"]
    L -->|"subprocess.Popen (cwd)"| M3["markowitz_app.py + markowitz_engine.py"]
    M1 --> CACHE[("financial_cache.json / precios_investing_5y.json")]
    M2 -->|"library_connector"| CACHE
    M3 -->|"Bibliothek / yfinance / Excel"| EX["Interaktive Charts & Excel (.xlsx)"]
```

## Installation und Ausführung

```powershell
pip install -r requirements.txt
python main.py
```
