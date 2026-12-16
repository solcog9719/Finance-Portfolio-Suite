# Finance Portfolio Suite

[English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

A modular desktop financial analytics, corporate valuation, and portfolio optimization suite built in Python and Tkinter (`main.py`), integrating three specialized desktop applications under one dark-themed launcher with live **8-language UI support** across both the launcher and every module.

## Project Purpose

**Finance Portfolio Suite** unifies institutional-style corporate statement diagnostics, forward corporate valuation, and Markowitz mean-variance portfolio optimization in isolated Python processes—keeping each application's internal math, local caches, and interactive Matplotlib charts cleanly modularized while sharing a common launcher, dependencies (`requirements.txt`), and 8-language user experience.

## Key Capabilities

* **Isolated Multi-Process Launcher (`main.py` + `suite_i18n.py`):** Modern dark-mode launcher (`#0f172a` / `#1e293b`) with hover cards, bullet highlights, process isolation via `subprocess.Popen(..., cwd=module_dir)`, and a live **8-language selector** (`Español`, `English`, `Português`, `Français`, `Deutsch`, `Italiano`, `日本語`, `简体中文`) persisted in `.suite_ui_prefs.json`.
* **Module 1 — Financial Library & Diagnostics (`Financial_Library.py`):** Corporate statement explorer (`financial_cache.json`), Horizontal/Vertical/Ratio analysis, sector comparisons, 11-page dynamic time series, 5-year weekly prices (`precios_investing_5y.json`), quantitative EDA, Beta/CAPM (Damodaran benchmarks), and Ollama AI Chat Guide.
* **Module 2 — Corporate Valuation & Simulation (`desktop_app.py`):** Master operating budgets, 5-year projected cash flows, NPV, IRR, WACC/CAPM, break-even analysis, **51 KPIs BI Dashboard**, sensitivity grids, scenarios, and Monte Carlo valuation integrated with the Financial Library.
* **Module 3 — Markowitz Portfolio & Monte Carlo (`markowitz_app.py`):** Mean-variance optimizer (`numpy` KKT-ADMM + closed-form short-selling solver), **5,000+ vectorized Monte Carlo portfolios**, Efficient Frontier & CAL Tangent (Max Sharpe), Global Min Variance, custom target returns `r*`, interactive `Wi` sliders, Base-100 backtest, and `.xlsx` export.

## Project Structure

```text
portafolio/
├── main.py                                       # 8-language Tkinter suite launcher (3 modular cards)
├── suite_i18n.py                                 # Localization dictionary & preference persistence for the launcher
├── run_suite.bat                                 # Windows quick-launch script (.venv / system pythonw)
├── requirements.txt                              # Shared Python dependencies
├── .gitignore                                    # Excludes .venv, __pycache__, UI prefs & generated exports
├── README.md                                     # Documentation (English)
├── README.es.md                                  # Documentation (Español)
├── README.pt.md                                  # Documentation (Português)
├── README.fr.md                                  # Documentation (Français)
├── README.de.md                                  # Documentation (Deutsch)
├── README.it.md                                  # Documentation (Italiano)
├── README.ja.md                                  # Documentation (日本語)
├── README.zh.md                                  # Documentation (简体中文)
└── modules/
    ├── biblioteca_financiera/                    # Module 1: Financial Library & Diagnostics
    │   ├── Financial_Library.py
    │   ├── financial_cache.json
    │   └── precios_investing_5y.json
    ├── valoracion_empresarial/                   # Module 2: Corporate Valuation & Simulation
    │   ├── desktop_app.py
    │   ├── ui_kpi_dashboard.py
    │   ├── ui_library_tab.py
    │   ├── data/datos_salida_51kpis.json
    │   └── engine/
    └── portafolio_markowitz/                     # Module 3: Markowitz Portfolio & Monte Carlo
        ├── markowitz_app.py
        ├── markowitz_engine.py
        └── markowitz_i18n.py
```

## Architecture

```mermaid
flowchart LR
    U["User (8-Language UI)"] --> L["main.py - FinancePortfolioSuiteApp"]
    L --> I18N["suite_i18n.py"]
    L -->|"subprocess.Popen (cwd)"| M1["Financial_Library.py"]
    L -->|"subprocess.Popen (cwd)"| M2["desktop_app.py + engine/"]
    L -->|"subprocess.Popen (cwd)"| M3["markowitz_app.py + markowitz_engine.py"]
    M1 --> CACHE[("financial_cache.json / precios_investing_5y.json")]
    M2 -->|"library_connector"| CACHE
    M3 -->|"Import Library / yfinance / Excel"| EX["Interactive Charts & Excel (.xlsx)"]
```

## Requirements & Installation

1. **Python 3.10+** with `tkinter` enabled.
2. Install dependencies from the repository root:

```powershell
pip install -r requirements.txt
```

Key packages in `requirements.txt`: `numpy`, `pandas`, `matplotlib`, `openpyxl`, `yfinance`, `pydantic`, `numpy-financial`, `requests`, `gspread`, `google-auth`, `certifi`.

## Usage

### Launch the Suite

```powershell
python main.py
```

Or on Windows, double-click `run_suite.bat`.

### Launch Any Module Directly

```powershell
python modules/biblioteca_financiera/Financial_Library.py
python modules/valoracion_empresarial/desktop_app.py
python modules/portafolio_markowitz/markowitz_app.py
```
