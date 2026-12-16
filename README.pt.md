# Finance Portfolio Suite

[English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

Suíte desktop modular em Python e Tkinter (`main.py`) para diagnóstico financeiro, valuation empresarial e otimização de portfólios de Markowitz, com suporte ao vivo a **8 idiomas** tanto no menu principal quanto em cada módulo.

## Objetivo do projeto

O **Finance Portfolio Suite** reúne três aplicações financeiras especializadas em um launcher unificado de tema escuro. Cada módulo roda em processo isolado (`subprocess.Popen`) com seu próprio diretório de trabalho para manter intactos caches JSON, cálculos matemáticos e gráficos Matplotlib.

## Principais recursos

* **Launcher em 8 idiomas (`main.py` + `suite_i18n.py`):** Interface escura moderna (`#0f172a` / `#1e293b`) com cartões interativos, tópicos de destaque e seletor de idioma em tempo real (`Español`, `English`, `Português`, `Français`, `Deutsch`, `Italiano`, `日本語`, `简体中文`) salvo em `.suite_ui_prefs.json`.
* **Módulo 1 — Biblioteca e Diagnóstico Financeiro (`Financial_Library.py`):** Demonstrações em cache (`financial_cache.json`), análise horizontal/vertical e índices, comparativo setorial, séries temporais paginadas, preços semanais 5A (`precios_investing_5y.json`), EDA, Beta/CAPM e guia por chat Ollama.
* **Módulo 2 — Valuation e Simulação Empresarial (`desktop_app.py`):** Orçamentos operacionais, fluxos de caixa projetados, VPL, TIR, WACC/CAPM, ponto de equilíbrio, **Painel BI de 51 KPIs**, sensibilidade, cenários e simulação Monte Carlo integrada à Biblioteca Financeira.
* **Módulo 3 — Portfólio de Markowitz (`markowitz_app.py`):** Otimizador média-variância (`numpy` KKT-ADMM + solução analítica com vendido), **simulador Monte Carlo de 5.000+ portfólios**, Fronteira Eficiente, Máximo Sharpe / Linha CAL, Variância Mínima, metas `r*`, sliders `Wi`, backtest Base 100 e exportação `.xlsx`.

## Estrutura do projeto

```text
portafolio/
├── main.py                                       # Launcher Tkinter em 8 idiomas (3 cartões modulares)
├── suite_i18n.py                                 # Dicionário de tradução e preferências do launcher
├── run_suite.bat                                 # Script de inicialização rápida no Windows
├── requirements.txt                              # Dependências Python compartilhadas
├── .gitignore                                    # Exclui .venv, __pycache__, preferências e exportações
├── README.md                                     # Documentação (English)
├── README.es.md                                  # Documentação (Español)
├── README.pt.md                                  # Documentação (Português)
├── README.fr.md                                  # Documentação (Français)
├── README.de.md                                  # Documentação (Deutsch)
├── README.it.md                                  # Documentação (Italiano)
├── README.ja.md                                  # Documentação (日本語)
├── README.zh.md                                  # Documentação (简体中文)
└── modules/
    ├── biblioteca_financiera/                    # Módulo 1: Biblioteca e Diagnóstico Financeiro
    │   ├── Financial_Library.py
    │   ├── financial_cache.json
    │   └── precios_investing_5y.json
    ├── valoracion_empresarial/                   # Módulo 2: Valuation e Simulação Empresarial
    │   ├── desktop_app.py
    │   ├── ui_kpi_dashboard.py
    │   ├── ui_library_tab.py
    │   ├── data/datos_salida_51kpis.json
    │   └── engine/
    └── portafolio_markowitz/                     # Módulo 3: Portfólio de Markowitz & Monte Carlo
        ├── markowitz_app.py
        ├── markowitz_engine.py
        └── markowitz_i18n.py
```

## Arquitetura

```mermaid
flowchart LR
    U["Usuário (UI em 8 idiomas)"] --> L["main.py - FinancePortfolioSuiteApp"]
    L --> I18N["suite_i18n.py"]
    L -->|"subprocess.Popen (cwd)"| M1["Financial_Library.py"]
    L -->|"subprocess.Popen (cwd)"| M2["desktop_app.py + engine/"]
    L -->|"subprocess.Popen (cwd)"| M3["markowitz_app.py + markowitz_engine.py"]
    M1 --> CACHE[("financial_cache.json / precios_investing_5y.json")]
    M2 -->|"library_connector"| CACHE
    M3 -->|"Importar Biblioteca / yfinance / Excel"| EX["Gráficos Interativos e Excel (.xlsx)"]
```

## Requisitos e execução

```powershell
pip install -r requirements.txt
python main.py
```
