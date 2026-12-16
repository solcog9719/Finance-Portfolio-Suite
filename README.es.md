# Finance Portfolio Suite

[English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

Suite modular de escritorio en Python y Tkinter (`main.py`) para diagnóstico de estados financieros, valoración empresarial y optimización de portafolios de Markowitz, con interfaz traducible en vivo a **8 idiomas** tanto en el menú principal como en cada aplicación incluida.

## Propósito del proyecto

**Finance Portfolio Suite** agrupa tres aplicaciones financieras especializadas bajo un launcher unificado de tema oscuro. Cada módulo se ejecuta en un proceso independiente (`subprocess.Popen`) con su propio directorio de trabajo para preservar sus rutas relativas, cachés JSON, cálculos y gráficos interactivos en Matplotlib.

## Capacidades principales

* **Menú Maestro en 8 idiomas (`main.py` + `suite_i18n.py`):** Interfaz oscura moderna (`#0f172a` / `#1e293b`) con tarjetas interactivas, viñetas de funciones clave y selector de idioma en vivo (`Español`, `English`, `Português`, `Français`, `Deutsch`, `Italiano`, `日本語`, `简体中文`) persistido en `.suite_ui_prefs.json`.
* **Módulo 1 — Biblioteca y Diagnóstico Financiero (`Financial_Library.py`):** Estados financieros cacheados (`financial_cache.json`), análisis horizontal, vertical y razones financieras, comparativo sectorial, series de tiempo paginadas, precios semanales 5A (`precios_investing_5y.json`), EDA, Beta/CAPM (Damodaran) y chat guía con Ollama.
* **Módulo 2 — Valoración y Simulación Empresarial (`desktop_app.py`):** Presupuestos maestros, flujos de caja proyectados, VPN, TIR, WACC/CAPM, punto de equilibrio, **Tablero BI de 51 KPIs**, matrices de sensibilidad, escenarios y simulación Monte Carlo conectada con la Biblioteca Financiera.
* **Módulo 3 — Portafolio de Markowitz (`markowitz_app.py`):** Optimizador media-varianza (`numpy` KKT-ADMM + solución analítica con cortos), **simulador Monte Carlo de 5,000+ portafolios**, Frontera Eficiente, Máximo Sharpe / Línea CAL, Mínima Varianza, objetivos `r*`, sliders interactivos `Wi`, backtest Base 100 y exportación `.xlsx`.

## Estructura del proyecto

```text
portafolio/
├── main.py                                       # Launcher Tkinter en 8 idiomas (3 tarjetas modulares)
├── suite_i18n.py                                 # Diccionario de traducción y preferencias del launcher
├── run_suite.bat                                 # Script de arranque rápido en Windows
├── requirements.txt                              # Dependencias consolidadas de Python
├── .gitignore                                    # Excluye .venv, __pycache__, preferencias y exportaciones
├── README.md                                     # Documentación (English)
├── README.es.md                                  # Documentación (Español)
├── README.pt.md                                  # Documentación (Português)
├── README.fr.md                                  # Documentación (Français)
├── README.de.md                                  # Documentación (Deutsch)
├── README.it.md                                  # Documentación (Italiano)
├── README.ja.md                                  # Documentación (日本語)
├── README.zh.md                                  # Documentación (简体中文)
└── modules/
    ├── biblioteca_financiera/                    # Módulo 1: Biblioteca y Diagnóstico Financiero
    │   ├── Financial_Library.py
    │   ├── financial_cache.json
    │   └── precios_investing_5y.json
    ├── valoracion_empresarial/                   # Módulo 2: Valoración y Simulación Empresarial
    │   ├── desktop_app.py
    │   ├── ui_kpi_dashboard.py
    │   ├── ui_library_tab.py
    │   ├── data/datos_salida_51kpis.json
    │   └── engine/
    └── portafolio_markowitz/                     # Módulo 3: Portafolio de Markowitz & Monte Carlo
        ├── markowitz_app.py
        ├── markowitz_engine.py
        └── markowitz_i18n.py
```

## Arquitectura

```mermaid
flowchart LR
    U["Usuario (UI en 8 idiomas)"] --> L["main.py - FinancePortfolioSuiteApp"]
    L --> I18N["suite_i18n.py"]
    L -->|"subprocess.Popen (cwd)"| M1["Financial_Library.py"]
    L -->|"subprocess.Popen (cwd)"| M2["desktop_app.py + engine/"]
    L -->|"subprocess.Popen (cwd)"| M3["markowitz_app.py + markowitz_engine.py"]
    M1 --> CACHE[("financial_cache.json / precios_investing_5y.json")]
    M2 -->|"library_connector"| CACHE
    M3 -->|"Importar Biblioteca / yfinance / Excel"| EX["Gráficos Interactivos y Excel (.xlsx)"]
```

## Requisitos e instalación

1. **Python 3.10+** con `tkinter` habilitado.
2. Instala las dependencias desde la raíz del proyecto:

```powershell
pip install -r requirements.txt
```

Paquetes principales en `requirements.txt`: `numpy`, `pandas`, `matplotlib`, `openpyxl`, `yfinance`, `pydantic`, `numpy-financial`, `requests`, `gspread`, `google-auth`, `certifi`.

## Uso

### Ejecutar la suite

```powershell
python main.py
```

O en Windows, haz doble clic en `run_suite.bat`.

### Ejecutar módulos individualmente

```powershell
python modules/biblioteca_financiera/Financial_Library.py
python modules/valoracion_empresarial/desktop_app.py
python modules/portafolio_markowitz/markowitz_app.py
```
