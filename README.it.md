# Finance Portfolio Suite

[English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

Suite desktop modulare in Python e Tkinter (`main.py`) per analisi di bilancio, valutazione aziendale e ottimizzazione di portafoglio di Markowitz, con supporto dal vivo in **8 lingue** sia nel launcher sia in ciascuna applicazione.

## Scopo del progetto

**Finance Portfolio Suite** riunisce tre applicazioni finanziarie specialistiche sotto un unico launcher a tema scuro. Ogni modulo viene avviato in un processo isolato (`subprocess.Popen`) nella propria directory di lavoro per preservare cache JSON, motori di calcolo e grafici interattivi Matplotlib.

## Funzionalità principali

* **Launcher in 8 lingue (`main.py` + `suite_i18n.py`):** Schede interattive in tema scuro (`#0f172a` / `#1e293b`) e selettore lingua in tempo reale (`Español`, `English`, `Português`, `Français`, `Deutsch`, `Italiano`, `日本語`, `简体中文`) salvato in `.suite_ui_prefs.json`.
* **Modulo 1 — Biblioteca e Diagnostica Finanziaria (`Financial_Library.py`):** Bilanci storici in cache (`financial_cache.json`), analisi orizzontale/verticale e indici, confronti settoriali, serie storiche paginate, prezzi settimanali 5A (`precios_investing_5y.json`), EDA, Beta/CAPM e guida chat Ollama.
* **Modulo 2 — Valutazione e Simulazione Aziendale (`desktop_app.py`):** Budget operativi, flussi di cassa prospettici, VAN, TIR, WACC/CAPM, punto di pareggio, **Dashboard BI con 51 KPI**, sensitività, scenari e simulazione Monte Carlo.
* **Modulo 3 — Portafoglio di Markowitz (`markowitz_app.py`):** Ottimizzatore media-varianza (`numpy` KKT-ADMM + soluzione analitica con vendite allo scoperto), **simulatore Monte Carlo da 5.000+ portafogli**, Frontiera Efficiente, Max Sharpe / retta CAL, Varianza Minima, target `r*`, cursori `Wi`, backtest Base 100 ed export `.xlsx`.

## Struttura del progetto

```text
portafolio/
├── main.py                                       # Launcher Tkinter in 8 lingue (3 schede modulari)
├── suite_i18n.py                                 # Traduzioni e preferenze del launcher
├── run_suite.bat                                 # Script di avvio rapido per Windows
├── requirements.txt                              # Dipendenze Python condivise
├── .gitignore                                    # Esclude .venv, __pycache__, preferenze ed export
├── README.md                                     # Documentazione (English)
├── README.es.md                                  # Documentazione (Español)
├── README.pt.md                                  # Documentazione (Português)
├── README.fr.md                                  # Documentazione (Français)
├── README.de.md                                  # Documentazione (Deutsch)
├── README.it.md                                  # Documentazione (Italiano)
├── README.ja.md                                  # Documentazione (日本語)
├── README.zh.md                                  # Documentazione (简体中文)
└── modules/
    ├── biblioteca_financiera/
    ├── valoracion_empresarial/
    └── portafolio_markowitz/
```

## Architettura

```mermaid
flowchart LR
    U["Utente (UI in 8 lingue)"] --> L["main.py - FinancePortfolioSuiteApp"]
    L --> I18N["suite_i18n.py"]
    L -->|"subprocess.Popen (cwd)"| M1["Financial_Library.py"]
    L -->|"subprocess.Popen (cwd)"| M2["desktop_app.py + engine/"]
    L -->|"subprocess.Popen (cwd)"| M3["markowitz_app.py + markowitz_engine.py"]
    M1 --> CACHE[("financial_cache.json / precios_investing_5y.json")]
    M2 -->|"library_connector"| CACHE
    M3 -->|"Biblioteca / yfinance / Excel"| EX["Grafici Interattivi ed Excel (.xlsx)"]
```

## Installazione ed esecuzione

```powershell
pip install -r requirements.txt
python main.py
```
