# Finance Portfolio Suite

[English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

Suite financière modulaire en Python et Tkinter (`main.py`) regroupant l'analyse des états financiers, l'évaluation d'entreprise et l'optimisation de portefeuille de Markowitz, avec prise en charge en direct de **8 langues** dans le lanceur et chaque module.

## Objectif du projet

**Finance Portfolio Suite** unifie trois applications financières de bureau dans un lanceur sombre moderne (`subprocess.Popen` avec répertoire de travail isolé), tout en préservant l'intégrité des caches JSON, des moteurs mathématiques et des graphiques Matplotlib.

## Fonctionnalités clés

* **Lanceur multilingue en 8 langues (`main.py` + `suite_i18n.py`) :** Cartes interactives en thème sombre (`#0f172a` / `#1e293b`) et sélecteur de langue en direct (`Español`, `English`, `Português`, `Français`, `Deutsch`, `Italiano`, `日本語`, `简体中文`) sauvegardé dans `.suite_ui_prefs.json`.
* **Module 1 — Bibliothèque & Diagnostic Financier (`Financial_Library.py`) :** États financiers (`financial_cache.json`), analyses horizontale/verticale et ratios, comparaison sectorielle, séries temporelles paginées, prix hebdomadaires 5 ans (`precios_investing_5y.json`), EDA, Bêta/CAPM et assistant chat Ollama.
* **Module 2 — Évaluation & Simulation d'Entreprise (`desktop_app.py`) :** Budgets directeurs, flux prévisionnels, VAN, TRI, WACC/CAPM, seuil de rentabilité, **tableau de bord BI à 51 KPI**, sensibilité, scénarios et simulation Monte Carlo.
* **Module 3 — Portefeuille de Markowitz (`markowitz_app.py`) :** Optimisation moyenne-variance (`numpy` KKT-ADMM + solution analytique avec vente à découvert), **simulateur Monte Carlo de 5 000+ portefeuilles**, Frontière Efficiente, Sharpe Max / droite CAL, Variance Minimale, cibles `r*`, curseurs `Wi`, backtest Base 100 et export `.xlsx`.

## Structure du projet

```text
portafolio/
├── main.py                                       # Lanceur Tkinter en 8 langues (3 cartes modulaires)
├── suite_i18n.py                                 # Traductions et préférences du lanceur
├── run_suite.bat                                 # Lanceur rapide Windows
├── requirements.txt                              # Dépendances Python partagées
├── .gitignore                                    # Exclut .venv, __pycache__, préférences et exports
├── README.md                                     # Documentation (English)
├── README.es.md                                  # Documentation (Español)
├── README.pt.md                                  # Documentation (Português)
├── README.fr.md                                  # Documentation (Français)
├── README.de.md                                  # Documentation (Deutsch)
├── README.it.md                                  # Documentation (Italiano)
├── README.ja.md                                  # Documentation (日本語)
├── README.zh.md                                  # Documentation (简体中文)
└── modules/
    ├── biblioteca_financiera/
    ├── valoracion_empresarial/
    └── portafolio_markowitz/
```

## Architecture

```mermaid
flowchart LR
    U["Utilisateur (UI en 8 langues)"] --> L["main.py - FinancePortfolioSuiteApp"]
    L --> I18N["suite_i18n.py"]
    L -->|"subprocess.Popen (cwd)"| M1["Financial_Library.py"]
    L -->|"subprocess.Popen (cwd)"| M2["desktop_app.py + engine/"]
    L -->|"subprocess.Popen (cwd)"| M3["markowitz_app.py + markowitz_engine.py"]
    M1 --> CACHE[("financial_cache.json / precios_investing_5y.json")]
    M2 -->|"library_connector"| CACHE
    M3 -->|"Bibliothèque / yfinance / Excel"| EX["Graphiques Interactifs et Excel (.xlsx)"]
```

## Installation et exécution

```powershell
pip install -r requirements.txt
python main.py
```
