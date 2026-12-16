# Finance Portfolio Suite

[English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

Python と Tkinter（`main.py`）で構築されたモジュラー型デスクトップ財務分析・企業価値評価・マーコウィッツ・ポートフォリオ最適化スイートです。ランチャーと全モジュールが **8言語** のリアルタイム切り替えに対応しています。

## プロジェクトの目的

**Finance Portfolio Suite** は、3つの専門的な金融デスクトップアプリをダークテーマの統合ランチャーにまとめ、各モジュールを `subprocess.Popen` による独立プロセスとローカル作業ディレクトリで安全に分離実行します。

## 主な機能

* **8言語対応ランチャー（`main.py` + `suite_i18n.py`）:** ダークテーマ（`#0f172a` / `#1e293b`）のモジュールカード、3項目の要約リスト、および `.suite_ui_prefs.json` に保存される8言語切り替え（`Español`, `English`, `Português`, `Français`, `Deutsch`, `Italiano`, `日本語`, `简体中文`）を搭載。
* **モジュール 1 — 財務ライブラリ & 診断（`Financial_Library.py`）:** 企業財務諸表キャッシュ（`financial_cache.json`）、水平・垂直分析と財務比率、業界ベンチマーク、11ページ時系列ビュー、5年週次株価（`precios_investing_5y.json`）、定量EDA、Beta/CAPM、Ollamaチャットガイド。
* **モジュール 2 — 企業価値評価 & シミュレーション（`desktop_app.py`）:** マスター予算、予測キャッシュフロー、NPV・IRR・WACC/CAPM、損益分岐点、**51項目財務KPIダッシュボード**、感応度分析、シナリオ比較、モンテカルロ試行。
* **モジュール 3 — マーコウィッツ・ポートフォリオ（`markowitz_app.py`）:** 平均分散最適化（`numpy` KKT-ADMM + 空売り解析解）、**5,000+ モンテカルロ・シミュレーター**、有効フロンティアと資本配分線（CAL / 最大シャープ）、最小分散、目標リターン `r*`、手動配分 `Wi` スライダー、指数100バックテスト、`.xlsx` エクスポート。

## プロジェクト構成

```text
portafolio/
├── main.py                                       # 8言語対応 Tkinter ランチャー（3モジュールカード）
├── suite_i18n.py                                 # ランチャー多言語辞書＆設定保存
├── run_suite.bat                                 # Windows クイック起動バッチ
├── requirements.txt                              # 共通 Python 依存関係
├── .gitignore                                    # .venv / __pycache__ / 設定 / 出力を除外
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

## アーキテクチャ

```mermaid
flowchart LR
    U["ユーザー (8言語 UI)"] --> L["main.py - FinancePortfolioSuiteApp"]
    L --> I18N["suite_i18n.py"]
    L -->|"subprocess.Popen (cwd)"| M1["Financial_Library.py"]
    L -->|"subprocess.Popen (cwd)"| M2["desktop_app.py + engine/"]
    L -->|"subprocess.Popen (cwd)"| M3["markowitz_app.py + markowitz_engine.py"]
    M1 --> CACHE[("financial_cache.json / precios_investing_5y.json")]
    M2 -->|"library_connector"| CACHE
    M3 -->|"ライブラリ / yfinance / Excel"| EX["対話型チャート＆Excel (.xlsx)"]
```

## インストールと実行

```powershell
pip install -r requirements.txt
python main.py
```
