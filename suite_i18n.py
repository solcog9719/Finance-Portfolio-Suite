# -*- coding: utf-8 -*-
"""
Internacionalización en 8 idiomas para el launcher Finance Portfolio Suite:
Español (es), English (en), Português (pt), Français (fr),
Deutsch (de), Italiano (it), 日本語 (ja), 简体中文 (zh).
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict

UI_LANGUAGES: Dict[str, str] = {
    "Español": "es",
    "English": "en",
    "Português": "pt",
    "Français": "fr",
    "Deutsch": "de",
    "Italiano": "it",
    "日本語": "ja",
    "简体中文": "zh",
}


def load_ui_lang_pref(base_dir: Path) -> str:
    """Devuelve el idioma guardado del launcher (por defecto 'Español')."""
    pref = base_dir / ".suite_ui_prefs.json"
    if pref.is_file():
        try:
            data = json.loads(pref.read_text(encoding="utf-8"))
            name = data.get("ui_language")
            if name in UI_LANGUAGES:
                return str(name)
        except Exception:
            pass
    return "Español"


def save_ui_lang_pref(base_dir: Path, lang_name: str) -> None:
    """Guarda el idioma seleccionado en .suite_ui_prefs.json."""
    pref = base_dir / ".suite_ui_prefs.json"
    try:
        pref.write_text(
            json.dumps({"ui_language": lang_name}, indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
    except Exception:
        pass


SUITE_STRINGS: Dict[str, Dict[str, Any]] = {
    "es": {
        "win_title": "Finance Portfolio Suite",
        "header_title": "Finance Portfolio Suite",
        "header_subtitle": "Suite financiera modular · Ejecución aislada por proceso independiente",
        "active_badge": "{n} MÓDULOS ACTIVOS",
        "lbl_lang": "Idioma:",
        "section_available": "Módulos disponibles",
        "btn_open": "Abrir módulo  →",
        "footer_note": "Cada módulo corre en su propio proceso con su directorio de trabajo local.",
        "status_ready": "Listo · Selecciona un módulo para iniciar.",
        "status_opened": "Abierto [{hora}] · {title} (PID {pid})",
        "status_missing": "Error · Falta archivo: {fname}",
        "status_launch_err": "Error al abrir {title}",
        "err_missing_title": "Archivo no encontrado",
        "err_missing_body": "No se encontró el script del módulo '{title}'.\n\nRuta esperada:\n{path}",
        "err_launch_title": "Error de lanzamiento",
        "err_launch_body": "No se pudo iniciar el módulo '{title}'.\n\nDetalle técnico:\n{err}",
        "modules": {
            "biblioteca_financiera": {
                "category": "DIAGNÓSTICO & DATOS",
                "title": "Biblioteca y Diagnóstico Financiero",
                "description": (
                    "Consulta estados financieros históricos, análisis horizontal/vertical "
                    "y comparativos sectoriales por empresa."
                ),
                "bullets": (
                    "Estados financieros, ratios y diagnóstico sectorial",
                    "Precios históricos 5A, EDA estadístico y cálculo de Beta",
                    "Series de tiempo dinámicas con exportación a Excel",
                ),
                "highlights": "Horizontal · Vertical · Ratios · Series 5A",
            },
            "valoracion_empresarial": {
                "category": "VALORACIÓN & SIMULACIÓN",
                "title": "Valoración y Simulación Empresarial",
                "description": (
                    "Modela flujos de caja proyectados, presupuestos maestros y valoración "
                    "corporativa bajo múltiples escenarios."
                ),
                "bullets": (
                    "Flujos de caja proyectados, VPN, TIR y WACC / CAPM",
                    "Tablero BI con 51 KPIs financieros y punto de equilibrio",
                    "Sensibilidad, escenarios y simulación Monte Carlo",
                ),
                "highlights": "Flujos · VPN / TIR · 51 KPIs · Escenarios",
            },
            "portafolio_markowitz": {
                "category": "PORTAFOLIO & RIESGO",
                "title": "Portafolio de Markowitz",
                "description": (
                    "Optimiza carteras media-varianza, traza la frontera eficiente y "
                    "simula portafolios en segundos."
                ),
                "bullets": (
                    "Simulador vectorizado de 5,000+ portafolios Monte Carlo",
                    "Mínima varianza, Máximo Sharpe (CAL) y objetivos r*",
                    "Covarianza, correlación, pesos Wi y backtest Base 100",
                ),
                "highlights": "Frontera · 5,000 MC · Máx. Sharpe · Covarianza",
            },
        },
    },
    "en": {
        "win_title": "Finance Portfolio Suite",
        "header_title": "Finance Portfolio Suite",
        "header_subtitle": "Modular finance suite · Isolated multi-process desktop execution",
        "active_badge": "{n} ACTIVE MODULES",
        "lbl_lang": "Language:",
        "section_available": "Available modules",
        "btn_open": "Open module  →",
        "footer_note": "Each module runs in its own isolated process and local working directory.",
        "status_ready": "Ready · Select a module to launch.",
        "status_opened": "Opened [{hora}] · {title} (PID {pid})",
        "status_missing": "Error · Missing file: {fname}",
        "status_launch_err": "Failed to launch {title}",
        "err_missing_title": "File Not Found",
        "err_missing_body": "Script for module '{title}' was not found.\n\nExpected path:\n{path}",
        "err_launch_title": "Launch Error",
        "err_launch_body": "Could not start module '{title}'.\n\nTechnical details:\n{err}",
        "modules": {
            "biblioteca_financiera": {
                "category": "DIAGNOSTICS & DATA",
                "title": "Financial Library & Diagnostics",
                "description": (
                    "Inspect historical financial statements, horizontal/vertical analysis, "
                    "and cross-company sector benchmarks."
                ),
                "bullets": (
                    "Financial statements, ratios & sector diagnostics",
                    "5Y historical prices, quantitative EDA & Beta/CAPM",
                    "Dynamic time series & Excel workbook export",
                ),
                "highlights": "Horizontal · Vertical · Ratios · 5Y Series",
            },
            "valoracion_empresarial": {
                "category": "VALUATION & SIMULATION",
                "title": "Corporate Valuation & Simulation",
                "description": (
                    "Model projected cash flows, master operating budgets, and corporate "
                    "valuation across multiple scenarios."
                ),
                "bullets": (
                    "Projected cash flows, NPV, IRR and WACC / CAPM",
                    "BI dashboard with 51 financial KPIs & break-even",
                    "Sensitivity grids, scenarios & Monte Carlo runs",
                ),
                "highlights": "Cash Flows · NPV / IRR · 51 KPIs · Scenarios",
            },
            "portafolio_markowitz": {
                "category": "PORTFOLIO & RISK",
                "title": "Markowitz Portfolio",
                "description": (
                    "Optimize mean-variance portfolios, plot the efficient frontier, and "
                    "run thousands of simulations in seconds."
                ),
                "bullets": (
                    "Vectorized 5,000+ Monte Carlo portfolio simulator",
                    "Min Variance, Max Sharpe (CAL) & target r* solver",
                    "Covariance, correlation, Wi weights & Base-100 backtest",
                ),
                "highlights": "Frontier · 5,000 MC · Max Sharpe · Covariance",
            },
        },
    },
    "pt": {
        "win_title": "Finance Portfolio Suite",
        "header_title": "Finance Portfolio Suite",
        "header_subtitle": "Suíte financeira modular · Execução isolada por processo independente",
        "active_badge": "{n} MÓDULOS ATIVOS",
        "lbl_lang": "Idioma:",
        "section_available": "Módulos disponíveis",
        "btn_open": "Abrir módulo  →",
        "footer_note": "Cada módulo roda em seu próprio processo com diretório de trabalho local.",
        "status_ready": "Pronto · Selecione um módulo para iniciar.",
        "status_opened": "Aberto [{hora}] · {title} (PID {pid})",
        "status_missing": "Erro · Arquivo ausente: {fname}",
        "status_launch_err": "Erro ao abrir {title}",
        "err_missing_title": "Arquivo não encontrado",
        "err_missing_body": "Script do módulo '{title}' não encontrado.\n\nCaminho esperado:\n{path}",
        "err_launch_title": "Erro de inicialização",
        "err_launch_body": "Não foi possível iniciar o módulo '{title}'.\n\nDetalhes técnicos:\n{err}",
        "modules": {
            "biblioteca_financiera": {
                "category": "DIAGNÓSTICO & DADOS",
                "title": "Biblioteca e Diagnóstico Financeiro",
                "description": (
                    "Consulte demonstrações financeiras históricas, análise horizontal/vertical "
                    "e comparativos setoriais."
                ),
                "bullets": (
                    "Demonstrações financeiras, índices e diagnóstico setorial",
                    "Preços históricos 5A, EDA estatístico e cálculo de Beta",
                    "Séries temporais dinâmicas com exportação para Excel",
                ),
                "highlights": "Horizontal · Vertical · Índices · Séries 5A",
            },
            "valoracion_empresarial": {
                "category": "VALUATION & SIMULAÇÃO",
                "title": "Valuation e Simulação Empresarial",
                "description": (
                    "Modele fluxos de caixa projetados, orçamentos mestres e valuation "
                    "corporativo em múltiplos cenários."
                ),
                "bullets": (
                    "Fluxos projetados, VPL, TIR e WACC / CAPM",
                    "Painel BI com 51 KPIs financeiros e ponto de equilíbrio",
                    "Sensibilidade, cenários e simulação Monte Carlo",
                ),
                "highlights": "Fluxos · VPL / TIR · 51 KPIs · Cenários",
            },
            "portafolio_markowitz": {
                "category": "PORTFÓLIO & RISCO",
                "title": "Portfólio de Markowitz",
                "description": (
                    "Otimize carteiras média-variância, trace a fronteira eficiente e "
                    "simule portfólios em segundos."
                ),
                "bullets": (
                    "Simulador vetorizado de 5.000+ portfólios Monte Carlo",
                    "Variância mínima, Máximo Sharpe (CAL) e metas r*",
                    "Covariância, correlação, pesos Wi e backtest Base 100",
                ),
                "highlights": "Fronteira · 5.000 MC · Máx. Sharpe · Covariância",
            },
        },
    },
    "fr": {
        "win_title": "Finance Portfolio Suite",
        "header_title": "Finance Portfolio Suite",
        "header_subtitle": "Suite financière modulaire · Exécution isolée par processus indépendant",
        "active_badge": "{n} MODULES ACTIFS",
        "lbl_lang": "Langue :",
        "section_available": "Modules disponibles",
        "btn_open": "Ouvrir le module  →",
        "footer_note": "Chaque module s'exécute dans son propre processus et répertoire local.",
        "status_ready": "Prêt · Sélectionnez un module à lancer.",
        "status_opened": "Ouvert [{hora}] · {title} (PID {pid})",
        "status_missing": "Erreur · Fichier manquant : {fname}",
        "status_launch_err": "Échec d'ouverture : {title}",
        "err_missing_title": "Fichier introuvable",
        "err_missing_body": "Script du module '{title}' introuvable.\n\nChemin attendu :\n{path}",
        "err_launch_title": "Erreur de lancement",
        "err_launch_body": "Impossible de démarrer '{title}'.\n\nDétail :\n{err}",
        "modules": {
            "biblioteca_financiera": {
                "category": "DIAGNOSTIC & DONNÉES",
                "title": "Bibliothèque & Diagnostic Financier",
                "description": (
                    "Consultez les états financiers historiques, analyses horizontale/verticale "
                    "et comparatifs sectoriels."
                ),
                "bullets": (
                    "États financiers, ratios et diagnostic sectoriel",
                    "Prix historiques 5A, EDA quantitatif et calcul du Bêta",
                    "Séries temporelles dynamiques et exportation Excel",
                ),
                "highlights": "Horizontal · Vertical · Ratios · Séries 5A",
            },
            "valoracion_empresarial": {
                "category": "ÉVALUATION & SIMULATION",
                "title": "Évaluation & Simulation d'Entreprise",
                "description": (
                    "Modélisez les flux de trésorerie prévisionnels, budgets et valorisation "
                    "d'entreprise multi-scénarios."
                ),
                "bullets": (
                    "Flux prévisionnels, VAN, TRI et WACC / CAPM",
                    "Tableau BI avec 51 KPI financiers et seuil de rentabilité",
                    "Sensibilité, scénarios et simulation Monte Carlo",
                ),
                "highlights": "Flux · VAN / TRI · 51 KPI · Scénarios",
            },
            "portafolio_markowitz": {
                "category": "PORTEFEUILLE & RISQUE",
                "title": "Portefeuille de Markowitz",
                "description": (
                    "Optimisez des portefeuilles moyenne-variance, tracez la frontière efficiente "
                    "et simulez en quelques secondes."
                ),
                "bullets": (
                    "Simulateur vectorisé de 5 000+ portefeuilles Monte Carlo",
                    "Variance min., Sharpe max. (CAL) et cibles r*",
                    "Covariance, corrélation, poids Wi et backtest Base 100",
                ),
                "highlights": "Frontière · 5 000 MC · Sharpe Max · Covariance",
            },
        },
    },
    "de": {
        "win_title": "Finance Portfolio Suite",
        "header_title": "Finance Portfolio Suite",
        "header_subtitle": "Modulare Finanzsuite · Isolierte Ausführung je eigenständigem Prozess",
        "active_badge": "{n} AKTIVE MODULE",
        "lbl_lang": "Sprache:",
        "section_available": "Verfügbare Module",
        "btn_open": "Modul öffnen  →",
        "footer_note": "Jedes Modul läuft in einem eigenen Prozess mit lokalem Arbeitsverzeichnis.",
        "status_ready": "Bereit · Wählen Sie ein Modul zum Starten.",
        "status_opened": "Geöffnet [{hora}] · {title} (PID {pid})",
        "status_missing": "Fehler · Datei fehlt: {fname}",
        "status_launch_err": "Startfehler bei {title}",
        "err_missing_title": "Datei nicht gefunden",
        "err_missing_body": "Skript für Modul '{title}' nicht gefunden.\n\nErwarteter Pfad:\n{path}",
        "err_launch_title": "Startfehler",
        "err_launch_body": "Modul '{title}' konnte nicht gestartet werden.\n\nDetails:\n{err}",
        "modules": {
            "biblioteca_financiera": {
                "category": "DIAGNOSE & DATEN",
                "title": "Finanzbibliothek & Diagnose",
                "description": (
                    "Analysieren Sie historische Finanzberichte, Horizontal-/Vertikalanalysen "
                    "und Branchenvergleiche."
                ),
                "bullets": (
                    "Abschlüsse, Kennzahlen und Branchenbenchmarking",
                    "5J-Kursdaten, statistische EDA und Beta/CAPM",
                    "Dynamische Zeitreihen & Excel-Arbeitsmappenexport",
                ),
                "highlights": "Horizontal · Vertikal · Kennzahlen · 5J-Reihen",
            },
            "valoracion_empresarial": {
                "category": "BEWERTUNG & SIMULATION",
                "title": "Unternehmensbewertung & Simulation",
                "description": (
                    "Modellieren Sie Cashflows, Masterbudgets und Unternehmensbewertungen "
                    "über mehrere Szenarien."
                ),
                "bullets": (
                    "Cashflow-Projektion, Kapitalwert (NPV), IRR & WACC",
                    "BI-Dashboard mit 51 Finanz-KPIs & Break-Even",
                    "Sensitivität, Szenarien und Monte-Carlo-Simulation",
                ),
                "highlights": "Cashflows · NPV / IRR · 51 KPIs · Szenarien",
            },
            "portafolio_markowitz": {
                "category": "PORTFOLIO & RISIKO",
                "title": "Markowitz-Portfolio",
                "description": (
                    "Optimieren Sie Mean-Variance-Portfolios, zeichnen Sie die Effizienzgrenze "
                    "und simulieren Sie sekundenschnell."
                ),
                "bullets": (
                    "Vektorisierter 5.000+ Monte-Carlo-Portfoliosimulator",
                    "Min. Varianz, Max. Sharpe (CAL) & Zielrenditen r*",
                    "Kovarianz, Korrelation, Wi-Gewichte & Basis-100-Backtest",
                ),
                "highlights": "Effizienz · 5.000 MC · Max Sharpe · Kovarianz",
            },
        },
    },
    "it": {
        "win_title": "Finance Portfolio Suite",
        "header_title": "Finance Portfolio Suite",
        "header_subtitle": "Suite finanziaria modulare · Esecuzione isolata per processo indipendente",
        "active_badge": "{n} MODULI ATTIVI",
        "lbl_lang": "Lingua:",
        "section_available": "Moduli disponibili",
        "btn_open": "Apri modulo  →",
        "footer_note": "Ogni modulo viene eseguito in un processo separato con directory locale.",
        "status_ready": "Pronto · Seleziona un modulo per iniziare.",
        "status_opened": "Aperto [{hora}] · {title} (PID {pid})",
        "status_missing": "Errore · File mancante: {fname}",
        "status_launch_err": "Errore all'avvio di {title}",
        "err_missing_title": "File non trovato",
        "err_missing_body": "Script del modulo '{title}' non trovato.\n\nPercorso atteso:\n{path}",
        "err_launch_title": "Errore di avvio",
        "err_launch_body": "Impossibile avviare '{title}'.\n\nDettaglio:\n{err}",
        "modules": {
            "biblioteca_financiera": {
                "category": "DIAGNOSTICA & DATI",
                "title": "Biblioteca e Diagnostica Finanziaria",
                "description": (
                    "Consulta bilanci storici, analisi orizzontale/verticale "
                    "e confronti settoriali tra aziende."
                ),
                "bullets": (
                    "Bilanci, indici finanziari e diagnostica di settore",
                    "Prezzi storici 5A, EDA quantitativa e calcolo Beta",
                    "Serie storiche dinamiche ed esportazione Excel",
                ),
                "highlights": "Orizzontale · Verticale · Indici · Serie 5A",
            },
            "valoracion_empresarial": {
                "category": "VALUTAZIONE & SIMULAZIONE",
                "title": "Valutazione e Simulazione Aziendale",
                "description": (
                    "Modella flussi di cassa prospettici, budget operativi e valutazione "
                    "aziendale su più scenari."
                ),
                "bullets": (
                    "Flussi prospettici, VAN, TIR e WACC / CAPM",
                    "Dashboard BI con 51 KPI finanziari e punto di pareggio",
                    "Sensitività, scenari e simulazione Monte Carlo",
                ),
                "highlights": "Flussi · VAN / TIR · 51 KPI · Scenari",
            },
            "portafolio_markowitz": {
                "category": "PORTAFOGLIO & RISCHIO",
                "title": "Portafoglio di Markowitz",
                "description": (
                    "Ottimizza portafogli media-varianza, traccia la frontiera efficiente "
                    "e simula in pochi secondi."
                ),
                "bullets": (
                    "Simulatore vettoriale da 5.000+ portafogli Monte Carlo",
                    "Varianza minima, Max Sharpe (CAL) e target r*",
                    "Covarianza, correlazione, pesi Wi e backtest Base 100",
                ),
                "highlights": "Frontiera · 5.000 MC · Max Sharpe · Covarianza",
            },
        },
    },
    "ja": {
        "win_title": "Finance Portfolio Suite",
        "header_title": "Finance Portfolio Suite",
        "header_subtitle": "モジュラー金融スイート · 独立プロセスによる安全な分離実行",
        "active_badge": "{n} 有効モジュール",
        "lbl_lang": "言語:",
        "section_available": "利用可能なモジュール",
        "btn_open": "モジュールを開く  →",
        "footer_note": "各モジュールはローカル作業ディレクトリ付きで独立プロセスとして起動します。",
        "status_ready": "準備完了 · 起動するモジュールを選択してください。",
        "status_opened": "起動済 [{hora}] · {title} (PID {pid})",
        "status_missing": "エラー · ファイル不足: {fname}",
        "status_launch_err": "{title} の起動に失敗しました",
        "err_missing_title": "ファイルが見つかりません",
        "err_missing_body": "モジュール '{title}' のスクリプトが見つかりません。\n\n想定パス:\n{path}",
        "err_launch_title": "起動エラー",
        "err_launch_body": "モジュール '{title}' を起動できませんでした。\n\n詳細:\n{err}",
        "modules": {
            "biblioteca_financiera": {
                "category": "財務診断 & データ",
                "title": "財務ライブラリ & 診断",
                "description": (
                    "過去の財務諸表、水平・垂直分析、業界別の比較ベンチマークを"
                    "高速に分析します。"
                ),
                "bullets": (
                    "財務諸表・各種財務比率・業界比較診断",
                    "5年株価データ・定量EDA分析・Beta/CAPM算出",
                    "動的な時系列チャート＆Excelエクスポート",
                ),
                "highlights": "水平分析 · 垂直分析 · 財務比率 · 5年時系列",
            },
            "valoracion_empresarial": {
                "category": "企業価値評価 & シミュレーション",
                "title": "企業価値評価 & シミュレーション",
                "description": (
                    "予測キャッシュフロー、マスター予算、複数シナリオでの企業価値評価を"
                    "統合モデル化します。"
                ),
                "bullets": (
                    "予測CF・NPV・IRR・WACC / CAPM 算出",
                    "51項目の財務KPIダッシュボード＆損益分岐点",
                    "感応度分析・シナリオ比較・モンテカルロ試行",
                ),
                "highlights": "CF予測 · NPV / IRR · 51 KPI · シナリオ",
            },
            "portafolio_markowitz": {
                "category": "ポートフォリオ & リスク",
                "title": "マーコウィッツ・ポートフォリオ",
                "description": (
                    "平均分散ポートフォリオ最適化、有効フロンティア描画、大規模試行を"
                    "数秒で実行します。"
                ),
                "bullets": (
                    "高速ベクトル化 5,000+ モンテカルロ・シミュレーター",
                    "最小分散・最大シャープ (CAL)・目標r*最適化",
                    "共分散・相関行列・手動配分Wi・指数100バックテスト",
                ),
                "highlights": "フロンティア · 5,000試行 · 最大シャープ · 共分散",
            },
        },
    },
    "zh": {
        "win_title": "Finance Portfolio Suite",
        "header_title": "Finance Portfolio Suite",
        "header_subtitle": "模块化金融分析套件 · 各应用独立进程隔离运行",
        "active_badge": "{n} 个已启用模块",
        "lbl_lang": "语言:",
        "section_available": "可用模块",
        "btn_open": "打开模块  →",
        "footer_note": "每个模块都在各自的独立进程和本地工作目录中运行。",
        "status_ready": "就绪 · 请选择要启动的模块。",
        "status_opened": "已启动 [{hora}] · {title} (PID {pid})",
        "status_missing": "错误 · 缺少文件: {fname}",
        "status_launch_err": "无法打开 {title}",
        "err_missing_title": "未找到文件",
        "err_missing_body": "未找到模块 '{title}' 的启动脚本。\n\n预期路径:\n{path}",
        "err_launch_title": "启动错误",
        "err_launch_body": "无法启动模块 '{title}'。\n\n详细信息:\n{err}",
        "modules": {
            "biblioteca_financiera": {
                "category": "财务诊断与数据",
                "title": "财务库与诊断分析",
                "description": (
                    "查询历史财务报表，开展水平与垂直结构分析，并对比同行业"
                    "核心财务指标。"
                ),
                "bullets": (
                    "三大财务报表、财务比率与行业横向诊断",
                    "5年历史行情、探索性统计 (EDA) 与 Beta 计算",
                    "动态时间序列对比及 Excel 报表导出",
                ),
                "highlights": "水平分析 · 垂直分析 · 比率 · 5年序列",
            },
            "valoracion_empresarial": {
                "category": "企业估值与模拟",
                "title": "企业估值与经营模拟",
                "description": (
                    "构建预测现金流与主预算模型，在多情景与敏感性框架下完成"
                    "企业价值评估。"
                ),
                "bullets": (
                    "预测自由现金流、NPV、IRR 与 WACC / CAPM",
                    "51项核心财务 KPI 看板与盈亏平衡点测算",
                    "敏感性矩阵、多情景对比与蒙特卡洛模拟",
                ),
                "highlights": "现金流 · NPV / IRR · 51 KPI · 多情景",
            },
            "portafolio_markowitz": {
                "category": "投资组合与风险",
                "title": "马科维茨投资组合",
                "description": (
                    "执行均值-方差组合优化、绘制有效前沿，并在数秒内完成大规模"
                    "蒙特卡洛随机模拟。"
                ),
                "bullets": (
                    "向量化 5,000+ 蒙特卡洛投资组合模拟器",
                    "最小方差、最大夏普比率 (CAL) 与目标收益 r*",
                    "协方差矩阵、相关热力图、权重 Wi 与基数100回测",
                ),
                "highlights": "有效前沿 · 5,000模拟 · 最大夏普 · 协方差",
            },
        },
    },
}


def tr(lang_name: str, key: str, **kwargs: Any) -> Any:
    """Retorna el texto localizado para el idioma elegido."""
    code = UI_LANGUAGES.get(lang_name, "es")
    val = SUITE_STRINGS.get(code, SUITE_STRINGS["es"]).get(key, SUITE_STRINGS["es"].get(key, key))
    if isinstance(val, str) and kwargs:
        try:
            return val.format(**kwargs)
        except Exception:
            return val
    return val


def tr_module(lang_name: str, mod_key: str) -> Dict[str, Any]:
    """Retorna los textos localizados de una tarjeta de módulo."""
    code = UI_LANGUAGES.get(lang_name, "es")
    mods = SUITE_STRINGS.get(code, SUITE_STRINGS["es"]).get("modules", {})
    if mod_key in mods:
        return mods[mod_key]
    return SUITE_STRINGS["es"]["modules"][mod_key]
