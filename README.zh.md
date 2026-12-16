# Finance Portfolio Suite

[English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

基于 Python 和 Tkinter（`main.py`）构建的模块化桌面金融分析套件，集成财务报表诊断、企业估值建模与马科维茨投资组合优化三大模块；启动器与所有子应用均原生支持 **8 种语言** 实时切换。

## 项目定位

**Finance Portfolio Suite** 将三款独立的桌面金融工具统一在现代深色启动器下，每个模块通过 `subprocess.Popen` 在独立进程与本地工作目录中隔离运行，完整保留各自的 JSON 缓存、核心算法和 Matplotlib 交互图表。

## 核心功能

* **8语言模块化启动器（`main.py` + `suite_i18n.py`）：** 深色卡片界面（`#0f172a` / `#1e293b`）、核心特性要点展示，以及保存在 `.suite_ui_prefs.json` 的 **8语言** 实时切换（`Español`, `English`, `Português`, `Français`, `Deutsch`, `Italiano`, `日本語`, `简体中文`）。
* **模块 1 — 财务库与诊断分析（`Financial_Library.py`）：** 本地缓存财报浏览（`financial_cache.json`）、水平/垂直结构与财务比率分析、行业横向对比、11页动态时间序列、5年周线行情（`precios_investing_5y.json`）、探索性统计（EDA）、Beta/CAPM 与 Ollama 智能导览助手。
* **模块 2 — 企业估值与经营模拟（`desktop_app.py`）：** 主预算编制、五年预测现金流、NPV、IRR、WACC/CAPM、盈亏平衡点、**51项 KPI 商业智能看板**、敏感性矩阵、多情景与蒙特卡洛估值。
* **模块 3 — 马科维茨投资组合（`markowitz_app.py`）：** 均值-方差优化器（`numpy` KKT-ADMM 算法及允许做空解析解）、**5,000+ 向量化蒙特卡洛组合模拟**、有效前沿与资本配置线（CAL / 最大夏普）、最小方差组合、目标收益 `r*`、权重 `Wi` 交互滑块、基数100历史回测及 `.xlsx` 导出。

## 项目结构

```text
portafolio/
├── main.py                                       # 8语言 Tkinter 套件启动器（3个模块卡片）
├── suite_i18n.py                                 # 启动器多语言字典与偏好持久化
├── run_suite.bat                                 # Windows 一键启动脚本
├── requirements.txt                              # 共享 Python 依赖清单
├── .gitignore                                    # 忽略 .venv、__pycache__、本地偏好与导出文件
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

## 系统架构

```mermaid
flowchart LR
    U["用户 (8语言界面)"] --> L["main.py - FinancePortfolioSuiteApp"]
    L --> I18N["suite_i18n.py"]
    L -->|"subprocess.Popen (cwd)"| M1["Financial_Library.py"]
    L -->|"subprocess.Popen (cwd)"| M2["desktop_app.py + engine/"]
    L -->|"subprocess.Popen (cwd)"| M3["markowitz_app.py + markowitz_engine.py"]
    M1 --> CACHE[("financial_cache.json / precios_investing_5y.json")]
    M2 -->|"library_connector"| CACHE
    M3 -->|"金融库 / yfinance / Excel"| EX["交互式图表与 Excel (.xlsx)"]
```

## 安装与运行

```powershell
pip install -r requirements.txt
python main.py
```
