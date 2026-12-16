"""Read-only connector to Financial Library Pro cache (financial_cache.json + precios_investing_5y.json)."""

from __future__ import annotations

from dataclasses import dataclass
import json
import math
from pathlib import Path
import re
from typing import Any

import numpy as np

from engine.schemas import ModeloFinancieroInputs

LIBRARY_DIR = Path(r"C:\Users\mlope\Desktop\SOLUCIONES\GITHUB")
CACHE_PATH = LIBRARY_DIR / "financial_cache.json"
PRICES_PATH = LIBRARY_DIR / "precios_investing_5y.json"

TICKER_ALIASES: dict[str, str] = {
    "GOOGLE": "GOOGL",
    "APPLE": "AAPL",
    "TESLA": "TSLA",
    "AMAZON": "AMZN",
    "NVDIA": "NVDA",
    "UPWORK": "UPWK",
    "AIRBNB": "ABNB",
    "BOOKING": "BKNG",
    "EXPEDIA": "EXPE",
}

METRICS_META: list[tuple[str, str | None]] = [
    ("ESTADO DE SITUACIÓN FINANCIERA", None),
    ("Activo total", "money"),
    ("Activos circulantes", "money"),
    ("Activos no circulantes", "money"),
    ("Capital contable", "money"),
    ("Utilidades retenidas", "money"),
    ("Pasivos totales (calculado)", "money"),
    ("Pasivos no circulantes", "money"),
    ("Pasivos circulantes (calculado)", "money"),
    ("Deuda financiera circulante", "money"),
    ("Deuda financiera no circulante", "money"),
    ("Capitalización total (fila 135)", "money"),
    ("", None),
    ("ESTADO DE RESULTADOS", None),
    ("Ingresos operativos", "money"),
    ("Utilidad bruta", "money"),
    ("Utilidad operativa", "money"),
    ("Utilidad antes de impuestos", "money"),
    ("Utilidad neta", "money"),
    ("UPA", "money_small"),
    ("Ingreso financiero", "money"),
    ("Gastos financieros", "money"),
    ("EBITDA", "money"),
    ("", None),
    ("FLUJO DE EFECTIVO", None),
    ("CFO - Flujo operativo", "money"),
    ("CFI - Flujo de inversión", "money"),
    ("CFF - Flujo de financiación", "money"),
]

BENCHMARK_INFO: dict[str, str] = {
    "US500": "S&P 500",
    "QQQ": "Nasdaq 100",
    "SPY": "SPDR S&P 500",
    "PORTFOLIO": "Portafolio Biblioteca (Equiponderado)",
}

DAMODARAN_PRESETS: dict[str, dict[str, Any]] = {
    "Hist. Geom. (1928-2025)": {"rf": 0.0453, "rm": 0.1002, "nota": "10Y T.Bond & S&P 500 Geom."},
    "Hist. Aritm. (1928-2025)": {"rf": 0.0482, "rm": 0.1186, "nota": "10Y T.Bond & S&P 500 Aritm."},
    "Actual Ene-2026 (Implícito)": {"rf": 0.0418, "rm": 0.0841, "nota": "T.Bond 4.18% + ERP 4.23%"},
}

SERIES_COLORS: list[str] = [
    "#38BDF8", "#10B981", "#F59E0B", "#EF4444", "#A78BFA", "#F472B6",
    "#34D399", "#FB923C", "#60A5FA", "#FBBF24", "#C084FC", "#2DD4BF",
    "#FB7185", "#A3E635", "#818CF8", "#E879F9",
]


def canonical_ticker(company_name: str) -> str:
    name = str(company_name or "").strip().upper()
    m = re.match(r"^FINANCIEROS_+([A-Z0-9.\-]+?)(?:_+\d+)?$", name)
    if m:
        name = m.group(1)
    return TICKER_ALIASES.get(name, name)


def safe_div(a: float | None, b: float | None) -> float | None:
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and b != 0:
        return float(a) / float(b)
    return None


def _is_num(x: Any) -> bool:
    return isinstance(x, (int, float)) and not (isinstance(x, float) and math.isnan(x))


def _avg(xs: list[Any]) -> float | None:
    vals = [float(x) for x in xs if _is_num(x)]
    return sum(vals) / len(vals) if vals else None


def ratio_definitions(d: dict[str, list[Any]], i: int) -> list[tuple[str, float | None, str]]:
    def g(name: str) -> float | None:
        vals = d.get(name, [])
        v = vals[i] if i < len(vals) else None
        return float(v) if _is_num(v) else None

    assets, equity = g("Activo total"), g("Capital contable")
    current_assets, current_liab = g("Activos circulantes"), g("Pasivos circulantes (calculado)")
    short_debt, long_debt = g("Deuda financiera circulante"), g("Deuda financiera no circulante")
    total_liab = g("Pasivos totales (calculado)")
    revenue, gross = g("Ingresos operativos"), g("Utilidad bruta")
    op_income, net_income, ebitda = g("Utilidad operativa"), g("Utilidad neta"), g("EBITDA")
    fin_exp, cfo = g("Gastos financieros"), g("CFO - Flujo operativo")
    market_cap = g("Capitalización total (fila 135)")

    total_debt = (short_debt + long_debt) if short_debt is not None and long_debt is not None else None

    def avg_bal(name: str) -> float | None:
        vals = d.get(name, [])
        if i > 0 and i < len(vals) and _is_num(vals[i]) and _is_num(vals[i - 1]):
            return (float(vals[i]) + float(vals[i - 1])) / 2.0
        return None

    sd0, ld0 = avg_bal("Deuda financiera circulante"), avg_bal("Deuda financiera no circulante")
    avg_debt = (sd0 + ld0) if (sd0 is not None and ld0 is not None) else None
    avg_equity = avg_bal("Capital contable")
    avg_assets = avg_bal("Activo total")
    invested_capital = (equity + total_debt) if equity is not None and total_debt is not None else None

    return [
        ("Liquidez corriente", safe_div(current_assets, current_liab), "x"),
        ("Capital de trabajo", (current_assets - current_liab) if current_assets is not None and current_liab is not None else None, "$"),
        ("D/E (deuda financiera / patrimonio)", safe_div(total_debt, equity), "x"),
        ("Endeudamiento a corto plazo", safe_div(short_debt, equity), "x"),
        ("Endeudamiento a largo plazo", safe_div(long_debt, equity), "x"),
        ("Índice de endeudamiento (pasivos / activos)", safe_div(total_liab, assets), "%"),
        ("Multiplicador de capital (activos / patrimonio)", safe_div(assets, equity), "x"),
        ("Costo de la deuda", safe_div(fin_exp, avg_debt), "%"),
        ("Margen bruto", safe_div(gross, revenue), "%"),
        ("Margen operativo", safe_div(op_income, revenue), "%"),
        ("Margen EBITDA", safe_div(ebitda, revenue), "%"),
        ("Margen neto", safe_div(net_income, revenue), "%"),
        ("ROI (utilidad operativa / capital invertido)", safe_div(op_income, invested_capital), "%"),
        ("ROE (utilidad neta / patrimonio promedio)", safe_div(net_income, avg_equity), "%"),
        ("Rotación de activos (ventas / activos promedio)", safe_div(revenue, avg_assets), "x"),
        ("Múltiplo de ventas (capitalización / ventas)", safe_div(market_cap, revenue), "x"),
        ("Múltiplo de utilidad (capitalización / utilidad neta)", safe_div(market_cap, net_income), "x"),
        ("Múltiplo de flujo operativo (capitalización / CFO)", safe_div(market_cap, cfo), "x"),
    ]


# ---------------------------------------------------------------------------
# Price / EDA / Beta calculations
# ---------------------------------------------------------------------------
def extract_weekly_returns(rows: list[dict[str, Any]]) -> tuple[list[tuple[str, float]], list[tuple[str, float, float]]]:
    valid = [
        (str(r.get("date", ""))[:10], float(r["close"]))
        for r in (rows or [])
        if r.get("date") and _is_num(r.get("close")) and float(r["close"]) > 0
    ]
    valid.sort(key=lambda x: x[0])
    rets: list[tuple[str, float, float]] = []
    for i in range(1, len(valid)):
        _, p_prev = valid[i - 1]
        d_cur, p_cur = valid[i]
        if p_prev > 0:
            rets.append((d_cur, p_cur, p_cur / p_prev - 1.0))
    return valid, rets


def build_benchmark_returns(
    prices_map: dict[str, Any], bench_code: str, company_symbols: list[str] | None = None
) -> tuple[dict[str, float], str]:
    if bench_code in ("US500", "SPY", "QQQ"):
        entry = prices_map.get(bench_code, {})
        _, rets = extract_weekly_returns(entry.get("rows", []))
        if rets:
            return {d: r for d, _, r in rets}, f"{bench_code} ({BENCHMARK_INFO.get(bench_code, bench_code)})"

    by_date: dict[str, list[float]] = {}
    syms = company_symbols or [k for k in prices_map if k not in ("US500", "SPY", "QQQ")]
    for sym in syms:
        _, rets = extract_weekly_returns(prices_map.get(sym, {}).get("rows", []))
        for d, _, r in rets:
            by_date.setdefault(d, []).append(r)
    return {d: sum(vs) / len(vs) for d, vs in by_date.items() if vs}, "Portafolio Biblioteca (Equiponderado)"


def compute_period_stats(
    rows: list[dict[str, Any]],
    bench_ret_map: dict[str, float] | None = None,
    year_filter: str | None = None,
    rf_annual: float = 0.0453,
    rm_annual: float = 0.1002,
) -> dict[str, Any] | None:
    valid_prices, all_rets = extract_weekly_returns(rows)
    if year_filter and str(year_filter).isdigit():
        yr = str(year_filter)
        rets_sel = [(d, p, r) for d, p, r in all_rets if d.startswith(yr)]
        prices_yr = [(d, p) for d, p in valid_prices if d.startswith(yr)]
        prev_prices = [(d, p) for d, p in valid_prices if d < f"{yr}-01-01"]
        p_start = prev_prices[-1][1] if prev_prices else (prices_yr[0][1] if prices_yr else None)
        p_end = prices_yr[-1][1] if prices_yr else (rets_sel[-1][1] if rets_sel else None)
    else:
        rets_sel = all_rets
        p_start = valid_prices[0][1] if valid_prices else None
        p_end = valid_prices[-1][1] if valid_prices else None

    n = len(rets_sel)
    if n == 0:
        return None

    dates_r = [d for d, _, _ in rets_sel]
    r_vals = [r for _, _, r in rets_sel]
    arr = np.asarray(r_vals, dtype=float)
    cum_curve = np.cumprod(1.0 + arr)
    cum_ret = float(cum_curve[-1] - 1.0)
    peaks = np.maximum.accumulate(np.insert(cum_curve, 0, 1.0))
    dd_curve = (np.insert(cum_curve, 0, 1.0) / peaks) - 1.0
    max_dd = float(np.min(dd_curve))
    mean_w = float(np.mean(arr))
    med_w = float(np.median(arr))
    std_w = float(np.std(arr, ddof=1)) if n >= 2 else 0.0
    var_95 = float(np.percentile(arr, 5))
    skew = float(np.mean(((arr - mean_w) / std_w) ** 3)) if std_w > 1e-12 and n >= 3 else 0.0
    kurt = float(np.mean(((arr - mean_w) / std_w) ** 4) - 3.0) if std_w > 1e-12 and n >= 3 else 0.0

    mean_ann = mean_w * 52.0
    vol_ann = std_w * math.sqrt(52.0)
    cagr = ((1.0 + cum_ret) ** (52.0 / n) - 1.0) if (1.0 + cum_ret) > 0 and n >= 4 else None
    ret_ref = cagr if cagr is not None else mean_ann
    sharpe = ((ret_ref - rf_annual) / vol_ann) if vol_ann > 1e-12 else None

    beta = alpha_ann = corr = r2 = capm_ke = alpha_jensen = treynor = None
    aligned_m: list[float] = []
    aligned_a: list[float] = []
    if bench_ret_map:
        for d, r_a in zip(dates_r, r_vals):
            r_m = bench_ret_map.get(d)
            if r_m is not None:
                aligned_m.append(r_m)
                aligned_a.append(r_a)
        if len(aligned_m) >= 6:
            ma = sum(aligned_a) / len(aligned_a)
            mm = sum(aligned_m) / len(aligned_m)
            var_m = sum((x - mm) ** 2 for x in aligned_m) / (len(aligned_m) - 1)
            var_a = sum((x - ma) ** 2 for x in aligned_a) / (len(aligned_a) - 1)
            cov_am = sum((xa - ma) * (xm - mm) for xa, xm in zip(aligned_a, aligned_m)) / (len(aligned_a) - 1)
            if var_m > 1e-12:
                beta = cov_am / var_m
                alpha_ann = (ma - beta * mm) * 52.0
                capm_ke = rf_annual + beta * (rm_annual - rf_annual)
                alpha_jensen = ret_ref - capm_ke
                if abs(beta) > 0.05:
                    treynor = (ret_ref - rf_annual) / beta
                if var_a > 1e-12:
                    corr = cov_am / math.sqrt(var_a * var_m)
                    r2 = corr ** 2

    return {
        "n_weeks": n,
        "price_start": p_start,
        "price_end": p_end,
        "cum_return": cum_ret,
        "cagr": cagr,
        "ret_ann_ref": ret_ref,
        "mean_weekly": mean_w,
        "mean_annual": mean_ann,
        "median_weekly": med_w,
        "std_weekly": std_w,
        "vol_annual": vol_ann,
        "min_weekly": float(np.min(arr)),
        "max_weekly": float(np.max(arr)),
        "skew": skew,
        "kurtosis": kurt,
        "var_95": var_95,
        "max_drawdown": max_dd,
        "sharpe": sharpe,
        "beta": beta,
        "alpha_annual": alpha_ann,
        "capm_ke": capm_ke,
        "alpha_jensen": alpha_jensen,
        "treynor": treynor,
        "corr": corr,
        "r2": r2,
        "dates": dates_r,
        "returns": r_vals,
        "cum_curve": (cum_curve - 1.0).tolist(),
        "dd_curve": dd_curve[1:].tolist(),
        "aligned_m": aligned_m,
        "aligned_a": aligned_a,
    }


def compute_company_annual_eda(
    rows: list[dict[str, Any]],
    bench_ret_map: dict[str, float] | None = None,
    rf_annual: float = 0.0453,
    rm_annual: float = 0.1002,
) -> list[tuple[str, dict[str, Any]]]:
    _, all_rets = extract_weekly_returns(rows)
    years = sorted({d[:4] for d, _, _ in all_rets})
    out: list[tuple[str, dict[str, Any]]] = []
    for yr in years:
        st = compute_period_stats(rows, bench_ret_map=bench_ret_map, year_filter=yr, rf_annual=rf_annual, rm_annual=rm_annual)
        if st and st["n_weeks"] >= 2:
            out.append((yr, st))
    full = compute_period_stats(rows, bench_ret_map=bench_ret_map, year_filter=None, rf_annual=rf_annual, rm_annual=rm_annual)
    if full:
        out.append(("COMPLETO (5A)", full))
    return out


def compute_correlation_matrix(
    prices_map: dict[str, Any],
    tickers: list[str],
    year_filter: str | None = None,
    bench_code: str | None = None,
) -> tuple[list[str], list[list[float | None]]]:
    series: dict[str, dict[str, float]] = {}
    ordered = list(tickers)
    if bench_code and bench_code in prices_map and bench_code not in ordered:
        ordered.append(bench_code)
    for t in ordered:
        _, rets = extract_weekly_returns(prices_map.get(t, {}).get("rows", []))
        if year_filter and str(year_filter).isdigit():
            rets = [(d, p, r) for d, p, r in rets if d.startswith(str(year_filter))]
        if len(rets) >= 6:
            series[t] = {d: r for d, _, r in rets}

    labels = list(series.keys())
    n = len(labels)
    mat: list[list[float | None]] = [[None] * n for _ in range(n)]
    for i in range(n):
        mat[i][i] = 1.0
        si = series[labels[i]]
        for j in range(i + 1, n):
            sj = series[labels[j]]
            common = [d for d in si if d in sj]
            if len(common) >= 6:
                xs = [si[d] for d in common]
                ys = [sj[d] for d in common]
                mx, my = sum(xs) / len(xs), sum(ys) / len(ys)
                vx = sum((a - mx) ** 2 for a in xs)
                vy = sum((b - my) ** 2 for b in ys)
                if vx > 1e-12 and vy > 1e-12:
                    c = sum((a - mx) * (b - my) for a, b in zip(xs, ys)) / math.sqrt(vx * vy)
                    mat[i][j] = mat[j][i] = c
    return labels, mat


# ---------------------------------------------------------------------------
# Library Loader & Outputs / Simulator Reference Builder
# ---------------------------------------------------------------------------
@dataclass
class LibraryCompanyItem:
    group: str
    company_name: str
    ticker: str
    periods: list[str]
    data: dict[str, list[Any]]

    @property
    def label(self) -> str:
        return f"{self.ticker} · {self.company_name} ({self.group})"


class FinancialLibraryRepository:
    """Loads Financial Library Pro caches in read-only mode."""

    def __init__(
        self,
        cache_path: Path = CACHE_PATH,
        prices_path: Path = PRICES_PATH,
    ) -> None:
        self.cache_path = cache_path
        self.prices_path = prices_path
        self.cache_raw: dict[str, Any] = {}
        self.prices_raw: dict[str, Any] = {}
        self.items: list[LibraryCompanyItem] = []
        self.reload()

    def reload(self) -> None:
        self.items = []
        try:
            if self.cache_path.is_file():
                self.cache_raw = json.loads(self.cache_path.read_text(encoding="utf-8"))
            else:
                self.cache_raw = {"groups": {}}
        except OSError:
            self.cache_raw = {"groups": {}}

        try:
            if self.prices_path.is_file():
                self.prices_raw = json.loads(self.prices_path.read_text(encoding="utf-8"))
            else:
                self.prices_raw = {"prices": {}}
        except OSError:
            self.prices_raw = {"prices": {}}

        for g_name, g_data in self.cache_raw.get("groups", {}).items():
            tabs = g_data.get("tabs") or list(g_data.get("companies", {}).keys())
            cos = g_data.get("companies", {})
            for cname in tabs:
                entry = cos.get(cname)
                if not entry:
                    continue
                self.items.append(
                    LibraryCompanyItem(
                        group=g_name,
                        company_name=cname,
                        ticker=canonical_ticker(cname),
                        periods=list(entry.get("periods", [])),
                        data=dict(entry.get("data", {})),
                    )
                )

    def groups(self) -> list[str]:
        return list(self.cache_raw.get("groups", {}).keys())

    def prices_map(self) -> dict[str, Any]:
        return self.prices_raw.get("prices", {})

    def unique_tickers(self) -> list[str]:
        seen: list[str] = []
        for it in self.items:
            if it.ticker not in seen:
                seen.append(it.ticker)
        return seen

    def find_by_ticker(self, ticker: str, preferred_group: str | None = None) -> LibraryCompanyItem | None:
        t = canonical_ticker(ticker)
        matches = [it for it in self.items if it.ticker == t]
        if not matches:
            return None
        if preferred_group:
            for m in matches:
                if m.group == preferred_group:
                    return m
        return matches[0]

    def items_for_group(self, group: str) -> list[LibraryCompanyItem]:
        if group == "Todas":
            # Deduplicate by ticker preserving first appearance
            seen: set[str] = set()
            out: list[LibraryCompanyItem] = []
            for it in self.items:
                if it.ticker not in seen:
                    seen.add(it.ticker)
                    out.append(it)
            return out
        return [it for it in self.items if it.group == group]


def compute_company_outputs(item: LibraryCompanyItem) -> list[tuple[str, str, float | None, str]]:
    """Compute exact Financial_Library.py OUTPUTS FINANCIEROS (Horizontal, Vertical, Ratios means)."""
    d = item.data
    n = len(item.periods)
    out: list[tuple[str, str, float | None, str]] = []

    # 1. Media horizontal
    for label, kind in METRICS_META:
        if kind is None:
            continue
        vals = d.get(label, [])
        changes: list[float] = []
        for i in range(1, min(n, len(vals))):
            prev, cur = vals[i - 1], vals[i]
            if _is_num(cur) and _is_num(prev) and prev != 0:
                changes.append(float(cur) / float(prev) - 1.0)
        out.append(("Media horizontal", label, _avg(changes), "%"))

    # 2. Media vertical
    v_groups = {
        "Activo total": [
            "Activos circulantes", "Activos no circulantes", "Capital contable", "Utilidades retenidas",
            "Pasivos totales (calculado)", "Pasivos circulantes (calculado)", "Pasivos no circulantes",
            "Deuda financiera circulante", "Deuda financiera no circulante", "Capitalización total (fila 135)",
        ],
        "Ingresos operativos": [
            "Utilidad bruta", "Utilidad operativa", "Utilidad antes de impuestos",
            "Utilidad neta", "Ingreso financiero", "Gastos financieros", "EBITDA",
        ],
    }
    for base, labels in v_groups.items():
        bvals = d.get(base, [])
        for label in labels:
            vals = d.get(label, [])
            pcts = [
                float(vals[i]) / float(bvals[i])
                for i in range(min(n, len(vals), len(bvals)))
                if _is_num(vals[i]) and _is_num(bvals[i]) and bvals[i] != 0
            ]
            out.append((f"Media vertical ({base})", label, _avg(pcts), "%"))

    # 3. Media ratios
    all_r = [ratio_definitions(d, i) for i in range(n)] or [ratio_definitions(d, 0)]
    for r_idx, (label, _, unit) in enumerate(all_r[0]):
        mean_r = _avg([row[r_idx][1] for row in all_r])
        out.append(("Media ratio", label, mean_r, unit))

    return out


def _latest_valid(vals: list[Any]) -> float | None:
    for v in reversed(vals or []):
        if _is_num(v):
            return float(v)
    return None


def build_simulation_reference(
    repo: FinancialLibraryRepository,
    item: LibraryCompanyItem,
    bench_code: str = "US500",
    damodaran_preset: str = "Hist. Geom. (1928-2025)",
) -> dict[str, Any]:
    """Build executive reference snapshot from Library outputs + Investing 5Y EDA for simulator inputs."""
    outputs = compute_company_outputs(item)
    out_map = {(sec, name): val for sec, name, val, _ in outputs}

    d = item.data
    n = len(item.periods)

    # Effective tax rate: 1 - Utilidad neta / UAI (averaged across valid positive UAI years)
    tax_rates = [
        1.0 - float(d["Utilidad neta"][i]) / float(d["Utilidad antes de impuestos"][i])
        for i in range(min(n, len(d.get("Utilidad neta", [])), len(d.get("Utilidad antes de impuestos", []))))
        if _is_num(d["Utilidad neta"][i])
        and _is_num(d["Utilidad antes de impuestos"][i])
        and float(d["Utilidad antes de impuestos"][i]) > 0
    ]
    tax_avg = _avg([t for t in tax_rates if 0.0 <= t <= 0.60])

    # Prices & EDA
    prices_map = repo.prices_map()
    bench_ret_map, bench_label = build_benchmark_returns(prices_map, bench_code)
    damo = DAMODARAN_PRESETS.get(damodaran_preset, DAMODARAN_PRESETS["Hist. Geom. (1928-2025)"])
    px_entry = prices_map.get(item.ticker, {})
    eda_full = compute_period_stats(
        px_entry.get("rows", []),
        bench_ret_map=bench_ret_map,
        rf_annual=damo["rf"],
        rm_annual=damo["rm"],
    )

    last_close = None
    if px_entry.get("rows"):
        valid_c = [float(r["close"]) for r in px_entry["rows"] if _is_num(r.get("close"))]
        if valid_c:
            last_close = valid_c[-1]

    act_circ = _latest_valid(d.get("Activos circulantes", []))
    pas_circ = _latest_valid(d.get("Pasivos circulantes (calculado)", []))
    kt_last = (act_circ - pas_circ) if (act_circ is not None and pas_circ is not None and act_circ > pas_circ) else None
    af_no_circ = _latest_valid(d.get("Activos no circulantes", []))

    return {
        "ticker": item.ticker,
        "empresa": item.company_name,
        "sector": item.group.upper(),
        "benchmark": bench_label,
        "damodaran_preset": damodaran_preset,
        "rf": damo["rf"],
        "rm": damo["rm"],
        "precio_accion": last_close,
        "beta": eda_full.get("beta") if eda_full else None,
        "cagr_5y": eda_full.get("cagr") if eda_full else None,
        "vol_5y": eda_full.get("vol_annual") if eda_full else None,
        "capm_ke": eda_full.get("capm_ke") if eda_full else None,
        "crec_ingresos": out_map.get(("Media horizontal", "Ingresos operativos")),
        "crec_utilidad": out_map.get(("Media horizontal", "Utilidad neta")),
        "margen_bruto": out_map.get(("Media ratio", "Margen bruto")),
        "margen_ebitda": out_map.get(("Media ratio", "Margen EBITDA")),
        "margen_neto": out_map.get(("Media ratio", "Margen neto")),
        "endeudamiento": out_map.get(("Media ratio", "Índice de endeudamiento (pasivos / activos)")),
        "costo_deuda": out_map.get(("Media ratio", "Costo de la deuda")),
        "ing_fin_pct": out_map.get(("Media vertical (Ingresos operativos)", "Ingreso financiero")),
        "tasa_impuestos": tax_avg,
        "roe": out_map.get(("Media ratio", "ROE (utilidad neta / patrimonio promedio)")),
        "roi": out_map.get(("Media ratio", "ROI (utilidad operativa / capital invertido)")),
        "per_hist": out_map.get(("Media ratio", "Múltiplo de utilidad (capitalización / utilidad neta)")),
        "p_ventas_hist": out_map.get(("Media ratio", "Múltiplo de ventas (capitalización / ventas)")),
        "activos_no_circ": af_no_circ,
        "capital_trabajo": kt_last,
        "ultimo_ingreso": _latest_valid(d.get("Ingresos operativos", [])),
        "ultimo_ebitda": _latest_valid(d.get("EBITDA", [])),
        "ultima_utilidad": _latest_valid(d.get("Utilidad neta", [])),
        "ultimo_cfo": _latest_valid(d.get("CFO - Flujo operativo", [])),
    }


def apply_reference_to_inputs(
    base: ModeloFinancieroInputs,
    ref: dict[str, Any],
    incluir_escala_activos: bool = False,
) -> ModeloFinancieroInputs:
    """Apply Library historical outputs & market/CAPM reference onto simulator inputs."""
    cfg = base.model_copy(deep=True)
    cfg.ticket = str(ref["ticker"]).upper()
    cfg.sector = str(ref["sector"]).upper()
    cfg.escenario = "HISTORICO REF"

    if _is_num(ref.get("precio_accion")) and ref["precio_accion"] > 0:
        cfg.mercado.precio_accion_actual = round(float(ref["precio_accion"]), 2)

    if _is_num(ref.get("rf")):
        cfg.costo_capital.tasa_libre_riesgo = round(float(np.clip(ref["rf"], 0.0, 0.5)), 4)
    if _is_num(ref.get("rm")):
        cfg.costo_capital.rentabilidad_mercado = round(float(np.clip(ref["rm"], 0.0, 0.6)), 4)
    if _is_num(ref.get("beta")) and ref["beta"] > 0:
        cfg.costo_capital.beta = round(float(np.clip(ref["beta"], 0.1, 5.0)), 2)
    if _is_num(ref.get("tasa_impuestos")):
        cfg.costo_capital.tasa_impuestos = round(float(np.clip(ref["tasa_impuestos"], 0.0, 0.6)), 4)
    if _is_num(ref.get("cagr_5y")):
        cfg.costo_capital.tasa_crecimiento_anual_accion = round(float(np.clip(ref["cagr_5y"], -0.3, 0.6)), 4)

    if _is_num(ref.get("endeudamiento")):
        cfg.financiamiento.tasa_endeudamiento = round(float(np.clip(ref["endeudamiento"], 0.02, 0.90)), 4)
    if _is_num(ref.get("costo_deuda")):
        cfg.financiamiento.tasa_interes_deuda = round(float(np.clip(ref["costo_deuda"], 0.005, 0.35)), 4)

    if _is_num(ref.get("crec_ingresos")):
        # Split historical revenue growth sensibly into demand & price growth
        g_rev = float(np.clip(ref["crec_ingresos"], -0.25, 0.60))
        cfg.ventas.crecimiento_demanda = round(g_rev * 0.70, 4)
        cfg.ventas.crecimiento_ticket = round(g_rev * 0.30, 4)

    if _is_num(ref.get("ing_fin_pct")):
        cfg.ventas.ingreso_financiero_pct = round(float(np.clip(ref["ing_fin_pct"], 0.0, 0.25)), 4)

    if _is_num(ref.get("margen_bruto")):
        mb = float(np.clip(ref["margen_bruto"], 0.05, 0.95))
        cfg.costos_variables.vincular_a_ticket_pct = True
        cfg.costos_variables.porcentaje_costo_ticket = round(1.0 - mb, 4)
        cfg.costos_variables.costo_variable_por_usuario = round(
            cfg.ventas.ticket_por_usuario * cfg.costos_variables.porcentaje_costo_ticket, 2
        )

    if incluir_escala_activos:
        if _is_num(ref.get("activos_no_circ")) and ref["activos_no_circ"] > 0:
            cfg.inversion_inicial.activos_fijos = round(float(ref["activos_no_circ"]) * 0.60, 0)
            cfg.inversion_inicial.activos_intangibles = round(float(ref["activos_no_circ"]) * 0.40, 0)
        if _is_num(ref.get("capital_trabajo")) and ref["capital_trabajo"] > 0:
            cfg.inversion_inicial.capital_trabajo = round(float(ref["capital_trabajo"]), 0)
        if _is_num(ref.get("ultimo_ingreso")) and ref["ultimo_ingreso"] > 0 and cfg.ventas.ticket_por_usuario > 0:
            cfg.ventas.demanda_anual = round(float(ref["ultimo_ingreso"]) / cfg.ventas.ticket_por_usuario, 0)

    return cfg
