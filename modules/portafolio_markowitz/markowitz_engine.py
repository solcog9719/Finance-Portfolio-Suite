# -*- coding: utf-8 -*-
"""
Motor Matemático y de Datos — Portafolio de Markowitz & Simulación Monte Carlo.

Replica y extiende el modelo de optimización media-varianza (Markowitz, 1952):
- Carga desde Excel (.xlsx/.csv), Biblioteca Financiera (precios_investing_5y.json) o Yahoo Finance.
- Rendimientos simples o logarítmicos, estadísticas individuales y matrices Covarianza/Correlación.
- Simulación Monte Carlo vectorizada (5,000+ portafolios en milisegundos).
- Optimización QP exacta (con restricción w >= 0 o con ventas en corto) para:
  * Portafolio de Mínima Varianza Global (MVP)
  * Frontera Eficiente continua y portafolios de rendimiento objetivo r*
  * Portafolio de Máximo Rendimiento
  * Portafolio Tangente / Máximo Ratio de Sharpe y Línea de Asignación de Capital (CAL)
- Backtest histórico acumulado (Base 100) y exportación completa a Excel (.xlsx).
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd


PERIODS_PER_YEAR_MAP: Dict[str, float] = {
    "monthly": 12.0,
    "weekly": 52.0,
    "daily": 252.0,
}


# ---------------------------------------------------------------------------
# Dataset integrado de referencia (CAT, NFLX, XOM, WMT · 01.01.2020 - 01.05.2025)
# Permite iniciar el módulo instantáneamente con el ejemplo de clase listo para simular.
# ---------------------------------------------------------------------------
DEFAULT_BENCHMARK_DATES: List[str] = [
    "2020-01-01", "2020-02-01", "2020-03-01", "2020-04-01", "2020-05-01",
    "2020-06-01", "2020-07-01", "2020-08-01", "2020-09-01", "2020-10-01",
    "2020-11-01", "2020-12-01", "2021-01-01", "2021-02-01", "2021-03-01",
    "2021-04-01", "2021-05-01", "2021-06-01", "2021-07-01", "2021-08-01",
    "2021-09-01", "2021-10-01", "2021-11-01", "2021-12-01", "2022-01-01",
    "2022-02-01", "2022-03-01", "2022-04-01", "2022-05-01", "2022-06-01",
    "2022-07-01", "2022-08-01", "2022-09-01", "2022-10-01", "2022-11-01",
    "2022-12-01", "2023-01-01", "2023-02-01", "2023-03-01", "2023-04-01",
    "2023-05-01", "2023-06-01", "2023-07-01", "2023-08-01", "2023-09-01",
    "2023-10-01", "2023-11-01", "2023-12-01", "2024-01-01", "2024-02-01",
    "2024-03-01", "2024-04-01", "2024-05-01", "2024-06-01", "2024-07-01",
    "2024-08-01", "2024-09-01", "2024-10-01", "2024-11-01", "2024-12-01",
    "2025-01-01", "2025-02-01", "2025-03-01", "2025-04-01", "2025-05-01",
]

DEFAULT_BENCHMARK_PRICES: Dict[str, List[float]] = {
    "CAT": [
        131.35, 124.24, 116.04, 116.38, 120.13, 126.5, 132.83, 142.31, 149.15, 157.09,
        173.59, 182.02, 182.84, 215.88, 231.87, 241.12, 241.08, 217.63, 206.75, 210.87,
        191.97, 204.01, 193.36, 206.74, 201.56, 187.58, 222.82, 210.54, 215.85, 178.76,
        198.25, 184.71, 164.08, 216.46, 236.41, 239.56, 252.29, 239.55, 228.84, 218.81,
        205.74, 246.05, 265.17, 281.13, 273.0, 226.05, 250.72, 295.67, 300.31, 333.96,
        366.43, 334.57, 338.52, 333.1, 346.2, 356.1, 391.12, 376.2, 406.11, 362.76,
        371.56, 343.92, 329.8, 309.27, 323.68,
    ],
    "NFLX": [
        345.09, 369.03, 375.5, 419.85, 419.73, 455.04, 488.88, 529.56, 500.03, 475.74,
        490.7, 540.73, 532.39, 538.85, 521.66, 513.47, 502.81, 528.21, 517.57, 569.19,
        610.34, 690.31, 641.9, 602.44, 427.14, 394.52, 374.59, 190.36, 197.44, 174.87,
        224.9, 223.56, 235.44, 291.88, 305.53, 294.88, 353.86, 322.13, 345.48, 329.93,
        395.23, 440.49, 438.97, 433.68, 377.6, 411.69, 473.97, 486.88, 564.11, 602.92,
        607.33, 550.64, 641.62, 674.88, 628.35, 701.35, 709.27, 756.03, 886.81, 891.32,
        976.76, 980.56, 932.53, 1131.72, 1156.49,
    ],
    "XOM": [
        62.12, 51.44, 37.98, 46.47, 45.47, 44.72, 42.08, 39.94, 34.33, 32.62,
        38.13, 41.22, 44.84, 54.37, 55.83, 57.24, 58.37, 63.08, 57.57, 54.52,
        58.82, 64.47, 59.84, 61.19, 75.96, 78.42, 82.59, 85.25, 96.0, 85.64,
        96.93, 95.59, 87.31, 110.81, 111.34, 110.3, 116.01, 109.91, 109.66, 118.34,
        102.18, 107.25, 107.24, 111.19, 117.58, 105.85, 102.74, 99.98, 102.81, 104.52,
        116.24, 118.27, 117.26, 115.12, 118.59, 117.94, 117.22, 116.78, 117.96, 107.57,
        106.83, 111.33, 118.92, 105.63, 106.21,
    ],
    "WMT": [
        38.16, 35.89, 37.87, 40.52, 41.35, 39.93, 43.13, 46.28, 46.64, 46.25,
        50.93, 48.05, 46.83, 43.31, 45.28, 46.64, 47.34, 47.01, 47.52, 49.37,
        46.46, 49.81, 46.88, 48.23, 46.6, 45.06, 49.64, 50.99, 42.88, 40.53,
        44.02, 44.18, 43.23, 47.44, 50.81, 47.26, 47.96, 47.38, 49.15, 50.32,
        48.96, 52.39, 53.29, 54.2, 53.31, 54.47, 51.9, 52.55, 55.08, 58.61,
        60.17, 59.35, 65.76, 67.71, 68.64, 77.23, 80.75, 81.95, 92.5, 90.35,
        98.16, 98.61, 87.79, 97.25, 98.75,
    ],
}


@dataclass
class PortfolioPoint:
    """Representa un portafolio evaluado (pesos, rendimiento, riesgo y Sharpe)."""

    name: str
    weights: np.ndarray
    expected_return: float
    volatility: float
    sharpe: float


@dataclass
class MarkowitzConfig:
    """Parámetros configurables de cálculo y simulación."""

    n_simulations: int = 5000
    cov_ddof: int = 0               # 0 = COVAR Excel (N), 1 = covarianza muestral (N-1)
    std_ddof: int = 1               # 1 = DESVEST.M / STDEV.S Excel (N-1)
    return_type: str = "simple"     # "simple" | "log"
    periods_per_year: float = 12.0  # 12 mensual, 52 semanal, 252 diario
    annualize: bool = False         # False = métricas del período base; True = anualizadas
    risk_free_rate: float = 0.0033  # Tasa libre de riesgo del período base (~4% anual / 12)
    allow_short: bool = False       # False = w >= 0 (sin cortos); True = solución analítica sin límite
    n_frontier_points: int = 60
    seed: Optional[int] = 42
    target_returns: List[float] = field(default_factory=lambda: [0.018, 0.020, 0.0225])
    manual_weights: Optional[List[float]] = None


@dataclass
class MarkowitzResult:
    """Salida completa del motor Markowitz lista para UI, gráficos y exportación."""

    tickers: List[str]
    dates: List[str]
    prices_df: pd.DataFrame
    returns_df: pd.DataFrame
    mean_returns: np.ndarray        # En escala de visualización (base o anualizada)
    asset_vols: np.ndarray          # Desv. estándar individual
    asset_vols_model: np.ndarray    # sqrt(diag(cov_matrix)) usada en la frontera
    cov_matrix: np.ndarray          # Matriz de covarianza escalada
    corr_matrix: np.ndarray         # Matriz de correlación [-1, 1]
    asset_stats_df: pd.DataFrame
    mc_weights: np.ndarray          # (n_sim, n_assets)
    mc_returns: np.ndarray          # (n_sim,)
    mc_vols: np.ndarray             # (n_sim,)
    mc_sharpes: np.ndarray          # (n_sim,)
    min_var_portfolio: PortfolioPoint
    max_sharpe_portfolio: PortfolioPoint
    max_return_portfolio: PortfolioPoint
    equal_weight_portfolio: PortfolioPoint
    manual_portfolio: PortfolioPoint
    frontier_points: List[PortfolioPoint]
    target_portfolios: List[PortfolioPoint]
    cumulative_df: pd.DataFrame     # Backtest base 100 de activos y portafolios clave
    config: MarkowitzConfig


# ---------------------------------------------------------------------------
# Proyección exacta sobre el simplex y optimizador QP puro en NumPy
# ---------------------------------------------------------------------------
def project_simplex(v: np.ndarray) -> np.ndarray:
    """Proyección euclidiana exacta de v sobre {w >= 0 : sum(w) = 1}."""
    n = len(v)
    if n == 1:
        return np.array([1.0], dtype=float)
    u = np.sort(v)[::-1]
    cssv = np.cumsum(u) - 1.0
    ind = np.arange(1, n + 1, dtype=float)
    cond = u - cssv / ind > 0.0
    rho = int(np.nonzero(cond)[0][-1]) + 1
    theta = cssv[rho - 1] / float(rho)
    w = np.maximum(v - theta, 0.0)
    s = float(w.sum())
    return w / s if s > 0 else np.full(n, 1.0 / n, dtype=float)


def _solve_simplex_qp_fista(
    Q: np.ndarray,
    c: np.ndarray,
    w_init: Optional[np.ndarray] = None,
    max_iter: int = 800,
    tol: float = 1e-11,
) -> np.ndarray:
    """Minimiza 0.5 * w^T Q w + c^T w sujeto a w >= 0, sum(w) = 1."""
    n = len(c)
    Q_sym = 0.5 * (Q + Q.T)
    eigs = np.linalg.eigvalsh(Q_sym)
    L = float(max(np.max(eigs), 1e-12)) * 1.05
    inv_L = 1.0 / L

    w = project_simplex(w_init if w_init is not None else np.full(n, 1.0 / n))
    y = w.copy()
    t = 1.0

    for _ in range(max_iter):
        grad = Q_sym @ y + c
        w_next = project_simplex(y - inv_L * grad)
        diff = np.linalg.norm(w_next - w)
        t_next = 0.5 * (1.0 + np.sqrt(1.0 + 4.0 * t * t))
        y = w_next + ((t - 1.0) / t_next) * (w_next - w)
        w = w_next
        t = t_next
        if diff < tol:
            break
    return w


def solve_min_variance(
    cov: np.ndarray,
    allow_short: bool = False,
) -> np.ndarray:
    """Portafolio de Mínima Varianza Global."""
    n = cov.shape[0]
    cov_sym = 0.5 * (cov + cov.T)
    # Regularización numérica mínima solo si la matriz es casi singular
    cov_reg = cov_sym + np.eye(n) * (1e-12 * max(float(np.trace(cov_sym)) / n, 1e-12))

    if allow_short:
        ones = np.ones(n, dtype=float)
        try:
            inv_ones = np.linalg.solve(cov_reg, ones)
            w = inv_ones / float(ones @ inv_ones)
            return w
        except np.linalg.LinAlgError:
            pass

    scale = max(float(np.max(np.diag(cov_reg))), 1e-12)
    return _solve_simplex_qp_fista(cov_reg / scale, np.zeros(n, dtype=float), max_iter=1500, tol=1e-12)


def solve_target_return(
    mu: np.ndarray,
    cov: np.ndarray,
    target_return: float,
    allow_short: bool = False,
) -> Optional[np.ndarray]:
    """
    Minimiza 0.5 * w^T Cov w sujeto a w^T mu = target_return, sum(w) = 1 (y w >= 0 si no hay cortos).
    Usa solución analítica (con cortos) o ADMM con matriz KKT pre-invertida (O(n^3) una sola vez).
    Retorna None si target_return está fuera del rango alcanzable cuando allow_short=False.
    """
    n = len(mu)
    cov_sym = 0.5 * (cov + cov.T)
    diag_mean = max(float(np.trace(cov_sym)) / max(n, 1), 1e-12)
    cov_reg = cov_sym + np.eye(n) * (1e-11 * diag_mean)

    if allow_short:
        ones = np.ones(n, dtype=float)
        if np.ptp(mu) < 1e-12:
            return solve_min_variance(cov_reg, allow_short=True)
        inv_1 = np.linalg.solve(cov_reg, ones)
        inv_mu = np.linalg.solve(cov_reg, mu)
        A_val = float(ones @ inv_mu)
        B_val = float(mu @ inv_mu)
        C_val = float(ones @ inv_1)
        det = B_val * C_val - A_val * A_val
        if abs(det) < 1e-18:
            return solve_min_variance(cov_reg, allow_short=True)
        lam1 = (C_val * target_return - A_val) / det
        lam2 = (B_val - A_val * target_return) / det
        return lam1 * inv_mu + lam2 * inv_1

    r_min = float(np.min(mu))
    r_max = float(np.max(mu))
    if target_return < r_min - 1e-9 or target_return > r_max + 1e-9:
        return None
    if target_return <= r_min + 1e-10:
        w = np.zeros(n, dtype=float)
        w[int(np.argmin(mu))] = 1.0
        return w
    if target_return >= r_max - 1e-10:
        w = np.zeros(n, dtype=float)
        w[int(np.argmax(mu))] = 1.0
        return w

    # Normalizamos Cov y mu a escala O(1) para condicionamiento numérico óptimo
    mu_span = max(r_max - r_min, 1e-9)
    Q = cov_reg / diag_mean
    mu_n = (mu - r_min) / mu_span
    rt_n = (target_return - r_min) / mu_span

    A = np.vstack([np.ones(n, dtype=float), mu_n])
    b = np.array([1.0, rt_n], dtype=float)

    rho = 2.0
    KKT = np.zeros((n + 2, n + 2), dtype=float)
    KKT[:n, :n] = Q + rho * np.eye(n)
    KKT[:n, n:] = A.T
    KKT[n:, :n] = A
    KKT[n:, n:] = -1e-12 * np.eye(2)
    KKT_inv = np.linalg.inv(KKT)

    z = np.full(n, 1.0 / n, dtype=float)
    u = np.zeros(n, dtype=float)
    rhs = np.zeros(n + 2, dtype=float)
    rhs[n:] = b

    for _ in range(400):
        rhs[:n] = rho * (z - u)
        sol = KKT_inv @ rhs
        x = sol[:n]
        z_new = np.maximum(x + u, 0.0)
        u = u + (x - z_new)
        if np.linalg.norm(x - z_new) < 1e-10 and np.linalg.norm(z_new - z) < 1e-10:
            z = z_new
            break
        z = z_new

    w = np.maximum(z, 0.0)
    w[w < 1e-9] = 0.0
    s = float(w.sum())
    return w / s if s > 0 else np.full(n, 1.0 / n, dtype=float)


def _eval_portfolio(
    name: str,
    weights: np.ndarray,
    mu: np.ndarray,
    cov: np.ndarray,
    rf: float,
) -> PortfolioPoint:
    r = float(weights @ mu)
    var = max(float(weights @ cov @ weights), 0.0)
    vol = float(np.sqrt(var))
    sharpe = (r - rf) / vol if vol > 1e-12 else 0.0
    return PortfolioPoint(
        name=name,
        weights=weights.copy(),
        expected_return=r,
        volatility=vol,
        sharpe=sharpe,
    )


# ---------------------------------------------------------------------------
# Motor principal Markowitz
# ---------------------------------------------------------------------------
def compute_markowitz(
    prices_df: pd.DataFrame,
    config: Optional[MarkowitzConfig] = None,
) -> MarkowitzResult:
    """
    Ejecuta todo el pipeline Markowitz sobre un DataFrame de precios limpio:
    index = fechas ordenadas ascendentemente, columns = tickers (>= 2 activos).
    """
    if config is None:
        config = MarkowitzConfig()

    clean_df = prices_df.copy()
    clean_df = clean_df.dropna(axis=1, how="all").dropna(axis=0, how="any")
    for col in clean_df.columns:
        clean_df[col] = pd.to_numeric(clean_df[col], errors="coerce")
    clean_df = clean_df.dropna(axis=0, how="any")

    if clean_df.shape[1] < 2:
        raise ValueError("Se requieren al menos 2 activos válidos con historial común.")
    if clean_df.shape[0] < 3:
        raise ValueError("Se requieren al menos 3 observaciones de precios por activo.")

    tickers = [str(c) for c in clean_df.columns]
    n_assets = len(tickers)

    if config.return_type == "log":
        returns_df = np.log(clean_df / clean_df.shift(1)).dropna(axis=0, how="any")
    else:
        returns_df = clean_df.pct_change().dropna(axis=0, how="any")

    if returns_df.shape[0] < 2:
        raise ValueError("No hay suficientes períodos de retorno tras calcular variaciones.")

    dates = [str(idx)[:10] for idx in clean_df.index]
    ret_arr = returns_df.to_numpy(dtype=float)

    # Medias, varianzas y matrices base
    mean_base = np.mean(ret_arr, axis=0)
    std_base = np.std(ret_arr, axis=0, ddof=config.std_ddof)
    cov_base = np.cov(ret_arr, rowvar=False, ddof=config.cov_ddof)
    corr_matrix = np.corrcoef(ret_arr, rowvar=False)
    corr_matrix = np.nan_to_num(corr_matrix, nan=0.0)

    factor_r = config.periods_per_year if config.annualize else 1.0
    factor_v = np.sqrt(config.periods_per_year) if config.annualize else 1.0
    factor_cov = config.periods_per_year if config.annualize else 1.0

    mu = mean_base * factor_r
    asset_vols = std_base * factor_v
    cov = cov_base * factor_cov
    asset_vols_model = np.sqrt(np.maximum(np.diag(cov), 0.0))
    rf = config.risk_free_rate * factor_r if config.annualize else config.risk_free_rate

    # Estadísticas individuales completas por activo
    n_obs = ret_arr.shape[0]
    cum_ret = np.prod(1.0 + ret_arr, axis=0) - 1.0
    skew_vals = []
    kurt_vals = []
    for i in range(n_assets):
        x = ret_arr[:, i] - mean_base[i]
        m2 = float(np.mean(x ** 2))
        if m2 > 1e-16:
            skew_vals.append(float(np.mean(x ** 3) / (m2 ** 1.5)))
            kurt_vals.append(float(np.mean(x ** 4) / (m2 ** 2) - 3.0))
        else:
            skew_vals.append(0.0)
            kurt_vals.append(0.0)

    asset_stats_df = pd.DataFrame(
        {
            "Ticker": tickers,
            "Mean_Return": mu,
            "Volatility": asset_vols,
            "Model_Vol": asset_vols_model,
            "Sharpe": [(mu[i] - rf) / asset_vols[i] if asset_vols[i] > 1e-12 else 0.0 for i in range(n_assets)],
            "Min_Period_Ret": np.min(ret_arr, axis=0),
            "Max_Period_Ret": np.max(ret_arr, axis=0),
            "Cumulative_Ret": cum_ret,
            "Skewness": skew_vals,
            "Excess_Kurtosis": kurt_vals,
            "Last_Price": clean_df.iloc[-1].to_numpy(dtype=float),
        }
    )

    # -----------------------------------------------------------------------
    # Simulación Monte Carlo vectorizada (5,000+ portafolios en milisegundos)
    # -----------------------------------------------------------------------
    n_sim = max(100, int(config.n_simulations))
    rng = np.random.default_rng(config.seed)
    if config.allow_short:
        raw_w = rng.normal(loc=1.0 / n_assets, scale=0.65, size=(n_sim, n_assets))
        row_sums = np.sum(raw_w, axis=1, keepdims=True)
        bad = np.abs(row_sums[:, 0]) < 1e-6
        raw_w[bad] = 1.0 / n_assets
        row_sums = np.sum(raw_w, axis=1, keepdims=True)
        mc_weights = raw_w / row_sums
    else:
        # Misma lógica que Excel (=RAND() normalizado entre suma de RAND())
        raw_w = rng.uniform(0.0, 1.0, size=(n_sim, n_assets))
        mc_weights = raw_w / np.sum(raw_w, axis=1, keepdims=True)

    mc_returns = mc_weights @ mu
    mc_vars = np.maximum(np.einsum("ij,jk,ik->i", mc_weights, cov, mc_weights), 0.0)
    mc_vols = np.sqrt(mc_vars)
    mc_sharpes = np.where(mc_vols > 1e-12, (mc_returns - rf) / mc_vols, 0.0)

    # -----------------------------------------------------------------------
    # Portafolios Óptimos & Frontera Eficiente
    # -----------------------------------------------------------------------
    w_min_var = solve_min_variance(cov, allow_short=config.allow_short)
    min_var_pt = _eval_portfolio("Min Variance", w_min_var, mu, cov, rf)

    if config.allow_short:
        # Con cortos permitidos, el máximo rendimiento no es finito; tomamos 1.35 * max(mu) como referencia superior
        w_max_ret = np.zeros(n_assets, dtype=float)
        w_max_ret[int(np.argmax(mu))] = 1.0
        r_high = float(np.max(mu)) * 1.25
        w_high = solve_target_return(mu, cov, r_high, allow_short=True)
        if w_high is not None:
            max_ret_pt = _eval_portfolio("Max Target (Short)", w_high, mu, cov, rf)
        else:
            max_ret_pt = _eval_portfolio("Max Return", w_max_ret, mu, cov, rf)
    else:
        w_max_ret = np.zeros(n_assets, dtype=float)
        w_max_ret[int(np.argmax(mu))] = 1.0
        max_ret_pt = _eval_portfolio("Max Return", w_max_ret, mu, cov, rf)

    # Trazado de la Frontera Eficiente desde Mínima Varianza hasta Máximo Rendimiento
    r_start = min_var_pt.expected_return
    r_end = max_ret_pt.expected_return
    if r_end <= r_start + 1e-9:
        r_grid = np.array([r_start], dtype=float)
    else:
        r_grid = np.linspace(r_start, r_end, max(12, int(config.n_frontier_points)))

    frontier_points: List[PortfolioPoint] = [min_var_pt]
    for r_t in r_grid[1:]:
        w_t = solve_target_return(mu, cov, float(r_t), allow_short=config.allow_short)
        if w_t is not None:
            frontier_points.append(_eval_portfolio(f"r={r_t:.4f}", w_t, mu, cov, rf))

    # Portafolio de Máximo Sharpe (Tangente): maximizar Sharpe sobre la frontera + refinamiento fino
    best_pt = max(frontier_points, key=lambda p: p.sharpe)
    # Búsqueda local de refinamiento en torno al mejor Sharpe de la grilla
    idx_best = frontier_points.index(best_pt)
    if len(frontier_points) >= 3:
        lo_r = frontier_points[max(0, idx_best - 1)].expected_return
        hi_r = frontier_points[min(len(frontier_points) - 1, idx_best + 1)].expected_return
        if hi_r > lo_r + 1e-9:
            for r_fine in np.linspace(lo_r, hi_r, 35):
                w_f = solve_target_return(mu, cov, float(r_fine), allow_short=config.allow_short)
                if w_f is not None:
                    pt_f = _eval_portfolio("Max Sharpe", w_f, mu, cov, rf)
                    if pt_f.sharpe > best_pt.sharpe:
                        best_pt = pt_f
    # Compara también con el mejor de Monte Carlo por si hay empate
    mc_best_idx = int(np.argmax(mc_sharpes))
    if mc_sharpes[mc_best_idx] > best_pt.sharpe:
        best_pt = _eval_portfolio("Max Sharpe", mc_weights[mc_best_idx], mu, cov, rf)

    max_sharpe_pt = PortfolioPoint(
        name="Max Sharpe",
        weights=best_pt.weights,
        expected_return=best_pt.expected_return,
        volatility=best_pt.volatility,
        sharpe=best_pt.sharpe,
    )

    # Pesos iguales (1/N) y Portafolio Manual
    w_eq = np.full(n_assets, 1.0 / n_assets, dtype=float)
    eq_pt = _eval_portfolio("Equal Weight (1/N)", w_eq, mu, cov, rf)

    if config.manual_weights is not None and len(config.manual_weights) == n_assets:
        w_man = np.array(config.manual_weights, dtype=float)
        if not config.allow_short:
            w_man = np.maximum(w_man, 0.0)
        s_man = float(np.sum(w_man))
        w_man = w_man / s_man if abs(s_man) > 1e-9 else w_eq.copy()
    else:
        # Si hay 4 activos usa [0.20, 0.40, 0.25, 0.15] como el ejemplo de clase; si no, 1/N
        if n_assets == 4:
            w_man = np.array([0.20, 0.40, 0.25, 0.15], dtype=float)
        else:
            w_man = w_eq.copy()
    manual_pt = _eval_portfolio("Manual Portfolio", w_man, mu, cov, rf)

    # Portafolios objetivo solicitados por el usuario
    target_portfolios: List[PortfolioPoint] = []
    for rt in config.target_returns:
        rt_eval = rt * factor_r if config.annualize and abs(rt) < 0.12 else rt
        w_t = solve_target_return(mu, cov, float(rt_eval), allow_short=config.allow_short)
        if w_t is not None:
            target_portfolios.append(_eval_portfolio(f"Target {rt_eval:.2%}", w_t, mu, cov, rf))

    # -----------------------------------------------------------------------
    # Backtest Histórico Acumulado (Base 100)
    # -----------------------------------------------------------------------
    simple_ret_df = clean_df.pct_change().fillna(0.0)
    cum_data: Dict[str, np.ndarray] = {}
    ret_mat = simple_ret_df.to_numpy(dtype=float)
    for idx, t in enumerate(tickers):
        cum_data[t] = 100.0 * np.cumprod(1.0 + ret_mat[:, idx])
    cum_data["Min_Variance"] = 100.0 * np.cumprod(1.0 + (ret_mat @ min_var_pt.weights))
    cum_data["Max_Sharpe"] = 100.0 * np.cumprod(1.0 + (ret_mat @ max_sharpe_pt.weights))
    cum_data["Equal_Weight"] = 100.0 * np.cumprod(1.0 + (ret_mat @ eq_pt.weights))
    cum_data["Manual"] = 100.0 * np.cumprod(1.0 + (ret_mat @ manual_pt.weights))
    cumulative_df = pd.DataFrame(cum_data, index=clean_df.index)

    return MarkowitzResult(
        tickers=tickers,
        dates=dates,
        prices_df=clean_df,
        returns_df=returns_df,
        mean_returns=mu,
        asset_vols=asset_vols,
        asset_vols_model=asset_vols_model,
        cov_matrix=cov,
        corr_matrix=corr_matrix,
        asset_stats_df=asset_stats_df,
        mc_weights=mc_weights,
        mc_returns=mc_returns,
        mc_vols=mc_vols,
        mc_sharpes=mc_sharpes,
        min_var_portfolio=min_var_pt,
        max_sharpe_portfolio=max_sharpe_pt,
        max_return_portfolio=max_ret_pt,
        equal_weight_portfolio=eq_pt,
        manual_portfolio=manual_pt,
        frontier_points=frontier_points,
        target_portfolios=target_portfolios,
        cumulative_df=cumulative_df,
        config=config,
    )


# ---------------------------------------------------------------------------
# Cargadores de datos (Benchmark integrado, Excel/CSV, Biblioteca, Yahoo Finance)
# ---------------------------------------------------------------------------
def load_benchmark_dataset() -> Tuple[pd.DataFrame, str]:
    """Retorna el DataFrame mensual de referencia (CAT, NFLX, XOM, WMT)."""
    df = pd.DataFrame(DEFAULT_BENCHMARK_PRICES, index=pd.to_datetime(DEFAULT_BENCHMARK_DATES))
    df.index.name = "Fecha"
    return df, "monthly"


def _parse_date_series(series: pd.Series) -> pd.Series:
    """Convierte fechas DD.MM.YYYY, YYYY-MM-DD o seriales Excel a Timestamp."""
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(series, errors="coerce")
    s_str = series.astype(str).str.strip()
    # Intenta formato DD.MM.YYYY común en Investing / Europa (ej. 01.05.2025)
    parsed = pd.to_datetime(s_str, format="%d.%m.%Y", errors="coerce")
    if parsed.notna().sum() >= max(2, int(len(series) * 0.5)):
        return parsed
    parsed = pd.to_datetime(s_str, dayfirst=True, errors="coerce")
    if parsed.notna().sum() >= max(2, int(len(series) * 0.5)):
        return parsed
    return pd.to_datetime(s_str, errors="coerce")


def _infer_frequency(index: pd.DatetimeIndex) -> str:
    if len(index) < 3:
        return "monthly"
    deltas = np.diff(index.to_numpy(dtype="datetime64[D]")).astype(float)
    med = float(np.median(np.abs(deltas)))
    if med <= 3.5:
        return "daily"
    if med <= 12.0:
        return "weekly"
    return "monthly"


def load_prices_from_file(filepath: str | Path, sheet_name: Optional[str] = None) -> Tuple[pd.DataFrame, str]:
    """
    Lee una tabla de precios históricos desde .xlsx o .csv.
    Auto-detecta la columna de fecha y el bloque contiguo de columnas numéricas de activos
    (por ejemplo B3:F68 en 'Hoja1' ignorando las fórmulas/tablas auxiliares a la derecha).
    """
    path = Path(filepath)
    if not path.is_file():
        raise FileNotFoundError(f"No existe el archivo: {path}")

    if path.suffix.lower() == ".csv":
        raw = pd.read_csv(path)
        return _extract_price_table(raw)

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    target_sheet = sheet_name if sheet_name in wb.sheetnames else wb.sheetnames[0]
    ws = wb[target_sheet]

    # Leer bloque inicial buscando fila de cabecera con "Fecha" / "Date" y cortar al terminar los precios
    rows_preview: List[List[Any]] = []
    for row in ws.iter_rows(min_row=1, max_row=2500, min_col=1, max_col=40, values_only=True):
        rows_preview.append(list(row))
    wb.close()

    header_row_idx: Optional[int] = None
    date_col_idx: Optional[int] = None
    for r_idx, row in enumerate(rows_preview[:25]):
        for c_idx, val in enumerate(row):
            if val is not None and str(val).strip().lower() in {"fecha", "date", "time", "periodo", "period"}:
                header_row_idx = r_idx
                date_col_idx = c_idx
                break
        if header_row_idx is not None:
            break

    if header_row_idx is None or date_col_idx is None:
        # Fallback genérico con pandas
        raw = pd.read_excel(path, sheet_name=target_sheet)
        return _extract_price_table(raw)

    header_vals = rows_preview[header_row_idx]
    # Determinar columnas contiguas inmediatamente a la derecha de la columna Fecha que tengan título
    asset_cols: List[Tuple[int, str]] = []
    for c_idx in range(date_col_idx + 1, len(header_vals)):
        h = header_vals[c_idx]
        if h is None or str(h).strip() == "":
            if asset_cols:
                break
            continue
        col_name = str(h).strip()
        # Si ya hay un nombre repetido (en Hoja1 G3:J3 repite CAT, NFLX, XOM, WMT para retornos), cortamos!
        if any(name == col_name for _, name in asset_cols):
            break
        asset_cols.append((c_idx, col_name))

    if len(asset_cols) < 2:
        raw = pd.read_excel(path, sheet_name=target_sheet)
        return _extract_price_table(raw)

    records: List[Dict[str, Any]] = []
    for row in rows_preview[header_row_idx + 1:]:
        d_val = row[date_col_idx] if date_col_idx < len(row) else None
        if d_val is None or str(d_val).strip() == "":
            if records:
                break
            continue
        rec: Dict[str, Any] = {"Fecha": d_val}
        all_num = True
        for c_idx, name in asset_cols:
            v = row[c_idx] if c_idx < len(row) else None
            try:
                rec[name] = float(v)
            except (TypeError, ValueError):
                all_num = False
                break
        if not all_num:
            if records:
                break
            continue
        records.append(rec)

    if len(records) < 3:
        raw = pd.read_excel(path, sheet_name=target_sheet)
        return _extract_price_table(raw)

    df = pd.DataFrame(records)
    df["Fecha"] = _parse_date_series(df["Fecha"])
    df = df.dropna(subset=["Fecha"]).sort_values("Fecha").set_index("Fecha")
    freq = _infer_frequency(df.index)
    return df, freq


def _extract_price_table(raw: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    df = raw.copy().dropna(axis=1, how="all").dropna(axis=0, how="all")
    date_col = None
    for c in df.columns:
        if str(c).strip().lower() in {"fecha", "date", "time"}:
            date_col = c
            break
    if date_col is None:
        date_col = df.columns[0]
    df[date_col] = _parse_date_series(df[date_col])
    df = df.dropna(subset=[date_col]).sort_values(date_col).set_index(date_col)
    num_cols: List[Any] = []
    for c in df.columns:
        conv = pd.to_numeric(df[c], errors="coerce")
        if conv.notna().sum() >= max(3, int(len(df) * 0.6)):
            df[c] = conv
            num_cols.append(c)
    df = df[num_cols].dropna(axis=0, how="any")
    if df.shape[1] < 2:
        raise ValueError("No se encontraron al menos 2 columnas numéricas de precios.")
    return df, _infer_frequency(df.index)


def list_library_tickers(json_path: str | Path) -> List[str]:
    """Lista los símbolos disponibles en precios_investing_5y.json."""
    path = Path(json_path)
    if not path.is_file():
        return []
    data = json.loads(path.read_text(encoding="utf-8"))
    prices = data.get("prices", {})
    return sorted([str(k) for k, v in prices.items() if isinstance(v, dict) and v.get("rows")])


def load_prices_from_library(
    json_path: str | Path,
    tickers: List[str],
    resample_freq: str = "monthly",
) -> Tuple[pd.DataFrame, str]:
    """Carga series históricas desde precios_investing_5y.json de Biblioteca Financiera."""
    path = Path(json_path)
    if not path.is_file():
        raise FileNotFoundError(f"No se encontró el archivo de biblioteca: {path}")
    data = json.loads(path.read_text(encoding="utf-8"))
    prices = data.get("prices", {})

    series_map: Dict[str, pd.Series] = {}
    for t in tickers:
        entry = prices.get(t)
        if not entry or not entry.get("rows"):
            continue
        rows = entry["rows"]
        s = pd.Series(
            [float(r["close"]) for r in rows],
            index=pd.to_datetime([r["date"] for r in rows]),
            name=t,
        ).sort_index()
        s = s[~s.index.duplicated(keep="last")]
        series_map[t] = s

    if len(series_map) < 2:
        raise ValueError("Selecciona al menos 2 activos válidos de la Biblioteca.")

    df = pd.concat(series_map.values(), axis=1).sort_index()
    if resample_freq == "monthly":
        df = df.resample("MS").last().dropna(axis=0, how="any")
        return df, "monthly"
    df = df.dropna(axis=0, how="any")
    return df, "weekly"


def load_prices_from_yfinance(
    tickers: List[str],
    period: str = "5y",
    interval: str = "1mo",
) -> Tuple[pd.DataFrame, str]:
    """Descarga precios históricos ajustados desde Yahoo Finance."""
    import yfinance as yf

    clean_tickers = [t.strip().upper() for t in tickers if t.strip()]
    clean_tickers = list(dict.fromkeys(clean_tickers))
    if len(clean_tickers) < 2:
        raise ValueError("Ingresa al menos 2 tickers separados por coma (ej. CAT, NFLX, XOM, WMT).")

    raw = yf.download(
        tickers=clean_tickers,
        period=period,
        interval=interval,
        auto_adjust=True,
        progress=False,
    )
    if raw is None or raw.empty:
        raise ValueError("Yahoo Finance no devolvió datos para esos tickers.")

    if isinstance(raw.columns, pd.MultiIndex):
        if "Close" in raw.columns.get_level_values(0):
            df = raw["Close"].copy()
        else:
            df = raw.xs(raw.columns.levels[0][0], axis=1, level=0).copy()
    else:
        df = raw[["Close"]].copy()
        df.columns = clean_tickers[:1]

    # Preservar el orden solicitado por el usuario y filtrar columnas vacías
    ordered = [t for t in clean_tickers if t in df.columns]
    df = df[ordered].dropna(axis=0, how="any")
    df.index = pd.to_datetime(df.index)
    freq_map = {"1d": "daily", "1wk": "weekly", "1mo": "monthly"}
    return df, freq_map.get(interval, _infer_frequency(df.index))


# ---------------------------------------------------------------------------
# Exportación profesional a Excel (.xlsx)
# ---------------------------------------------------------------------------
def export_markowitz_excel(result: MarkowitzResult, out_path: str | Path) -> Path:
    """Exporta todo el modelo Markowitz (precios, retornos, matrices, frontera, 5000 simulaciones)."""
    path = Path(out_path)
    wb = openpyxl.Workbook()

    hdr_fill = PatternFill("solid", fgColor="0F172A")
    sub_fill = PatternFill("solid", fgColor="1E3A5F")
    hdr_font = Font(color="FFFFFF", bold=True, size=10)
    bold_font = Font(bold=True, size=10)

    def _style_header_row(ws: Any, row_idx: int, n_cols: int, fill=hdr_fill) -> None:
        for c in range(1, n_cols + 1):
            cell = ws.cell(row_idx, c)
            cell.fill = fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center")

    # 1. Hoja Resumen & Portafolios Óptimos
    ws_res = wb.active
    ws_res.title = "Resumen_Markowitz"

    ws_res.append(["Portafolio de Markowitz — Resumen Ejecutivo"])
    ws_res.cell(1, 1).font = Font(bold=True, size=13)
    ws_res.append([
        f"Activos: {', '.join(result.tickers)}",
        f"Observaciones: {len(result.returns_df)}",
        f"Simulaciones Monte Carlo: {len(result.mc_returns):,}",
        f"Modo: {'Anualizado' if result.config.annualize else 'Período Base'}",
        f"Covarianza ddof={result.config.cov_ddof}",
        f"Rf={result.config.risk_free_rate:.4%}",
    ])
    ws_res.append([])

    port_headers = ["Portafolio"] + [f"W({t})" for t in result.tickers] + ["Suma", "Riesgo (σ)", "Rendimiento (r)", "Sharpe"]
    ws_res.append(port_headers)
    _style_header_row(ws_res, ws_res.max_row, len(port_headers))

    key_ports = [
        result.min_var_portfolio,
        result.max_sharpe_portfolio,
        result.max_return_portfolio,
        result.equal_weight_portfolio,
        result.manual_portfolio,
    ] + result.target_portfolios

    for p in key_ports:
        row_vals = [p.name] + [float(w) for w in p.weights] + [float(np.sum(p.weights)), p.volatility, p.expected_return, p.sharpe]
        ws_res.append(row_vals)
        r_cur = ws_res.max_row
        for c in range(2, 2 + len(result.tickers) + 3):
            ws_res.cell(r_cur, c).number_format = "0.00%"
        ws_res.cell(r_cur, len(port_headers)).number_format = "0.000"

    ws_res.append([])
    stats_headers = ["Ticker", "Rendimiento Promedio", "Desv. Estándar", "Vol. Modelo", "Sharpe", "Mín. Período", "Máx. Período", "Ret. Acumulado", "Último Precio"]
    ws_res.append(stats_headers)
    _style_header_row(ws_res, ws_res.max_row, len(stats_headers), fill=sub_fill)
    for _, row in result.asset_stats_df.iterrows():
        ws_res.append([
            row["Ticker"],
            float(row["Mean_Return"]),
            float(row["Volatility"]),
            float(row["Model_Vol"]),
            float(row["Sharpe"]),
            float(row["Min_Period_Ret"]),
            float(row["Max_Period_Ret"]),
            float(row["Cumulative_Ret"]),
            float(row["Last_Price"]),
        ])
        r_cur = ws_res.max_row
        for c in [2, 3, 4, 6, 7, 8]:
            ws_res.cell(r_cur, c).number_format = "0.00%"
        ws_res.cell(r_cur, 5).number_format = "0.000"
        ws_res.cell(r_cur, 9).number_format = "$#,##0.00"

    # Matrices Covarianza y Correlación
    ws_res.append([])
    ws_res.append(["Matriz de Covarianza"])
    ws_res.cell(ws_res.max_row, 1).font = bold_font
    cov_hdr = ["Covarianza"] + result.tickers
    ws_res.append(cov_hdr)
    _style_header_row(ws_res, ws_res.max_row, len(cov_hdr), fill=sub_fill)
    for i, t in enumerate(result.tickers):
        ws_res.append([t] + [float(v) for v in result.cov_matrix[i]])
        for c in range(2, 2 + len(result.tickers)):
            ws_res.cell(ws_res.max_row, c).number_format = "0.000000"

    ws_res.append([])
    ws_res.append(["Matriz de Correlación"])
    ws_res.cell(ws_res.max_row, 1).font = bold_font
    corr_hdr = ["Correlación"] + result.tickers
    ws_res.append(corr_hdr)
    _style_header_row(ws_res, ws_res.max_row, len(corr_hdr), fill=sub_fill)
    for i, t in enumerate(result.tickers):
        ws_res.append([t] + [float(v) for v in result.corr_matrix[i]])
        for c in range(2, 2 + len(result.tickers)):
            ws_res.cell(ws_res.max_row, c).number_format = "0.000"

    # 2. Hoja Frontera Eficiente
    ws_fe = wb.create_sheet("Frontera_Eficiente")
    fe_hdr = ["#", "Riesgo (σ)", "Rendimiento (r)", "Sharpe"] + [f"W({t})" for t in result.tickers]
    ws_fe.append(fe_hdr)
    _style_header_row(ws_fe, 1, len(fe_hdr))
    for i, p in enumerate(result.frontier_points, start=1):
        ws_fe.append([i, p.volatility, p.expected_return, p.sharpe] + [float(w) for w in p.weights])
        r_cur = ws_fe.max_row
        ws_fe.cell(r_cur, 2).number_format = "0.00%"
        ws_fe.cell(r_cur, 3).number_format = "0.00%"
        ws_fe.cell(r_cur, 4).number_format = "0.000"
        for c in range(5, 5 + len(result.tickers)):
            ws_fe.cell(r_cur, c).number_format = "0.00%"

    # 3. Hoja Precios y Retornos
    ws_pr = wb.create_sheet("Precios_y_Retornos")
    pr_hdr = ["Fecha"] + [f"Precio_{t}" for t in result.tickers] + [f"Retorno_{t}" for t in result.tickers]
    ws_pr.append(pr_hdr)
    _style_header_row(ws_pr, 1, len(pr_hdr))
    for idx_dt, row_p in result.prices_df.iterrows():
        dt_str = str(idx_dt)[:10]
        p_vals = [float(row_p[t]) for t in result.tickers]
        if idx_dt in result.returns_df.index:
            r_vals = [float(result.returns_df.loc[idx_dt, t]) for t in result.tickers]
        else:
            r_vals = [None] * len(result.tickers)
        ws_pr.append([dt_str] + p_vals + r_vals)
        r_cur = ws_pr.max_row
        for c in range(2, 2 + len(result.tickers)):
            ws_pr.cell(r_cur, c).number_format = "$#,##0.00"
        for c in range(2 + len(result.tickers), 2 + 2 * len(result.tickers)):
            if ws_pr.cell(r_cur, c).value is not None:
                ws_pr.cell(r_cur, c).number_format = "0.00%"

    # 4. Hoja Simulación Monte Carlo (5,000+ portafolios)
    ws_mc = wb.create_sheet("MonteCarlo_Simulaciones")
    mc_hdr = ["N°"] + [f"W({t})" for t in result.tickers] + ["σ(Portafolio)", "r(Portafolio)", "Sharpe"]
    ws_mc.append(mc_hdr)
    _style_header_row(ws_mc, 1, len(mc_hdr))
    for i in range(len(result.mc_returns)):
        ws_mc.append(
            [i + 1]
            + [float(w) for w in result.mc_weights[i]]
            + [float(result.mc_vols[i]), float(result.mc_returns[i]), float(result.mc_sharpes[i])]
        )

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col[:60]), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 3, 12), 26)

    wb.save(path)
    return path
