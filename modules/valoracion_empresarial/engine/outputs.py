"""Orchestrator, 51-KPI summary table (DATOS DE SALIDA), sensitivity & Monte Carlo."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
import numpy as np
import pandas as pd

from engine.estados import (
    BalanceGeneralResult,
    EstadoResultadosResult,
    FlujoCajaYValoracionResult,
    IndicadoresBursatilesResult,
    calcular_estado_resultados,
    calcular_flujo_y_balance,
)
from engine.presupuestos import (
    CostosGastosResult,
    DepreciacionResult,
    FinanciamientoResult,
    InversionResult,
    VentasResult,
    calcular_presupuesto_costos_gastos,
    calcular_presupuesto_depreciacion,
    calcular_presupuesto_financiamiento,
    calcular_presupuesto_inversion,
    calcular_presupuesto_ventas,
)
from engine.schemas import ModeloFinancieroInputs


@dataclass
class FullValuationModel:
    inputs: ModeloFinancieroInputs
    ventas: VentasResult
    costos: CostosGastosResult
    depreciacion: DepreciacionResult
    inversion: InversionResult
    financiamiento: FinanciamientoResult
    estado_resultados: EstadoResultadosResult
    balance_general: BalanceGeneralResult
    bursatiles: IndicadoresBursatilesResult
    flujo_y_valoracion: FlujoCajaYValoracionResult
    kpis_51: dict[str, object]


def _mean(vals: list[float]) -> float:
    return sum(vals) / len(vals) if vals else 0.0


def _avg_yoy_growth(series: list[float]) -> float:
    rates: list[float] = []
    for i in range(1, len(series)):
        prev = series[i - 1]
        if prev != 0:
            rates.append((series[i] - prev) / prev)
    return _mean(rates)


def build_outputs_51_kpis(
    inputs: ModeloFinancieroInputs,
    ventas: VentasResult,
    costos: CostosGastosResult,
    inversion: InversionResult,
    financiamiento: FinanciamientoResult,
    er: EstadoResultadosResult,
    balance: BalanceGeneralResult,
    bursatiles: IndicadoresBursatilesResult,
    flujo: FlujoCajaYValoracionResult,
) -> dict[str, object]:
    """Produce the exact 51 output columns from DATOS DE SALIDA (BASE_DATOS)."""
    ingreso_y1 = er.ingresos[0]
    demanda_y1 = ventas.demandas[0]
    cv_y1 = -er.costos_variables[0]
    cf_y1 = -er.costos_fijos[0]
    nomina_y1 = costos.nomina_anual_total[0]
    generales_y1 = costos.generales_anual_total[0]
    emp = costos.total_empleados
    costo_anual_emp = nomina_y1 / emp if emp else 0.0

    return {
        "Fecha": date.today().strftime("%d/%m/%y"),
        "Empresa": inputs.ticket,
        "Sector": inputs.sector,
        "ESCENARIO": inputs.escenario,
        "P/VENTAS": _mean(bursatiles.precio_ventas),
        "P/FCO": _mean(bursatiles.precio_fco),
        "PER": _mean(bursatiles.per),
        "Inversion": inversion.inversion_total,
        "Demanda": demanda_y1,
        "Ingreso": ingreso_y1,
        "EBITDA": er.ebitda[0],
        "UDI": er.udi[0],
        "Impuestos": -er.impuestos[0],
        "Costo variable": cv_y1,
        "Costos fijos": cf_y1,
        "Nomina": nomina_y1,
        "Marketing, I & D, otros.": generales_y1,
        "Costo anual x empleado": costo_anual_emp,
        "Costo mensual x empleado": costo_anual_emp / 12.0,
        "GAO": (ingreso_y1 - cv_y1) / cf_y1 if cf_y1 else 0.0,
        "Ticket x cliente": ingreso_y1 / demanda_y1 if demanda_y1 else 0.0,
        "CAC": generales_y1 / demanda_y1 if demanda_y1 else 0.0,
        "Numero de empleados": emp,
        "Numero de oficinas y bodegas": inputs.costos_fijos.numero_locales,
        "Crecimiento ingreso": _avg_yoy_growth(er.ingresos),
        "Inflacion costo variable": _avg_yoy_growth(costos.costos_variables_anuales),
        "Inflacion costo fijo": _avg_yoy_growth(costos.costos_fijos_anuales),
        "Crecimiento utilidad neta": _avg_yoy_growth(er.udi),
        "Crecimiento flujo de caja operativo": _avg_yoy_growth(flujo.fco[1:]),
        "Crecimiento flujo de caja Economico": _avg_yoy_growth(flujo.fce[1:]),
        "Crecimiento flujo de caja financiero": _avg_yoy_growth(flujo.fcf[1:]),
        "Crecimiento de la accion": inputs.costo_capital.tasa_crecimiento_anual_accion,
        "Margen bruto": _mean(er.margen_bruto),
        "Margen EBITDA": _mean(er.margen_ebitda),
        "Margen neto": _mean(er.margen_udi),
        "Ingresos Financieros": inputs.ventas.ingreso_financiero_pct,
        "Rotacion activos": _mean(balance.dupont["Rotacion de activos"]),
        "Precio accion": inputs.mercado.precio_accion_actual,
        "Precio teorico": flujo.valor_teorico_accion,
        "Perpetuidad": inputs.costo_capital.tasa_crecimiento_perpetuo,
        "Ciclo efectivo": None,
        "Endeudamiento": inputs.financiamiento.tasa_endeudamiento,
        "Plazo deuda": financiamiento.periodos_totales,
        "WACC": flujo.wacc,
        "COK": flujo.cok,
        "Beta": inputs.costo_capital.beta,
        "Costo deuda": inputs.financiamiento.tasa_interes_deuda,
        "VAN": flujo.valoracion_financiera.van / inputs.mercado.trm_usdcop,
        "TIR": flujo.valoracion_financiera.tir,
        "BC": flujo.valoracion_financiera.bc,
        "PayBack": flujo.valoracion_financiera.payback,
    }


def run_full_model(inputs: ModeloFinancieroInputs) -> FullValuationModel:
    """Execute the full end-to-end financial valuation pipeline."""
    ventas = calcular_presupuesto_ventas(inputs)
    costos = calcular_presupuesto_costos_gastos(inputs, ventas)
    dep = calcular_presupuesto_depreciacion(inputs)
    inversion = calcular_presupuesto_inversion(inputs, ventas)
    financiamiento = calcular_presupuesto_financiamiento(inputs, inversion)
    er = calcular_estado_resultados(inputs, ventas, costos, dep, financiamiento)
    flujo, balance, bursatiles = calcular_flujo_y_balance(
        inputs, inversion, dep, financiamiento, er
    )
    kpis_51 = build_outputs_51_kpis(
        inputs, ventas, costos, inversion, financiamiento, er, balance, bursatiles, flujo
    )
    return FullValuationModel(
        inputs=inputs,
        ventas=ventas,
        costos=costos,
        depreciacion=dep,
        inversion=inversion,
        financiamiento=financiamiento,
        estado_resultados=er,
        balance_general=balance,
        bursatiles=bursatiles,
        flujo_y_valoracion=flujo,
        kpis_51=kpis_51,
    )


def run_sensitivity_grid(
    base_inputs: ModeloFinancieroInputs,
    x_deltas: list[float],
    y_deltas: list[float],
    x_param: str = "crecimiento_demanda",
    y_param: str = "prima_riesgo_adicional",
    metric: str = "precio_teorico",
) -> pd.DataFrame:
    """2D sensitivity matrix across two key valuation drivers."""
    rows: list[tuple[float, dict[str, float]]] = []
    for y_d in y_deltas:
        row: dict[str, float] = {}
        y_val = 0.0
        for x_d in x_deltas:
            cfg = base_inputs.model_copy(deep=True)
            if x_param == "crecimiento_demanda":
                cfg.ventas.crecimiento_demanda = max(-0.4, cfg.ventas.crecimiento_demanda + x_d)
                x_val = cfg.ventas.crecimiento_demanda
            elif x_param == "crecimiento_ticket":
                cfg.ventas.crecimiento_ticket = max(-0.4, cfg.ventas.crecimiento_ticket + x_d)
                x_val = cfg.ventas.crecimiento_ticket
            else:
                cfg.costo_capital.tasa_crecimiento_perpetuo = max(
                    -0.05, cfg.costo_capital.tasa_crecimiento_perpetuo + x_d
                )
                x_val = cfg.costo_capital.tasa_crecimiento_perpetuo

            if y_param == "prima_riesgo_adicional":
                cfg.costo_capital.prima_riesgo_adicional = max(
                    0.0, cfg.costo_capital.prima_riesgo_adicional + y_d
                )
                y_val = cfg.costo_capital.prima_riesgo_adicional
            elif y_param == "tasa_crecimiento_perpetuo":
                cfg.costo_capital.tasa_crecimiento_perpetuo = max(
                    -0.05, cfg.costo_capital.tasa_crecimiento_perpetuo + y_d
                )
                y_val = cfg.costo_capital.tasa_crecimiento_perpetuo
            else:
                cfg.costo_capital.beta = max(0.1, cfg.costo_capital.beta + y_d)
                y_val = cfg.costo_capital.beta

            res = run_full_model(cfg)
            if metric == "precio_teorico":
                val = res.flujo_y_valoracion.valor_teorico_accion
            elif metric == "van_economico":
                val = res.flujo_y_valoracion.valoracion_economica.van
            elif metric == "van_financiero":
                val = res.flujo_y_valoracion.valoracion_financiera.van
            else:
                val = res.flujo_y_valoracion.valor_empresarial

            row[f"{x_val:.1%}"] = val
        rows.append((y_val, row))

    index_labels = [f"{y_val:.1%}" if y_param != "beta" else f"{y_val:.2f}x" for y_val, _ in rows]
    df = pd.DataFrame([r for _, r in rows], index=index_labels)
    return df


def run_monte_carlo(
    base_inputs: ModeloFinancieroInputs,
    n_sims: int = 300,
    std_demanda: float = 0.025,
    std_ticket: float = 0.015,
    std_inflacion: float = 0.015,
    seed: int = 42,
) -> pd.DataFrame:
    """Monte Carlo simulation on key operational growth & inflation drivers."""
    rng = np.random.default_rng(seed)
    records: list[dict[str, float]] = []

    d_shocks = rng.normal(base_inputs.ventas.crecimiento_demanda, std_demanda, n_sims)
    t_shocks = rng.normal(base_inputs.ventas.crecimiento_ticket, std_ticket, n_sims)
    i_shocks = rng.normal(base_inputs.costos_fijos.tasa_inflacion, std_inflacion, n_sims)

    for k in range(n_sims):
        cfg = base_inputs.model_copy(deep=True)
        cfg.ventas.crecimiento_demanda = float(np.clip(d_shocks[k], -0.30, 0.50))
        cfg.ventas.crecimiento_ticket = float(np.clip(t_shocks[k], -0.20, 0.40))
        cfg.costos_fijos.tasa_inflacion = float(np.clip(i_shocks[k], 0.0, 0.40))
        res = run_full_model(cfg)
        fv = res.flujo_y_valoracion
        records.append({
            "crecimiento_demanda": cfg.ventas.crecimiento_demanda,
            "crecimiento_ticket": cfg.ventas.crecimiento_ticket,
            "tasa_inflacion": cfg.costos_fijos.tasa_inflacion,
            "precio_teorico": fv.valor_teorico_accion,
            "valor_empresarial": fv.valor_empresarial,
            "van_economico": fv.valoracion_economica.van,
            "van_financiero": fv.valoracion_financiera.van,
            "tir_economica": fv.valoracion_economica.tir or 0.0,
            "tir_financiera": fv.valoracion_financiera.tir or 0.0,
        })
    return pd.DataFrame(records)
