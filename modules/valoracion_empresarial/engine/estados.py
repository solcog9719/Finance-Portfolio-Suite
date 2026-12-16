"""Financial statements, DuPont analysis, and valuation engine."""

from __future__ import annotations

from dataclasses import dataclass
import numpy as np
import numpy_financial as npf

from engine.presupuestos import (
    CostosGastosResult,
    DepreciacionResult,
    FinanciamientoResult,
    InversionResult,
    VentasResult,
)
from engine.schemas import ModeloFinancieroInputs


@dataclass
class EstadoResultadosResult:
    anos: list[int]
    ingresos: list[float]
    costos_variables: list[float]
    margen_contribucion: list[float]
    costos_fijos: list[float]
    ebitda: list[float]
    depreciacion: list[float]
    amortizacion: list[float]
    ebit: list[float]
    ingresos_financieros: list[float]
    gastos_financieros: list[float]
    uai: list[float]
    impuestos: list[float]
    udi: list[float]
    variacion_udi_abs: list[float | None]
    variacion_udi_pct: list[float | None]
    margen_bruto: list[float]
    margen_ebitda: list[float]
    margen_ebit: list[float]
    margen_udi: list[float]
    gao: list[float]
    costo_operativo_total: list[float]
    costo_operativo_pct_ingreso: list[float]
    costo_operativo_por_unidad: list[float]


@dataclass
class BalanceGeneralResult:
    anos: list[int]  # 0..N
    efectivo: list[float]
    inventario: list[float]
    activos_corrientes: list[float]
    activo_fijo_neto: list[float]
    activo_diferido_neto: list[float]
    activos_no_corrientes: list[float]
    activos_totales: list[float]
    obligaciones_financieras: list[float]
    capital_social: list[float]
    utilidad_ejercicio: list[float]
    utilidades_acumuladas: list[float]
    patrimonio_total: list[float]
    pasivo_mas_patrimonio: list[float]
    sumas_iguales: list[float]
    dupont: dict[str, list[float]]


@dataclass
class IndicadoresBursatilesResult:
    anos: list[int]
    numero_acciones: float
    precio_accion: list[float]
    upa: list[float]
    per: list[float]
    precio_ventas: list[float]
    precio_ebitda: list[float]
    precio_fco: list[float]
    precio_activos: list[float]


@dataclass
class ValoracionIndicadores:
    tasa_descuento: float
    flujos_con_perpetuidad: list[float]
    flujos_acumulados: list[float]
    van: float
    tir: float | None
    bc: float | None
    payback: float | None
    decision_van: str
    decision_tir: str
    decision_bc: str
    decision_payback: str


@dataclass
class FlujoCajaYValoracionResult:
    anos: list[int]  # 0..N
    rf: float
    rm: float
    beta: float
    prima_riesgo: float
    capm: float
    riesgo_pais: float
    capm_ajustado_pais: float
    prima_adicional: float
    cok: float
    wacc: float
    wacc_peso_equity: float
    wacc_peso_deuda: float
    fco: list[float]  # index 0..N (0 at t=0)
    fce: list[float]  # index 0..N
    fcf: list[float]  # index 0..N
    cuotas_prestamo: list[float]
    saldo_inicial_efectivo: list[float]
    saldo_final_efectivo: list[float]
    valoracion_economica: ValoracionIndicadores
    valoracion_financiera: ValoracionIndicadores
    fcf_perpetuidad: float
    fcf_total_descuento: list[float]
    factores_descuento: list[float]
    valores_presentes_fcf: list[float]
    sumatoria_flujos_descontados: list[float]
    valor_economico: float
    deuda_inicial: float
    efectivo_inicial: float
    valor_empresarial: float
    valor_teorico_accion: float
    valor_teorico_accion_cop: float
    vp_operativo_escalonado: float
    vp_economico_escalonado: float
    vp_financiero_escalonado: float


def _safe_div(num: float, den: float) -> float:
    return num / den if den not in (0.0, None) else 0.0


def _compute_payback(flows: list[float]) -> tuple[list[float], float | None]:
    acum: list[float] = []
    running = 0.0
    for f in flows:
        running += f
        acum.append(running)

    if acum[0] >= 0:
        return acum, 0.0

    for t in range(len(acum) - 1):
        if acum[t] < 0 and acum[t + 1] >= 0 and flows[t + 1] > 0:
            return acum, float(t) + (-acum[t]) / flows[t + 1]

    return acum, None


def _safe_irr(flows: list[float]) -> float | None:
    try:
        val = float(npf.irr(flows))
        if np.isnan(val) or np.isinf(val):
            return None
        return val
    except Exception:
        return None


def calcular_estado_resultados(
    inputs: ModeloFinancieroInputs,
    ventas: VentasResult,
    costos: CostosGastosResult,
    dep: DepreciacionResult,
    fin: FinanciamientoResult,
) -> EstadoResultadosResult:
    n = inputs.politicas.horizonte_anos
    anos = list(range(1, n + 1))

    ingresos = list(ventas.ingresos_anuales)
    cv_neg = [-x for x in costos.costos_variables_anuales]
    mc = [ingresos[i] + cv_neg[i] for i in range(n)]
    cf_neg = [-x for x in costos.costos_fijos_anuales]
    ebitda = [mc[i] + cf_neg[i] for i in range(n)]
    dep_neg = [-x for x in dep.depreciacion_anual]
    amort_neg = [-x for x in dep.amortizacion_anual]
    ebit = [ebitda[i] + dep_neg[i] + amort_neg[i] for i in range(n)]
    ing_fin = [ingresos[i] * inputs.ventas.ingreso_financiero_pct for i in range(n)]
    gast_fin = [-float(fin.tabla_amortizacion[i + 1]["Intereses"]) for i in range(n)]
    uai = [ebit[i] + ing_fin[i] + gast_fin[i] for i in range(n)]
    tasa_tax = inputs.costo_capital.tasa_impuestos
    impuestos = [0.0 if uai[i] < 0 else -uai[i] * tasa_tax for i in range(n)]
    udi = [uai[i] + impuestos[i] for i in range(n)]

    var_abs: list[float | None] = [None]
    var_pct: list[float | None] = [None]
    for i in range(1, n):
        diff = udi[i] - udi[i - 1]
        var_abs.append(diff)
        var_pct.append(_safe_div(diff, udi[i - 1]) if udi[i - 1] != 0 else None)

    costo_op_tot = [-(cv_neg[i] + cf_neg[i]) for i in range(n)]

    return EstadoResultadosResult(
        anos=anos,
        ingresos=ingresos,
        costos_variables=cv_neg,
        margen_contribucion=mc,
        costos_fijos=cf_neg,
        ebitda=ebitda,
        depreciacion=dep_neg,
        amortizacion=amort_neg,
        ebit=ebit,
        ingresos_financieros=ing_fin,
        gastos_financieros=gast_fin,
        uai=uai,
        impuestos=impuestos,
        udi=udi,
        variacion_udi_abs=var_abs,
        variacion_udi_pct=var_pct,
        margen_bruto=[_safe_div(mc[i], ingresos[i]) for i in range(n)],
        margen_ebitda=[_safe_div(ebitda[i], ingresos[i]) for i in range(n)],
        margen_ebit=[_safe_div(ebit[i], ingresos[i]) for i in range(n)],
        margen_udi=[_safe_div(udi[i], ingresos[i]) for i in range(n)],
        gao=[abs(_safe_div(mc[i], cf_neg[i])) for i in range(n)],
        costo_operativo_total=costo_op_tot,
        costo_operativo_pct_ingreso=[_safe_div(costo_op_tot[i], ingresos[i]) for i in range(n)],
        costo_operativo_por_unidad=[_safe_div(costo_op_tot[i], ventas.demandas[i]) for i in range(n)],
    )


def calcular_flujo_y_balance(
    inputs: ModeloFinancieroInputs,
    inversion: InversionResult,
    dep: DepreciacionResult,
    fin: FinanciamientoResult,
    er: EstadoResultadosResult,
) -> tuple[FlujoCajaYValoracionResult, BalanceGeneralResult, IndicadoresBursatilesResult]:
    n = inputs.politicas.horizonte_anos
    anos_0_n = list(range(0, n + 1))

    # 1. CAPM / COK
    ck = inputs.costo_capital
    rf = ck.tasa_libre_riesgo
    rm = ck.rentabilidad_mercado
    beta = ck.beta
    pr = rm - rf
    capm = rf + pr * beta
    capm_pais = capm + ck.riesgo_pais
    cok = capm_pais + ck.prima_riesgo_adicional

    # 2. WACC
    if inputs.modo_calculo == "exacto_sheets":
        peso_eq = inputs.financiamiento.tasa_endeudamiento
        peso_deuda = 1.0 - peso_eq
    else:
        peso_deuda = inputs.financiamiento.tasa_endeudamiento
        peso_eq = 1.0 - peso_deuda

    wacc = peso_eq * cok + peso_deuda * inputs.financiamiento.tasa_interes_deuda * (1.0 - ck.tasa_impuestos)

    # 3. FCO, FCE, FCF (indices 0..n)
    fco: list[float] = [0.0]
    for i in range(n):
        fco.append(
            er.ingresos[i]
            + er.ingresos_financieros[i]
            + er.costos_variables[i]
            + er.costos_fijos[i]
            + er.impuestos[i]
        )

    fce: list[float] = [-inversion.inversion_total]
    for t in range(1, n + 1):
        val_res = dep.valor_residual_ano5 if t == n else 0.0
        fce.append(fco[t] + inversion.kt_variacion_flujo[t] + val_res)

    cuotas_prestamo: list[float] = [0.0]
    for t in range(1, n + 1):
        if inputs.modo_calculo == "exacto_sheets" and t >= 2:
            # FLUJO DE CAJA!Q18..T18 copies Q18 (Año 2 cuota)
            cuotas_prestamo.append(-float(fin.tabla_amortizacion[2]["Cuota"]))
        else:
            cuotas_prestamo.append(-float(fin.tabla_amortizacion[t]["Cuota"]))

    fcf: list[float] = [fce[0] + fin.prestamo_bancario]
    for t in range(1, n + 1):
        fcf.append(fce[t] + cuotas_prestamo[t])

    # Efectivo (note: BALANCE GENERAL!C5 is 0, so Año 1 starts from 0)
    saldo_ini_ef: list[float] = [0.0, 0.0]
    saldo_fin_ef: list[float] = [fcf[0], fcf[1]]
    for t in range(2, n + 1):
        ini = saldo_fin_ef[t - 1]
        saldo_ini_ef.append(ini)
        saldo_fin_ef.append(ini + fcf[t])

    # 4. Valoración Económica (FCE + perpetuidad @ WACC)
    g = ck.tasa_crecimiento_perpetuo
    perp_econ = fce[n] * (1.0 + g) / (wacc - g) if wacc != g else 0.0
    fce_perp_flows = list(fce)
    fce_perp_flows[n] = fce[n] + perp_econ

    van_econ = float(npf.npv(wacc, fce_perp_flows))
    tir_econ = _safe_irr(fce_perp_flows)
    bc_econ = (van_econ - fce_perp_flows[0]) / abs(fce_perp_flows[0]) if fce_perp_flows[0] != 0 else None
    acum_econ, pb_econ = _compute_payback(fce_perp_flows)

    val_econ = ValoracionIndicadores(
        tasa_descuento=wacc,
        flujos_con_perpetuidad=fce_perp_flows,
        flujos_acumulados=acum_econ,
        van=van_econ,
        tir=tir_econ,
        bc=bc_econ,
        payback=pb_econ,
        decision_van="Viable" if van_econ > 0 else "Inviable",
        decision_tir="Viable" if (tir_econ is not None and tir_econ > wacc) else "Inviable",
        decision_bc="Viable" if (bc_econ is not None and bc_econ > 1) else "Inviable",
        decision_payback="Viable" if pb_econ is not None else "Inviable",
    )

    # 5. Valoración Financiera (FCF + perpetuidad @ COK)
    perp_fin = fcf[n] * (1.0 + g) / (cok - g) if cok != g else 0.0
    fcf_perp_flows = list(fcf)
    fcf_perp_flows[n] = fcf[n] + perp_fin

    van_fin = float(npf.npv(cok, fcf_perp_flows))
    tir_fin = _safe_irr(fcf_perp_flows)
    bc_fin = (van_fin - fcf_perp_flows[0]) / abs(fcf_perp_flows[0]) if fcf_perp_flows[0] != 0 else None
    acum_fin, pb_fin = _compute_payback(fcf_perp_flows)

    val_fin = ValoracionIndicadores(
        tasa_descuento=cok,
        flujos_con_perpetuidad=fcf_perp_flows,
        flujos_acumulados=acum_fin,
        van=van_fin,
        tir=tir_fin,
        bc=bc_fin,
        payback=pb_fin,
        decision_van="Viable" if van_fin > 0 else "Inviable",
        decision_tir="Viable" if (tir_fin is not None and tir_fin > cok) else "Inviable",
        decision_bc="Viable" if (bc_fin is not None and bc_fin > 1) else "Inviable",
        decision_payback="Viable" if pb_fin is not None else "Inviable",
    )

    # 6. Valor Económico / Empresarial / Precio Teórico (N27:O41)
    fcf_tot_desc = list(fcf)
    fcf_tot_desc[n] = fcf[n] + perp_fin

    if inputs.modo_calculo == "exacto_sheets":
        # Replicates T30 = 1/(1+O3)^4
        exps = [0, 1, 2, 3, 4, 4] if n == 5 else list(range(n)) + [n - 1]
    else:
        exps = list(range(n + 1))

    factores_desc = [1.0 / ((1.0 + cok) ** e) for e in exps]
    vps = [fcf_tot_desc[t] * factores_desc[t] for t in range(n + 1)]
    sum_desc = [0.0]
    run_vp = 0.0
    for t in range(1, n + 1):
        run_vp += vps[t]
        sum_desc.append(run_vp)

    valor_economico = sum_desc[-1]
    deuda_ini = fin.prestamo_bancario
    efectivo_ini = 0.0
    valor_empresarial = valor_economico + deuda_ini - efectivo_ini

    num_acciones = fin.aporte_socios / inputs.mercado.precio_accion_actual
    valor_teorico_accion = _safe_div(valor_empresarial, num_acciones)
    valor_teorico_cop = valor_teorico_accion * inputs.mercado.trm_usdcop

    # Escalonado (AH5:AK5)
    vp_op_esc = float(npf.npv(wacc, [0.0] + fco[1:])) + (
        (fco[n] * (1.0 + g) / (wacc - g)) / ((1.0 + wacc) ** n) if wacc != g else 0.0
    )
    vp_ec_esc = van_econ - fce[0]
    vp_fin_esc = van_fin - fcf[0]

    flujo_res = FlujoCajaYValoracionResult(
        anos=anos_0_n,
        rf=rf,
        rm=rm,
        beta=beta,
        prima_riesgo=pr,
        capm=capm,
        riesgo_pais=ck.riesgo_pais,
        capm_ajustado_pais=capm_pais,
        prima_adicional=ck.prima_riesgo_adicional,
        cok=cok,
        wacc=wacc,
        wacc_peso_equity=peso_eq,
        wacc_peso_deuda=peso_deuda,
        fco=fco,
        fce=fce,
        fcf=fcf,
        cuotas_prestamo=cuotas_prestamo,
        saldo_inicial_efectivo=saldo_ini_ef,
        saldo_final_efectivo=saldo_fin_ef,
        valoracion_economica=val_econ,
        valoracion_financiera=val_fin,
        fcf_perpetuidad=perp_fin,
        fcf_total_descuento=fcf_tot_desc,
        factores_descuento=factores_desc,
        valores_presentes_fcf=vps,
        sumatoria_flujos_descontados=sum_desc,
        valor_economico=valor_economico,
        deuda_inicial=deuda_ini,
        efectivo_inicial=efectivo_ini,
        valor_empresarial=valor_empresarial,
        valor_teorico_accion=valor_teorico_accion,
        valor_teorico_accion_cop=valor_teorico_cop,
        vp_operativo_escalonado=vp_op_esc,
        vp_economico_escalonado=vp_ec_esc,
        vp_financiero_escalonado=vp_fin_esc,
    )

    # 7. Balance General (Año 0..N)
    bg_efectivo = [0.0] + saldo_fin_ef[1:]
    bg_inventario = list(inversion.kt_saldo_anual)
    bg_act_corr = [bg_efectivo[t] + bg_inventario[t] for t in range(n + 1)]

    bg_af_neto = list(dep.activos_fijos_netos_serie)
    if inputs.politicas.incluir_valor_residual_ano5:
        bg_af_neto[n] -= dep.valor_residual_ano5
    bg_dif_neto = list(dep.activos_diferidos_netos_serie)
    bg_act_nocorr = [bg_af_neto[t] + bg_dif_neto[t] for t in range(n + 1)]
    bg_act_tot = [bg_act_corr[t] + bg_act_nocorr[t] for t in range(n + 1)]

    bg_deuda = [float(fin.tabla_amortizacion[t]["Saldo Final"]) for t in range(n + 1)]
    bg_cap_social = [fin.aporte_socios] * (n + 1)
    bg_util_ej = [0.0] + list(er.udi)
    bg_util_acum = [0.0]
    for t in range(1, n + 1):
        if t == 1:
            bg_util_acum.append(0.0)
        else:
            bg_util_acum.append(
                bg_util_acum[t - 1]
                + bg_util_ej[t - 1] * (1.0 - inputs.politicas.tasa_reparto_dividendos)
            )
    bg_patrimonio = [bg_cap_social[t] + bg_util_ej[t] + bg_util_acum[t] for t in range(n + 1)]
    bg_pas_pat = [bg_deuda[t] + bg_patrimonio[t] for t in range(n + 1)]
    sumas_iguales = [bg_act_tot[t] - bg_pas_pat[t] for t in range(n + 1)]

    # DuPont (años 1..N)
    dp_margen = [_safe_div(er.udi[i], er.ingresos[i]) for i in range(n)]
    dp_rotacion = [_safe_div(er.ingresos[i], bg_act_tot[i + 1]) for i in range(n)]
    dp_roi = [dp_margen[i] * dp_rotacion[i] for i in range(n)]
    dp_mult = [_safe_div(bg_act_tot[i + 1], bg_patrimonio[i + 1]) for i in range(n)]
    dp_roe = [dp_roi[i] * dp_mult[i] for i in range(n)]

    balance_res = BalanceGeneralResult(
        anos=anos_0_n,
        efectivo=bg_efectivo,
        inventario=bg_inventario,
        activos_corrientes=bg_act_corr,
        activo_fijo_neto=bg_af_neto,
        activo_diferido_neto=bg_dif_neto,
        activos_no_corrientes=bg_act_nocorr,
        activos_totales=bg_act_tot,
        obligaciones_financieras=bg_deuda,
        capital_social=bg_cap_social,
        utilidad_ejercicio=bg_util_ej,
        utilidades_acumuladas=bg_util_acum,
        patrimonio_total=bg_patrimonio,
        pasivo_mas_patrimonio=bg_pas_pat,
        sumas_iguales=sumas_iguales,
        dupont={
            "Margen neto": dp_margen,
            "Rotacion de activos": dp_rotacion,
            "ROI": dp_roi,
            "Multiplicador de capital": dp_mult,
            "ROE": dp_roe,
        },
    )

    # 8. Indicadores Bursátiles (ESTADO DE RESULTADOS!I14:O21)
    precios_acc = [inputs.mercado.precio_accion_actual]
    for i in range(1, n):
        precios_acc.append(precios_acc[i - 1] * (1.0 + ck.tasa_crecimiento_anual_accion))
    upa = [_safe_div(er.udi[i], num_acciones) for i in range(n)]
    per = [_safe_div(precios_acc[i], upa[i]) for i in range(n)]
    mkt_cap = [precios_acc[i] * num_acciones for i in range(n)]

    bursatiles = IndicadoresBursatilesResult(
        anos=list(range(1, n + 1)),
        numero_acciones=num_acciones,
        precio_accion=precios_acc,
        upa=upa,
        per=per,
        precio_ventas=[_safe_div(mkt_cap[i], er.ingresos[i]) for i in range(n)],
        precio_ebitda=[_safe_div(mkt_cap[i], er.ebitda[i]) for i in range(n)],
        precio_fco=[_safe_div(mkt_cap[i], fco[i + 1]) for i in range(n)],
        precio_activos=[_safe_div(mkt_cap[i], bg_pas_pat[i + 1]) for i in range(n)],
    )

    return flujo_res, balance_res, bursatiles
