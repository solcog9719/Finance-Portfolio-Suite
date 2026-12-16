"""All 5 master budget calculations migrated from Google Sheets."""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP

from engine.schemas import ModeloFinancieroInputs


def excel_round(value: float, digits: int = 0) -> float:
    """Replicate Excel/Google Sheets ROUND() half-away-from-zero semantics."""
    q = Decimal("1") if digits == 0 else Decimal("1." + "0" * digits) if digits < 0 else Decimal("0." + "0" * (digits - 1) + "1")
    d = Decimal(str(value)).quantize(q, rounding=ROUND_HALF_UP)
    return float(d)


@dataclass
class VentasResult:
    anos: list[int]
    precios_unitarios: list[float]
    demandas: list[float]
    ingresos_anuales: list[float]
    media_ingresos: float
    media_ingresos_usd: float
    media_demanda: float
    mensual_ano1: list[dict[str, float | str]]


@dataclass
class CostosGastosResult:
    anos: list[int]
    costo_variable_unitario: list[float]
    costos_variables_anuales: list[float]
    nomina_detalle: list[dict[str, float | int | str]]
    total_empleados: int
    nomina_por_dpto_ano1: dict[str, float]
    nomina_anual_por_dpto: dict[str, list[float]]
    nomina_anual_total: list[float]
    generales_detalle_ano1: list[dict[str, float | str]]
    generales_anual_por_concepto: dict[str, list[float]]
    generales_anual_total: list[float]
    costos_fijos_anuales: list[float]
    pct_nomina_ventas: float
    costos_fijos_mensual_ano1: list[dict[str, float | str]]


@dataclass
class DepreciacionResult:
    activos_fijos_brutos: float
    valor_salvamento_af: float
    depreciacion_anual_max: float
    depreciacion_anual: list[float]
    amortizacion_anual: list[float]
    activos_fijos_brutos_serie: list[float]
    dep_acumulada_serie: list[float]
    activos_fijos_netos_serie: list[float]
    activos_diferidos_brutos: float
    activos_diferidos_brutos_serie: list[float]
    amort_acumulada_serie: list[float]
    activos_diferidos_netos_serie: list[float]
    valor_residual_ano5: float


@dataclass
class InversionResult:
    activos_fijos: float
    activos_diferidos_total: float
    capital_trabajo_inicial: float
    inversion_total: float
    distribucion: dict[str, float]
    kt_saldo_anual: list[float]  # index 0..N (year N is 0 upon recovery)
    kt_variacion_flujo: list[float]  # index 0..N (positive at year N = recovery)


@dataclass
class FinanciamientoResult:
    inversion_total: float
    prestamo_bancario: float
    aporte_socios: float
    pct_deuda_real: float
    pct_equity_real: float
    periodos_gracia: int
    numero_pagos: int
    periodos_totales: int
    valor_a_financiar: float
    cuota_anual: float
    tabla_amortizacion: list[dict[str, float | int]]


def calcular_presupuesto_ventas(inputs: ModeloFinancieroInputs) -> VentasResult:
    n = inputs.politicas.horizonte_anos
    anos = list(range(1, n + 1))

    precios: list[float] = []
    demandas: list[float] = []
    ingresos: list[float] = []

    p = float(inputs.ventas.ticket_por_usuario)
    d = float(inputs.ventas.demanda_anual)

    for idx in range(n):
        if idx > 0:
            p = excel_round(p * (1.0 + inputs.ventas.crecimiento_ticket))
            d = excel_round(d * (1.0 + inputs.ventas.crecimiento_demanda))
        precios.append(p)
        demandas.append(d)
        ingresos.append(p * d)

    meses = [
        "Enero", "Febrero", "Marzo",
        "Abril", "Mayo", "Junio",
        "Julio", "Agosto", "Septiembre",
        "Octubre", "Noviembre", "Diciembre",
    ]
    est = inputs.ventas.estacionalidad_trimestral
    mensual_ano1: list[dict[str, float | str]] = []
    for m_idx, mes in enumerate(meses):
        q_idx = m_idx // 3
        est_q = est[q_idx]
        ing_trim = est_q * ingresos[0]
        ing_mes = ing_trim / 3.0
        mensual_ano1.append({
            "Mes": mes,
            "Trimestre": f"T{q_idx + 1}",
            "Estacionalidad Trimestral": est_q,
            "Ingreso Trimestral": ing_trim,
            "Ingreso Mensual": ing_mes,
        })

    media_ingresos = sum(ingresos) / len(ingresos)
    media_demanda = sum(demandas) / len(demandas)

    return VentasResult(
        anos=anos,
        precios_unitarios=precios,
        demandas=demandas,
        ingresos_anuales=ingresos,
        media_ingresos=media_ingresos,
        media_ingresos_usd=media_ingresos / inputs.mercado.trm_usdcop,
        media_demanda=media_demanda,
        mensual_ano1=mensual_ano1,
    )


def calcular_presupuesto_costos_gastos(
    inputs: ModeloFinancieroInputs, ventas: VentasResult
) -> CostosGastosResult:
    n = inputs.politicas.horizonte_anos
    anos = list(range(1, n + 1))

    # 1. Costos Variables
    cv_unit_list: list[float] = []
    cv_total_list: list[float] = []
    cv_u = float(inputs.resolved_costo_variable_unit())
    for idx in range(n):
        if idx > 0:
            cv_u = excel_round(cv_u * (1.0 + inputs.costos_variables.crecimiento_costo_variable))
        cv_unit_list.append(cv_u)
        cv_total_list.append(cv_u * ventas.demandas[idx])

    # 2. Nómina
    factor_extra = inputs.nomina.factor_prestacional - 1.0
    nomina_detalle: list[dict[str, float | int | str]] = []
    total_empleados = 0
    dpto_ano1 = {"produccion": 0.0, "ventas": 0.0, "administracion": 0.0}

    for item in inputs.nomina.cargos:
        prest_unit = item.salario_mensual * factor_extra
        costo_mensual = (item.salario_mensual + prest_unit) * item.cantidad
        costo_anual = costo_mensual * 12.0
        total_empleados += item.cantidad
        dpto_ano1[item.departamento] += costo_anual
        nomina_detalle.append({
            "Area": item.departamento,
            "Cargo": item.cargo,
            "Empleados": item.cantidad,
            "Salario Mensual": item.salario_mensual,
            "Prestaciones Unitarias": prest_unit,
            "Costo Mensual": costo_mensual,
            "Costo Anual": costo_anual,
        })

    nomina_anual_por_dpto: dict[str, list[float]] = {k: [] for k in dpto_ano1}
    nomina_anual_total: list[float] = []
    inf_nom = inputs.nomina.tasa_inflacion_nomina
    for idx in range(n):
        total_y = 0.0
        for dpto, base_val in dpto_ano1.items():
            val = base_val if idx == 0 else nomina_anual_por_dpto[dpto][idx - 1] * (1.0 + inf_nom)
            nomina_anual_por_dpto[dpto].append(val)
            total_y += val
        nomina_anual_total.append(total_y)

    # 3. Costos Generales Fijos
    cf = inputs.costos_fijos
    base_generales = [
        ("Alquiler local", cf.numero_locales, cf.alquiler_por_local),
        ("Servicios publicos", cf.numero_locales, cf.servicios_publicos),
        ("Papeleria y utiles", cf.numero_locales, cf.papeleria_utiles),
        ("Campañas de marketing", cf.campanas_mkt_por_ano, cf.campanas_marketing),
        ("Investigacion y desarrollo", cf.campanas_id_por_ano, cf.investigacion_desarrollo),
    ]
    total_gen_y1 = sum(qty * unit_m * 12.0 for _, qty, unit_m in base_generales)
    generales_detalle_ano1: list[dict[str, float | str]] = []
    generales_anual_por_concepto: dict[str, list[float]] = {}
    for concepto, qty, unit_m in base_generales:
        mensual = qty * unit_m
        anual = mensual * 12.0
        generales_detalle_ano1.append({
            "Concepto": concepto,
            "Cantidad": qty,
            "Costo x Mes": unit_m,
            "Costo Mensual": mensual,
            "Costo Anual": anual,
            "Distribucion": anual / total_gen_y1 if total_gen_y1 else 0.0,
        })
        serie = []
        for idx in range(n):
            serie.append(anual if idx == 0 else serie[idx - 1] * (1.0 + cf.tasa_inflacion))
        generales_anual_por_concepto[concepto] = serie

    generales_anual_total = [
        sum(generales_anual_por_concepto[c][idx] for c in generales_anual_por_concepto)
        for idx in range(n)
    ]
    costos_fijos_anuales = [
        nomina_anual_total[idx] + generales_anual_total[idx] for idx in range(n)
    ]

    nomina_total_y1 = nomina_anual_total[0]
    pct_ventas = dpto_ano1["ventas"] / nomina_total_y1 if nomina_total_y1 else 0.0

    meses = [
        "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
        "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
    ]
    nom_m = nomina_total_y1 / 12.0
    gen_m = generales_anual_total[0] / 12.0
    tot_m = nom_m + gen_m
    ventas_m = tot_m * pct_ventas
    admin_m = tot_m - ventas_m
    costos_fijos_mensual_ano1 = [
        {
            "Mes": m,
            "Nomina": nom_m,
            "Generales": gen_m,
            "Administracion": admin_m,
            "Ventas": ventas_m,
            "Costo Fijo Total": tot_m,
        }
        for m in meses
    ]

    return CostosGastosResult(
        anos=anos,
        costo_variable_unitario=cv_unit_list,
        costos_variables_anuales=cv_total_list,
        nomina_detalle=nomina_detalle,
        total_empleados=total_empleados,
        nomina_por_dpto_ano1=dpto_ano1,
        nomina_anual_por_dpto=nomina_anual_por_dpto,
        nomina_anual_total=nomina_anual_total,
        generales_detalle_ano1=generales_detalle_ano1,
        generales_anual_por_concepto=generales_anual_por_concepto,
        generales_anual_total=generales_anual_total,
        costos_fijos_anuales=costos_fijos_anuales,
        pct_nomina_ventas=pct_ventas,
        costos_fijos_mensual_ano1=costos_fijos_mensual_ano1,
    )


def calcular_presupuesto_depreciacion(inputs: ModeloFinancieroInputs) -> DepreciacionResult:
    n = inputs.politicas.horizonte_anos
    inv = inputs.inversion_inicial
    pol = inputs.politicas

    af_bruto = inv.activos_fijos
    salvamento_af = af_bruto * pol.tasa_salvamento_activos_fijos
    dep_anual_max = (af_bruto - salvamento_af) / inv.vida_util_activos_fijos

    amort_dif = inv.activos_diferidos / pol.vida_util_diferidos
    amort_int = inv.activos_intangibles / pol.vida_util_intangibles

    dep_anual: list[float] = []
    amort_anual: list[float] = []
    for t in range(1, n + 1):
        dep_anual.append(dep_anual_max if t <= inv.vida_util_activos_fijos else 0.0)
        a_d = amort_dif if t <= pol.vida_util_diferidos else 0.0
        a_i = amort_int if t <= pol.vida_util_intangibles else 0.0
        amort_anual.append(a_d + a_i)

    af_brutos_serie = [af_bruto] * (n + 1)
    dep_acum_serie = [0.0]
    af_netos_serie = [af_bruto]
    for t in range(n):
        acum = dep_acum_serie[-1] + dep_anual[t]
        dep_acum_serie.append(acum)
        af_netos_serie.append(af_bruto - acum)

    dif_bruto = inv.activos_intangibles + inv.activos_diferidos
    dif_brutos_serie = [dif_bruto] * (n + 1)
    amort_acum_serie = [0.0]
    dif_netos_serie = [dif_bruto]
    for t in range(n):
        acum = amort_acum_serie[-1] + amort_anual[t]
        amort_acum_serie.append(acum)
        dif_netos_serie.append(dif_bruto - acum)

    valor_residual = af_netos_serie[-1] if pol.incluir_valor_residual_ano5 else 0.0

    return DepreciacionResult(
        activos_fijos_brutos=af_bruto,
        valor_salvamento_af=salvamento_af,
        depreciacion_anual_max=dep_anual_max,
        depreciacion_anual=dep_anual,
        amortizacion_anual=amort_anual,
        activos_fijos_brutos_serie=af_brutos_serie,
        dep_acumulada_serie=dep_acum_serie,
        activos_fijos_netos_serie=af_netos_serie,
        activos_diferidos_brutos=dif_bruto,
        activos_diferidos_brutos_serie=dif_brutos_serie,
        amort_acumulada_serie=amort_acum_serie,
        activos_diferidos_netos_serie=dif_netos_serie,
        valor_residual_ano5=valor_residual,
    )


def calcular_presupuesto_inversion(
    inputs: ModeloFinancieroInputs, ventas: VentasResult
) -> InversionResult:
    n = inputs.politicas.horizonte_anos
    inv = inputs.inversion_inicial

    af = inv.activos_fijos
    dif = inv.activos_intangibles + inv.activos_diferidos
    kt0 = inv.capital_trabajo
    total = af + dif + kt0

    distribucion = {
        "Fijo": af / total if total else 0.0,
        "Diferido": dif / total if total else 0.0,
        "Capital de trabajo": kt0 / total if total else 0.0,
    }

    kt_saldo: list[float] = [kt0]
    kt_flujo: list[float] = [-kt0]

    for idx in range(n - 1):
        # Año 1..N-1: KT crece según variación ventas (Año t+1 respecto a Año t)
        v_curr = ventas.ingresos_anuales[idx]
        v_next = ventas.ingresos_anuales[idx + 1]
        growth = (v_next - v_curr) / v_curr if v_curr else 0.0
        next_kt = kt_saldo[-1] * (1.0 + growth)
        kt_flujo.append(kt_saldo[-1] - next_kt)
        kt_saldo.append(next_kt)

    # Año N: recuperación 100% del capital de trabajo (CW[N] = 0, CX[N] = CW[N-1])
    kt_flujo.append(kt_saldo[-1])
    kt_saldo.append(0.0)

    return InversionResult(
        activos_fijos=af,
        activos_diferidos_total=dif,
        capital_trabajo_inicial=kt0,
        inversion_total=total,
        distribucion=distribucion,
        kt_saldo_anual=kt_saldo,
        kt_variacion_flujo=kt_flujo,
    )


def calcular_presupuesto_financiamiento(
    inputs: ModeloFinancieroInputs, inversion: InversionResult
) -> FinanciamientoResult:
    fin = inputs.financiamiento
    inv_total = inversion.inversion_total
    prestamo = inv_total * fin.tasa_endeudamiento
    aporte = inv_total - prestamo

    r_d = fin.tasa_interes_deuda
    gracia = fin.periodos_gracia
    n_pagos = fin.numero_pagos
    tot_periodos = gracia + n_pagos

    valor_financiar = prestamo * ((1.0 + r_d) ** gracia)
    if prestamo == 0.0:
        cuota = 0.0
    elif r_d == 0.0:
        cuota = valor_financiar / n_pagos
    else:
        cuota = (valor_financiar * r_d) / (1.0 - (1.0 + r_d) ** (-n_pagos))

    tabla: list[dict[str, float | int]] = [
        {
            "Año": 0,
            "Saldo Inicial": prestamo,
            "Cuota": 0.0,
            "Intereses": 0.0,
            "Amortizacion": 0.0,
            "Saldo Final": prestamo,
        }
    ]
    saldo_prev = prestamo
    for t in range(1, tot_periodos + 1):
        intereses = saldo_prev * r_d
        if inputs.modo_calculo == "exacto_sheets":
            cuota_t = 0.0 if t == gracia else cuota
        else:
            cuota_t = 0.0 if t <= gracia else cuota
        amort_t = cuota_t - intereses
        saldo_fin = saldo_prev - amort_t
        tabla.append({
            "Año": t,
            "Saldo Inicial": saldo_prev,
            "Cuota": cuota_t,
            "Intereses": intereses,
            "Amortizacion": amort_t,
            "Saldo Final": saldo_fin,
        })
        saldo_prev = saldo_fin

    return FinanciamientoResult(
        inversion_total=inv_total,
        prestamo_bancario=prestamo,
        aporte_socios=aporte,
        pct_deuda_real=prestamo / inv_total if inv_total else 0.0,
        pct_equity_real=aporte / inv_total if inv_total else 0.0,
        periodos_gracia=gracia,
        numero_pagos=n_pagos,
        periodos_totales=tot_periodos,
        valor_a_financiar=valor_financiar,
        cuota_anual=cuota,
        tabla_amortizacion=tabla,
    )
