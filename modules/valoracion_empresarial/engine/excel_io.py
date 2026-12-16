"""Excel / JSON import & export helpers compatible with MODELO_FINANCIERO and DATOS DE SALIDA."""

from __future__ import annotations

from io import BytesIO
import json
from typing import Any
import openpyxl
import pandas as pd

from engine.outputs import FullValuationModel
from engine.schemas import (
    CargoNomina,
    ModeloFinancieroInputs,
    build_default_googl_optimista,
)


def parse_modelo_financiero_xlsx(file_bytes: bytes) -> ModeloFinancieroInputs:
    """Parse an exported Excel workbook containing a MODELO_FINANCIERO sheet."""
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
    sheet_name = "MODELO_FINANCIERO" if "MODELO_FINANCIERO" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]

    def val(cell_ref: str, default: Any = None) -> Any:
        v = ws[cell_ref].value
        return default if v is None or v == "" else v

    def num(cell_ref: str, default: float) -> float:
        v = val(cell_ref, default)
        if isinstance(v, (int, float)):
            return float(v)
        cleaned = str(v).replace("$", "").replace(",", "").replace("%", "").replace("años", "").replace("x", "").strip()
        try:
            return float(cleaned)
        except ValueError:
            return float(default)

    base = build_default_googl_optimista()
    base.ticket = str(val("C3", base.ticket)).strip()
    base.sector = str(val("F3", base.sector)).strip()
    base.escenario = str(val("I3", base.escenario)).strip()

    base.inversion_inicial.activos_fijos = num("C5", base.inversion_inicial.activos_fijos)
    base.inversion_inicial.activos_intangibles = num("C6", base.inversion_inicial.activos_intangibles)
    base.inversion_inicial.activos_diferidos = num("C7", base.inversion_inicial.activos_diferidos)
    base.inversion_inicial.capital_trabajo = num("C8", base.inversion_inicial.capital_trabajo)
    base.inversion_inicial.vida_util_activos_fijos = int(round(num("C9", base.inversion_inicial.vida_util_activos_fijos)))

    base.financiamiento.tasa_endeudamiento = num("C12", base.financiamiento.tasa_endeudamiento)
    base.financiamiento.tasa_interes_deuda = num("C13", base.financiamiento.tasa_interes_deuda)
    base.financiamiento.periodos_gracia = int(round(num("C14", base.financiamiento.periodos_gracia)))
    base.financiamiento.numero_pagos = int(round(num("C15", base.financiamiento.numero_pagos)))

    base.costo_capital.pais = str(val("C18", base.costo_capital.pais)).strip().lower()
    base.costo_capital.tasa_impuestos = num("C19", base.costo_capital.tasa_impuestos)
    base.costo_capital.tasa_libre_riesgo = num("C20", base.costo_capital.tasa_libre_riesgo)
    base.costo_capital.rentabilidad_mercado = num("C21", base.costo_capital.rentabilidad_mercado)
    base.costo_capital.beta = num("C22", base.costo_capital.beta)
    base.costo_capital.riesgo_pais = num("C23", base.costo_capital.riesgo_pais)
    base.costo_capital.prima_riesgo_adicional = num("C24", base.costo_capital.prima_riesgo_adicional)
    base.costo_capital.tasa_crecimiento_perpetuo = num("C25", base.costo_capital.tasa_crecimiento_perpetuo)
    base.costo_capital.tasa_crecimiento_anual_accion = num("C26", base.costo_capital.tasa_crecimiento_anual_accion)

    base.ventas.demanda_anual = num("F5", base.ventas.demanda_anual)
    base.ventas.ticket_por_usuario = num("F6", base.ventas.ticket_por_usuario)
    base.ventas.crecimiento_ticket = num("F7", base.ventas.crecimiento_ticket)
    base.ventas.crecimiento_demanda = num("F8", base.ventas.crecimiento_demanda)
    base.ventas.ingreso_financiero_pct = num("F9", base.ventas.ingreso_financiero_pct)

    base.costos_variables.vincular_a_ticket_pct = False
    base.costos_variables.costo_variable_por_usuario = num("F12", base.costos_variables.costo_variable_por_usuario)
    base.costos_variables.crecimiento_costo_variable = num("F13", base.costos_variables.crecimiento_costo_variable)

    base.costos_fijos.alquiler_por_local = num("F18", base.costos_fijos.alquiler_por_local)
    base.costos_fijos.servicios_publicos = num("F19", base.costos_fijos.servicios_publicos)
    base.costos_fijos.papeleria_utiles = num("F20", base.costos_fijos.papeleria_utiles)
    base.costos_fijos.numero_locales = int(round(num("F21", base.costos_fijos.numero_locales)))
    base.costos_fijos.campanas_marketing = num("F22", base.costos_fijos.campanas_marketing)
    base.costos_fijos.investigacion_desarrollo = num("F23", base.costos_fijos.investigacion_desarrollo)
    base.costos_fijos.campanas_mkt_por_ano = int(round(num("F24", base.costos_fijos.campanas_mkt_por_ano)))
    base.costos_fijos.campanas_id_por_ano = int(round(num("F25", base.costos_fijos.campanas_id_por_ano)))
    base.costos_fijos.tasa_inflacion = num("F26", base.costos_fijos.tasa_inflacion)

    base.nomina.factor_prestacional = num("I5", base.nomina.factor_prestacional)
    base.nomina.tasa_inflacion_nomina = num("I6", base.nomina.tasa_inflacion_nomina)

    cargos: list[CargoNomina] = []
    for row_idx in range(8, 23):
        cargo = val(f"H{row_idx}")
        if not cargo:
            continue
        qty = int(round(num(f"I{row_idx}", 0)))
        sal = num(f"J{row_idx}", 0.0)
        dpto = str(val(f"K{row_idx}", "administracion")).strip().lower()
        if dpto not in ("produccion", "administracion", "ventas"):
            dpto = "administracion"
        cargos.append(CargoNomina(cargo=str(cargo).strip(), cantidad=qty, salario_mensual=sal, departamento=dpto))
    if cargos:
        base.nomina.cargos = cargos

    return base


def export_full_report_xlsx(model: FullValuationModel) -> bytes:
    """Export all budgets, financial statements, valuation, and 51 KPIs to Excel."""
    buf = BytesIO()
    n = model.inputs.politicas.horizonte_anos
    cols_1_n = [f"Año {t}" for t in range(1, n + 1)]
    cols_0_n = [f"Año {t}" for t in range(0, n + 1)]

    er = model.estado_resultados
    df_er = pd.DataFrame(
        [
            er.ingresos,
            er.costos_variables,
            er.margen_contribucion,
            er.costos_fijos,
            er.ebitda,
            er.depreciacion,
            er.amortizacion,
            er.ebit,
            er.ingresos_financieros,
            er.gastos_financieros,
            er.uai,
            er.impuestos,
            er.udi,
        ],
        index=[
            "Ingresos",
            "- Costos variables",
            "= Margen de contribucion",
            "- Costos fijos",
            "= EBITDA",
            "- Depreciacion",
            "- Amortizacion",
            "= EBIT",
            "+ Ingresos financieros",
            "- Gastos financieros",
            "= UAI",
            "- Impuestos",
            "= UDI",
        ],
        columns=cols_1_n,
    )

    bg = model.balance_general
    df_bg = pd.DataFrame(
        [
            bg.efectivo,
            bg.inventario,
            bg.activos_corrientes,
            bg.activo_fijo_neto,
            bg.activo_diferido_neto,
            bg.activos_no_corrientes,
            bg.activos_totales,
            bg.obligaciones_financieras,
            bg.capital_social,
            bg.utilidad_ejercicio,
            bg.utilidades_acumuladas,
            bg.patrimonio_total,
            bg.pasivo_mas_patrimonio,
            bg.sumas_iguales,
        ],
        index=[
            "Efectivo",
            "Inventario",
            "Activos Corrientes",
            "Activo fijo neto",
            "Activo diferido neto",
            "Activos no Corrientes",
            "Activos Totales",
            "Obligaciones financieras",
            "Capital social",
            "Utilidad del ejercicio",
            "Utilidades Acumuladas",
            "Patrimonio Total",
            "PASIVO + PATRIMONIO",
            "SUMAS IGUALES",
        ],
        columns=cols_0_n,
    )

    fv = model.flujo_y_valoracion
    df_fc = pd.DataFrame(
        [
            fv.fco,
            fv.fce,
            fv.fcf,
            fv.saldo_inicial_efectivo,
            fv.saldo_final_efectivo,
        ],
        index=[
            "Flujo de Caja Operativo (FCO)",
            "Flujo de Caja Economico (FCE)",
            "Flujo de Caja Financiero (FCF)",
            "Saldo Inicial Efectivo",
            "Saldo Final Efectivo",
        ],
        columns=cols_0_n,
    )

    df_amort = pd.DataFrame(model.financiamiento.tabla_amortizacion)
    df_nom = pd.DataFrame(model.costos.nomina_detalle)
    df_kpis = pd.DataFrame([model.kpis_51])
    df_inputs = pd.DataFrame([json.loads(model.inputs.model_dump_json())])

    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_kpis.to_excel(writer, sheet_name="OUTPUTS_51_KPIS", index=False)
        df_er.to_excel(writer, sheet_name="ESTADO_RESULTADOS")
        df_bg.to_excel(writer, sheet_name="BALANCE_GENERAL")
        df_fc.to_excel(writer, sheet_name="FLUJO_CAJA")
        df_amort.to_excel(writer, sheet_name="AMORTIZACION_DEUDA", index=False)
        df_nom.to_excel(writer, sheet_name="NOMINA", index=False)
        df_inputs.to_excel(writer, sheet_name="INPUTS_JSON", index=False)

    return buf.getvalue()
