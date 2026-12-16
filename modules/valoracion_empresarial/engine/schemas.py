"""Pydantic schemas, country catalog, and default presets for the valuation model."""

from __future__ import annotations

from typing import Literal
from pydantic import BaseModel, Field, model_validator


CATALOGO_PAISES: dict[str, str] = {
    "colombia": "emergente",
    "ecuador": "emergente",
    "peru": "emergente",
    "mexico": "emergente",
    "brazil": "emergente",
    "salvador": "emergente",
    "chile": "emergente",
    "argentina": "emergente",
    "usa": "desarrollado",
    "canada": "desarrollado",
    "españa": "desarrollado",
    "rusia": "desarrollado",
    "italia": "desarrollado",
    "alemania": "desarrollado",
    "austria": "desarrollado",
    "polonia": "desarrollado",
    "rumania": "desarrollado",
    "china": "desarrollado",
    "japon": "desarrollado",
    "corea": "desarrollado",
    "iran": "desarrollado",
    "india": "emergente",
    "pakistan": "emergente",
    "irak": "emergente",
}

DEPARTAMENTOS: list[str] = ["produccion", "administracion", "ventas"]


class CargoNomina(BaseModel):
    """Single payroll position row from MODELO_FINANCIERO!H8:K22."""

    cargo: str = Field(..., min_length=1)
    cantidad: int = Field(..., ge=0)
    salario_mensual: float = Field(..., ge=0.0)
    departamento: Literal["produccion", "administracion", "ventas"]


class InversionInicialInputs(BaseModel):
    """Initial investment inputs (MODELO_FINANCIERO!B4:C9)."""

    activos_fijos: float = Field(21_000_000_000.0, ge=0.0)
    activos_intangibles: float = Field(19_000_000_000.0, ge=0.0)
    activos_diferidos: float = Field(1_000_000.0, ge=0.0)
    capital_trabajo: float = Field(9_000_000_000.0, ge=0.0)
    vida_util_activos_fijos: int = Field(15, ge=1)


class FinanciamientoInputs(BaseModel):
    """Debt financing inputs (MODELO_FINANCIERO!B11:C15)."""

    tasa_endeudamiento: float = Field(0.22, ge=0.0, le=1.0)
    tasa_interes_deuda: float = Field(0.05, ge=0.0, le=1.0)
    periodos_gracia: int = Field(1, ge=0, le=30)
    numero_pagos: int = Field(15, ge=1, le=50)


class CostoCapitalInputs(BaseModel):
    """Shareholder cost of capital / CAPM inputs (MODELO_FINANCIERO!B17:C26)."""

    pais: str = Field("usa")
    tasa_impuestos: float = Field(0.19, ge=0.0, le=1.0)
    tasa_libre_riesgo: float = Field(0.05, ge=0.0, le=1.0)
    rentabilidad_mercado: float = Field(0.11, ge=0.0, le=1.0)
    beta: float = Field(1.23, ge=0.0)
    riesgo_pais: float = Field(0.01, ge=0.0, le=1.0)
    prima_riesgo_adicional: float = Field(0.50, ge=0.0, le=2.0)
    tasa_crecimiento_perpetuo: float = Field(0.05, ge=-0.1, le=0.5)
    tasa_crecimiento_anual_accion: float = Field(0.10, ge=-0.5, le=2.0)


class VentasInputs(BaseModel):
    """Sales budget inputs (MODELO_FINANCIERO!E4:F9 + seasonality)."""

    demanda_anual: float = Field(17_600_000.0, ge=0.0)
    ticket_por_usuario: float = Field(2_200.0, ge=0.0)
    crecimiento_ticket: float = Field(0.04, ge=-0.5, le=2.0)
    crecimiento_demanda: float = Field(0.08, ge=-0.5, le=2.0)
    ingreso_financiero_pct: float = Field(0.01, ge=0.0, le=1.0)
    estacionalidad_trimestral: list[float] = Field(
        default_factory=lambda: [0.10, 0.15, 0.35, 0.40],
        min_length=4,
        max_length=4,
    )

    @model_validator(mode="after")
    def _validate_seasonality(self) -> "VentasInputs":
        total = sum(self.estacionalidad_trimestral)
        if abs(total - 1.0) > 1e-4:
            raise ValueError(
                f"La estacionalidad trimestral debe sumar 100% (1.0), actual: {total:.4f}"
            )
        return self


class CostosVariablesInputs(BaseModel):
    """Variable cost inputs (MODELO_FINANCIERO!E11:F13)."""

    costo_variable_por_usuario: float = Field(946.0, ge=0.0)
    vincular_a_ticket_pct: bool = Field(
        False,
        description="Si es True, calcula costo_variable = ticket_por_usuario * porcentaje_costo_ticket (como =F6*43/100 en Sheets).",
    )
    porcentaje_costo_ticket: float = Field(0.43, ge=0.0, le=2.0)
    crecimiento_costo_variable: float = Field(0.04, ge=-0.5, le=2.0)


class CostosFijosInputs(BaseModel):
    """Fixed general expenses inputs (MODELO_FINANCIERO!E17:F26)."""

    alquiler_por_local: float = Field(15_000.0, ge=0.0)
    servicios_publicos: float = Field(10_000.0, ge=0.0)
    papeleria_utiles: float = Field(1_000.0, ge=0.0)
    numero_locales: int = Field(500, ge=0)
    campanas_marketing: float = Field(10_000_000.0, ge=0.0)
    investigacion_desarrollo: float = Field(8_000_000.0, ge=0.0)
    campanas_mkt_por_ano: int = Field(36, ge=0)
    campanas_id_por_ano: int = Field(36, ge=0)
    tasa_inflacion: float = Field(0.07, ge=-0.2, le=2.0)


class NominaInputs(BaseModel):
    """Payroll inputs (MODELO_FINANCIERO!H4:K23)."""

    factor_prestacional: float = Field(1.48, ge=1.0, le=3.0)
    tasa_inflacion_nomina: float = Field(0.05, ge=-0.2, le=2.0)
    cargos: list[CargoNomina] = Field(default_factory=list)


class PoliticasModeloInputs(BaseModel):
    """Model policies hardcoded across the master budget workbook."""

    horizonte_anos: int = Field(5, ge=3, le=10)
    tasa_salvamento_activos_fijos: float = Field(0.15, ge=0.0, le=1.0)
    vida_util_intangibles: int = Field(10, ge=1, le=50)
    vida_util_diferidos: int = Field(5, ge=1, le=50)
    tasa_reparto_dividendos: float = Field(0.0, ge=0.0, le=1.0)
    incluir_valor_residual_ano5: bool = Field(
        False,
        description="En el Sheet original, CC14 está vacío (0); activar para recuperar el valor residual contable en año 5.",
    )


class MercadoExternoInputs(BaseModel):
    """External market inputs replacing GOOGLEFINANCE calls."""

    precio_accion_actual: float = Field(262.57, gt=0.0)
    trm_usdcop: float = Field(3497.38, gt=0.0)


class ModeloFinancieroInputs(BaseModel):
    """Complete centralized input schema for the valuation system."""

    ticket: str = Field("GOOGL", min_length=1)
    sector: str = Field("TECNOLOGIA", min_length=1)
    escenario: str = Field("OPTIMISTA", min_length=1)
    inversion_inicial: InversionInicialInputs = Field(default_factory=InversionInicialInputs)
    financiamiento: FinanciamientoInputs = Field(default_factory=FinanciamientoInputs)
    costo_capital: CostoCapitalInputs = Field(default_factory=CostoCapitalInputs)
    ventas: VentasInputs = Field(default_factory=VentasInputs)
    costos_variables: CostosVariablesInputs = Field(default_factory=CostosVariablesInputs)
    costos_fijos: CostosFijosInputs = Field(default_factory=CostosFijosInputs)
    nomina: NominaInputs = Field(default_factory=NominaInputs)
    politicas: PoliticasModeloInputs = Field(default_factory=PoliticasModeloInputs)
    mercado: MercadoExternoInputs = Field(default_factory=MercadoExternoInputs)
    modo_calculo: Literal["corregido", "exacto_sheets"] = Field(
        "corregido",
        description=(
            "'corregido' corrige los pesos invertidos del WACC, el exponente del año 5 en descuento "
            "y la condición de periodo de gracia; 'exacto_sheets' replica 1:1 las fórmulas del Google Sheet."
        ),
    )

    def resolved_costo_variable_unit(self) -> float:
        if self.costos_variables.vincular_a_ticket_pct:
            return self.ventas.ticket_por_usuario * self.costos_variables.porcentaje_costo_ticket
        return self.costos_variables.costo_variable_por_usuario


def default_cargos_googl() -> list[CargoNomina]:
    """Exact 15 payroll roles from MODELO_FINANCIERO!H8:K22."""
    return [
        CargoNomina(cargo="CEO", cantidad=10, salario_mensual=62_000, departamento="administracion"),
        CargoNomina(cargo="CFO", cantidad=10, salario_mensual=62_000, departamento="administracion"),
        CargoNomina(cargo="CTO", cantidad=10, salario_mensual=62_000, departamento="administracion"),
        CargoNomina(cargo="CPO", cantidad=10, salario_mensual=62_000, departamento="produccion"),
        CargoNomina(cargo="Secretarias", cantidad=120, salario_mensual=5_000, departamento="administracion"),
        CargoNomina(cargo="Contador", cantidad=80, salario_mensual=15_000, departamento="administracion"),
        CargoNomina(cargo="Auxiliar contable", cantidad=80, salario_mensual=13_000, departamento="administracion"),
        CargoNomina(cargo="Jefe administrativo", cantidad=60, salario_mensual=27_500, departamento="administracion"),
        CargoNomina(cargo="Jefe de ventas", cantidad=100, salario_mensual=27_500, departamento="ventas"),
        CargoNomina(cargo="Vendedores", cantidad=3_000, salario_mensual=13_000, departamento="ventas"),
        CargoNomina(cargo="Jefe de produccion", cantidad=40, salario_mensual=27_500, departamento="produccion"),
        CargoNomina(cargo="Supervisor de produccion", cantidad=100, salario_mensual=16_500, departamento="produccion"),
        CargoNomina(cargo="Operarios de produccion", cantidad=3_000, salario_mensual=13_000, departamento="produccion"),
        CargoNomina(cargo="Aseo", cantidad=300, salario_mensual=2_000, departamento="administracion"),
        CargoNomina(cargo="Vigilancia", cantidad=300, salario_mensual=2_000, departamento="administracion"),
    ]


def build_default_googl_optimista(
    modo_calculo: Literal["corregido", "exacto_sheets"] = "corregido",
) -> ModeloFinancieroInputs:
    """Returns the exact GOOGL OPTIMISTA configuration observed in MODELO_FINANCIERO."""
    return ModeloFinancieroInputs(
        ticket="GOOGL",
        sector="TECNOLOGIA",
        escenario="OPTIMISTA",
        costos_variables=CostosVariablesInputs(
            costo_variable_por_usuario=946.0,
            vincular_a_ticket_pct=True,
            porcentaje_costo_ticket=0.43,
            crecimiento_costo_variable=0.04,
        ),
        nomina=NominaInputs(
            factor_prestacional=1.48,
            tasa_inflacion_nomina=0.05,
            cargos=default_cargos_googl(),
        ),
        modo_calculo=modo_calculo,
    )


def build_presets() -> dict[str, ModeloFinancieroInputs]:
    """Built-in starter presets for quick executive scenario comparison."""
    base = build_default_googl_optimista()

    conservador = base.model_copy(deep=True)
    conservador.escenario = "CONSERVADOR"
    conservador.ventas.demanda_anual = 14_500_000.0
    conservador.ventas.crecimiento_demanda = 0.06
    conservador.ventas.crecimiento_ticket = 0.03
    conservador.costo_capital.prima_riesgo_adicional = 0.35

    pesimista = base.model_copy(deep=True)
    pesimista.escenario = "PESIMISTA"
    pesimista.ventas.demanda_anual = 11_500_000.0
    pesimista.ventas.crecimiento_demanda = 0.04
    pesimista.ventas.crecimiento_ticket = 0.02
    pesimista.costo_capital.prima_riesgo_adicional = 0.25

    return {
        "GOOGL - OPTIMISTA (Original)": base,
        "GOOGL - CONSERVADOR": conservador,
        "GOOGL - PESIMISTA": pesimista,
    }
