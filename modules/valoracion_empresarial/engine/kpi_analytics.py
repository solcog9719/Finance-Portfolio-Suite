"""Analytics, parsing, normalization, and BI dataset helpers for the 51 output KPIs."""

from __future__ import annotations

from io import BytesIO
import json
from pathlib import Path
import re
from typing import Any

import pandas as pd

KPI_51_SCHEMA: list[tuple[str, str, str]] = [
    ("Fecha", "Identificación", "text"),
    ("Empresa", "Identificación", "text"),
    ("Sector", "Identificación", "text"),
    ("ESCENARIO", "Identificación", "text"),
    ("P/VENTAS", "Múltiplos Bursátiles", "ratio"),
    ("P/FCO", "Múltiplos Bursátiles", "ratio"),
    ("PER", "Múltiplos Bursátiles", "ratio"),
    ("Inversion", "Escala y P&L Año 1", "money"),
    ("Demanda", "Escala y P&L Año 1", "count"),
    ("Ingreso", "Escala y P&L Año 1", "money"),
    ("EBITDA", "Escala y P&L Año 1", "money"),
    ("UDI", "Escala y P&L Año 1", "money"),
    ("Impuestos", "Escala y P&L Año 1", "money"),
    ("Costo variable", "Escala y P&L Año 1", "money"),
    ("Costos fijos", "Escala y P&L Año 1", "money"),
    ("Nomina", "Escala y P&L Año 1", "money"),
    ("Marketing, I & D, otros.", "Escala y P&L Año 1", "money"),
    ("Costo anual x empleado", "Unit Economics y Talento", "money"),
    ("Costo mensual x empleado", "Unit Economics y Talento", "money"),
    ("GAO", "Unit Economics y Talento", "ratio"),
    ("Ticket x cliente", "Unit Economics y Talento", "money"),
    ("CAC", "Unit Economics y Talento", "money"),
    ("Numero de empleados", "Unit Economics y Talento", "count"),
    ("Numero de oficinas y bodegas", "Unit Economics y Talento", "count"),
    ("Crecimiento ingreso", "Crecimiento y Flujos", "pct"),
    ("Inflacion costo variable", "Crecimiento y Flujos", "pct"),
    ("Inflacion costo fijo", "Crecimiento y Flujos", "pct"),
    ("Crecimiento utilidad neta", "Crecimiento y Flujos", "pct"),
    ("Crecimiento flujo de caja operativo", "Crecimiento y Flujos", "pct"),
    ("Crecimiento flujo de caja Economico", "Crecimiento y Flujos", "pct"),
    ("Crecimiento flujo de caja financiero", "Crecimiento y Flujos", "pct"),
    ("Crecimiento de la accion", "Crecimiento y Flujos", "pct"),
    ("Margen bruto", "Márgenes y Eficiencia", "pct"),
    ("Margen EBITDA", "Márgenes y Eficiencia", "pct"),
    ("Margen neto", "Márgenes y Eficiencia", "pct"),
    ("Ingresos Financieros", "Márgenes y Eficiencia", "pct"),
    ("Rotacion activos", "Márgenes y Eficiencia", "ratio"),
    ("Precio accion", "Valoración y Capital", "money_small"),
    ("Precio teorico", "Valoración y Capital", "money_small"),
    ("Perpetuidad", "Valoración y Capital", "pct"),
    ("Ciclo efectivo", "Márgenes y Eficiencia", "count"),
    ("Endeudamiento", "Valoración y Capital", "pct"),
    ("Plazo deuda", "Valoración y Capital", "years"),
    ("WACC", "Valoración y Capital", "pct"),
    ("COK", "Valoración y Capital", "pct"),
    ("Beta", "Valoración y Capital", "ratio"),
    ("Costo deuda", "Valoración y Capital", "pct"),
    ("VAN", "Valoración y Capital", "money_small"),
    ("TIR", "Valoración y Capital", "pct"),
    ("BC", "Valoración y Capital", "ratio"),
    ("PayBack", "Valoración y Capital", "years"),
]

KPI_51_NAMES: list[str] = [k for k, _, _ in KPI_51_SCHEMA]
KPI_TYPE_MAP: dict[str, str] = {k: t for k, _, t in KPI_51_SCHEMA}
KPI_CAT_MAP: dict[str, str] = {k: c for k, c, _ in KPI_51_SCHEMA}
NUMERIC_KPI_NAMES: list[str] = [k for k, _, t in KPI_51_SCHEMA if t != "text"]


def parse_kpi_raw_value(raw: Any, kind: str) -> Any:
    """Parse formatted Google Sheets / Excel KPI strings into clean Python numbers."""
    if raw is None:
        return None
    if isinstance(raw, (int, float)):
        if pd.isna(raw):
            return None
        return float(raw)

    txt = str(raw).strip()
    if txt == "" or txt.lower() in ("nan", "none", "n/a", "-"):
        return None
    if kind == "text":
        return txt

    is_pct = "%" in txt
    cleaned = (
        txt.replace("$", "")
        .replace("%", "")
        .replace("años", "")
        .replace("anos", "")
        .replace("x", "")
        .replace(" ", "")
    )
    # Remove thousands commas cleanly
    cleaned = cleaned.replace(",", "")
    m = re.search(r"-?\d+(?:\.\d+)?", cleaned)
    if not m:
        return None
    val = float(m.group(0))
    if kind == "pct" and (is_pct or abs(val) > 1.5):
        val = val / 100.0
    return val


def normalize_kpi_record(raw_row: dict[str, Any]) -> dict[str, Any]:
    """Normalize a single dictionary row into the canonical 51-KPI schema."""
    stripped = {str(k).strip(): v for k, v in raw_row.items()}
    out: dict[str, Any] = {}
    for kpi_name, _, kind in KPI_51_SCHEMA:
        val = stripped.get(kpi_name)
        out[kpi_name] = parse_kpi_raw_value(val, kind)
    return out


def format_kpi_value(kpi_name: str, val: Any) -> str:
    """Human-readable display formatting for any of the 51 KPIs."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return "N/A"
    kind = KPI_TYPE_MAP.get(kpi_name, "text")
    if kind == "text":
        return str(val)
    fval = float(val)
    if kind == "pct":
        return f"{fval * 100:,.2f}%"
    if kind == "ratio":
        return f"{fval:,.2f}x"
    if kind == "years":
        return f"{fval:,.2f} años"
    if kind == "count":
        return f"{fval:,.0f}"
    if kind == "money_small":
        return f"$ {fval:,.2f}"
    if abs(fval) >= 1e9:
        return f"$ {fval / 1e9:,.2f} B"
    if abs(fval) >= 1e6:
        return f"$ {fval / 1e6:,.2f} M"
    return f"$ {fval:,.2f}"


def kpis_records_to_dataframe(records: list[dict[str, Any]]) -> pd.DataFrame:
    """Build an enriched DataFrame from normalized 51-KPI records."""
    normed = [normalize_kpi_record(r) for r in records]
    df = pd.DataFrame(normed)
    if df.empty:
        return df

    for col, _, kind in KPI_51_SCHEMA:
        if kind != "text" and col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    df["Etiqueta"] = (
        df["Empresa"].fillna("").astype(str).str.strip()
        + " · "
        + df["ESCENARIO"].fillna("").astype(str).str.strip()
        + " ("
        + df["Fecha"].fillna("").astype(str).str.strip()
        + ")"
    )
    df["Etiqueta Corta"] = (
        df["Empresa"].fillna("").astype(str).str.strip()
        + " · "
        + df["ESCENARIO"].fillna("").astype(str).str.strip()
    )
    df["Upside %"] = (df["Precio teorico"] / df["Precio accion"]) - 1.0
    df["Spread TIR-WACC"] = df["TIR"] - df["WACC"]
    df["Ratio Ticket/CAC"] = df["Ticket x cliente"] / df["CAC"]
    return df


def import_51_kpis_from_file(path: Path) -> list[dict[str, Any]]:
    """Load 51-KPI rows from CSV, XLSX, or JSON."""
    suffix = path.suffix.lower()
    if suffix == ".json":
        raw = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(raw, dict):
            raw = [raw]
        return [normalize_kpi_record(r) for r in raw]
    if suffix == ".csv":
        df = pd.read_csv(path)
        return [normalize_kpi_record(r) for r in df.to_dict(orient="records")]
    if suffix in (".xlsx", ".xls"):
        xl = pd.ExcelFile(BytesIO(path.read_bytes()))
        sheet = "OUTPUTS_51_KPIS" if "OUTPUTS_51_KPIS" in xl.sheet_names else xl.sheet_names[0]
        df = pd.read_excel(xl, sheet_name=sheet)
        return [normalize_kpi_record(r) for r in df.to_dict(orient="records")]
    raise ValueError(f"Formato no soportado: {suffix}")


def get_seed_51_kpis_path(base_dir: Path) -> Path:
    return base_dir / "data" / "datos_salida_51kpis.json"


def load_51_kpis_dataset(base_dir: Path, history_file: Path) -> list[dict[str, Any]]:
    """Load merged dataset: user saved runs + seeded Google Sheets DATOS DE SALIDA."""
    records: list[dict[str, Any]] = []
    if history_file.exists():
        try:
            loaded = json.loads(history_file.read_text(encoding="utf-8"))
            if isinstance(loaded, list):
                records.extend(normalize_kpi_record(r) for r in loaded)
        except Exception:
            pass

    seed_path = get_seed_51_kpis_path(base_dir)
    if not records and seed_path.exists():
        try:
            seeded = json.loads(seed_path.read_text(encoding="utf-8"))
            if isinstance(seeded, list):
                records.extend(normalize_kpi_record(r) for r in seeded)
        except Exception:
            pass

    return records
