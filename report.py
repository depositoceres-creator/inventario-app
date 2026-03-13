from __future__ import annotations

from dataclasses import dataclass
from typing import Mapping, Optional
import pandas as pd


@dataclass(frozen=True)
class SectorTables:
    consumo: pd.DataFrame
    inventario: pd.DataFrame


@dataclass(frozen=True)
class ReportTables:
    resumen_consumo: pd.DataFrame
    resumen_inventario: pd.DataFrame
    sectores: dict[str, SectorTables]


OUT_COLS = ["Producto", "Cantidad", "Unidad de medida", "Costo"]


def _normalize_table(rows: list[dict], cost_map: Mapping[str, float]) -> pd.DataFrame:
    """
    Convierte una lista de dicts a DataFrame con columnas estándar y costo calculado.
    """
    df = pd.DataFrame(rows)

    # Asegurar columnas base
    if "Producto" not in df.columns:
        df["Producto"] = ""
    if "Cantidad" not in df.columns:
        df["Cantidad"] = 0.0
    if "Unidad de medida" not in df.columns:
        df["Unidad de medida"] = ""

    # Normalizaciones
    df["Producto"] = df["Producto"].astype(str).str.strip()
    df["Cantidad"] = pd.to_numeric(df["Cantidad"], errors="coerce").fillna(0.0)

    # Costo unitario por producto (vectorizado)
    unit_cost = df["Producto"].map(lambda p: float(cost_map.get(p, 0.0)))
    df["Costo"] = df["Cantidad"] * unit_cost

    # Orden y columnas finales
    df = df[OUT_COLS]
    return df


def build_tables(
    consumo_by_sector: dict[str, list[dict]],
    inventario_by_sector: dict[str, list[dict]],
    cost_map: Mapping[str, float],
    *,
    sector_order: Optional[list[str]] = None,
) -> ReportTables:
    """
    Mantiene compatibilidad con el esquema viejo:
      - consumo_by_sector: dict[sector] -> list[rows]
      - inventario_by_sector: dict[sector] -> list[rows]

    sector_order opcional para ordenar sectores (ej: SHEET_ORDER sin RESUMEN/COSTO).
    """
    if sector_order:
        sectores = [s for s in sector_order if (s in consumo_by_sector or s in inventario_by_sector)]
        # incluir cualquier otro sector no listado, al final
        extra = sorted(set(consumo_by_sector) | set(inventario_by_sector) - set(sectores))
        sectores.extend(extra)
    else:
        sectores = sorted(set(consumo_by_sector) | set(inventario_by_sector))

    sector_tables: dict[str, SectorTables] = {}
    resumen_rows_consumo: list[dict] = []
    resumen_rows_inventario: list[dict] = []

    for s in sectores:
        cdf = (
            _normalize_table(consumo_by_sector.get(s, []), cost_map)
            if consumo_by_sector.get(s)
            else pd.DataFrame(columns=OUT_COLS)
        )
        idf = (
            _normalize_table(inventario_by_sector.get(s, []), cost_map)
            if inventario_by_sector.get(s)
            else pd.DataFrame(columns=OUT_COLS)
        )

        resumen_rows_consumo.append(
            {"Sector": s, "Total": float(cdf["Costo"].sum()) if not cdf.empty else 0.0}
        )
        resumen_rows_inventario.append(
            {"Sector": s, "Total": float(idf["Costo"].sum()) if not idf.empty else 0.0}
        )

        sector_tables[s] = SectorTables(consumo=cdf, inventario=idf)

    resumen_consumo = pd.DataFrame(resumen_rows_consumo)
    resumen_inventario = pd.DataFrame(resumen_rows_inventario)

    return ReportTables(
        resumen_consumo=resumen_consumo,
        resumen_inventario=resumen_inventario,
        sectores=sector_tables,
    )


def build_tables_from_sector_tables(
    sector_tables: dict[str, dict[str, list[dict]]],
    cost_map: Mapping[str, float],
    *,
    sector_order: Optional[list[str]] = None,
) -> ReportTables:
    """
    Adaptado al esquema NUEVO del programa (streamlit_app):
      sector_tables: dict[sector] -> {"consumo": list[rows], "inventario": list[rows]}

    Compatible con CERES/Stock y PUNTA/Stock (o cualquier otra unidad) porque no asume nombres.
    """
    consumo_by: dict[str, list[dict]] = {}
    invent_by: dict[str, list[dict]] = {}

    for sector, t in (sector_tables or {}).items():
        consumo_by[sector] = list(t.get("consumo", []) or [])
        invent_by[sector] = list(t.get("inventario", []) or [])

    return build_tables(consumo_by, invent_by, cost_map, sector_order=sector_order)