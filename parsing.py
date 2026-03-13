from __future__ import annotations

import io
import math
import re
from dataclasses import dataclass

import pandas as pd


def _norm(s: object) -> str:
    if s is None:
        return ""
    return str(s).strip()


def _to_float(x: object) -> float:
    if x is None:
        return 0.0
    if isinstance(x, (int, float)):
        # pandas suele traer NaN como float("nan")
        try:
            if isinstance(x, float) and math.isnan(x):
                return 0.0
        except Exception:
            pass
        return float(x)
    s = str(x).strip()
    if not s:
        return 0.0
    if s.lower() == "nan":
        return 0.0
    # soporta 1.234,56 y 1234.56
    if s.count(",") == 1 and s.count(".") >= 1:
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


_LOCATION_SUFFIX_RE = re.compile(r"\s*\(\d+\)\s*$")


def _norm_location(loc: str) -> str:
    # "CERES/Stock/ALMACEN (278)" -> "CERES/Stock/ALMACEN"
    return _LOCATION_SUFFIX_RE.sub("", (loc or "").strip())


@dataclass(frozen=True)
class QuantRow:
    ubicacion: str
    producto: str
    cantidad: float
    unidad: str


@dataclass(frozen=True)
class ManualInvRow:
    ubicacion: str
    producto: str
    cantidad: float
    unidad: str


def _pick_column(
    df: pd.DataFrame,
    col_map: dict[str, object],
    preferred: list[str],
    fallback_pattern: str,
) -> object | None:
    # 1) match exact preferred keys (case-insensitive)
    for key in preferred:
        c = col_map.get(key)
        if c is not None:
            return c

    # 2) fallback regex over column names
    rx = re.compile(fallback_pattern, flags=re.IGNORECASE)
    for c in df.columns:
        name = str(c).strip()
        if rx.search(name):
            return c
    return None


def read_odoo_quant(file_bytes: bytes) -> list[QuantRow]:
    """
    Cantidades (stock.quant).xlsx

    Columnas típicas (pueden variar):
      - Ubicación
      - Producto
      - Cantidad en inventario / Cantidad / ...
      - Unidad de medida

    Tiene filas "encabezado" donde Producto está vacío (NaN) y Ubicación viene como "... (278)".
    Esas filas se ignoran.
    """
    df = pd.read_excel(io.BytesIO(file_bytes))
    col_map = {str(c).strip().lower(): c for c in df.columns}

    c_loc = col_map.get("ubicación") or col_map.get("ubicacion") or df.columns[0]
    c_prod = col_map.get("producto") or df.columns[1]

    c_qty = col_map.get("cantidad")
    if c_qty is None:
        # fallback: primera columna que contenga "cant"
        for c in df.columns:
            if "cant" in str(c).strip().lower():
                c_qty = c
                break

    c_uom = col_map.get("unidad de medida") or col_map.get("unidad") or col_map.get("uom")
    if c_uom is None:
        # fallback: última
        c_uom = df.columns[-1]

    out: list[QuantRow] = []
    for _, r in df.iterrows():
        loc = _norm(r.get(c_loc))
        prod = _norm(r.get(c_prod))
        if not prod:
            continue
        out.append(
            QuantRow(
                ubicacion=_norm_location(loc),
                producto=prod,
                cantidad=_to_float(r.get(c_qty)),
                unidad=_norm(r.get(c_uom)) or "u",
            )
        )
    return out


def read_manual_inventory(file_bytes: bytes) -> list[ManualInvRow]:
    """
    INVENTARIO (hecho a mano).

    ✅ FIX IMPORTANTE PARA PUNTA:
    Soporta variaciones de columna de cantidad, por ejemplo:
      - "Cantidades contadas" (CERES)
      - "Cantidades" / "Cantidad" (PUNTA)

    Columnas típicas:
      Producto | Cantidades(*) | Unidad de medida | Ubicación

    Filtra cantidad > 0 y producto no vacío.
    """
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    out: list[ManualInvRow] = []

    for sh in xls.sheet_names:
        df = xls.parse(sh)
        if df is None or df.empty:
            continue

        col_map = {str(c).strip().lower(): c for c in df.columns}

        c_prod = _pick_column(
            df,
            col_map,
            preferred=["producto", "product", "nombre"],
            fallback_pattern=r"\bproducto\b|\bproduct\b|\bnombre\b",
        )

        c_qty = _pick_column(
            df,
            col_map,
            preferred=[
                "cantidades contadas",
                "cantidad contada",
                "cantidades",
                "cantidad",
                "qty",
            ],
            fallback_pattern=r"\bcant\w*\b|\bqty\b",
        )

        c_uom = _pick_column(
            df,
            col_map,
            preferred=["unidad de medida", "unidad", "uom", "udm"],
            fallback_pattern=r"unidad|uom|medida|udm",
        )

        c_loc = _pick_column(
            df,
            col_map,
            preferred=["ubicación", "ubicacion", "location"],
            fallback_pattern=r"ubicaci\w*|location",
        )

        if not (c_prod and c_qty and c_uom and c_loc):
            continue

        for _, r in df.iterrows():
            prod = _norm(r.get(c_prod))
            if not prod:
                continue
            qty = _to_float(r.get(c_qty))
            if qty <= 0:
                continue
            loc = _norm_location(_norm(r.get(c_loc)))
            uom = _norm(r.get(c_uom)) or "u"
            out.append(ManualInvRow(ubicacion=loc, producto=prod, cantidad=qty, unidad=uom))

    return out


def read_odoo_costs(file_bytes: bytes) -> dict[str, float]:
    """
    Producto (product.template).xlsx
    Columnas típicas: 'Nombre' y 'Coste' (además de otras).
    """
    df = pd.read_excel(io.BytesIO(file_bytes))
    col_map = {str(c).strip().lower(): c for c in df.columns}

    c_name = col_map.get("nombre") or col_map.get("name") or df.columns[0]
    c_cost = col_map.get("coste") or col_map.get("costo") or col_map.get("cost")

    if c_cost is None:
        for c in df.columns:
            s = str(c).strip().lower()
            if "cost" in s or "coste" in s or "costo" in s:
                c_cost = c
                break
    if c_cost is None:
        c_cost = df.columns[1]

    out: dict[str, float] = {}
    for _, r in df.iterrows():
        name = _norm(r.get(c_name))
        if not name:
            continue
        out[name] = float(_to_float(r.get(c_cost)))
    return out