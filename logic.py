from __future__ import annotations

from collections import defaultdict
from parsing import QuantRow, ManualInvRow

# Hojas y ubicaciones EXACTAS (sin el " (278)")
SECTORES = [
    ("BAR CONEXIÓN", "CERES/Stock/BAR CONEXION"),
    ("CERES ALMACEN", "CERES/Stock/ALMACEN"),
    ("CERES COCINA", "CERES/Stock/COCINA"),
    ("MERCURIO BODEGA", "CERES/Stock/MERCURIO/Bodega"),
    ("MERCURIO CAMARA-ALMACEN", "CERES/Stock/MERCURIO/Cocina-Eventos"),
    ("CATERING", "CERES/Stock/CATERING"),
]


# Hojas y ubicaciones EXACTAS para PUNTA/Stock
SECTORES_PUNTA = [
    ("PUNTA ALMACEN", "PUNTA/Stock/ALMACEN"),
    ("PUNTA APERITIVOS", "PUNTA/Stock/APERITIVOS"),
    ("PUNTA BODEGA", "PUNTA/Stock/BODEGA"),
    ("PUNTA CAMARA", "PUNTA/Stock/CAMARA"),
    ("PUNTA COCINA-EVENTOS", "PUNTA/Stock/COCINA-EVENTOS"),
    ("PUNTA GASEOSAS", "PUNTA/Stock/GASEOSAS"),
    ("CATERING", "PUNTA/Stock/CATERING"),
]


def _group_quant_by_location(quant_rows: list[QuantRow]) -> dict[str, list[QuantRow]]:
    by = defaultdict(list)
    for r in quant_rows:
        by[r.ubicacion].append(r)
    return by


def _group_manual_by_location(manual_rows: list[ManualInvRow]) -> dict[str, list[ManualInvRow]]:
    by = defaultdict(list)
    for r in manual_rows:
        by[r.ubicacion].append(r)
    return by


def build_sector_tables(
    quant_rows: list[QuantRow],
    manual_rows: list[ManualInvRow],
) -> dict[str, dict[str, list[dict]]]:
    """
    sector -> {"consumo": [...], "inventario": [...]}

    Consumo (por sector) = Cantidad(stock.quant) - Cantidad(inventario) por mismo Producto.
    Si el producto está en stock.quant pero no en inventario -> consumo = cantidad(stock.quant).
    CATERING no tiene inventario.
    """
    quant_by_loc = _group_quant_by_location(quant_rows)
    manual_by_loc = _group_manual_by_location(manual_rows)

    result: dict[str, dict[str, list[dict]]] = {}

    for sector, loc in SECTORES:
        qrows = quant_by_loc.get(loc, [])
        mrows = manual_by_loc.get(loc, [])

        inv_qty = defaultdict(float)
        inv_unit = {}
        for m in mrows:
            inv_qty[m.producto] += float(m.cantidad)
            inv_unit.setdefault(m.producto, m.unidad)

        inventario_table = [
            {"Producto": m.producto, "Cantidad": float(m.cantidad), "Unidad de medida": m.unidad}
            for m in mrows
        ]

        consumo_table = []
        for q in qrows:
            cons = float(q.cantidad) - float(inv_qty.get(q.producto, 0.0))
            consumo_table.append(
                {
                    "Producto": q.producto,
                    "Cantidad": cons,
                    "Unidad de medida": q.unidad or inv_unit.get(q.producto, "u"),
                }
            )

        consumo_table.sort(key=lambda x: (x.get("Producto") or ""))
        inventario_table.sort(key=lambda x: (x.get("Producto") or ""))

        if sector == "CATERING":
            inventario_table = []

        result[sector] = {"consumo": consumo_table, "inventario": inventario_table}

    return result


def build_sector_tables_punta(
    quant_rows: list[QuantRow],
    manual_rows: list[ManualInvRow],
) -> dict[str, dict[str, list[dict]]]:
    """Misma lógica que build_sector_tables(), pero para la unidad PUNTA/Stock."""
    quant_by_loc = _group_quant_by_location(quant_rows)
    manual_by_loc = _group_manual_by_location(manual_rows)

    result: dict[str, dict[str, list[dict]]] = {}

    for sector, loc in SECTORES_PUNTA:
        qrows = quant_by_loc.get(loc, [])
        mrows = manual_by_loc.get(loc, [])

        inv_qty = defaultdict(float)
        inv_unit = {}
        for m in mrows:
            inv_qty[m.producto] += float(m.cantidad)
            inv_unit.setdefault(m.producto, m.unidad)

        inventario_table = [
            {"Producto": m.producto, "Cantidad": float(m.cantidad), "Unidad de medida": m.unidad}
            for m in mrows
        ]

        consumo_table = []
        for q in qrows:
            cons = float(q.cantidad) - float(inv_qty.get(q.producto, 0.0))
            consumo_table.append(
                {
                    "Producto": q.producto,
                    "Cantidad": cons,
                    "Unidad de medida": q.unidad or inv_unit.get(q.producto, "u"),
                }
            )

        consumo_table.sort(key=lambda x: (x.get("Producto") or ""))
        inventario_table.sort(key=lambda x: (x.get("Producto") or ""))

        if sector == "CATERING":
            inventario_table = []

        result[sector] = {"consumo": consumo_table, "inventario": inventario_table}

    return result