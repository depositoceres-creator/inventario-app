from __future__ import annotations

import io
import unicodedata
from copy import copy
from typing import Any, Dict, List, Tuple, Optional

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Border, Font, Alignment


SHEET_ORDER = [
    "RESUMEN",
    "BAR CONEXIÓN",
    "CERES ALMACEN",
    "CERES COCINA",
    "MERCURIO BODEGA",
    "MERCURIO CAMARA-ALMACEN",
    "CATERING",
    "COSTO",
]

SHEET_ORDER_PUNTA = [
    "RESUMEN",
    "PUNTA ALMACEN",
    "PUNTA APERITIVOS",
    "PUNTA BODEGA",
    "PUNTA CAMARA",
    "PUNTA COCINA-EVENTOS",
    "PUNTA GASEOSAS",
    "CATERING",
    "COSTO",
]


# ============================================================
# Helpers básicos
# ============================================================
def _is_merged(ws, r: int, c: int) -> bool:
    return isinstance(ws.cell(r, c), MergedCell)


def _copy_style(dst, src):
    dst._style = copy(src._style)
    dst.number_format = src.number_format
    dst.font = copy(src.font)
    dst.fill = copy(src.fill)
    dst.border = copy(src.border)
    dst.alignment = copy(src.alignment)
    dst.protection = copy(src.protection)


def _set_like(ws, r: int, c: int, value: Any, tpl_cell) -> bool:
    if _is_merged(ws, r, c):
        return False
    cell = ws.cell(r, c)
    cell.value = value
    _copy_style(cell, tpl_cell)
    return True


def _clear_values(ws, r1: int, r2: int, c1: int, c2: int):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            if _is_merged(ws, r, c):
                continue
            ws.cell(r, c).value = None


def _ensure_col_width(ws, col_idx: int, min_width: float):
    letter = get_column_letter(col_idx)
    dim = ws.column_dimensions[letter]
    current = dim.width or 0
    if current < min_width:
        dim.width = min_width


def _find_row_anywhere(ws, text: str, max_cols: int = 40) -> int | None:
    t = text.upper()
    maxc = min(ws.max_column or 1, max_cols)
    for r in range(1, (ws.max_row or 1) + 1):
        for c in range(1, maxc + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and t in v.upper():
                return r
    return None


def _safe_float(x: Any) -> float:
    if x is None:
        return 0.0
    try:
        s = str(x).strip()
        if not s or s.lower() == "nan":
            return 0.0
        if s.count(",") == 1 and s.count(".") >= 1:
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", ".")
        return float(s)
    except Exception:
        try:
            return float(x)
        except Exception:
            return 0.0


def _valid_product(p: Any) -> bool:
    s = str(p).strip() if p is not None else ""
    return bool(s) and s.lower() != "nan"


def _rename_sheet(wb, old: str, new: str):
    if old in wb.sheetnames and new not in wb.sheetnames:
        wb[old].title = new


def _norm(s: str) -> str:
    s = s or ""
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return s.strip().upper()


# ============================================================
# Header styles (para corregir bordes en BAR CONEXIÓN y clones)
# ============================================================
def _snap_cell_style(cell):
    return (
        copy(cell._style),
        cell.number_format,
        copy(cell.font),
        copy(cell.fill),
        copy(cell.border),
        copy(cell.alignment),
        copy(cell.protection),
    )


def _apply_cell_style(cell, snap):
    st, nf, font, fill, border, align, prot = snap
    cell._style = copy(st)
    cell.number_format = nf
    cell.font = copy(font)
    cell.fill = copy(fill)
    cell.border = copy(border)
    cell.alignment = copy(align)
    cell.protection = copy(prot)


def _capture_header_styles(ws) -> Dict[Tuple[int, int], tuple]:
    # Row 3: B..E y H..K
    styles: Dict[Tuple[int, int], tuple] = {}
    r = 3
    for c in range(2, 6):  # B..E
        if not _is_merged(ws, r, c):
            styles[(r, c)] = _snap_cell_style(ws.cell(r, c))
    for c in range(8, 12):  # H..K
        if not _is_merged(ws, r, c):
            styles[(r, c)] = _snap_cell_style(ws.cell(r, c))
    return styles


def _apply_header_styles(ws, styles: Dict[Tuple[int, int], tuple]):
    for (r, c), snap in styles.items():
        if _is_merged(ws, r, c):
            continue
        _apply_cell_style(ws.cell(r, c), snap)


# ============================================================
# Limpieza a blanco REAL (sin “celestes fantasma”)
# ============================================================
_BLANK_FILL = PatternFill()
_BLANK_BORDER = Border()
_BLANK_FONT = Font()
_BLANK_ALIGN = Alignment()
_BLANK_NUMFMT = "General"


def _clear_to_blank(ws, r: int, c: int):
    if _is_merged(ws, r, c):
        return
    cell = ws.cell(r, c)
    cell.value = None
    cell.fill = _BLANK_FILL
    cell.border = _BLANK_BORDER
    cell.font = _BLANK_FONT
    cell.alignment = _BLANK_ALIGN
    cell.number_format = _BLANK_NUMFMT


# ============================================================
# Move block (2 filas) preservando estilo y merges
# ============================================================
def _merged_ranges_in_block(ws, top: int, n_rows: int, c1: int, c2: int):
    out = []
    bottom = top + n_rows - 1
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= top and rng.max_row <= bottom and rng.min_col >= c1 and rng.max_col <= c2:
            out.append(rng)
    return out


def _move_block(ws, src_top: int, n_rows: int, c1: int, c2: int, dst_top: int):
    if src_top == dst_top:
        return

    src_merges = _merged_ranges_in_block(ws, src_top, n_rows, c1, c2)
    dst_merges = _merged_ranges_in_block(ws, dst_top, n_rows, c1, c2)

    for rng in src_merges:
        ws.unmerge_cells(str(rng))
    for rng in dst_merges:
        ws.unmerge_cells(str(rng))

    snap = {}
    for r in range(src_top, src_top + n_rows):
        for c in range(c1, c2 + 1):
            if _is_merged(ws, r, c):
                continue
            cell = ws.cell(r, c)
            snap[(r - src_top, c - c1)] = (
                cell.value,
                copy(cell._style),
                cell.number_format,
                copy(cell.font),
                copy(cell.fill),
                copy(cell.border),
                copy(cell.alignment),
                copy(cell.protection),
            )

    for r in range(src_top, src_top + n_rows):
        for c in range(c1, c2 + 1):
            _clear_to_blank(ws, r, c)
    for r in range(dst_top, dst_top + n_rows):
        for c in range(c1, c2 + 1):
            _clear_to_blank(ws, r, c)

    for (ro, co), pack in snap.items():
        r = dst_top + ro
        c = c1 + co
        if _is_merged(ws, r, c):
            continue
        v, st, nf, font, fill, border, align, prot = pack
        cell = ws.cell(r, c)
        cell.value = v
        cell._style = st
        cell.number_format = nf
        cell.font = font
        cell.fill = fill
        cell.border = border
        cell.alignment = align
        cell.protection = prot

    delta = dst_top - src_top
    for rng in src_merges:
        new_min_r = rng.min_row + delta
        new_max_r = rng.max_row + delta
        new = f"{get_column_letter(rng.min_col)}{new_min_r}:{get_column_letter(rng.max_col)}{new_max_r}"
        ws.merge_cells(new)


# ============================================================
# Normalizar layout del TOTAL
#   CONSUMO: label B:E, value D:E, fórmula en D
#   INVENTARIO: label H:K, value J:K, fórmula en J
# ============================================================
def _unmerge_intersecting(ws, r: int, c1: int, c2: int):
    to_unmerge = []
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row <= r <= rng.max_row and not (rng.max_col < c1 or rng.min_col > c2):
            to_unmerge.append(str(rng))
    for s in to_unmerge:
        ws.unmerge_cells(s)


def _standardize_total_block(ws, label_row: int, kind: str):
    if kind == "consumo":
        c1, c2 = 2, 5  # B..E
        v1, v2 = 4, 5  # D..E
    else:
        c1, c2 = 8, 11  # H..K
        v1, v2 = 10, 11  # J..K

    _unmerge_intersecting(ws, label_row, c1, c2)
    ws.merge_cells(start_row=label_row, start_column=c1, end_row=label_row, end_column=c2)

    val_row = label_row + 1
    _unmerge_intersecting(ws, val_row, c1, c2)
    ws.merge_cells(start_row=val_row, start_column=v1, end_row=val_row, end_column=v2)


# ============================================================
# COSTO
# ============================================================
def _write_cost_sheet(wb, cost_rows: List[Tuple[str, float]]):
    if "COSTO" not in wb.sheetnames:
        wb.create_sheet("COSTO")
    ws = wb["COSTO"]

    for r in range(1, max(ws.max_row, 2) + 1):
        ws.cell(r, 1).value = None
        ws.cell(r, 2).value = None

    ws["A1"].value = "Nombre"
    ws["B1"].value = "Coste"

    for i, (name, cost) in enumerate(cost_rows, start=2):
        ws.cell(i, 1).value = name
        ws.cell(i, 2).value = float(cost)


# ============================================================
# Sector sheet (CONSUMO/INVENTARIO)
# Devuelve refs para RESUMEN (fórmulas a celdas totales)
# ============================================================
def _write_sector_sheet(
    ws,
    consumo_rows: List[dict],
    invent_rows: List[dict] | None,
    *,
    header_styles: Optional[Dict[Tuple[int, int], tuple]] = None,
) -> Dict[str, str]:
    START_ROW = 4

    if header_styles:
        _apply_header_styles(ws, header_styles)

    consumo_rows = [
    r for r in (consumo_rows or [])
    if _valid_product(r.get("Producto")) and abs(_safe_float(r.get("Cantidad"))) > 1e-9
]
    if invent_rows is not None:
        invent_rows = [
            r for r in (invent_rows or [])
            if _valid_product(r.get("Producto")) and _safe_float(r.get("Cantidad")) > 0
        ]

    total_c_row = _find_row_anywhere(ws, "TOTAL CONSUMO")
    if total_c_row is None:
        raise ValueError(f"No encontré 'TOTAL CONSUMO' en la hoja {ws.title}.")

    total_i_row = None
    if invent_rows is not None:
        total_i_row = _find_row_anywhere(ws, "TOTAL INVENTARIO")
        if total_i_row is None:
            raise ValueError(f"No encontré 'TOTAL INVENTARIO' en la hoja {ws.title}.")

    nC = len(consumo_rows)
    nI = len(invent_rows) if invent_rows is not None else 0

    capC = (total_c_row - 1) - START_ROW + 1
    if (nC + 1) > capC:
        ws.insert_rows(total_c_row, amount=((nC + 1) - capC))
        total_c_row = _find_row_anywhere(ws, "TOTAL CONSUMO")
        if invent_rows is not None:
            total_i_row = _find_row_anywhere(ws, "TOTAL INVENTARIO")

    if invent_rows is not None and total_i_row is not None:
        capI = (total_i_row - 1) - START_ROW + 1
        if (nI + 1) > capI:
            ws.insert_rows(total_i_row, amount=((nI + 1) - capI))
            total_c_row = _find_row_anywhere(ws, "TOTAL CONSUMO")
            total_i_row = _find_row_anywhere(ws, "TOTAL INVENTARIO")

    total_c_row = _find_row_anywhere(ws, "TOTAL CONSUMO")
    if total_c_row is None:
        raise ValueError(f"Perdí 'TOTAL CONSUMO' en {ws.title}.")
    if invent_rows is not None:
        total_i_row = _find_row_anywhere(ws, "TOTAL INVENTARIO")
        if total_i_row is None:
            raise ValueError(f"Perdí 'TOTAL INVENTARIO' en {ws.title}.")

    tplB, tplC, tplD, tplE = ws.cell(START_ROW, 2), ws.cell(START_ROW, 3), ws.cell(START_ROW, 4), ws.cell(START_ROW, 5)
    tplH, tplI, tplJ, tplK = ws.cell(START_ROW, 8), ws.cell(START_ROW, 9), ws.cell(START_ROW, 10), ws.cell(START_ROW, 11)

    _clear_values(ws, START_ROW, total_c_row - 1, 2, 5)
    if invent_rows is not None and total_i_row is not None:
        _clear_values(ws, START_ROW, total_i_row - 1, 8, 11)

    capC = (total_c_row - 1) - START_ROW + 1
    for i in range(capC):
        r = START_ROW + i
        if i < nC:
            row = consumo_rows[i]
            prod = str(row.get("Producto", "") or "").strip()
            qty = _safe_float(row.get("Cantidad"))
            uom = str(row.get("Unidad de medida", "") or "").strip()

            _set_like(ws, r, 2, prod, tplB)
            _set_like(ws, r, 3, qty, tplC)
            _set_like(ws, r, 4, uom, tplD)

            prod_cell = ws.cell(r, 2).coordinate
            qty_cell = ws.cell(r, 3).coordinate
            _set_like(ws, r, 5, f"=IFERROR({qty_cell}*VLOOKUP({prod_cell},COSTO!A:B,2,FALSE),0)", tplE)
        else:
            for c in (2, 3, 4, 5):
                _clear_to_blank(ws, r, c)

    if invent_rows is not None and total_i_row is not None:
        capI = (total_i_row - 1) - START_ROW + 1
        for i in range(capI):
            r = START_ROW + i
            if i < nI:
                row = invent_rows[i]
                prod = str(row.get("Producto", "") or "").strip()
                qty = _safe_float(row.get("Cantidad"))
                uom = str(row.get("Unidad de medida", "") or "").strip()

                _set_like(ws, r, 8, prod, tplH)
                _set_like(ws, r, 9, qty, tplI)
                _set_like(ws, r, 10, uom, tplJ)

                prod_cell = ws.cell(r, 8).coordinate
                qty_cell = ws.cell(r, 9).coordinate
                _set_like(ws, r, 11, f"=IFERROR({qty_cell}*VLOOKUP({prod_cell},COSTO!A:B,2,FALSE),0)", tplK)
            else:
                for c in (8, 9, 10, 11):
                    _clear_to_blank(ws, r, c)

    desired_c_label = START_ROW + nC + 1
    if desired_c_label != total_c_row:
        _move_block(ws, total_c_row, 2, 2, 5, desired_c_label)
        total_c_row = desired_c_label

    if invent_rows is not None and total_i_row is not None:
        desired_i_label = START_ROW + nI + 1
        if desired_i_label != total_i_row:
            _move_block(ws, total_i_row, 2, 8, 11, desired_i_label)
            total_i_row = desired_i_label

    # --- TOTAL CONSUMO
    _standardize_total_block(ws, total_c_row, "consumo")
    total_c_val_row = total_c_row + 1
    cons_label_style_src = ws.cell(total_c_row, 2)        # B (top-left merged)
    cons_value_style_src = ws.cell(total_c_val_row, 4)    # D (top-left merged)

    cons_formula_cell = ws.cell(total_c_val_row, 4)  # D
    if nC <= 0:
        cons_formula_cell.value = "=0"
    else:
        cons_formula_cell.value = f"=SUM(E{START_ROW}:E{START_ROW + nC - 1})"
    cons_ref = f"='{ws.title}'!D{total_c_val_row}"

    # --- TOTAL INVENTARIO
    inv_ref = ""
    if invent_rows is not None and total_i_row is not None:
        _standardize_total_block(ws, total_i_row, "inventario")
        total_i_val_row = total_i_row + 1

        # ✅ FIX ESTÉTICO: clonar el estilo del TOTAL CONSUMO al TOTAL INVENTARIO
        _copy_style(ws.cell(total_i_row, 8), cons_label_style_src)       # H
        _copy_style(ws.cell(total_i_val_row, 10), cons_value_style_src)  # J

        inv_formula_cell = ws.cell(total_i_val_row, 10)  # J
        if nI <= 0:
            inv_formula_cell.value = "=0"
        else:
            inv_formula_cell.value = f"=SUM(K{START_ROW}:K{START_ROW + nI - 1})"
        inv_ref = f"='{ws.title}'!J{total_i_val_row}"

    _ensure_col_width(ws, 5, 16)
    _ensure_col_width(ws, 11, 16)

    return {"cons_ref": cons_ref, "inv_ref": inv_ref}


# ============================================================
# RESUMEN (por fórmulas, sin ensuciar columnas)
# ============================================================
def _find_cell_any(ws, text: str, max_row: int = 30, max_col: int = 30) -> Optional[Tuple[int, int]]:
    target = _norm(text)
    for r in range(1, min(max_row, ws.max_row or max_row) + 1):
        for c in range(1, min(max_col, ws.max_column or max_col) + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and _norm(v) == target:
                return (r, c)
    return None


def _find_row_in_col(ws, col: int, text: str, max_row: int = 80) -> Optional[int]:
    target = _norm(text)
    for r in range(1, min(max_row, ws.max_row or max_row) + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and _norm(v) == target:
            return r
    return None


def _write_resumen_formulas(ws, totals_ref: Dict[str, Dict[str, str]], include_catering: bool):
    consumo_hdr = _find_cell_any(ws, "CONSUMO")
    inv_hdr = _find_cell_any(ws, "INVENTARIO")

    if not consumo_hdr or not inv_hdr:
        consumo_sector_col = 2  # B
        inv_sector_col = 7      # G
        consumo_hdr_row = 2
        inv_hdr_row = 2
    else:
        consumo_sector_col = consumo_hdr[1]
        inv_sector_col = inv_hdr[1]
        consumo_hdr_row = consumo_hdr[0]
        inv_hdr_row = inv_hdr[0]

    consumo_amt_col = consumo_sector_col + 2
    inv_amt_col = inv_sector_col + 2
    consumo_out_col = consumo_amt_col + 1
    inv_out_col = inv_amt_col + 1

    cons_sectors = [
        "BAR CONEXIÓN",
        "CERES ALMACEN",
        "CERES COCINA",
        "MERCURIO BODEGA",
        "MERCURIO CAMARA-ALMACEN",
        "CATERING",
    ]
    inv_sectors = [
        "BAR CONEXIÓN",
        "CERES ALMACEN",
        "CERES COCINA",
        "MERCURIO BODEGA",
        "MERCURIO CAMARA-ALMACEN",
    ]

    r_total_cons = _find_row_in_col(ws, consumo_sector_col, "TOTAL")
    if r_total_cons:
        for r in range(consumo_hdr_row + 1, r_total_cons + 2):
            if not _is_merged(ws, r, consumo_amt_col):
                ws.cell(r, consumo_amt_col).value = None
            if consumo_out_col <= ws.max_column and not _is_merged(ws, r, consumo_out_col):
                ws.cell(r, consumo_out_col).value = None

    r_total_inv = _find_row_in_col(ws, inv_sector_col, "TOTAL")
    if r_total_inv:
        for r in range(inv_hdr_row + 1, r_total_inv + 2):
            if not _is_merged(ws, r, inv_amt_col):
                ws.cell(r, inv_amt_col).value = None
            if inv_out_col <= ws.max_column and not _is_merged(ws, r, inv_out_col):
                ws.cell(r, inv_out_col).value = None

    cons_cells_for_sum: List[str] = []
    for s in cons_sectors:
        r = _find_row_in_col(ws, consumo_sector_col, s)
        if not r:
            continue

        if s == "CATERING" and not include_catering:
            ws.cell(r, consumo_amt_col).value = "=0"
            cons_cells_for_sum.append(f"{get_column_letter(consumo_amt_col)}{r}")
            continue

        ref = totals_ref.get(s, {}).get("cons_ref", "")
        ws.cell(r, consumo_amt_col).value = ref if ref else "=0"
        cons_cells_for_sum.append(f"{get_column_letter(consumo_amt_col)}{r}")

    inv_cells_for_sum: List[str] = []
    for s in inv_sectors:
        r = _find_row_in_col(ws, inv_sector_col, s)
        if not r:
            continue
        ref = totals_ref.get(s, {}).get("inv_ref", "")
        ws.cell(r, inv_amt_col).value = ref if ref else "=0"
        inv_cells_for_sum.append(f"{get_column_letter(inv_amt_col)}{r}")

    r_cat_inv = _find_row_in_col(ws, inv_sector_col, "CATERING")
    if r_cat_inv:
        ws.cell(r_cat_inv, inv_sector_col).value = None
        ws.cell(r_cat_inv, inv_amt_col).value = None
        if inv_out_col <= ws.max_column:
            ws.cell(r_cat_inv, inv_out_col).value = None

    if r_total_cons:
        val_row = r_total_cons + 1
        target_cell = ws.cell(val_row, consumo_sector_col) if _is_merged(ws, val_row, consumo_amt_col) else ws.cell(val_row, consumo_amt_col)
        target_cell.value = "=SUM(" + ",".join(cons_cells_for_sum) + ")" if cons_cells_for_sum else "=0"

    if r_total_inv:
        val_row = r_total_inv + 1
        target_cell = ws.cell(val_row, inv_sector_col) if _is_merged(ws, val_row, inv_amt_col) else ws.cell(val_row, inv_amt_col)
        target_cell.value = "=SUM(" + ",".join(inv_cells_for_sum) + ")" if inv_cells_for_sum else "=0"


# ============================================================
# API PRINCIPAL (CERES/Stock) - no cambia lógica, solo fixes estéticos
# ============================================================
def export_with_template(
    template_bytes: bytes,
    tables_by_sector: Optional[Dict[str, dict]] = None,
    sector_tables: Optional[Dict[str, dict]] = None,
    cost_rows: Optional[List[Tuple[str, float]]] = None,
    resumen_rows: Optional[List[dict]] = None,
) -> bytes:
    wb = load_workbook(io.BytesIO(template_bytes))

    _rename_sheet(wb, "BAR CONEXION", "BAR CONEXIÓN")

    sector_tables = sector_tables or tables_by_sector or {}
    cost_rows = cost_rows or []

    include_catering = bool(sector_tables.get("CATERING", {}).get("consumo"))

    keep = [
        "RESUMEN",
        "BAR CONEXIÓN",
        "CERES ALMACEN",
        "CERES COCINA",
        "MERCURIO BODEGA",
        "MERCURIO CAMARA-ALMACEN",
        "COSTO",
    ]
    if include_catering:
        keep.insert(-1, "CATERING")

    # Capturar estilos de header desde una hoja “buena”
    ref_name = "CERES ALMACEN" if "CERES ALMACEN" in wb.sheetnames else None
    if not ref_name:
        for cand in keep:
            if cand in wb.sheetnames and cand not in ("RESUMEN", "COSTO"):
                ref_name = cand
                break
    header_styles = _capture_header_styles(wb[ref_name]) if ref_name else {}

    for sh in list(wb.sheetnames):
        if sh not in keep:
            wb.remove(wb[sh])

    _write_cost_sheet(wb, cost_rows)
    if "COSTO" in wb.sheetnames:
        wb["COSTO"].sheet_state = "hidden"

    totals_ref: Dict[str, Dict[str, str]] = {}
    for sh in keep:
        if sh in ("RESUMEN", "COSTO"):
            continue
        t = sector_tables.get(sh, {"consumo": [], "inventario": []})
        consumo = t.get("consumo", []) or []
        invent = None if sh == "CATERING" else (t.get("inventario", []) or [])
        totals_ref[sh] = _write_sector_sheet(wb[sh], consumo, invent, header_styles=header_styles)

    if "RESUMEN" in wb.sheetnames:
        _write_resumen_formulas(wb["RESUMEN"], totals_ref, include_catering)

    desired = [s for s in SHEET_ORDER if s in wb.sheetnames]
    wb._sheets = [wb[s] for s in desired]

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ============================================================
# PUNTA/Stock - misma lógica + fixes estéticos
# ============================================================
def _copy_row_style(ws, src_row: int, dst_row: int, max_col: int = 12):
    for c in range(1, max_col + 1):
        src = ws.cell(src_row, c)
        dst = ws.cell(dst_row, c)
        if isinstance(src, MergedCell) or isinstance(dst, MergedCell):
            continue
        dst._style = copy(src._style)
        dst.number_format = src.number_format
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.protection = copy(src.protection)


def _prepare_resumen_punta(ws):
    cons_sectors = [
        "PUNTA ALMACEN",
        "PUNTA APERITIVOS",
        "PUNTA BODEGA",
        "PUNTA CAMARA",
        "PUNTA COCINA-EVENTOS",
        "PUNTA GASEOSAS",
        "CATERING",
    ]
    inv_sectors = [
        "PUNTA ALMACEN",
        "PUNTA APERITIVOS",
        "PUNTA BODEGA",
        "PUNTA CAMARA",
        "PUNTA COCINA-EVENTOS",
        "PUNTA GASEOSAS",
    ]

    consumo_hdr = _find_cell_any(ws, "CONSUMO")
    inv_hdr = _find_cell_any(ws, "INVENTARIO")
    consumo_sector_col = consumo_hdr[1] if consumo_hdr else 2
    inv_sector_col = inv_hdr[1] if inv_hdr else 7

    start_row = (consumo_hdr[0] + 1) if consumo_hdr else 3
    total_row = _find_row_in_col(ws, consumo_sector_col, "TOTAL")
    if not total_row:
        return

    current_rows = total_row - start_row
    desired_rows = len(cons_sectors)
    if desired_rows > current_rows:
        add = desired_rows - current_rows
        insert_at = total_row
        ws.insert_rows(insert_at, amount=add)

        for i in range(add):
            r = insert_at + i
            _copy_row_style(ws, start_row, r, max_col=max(12, ws.max_column or 12))
            ws.merge_cells(start_row=r, start_column=consumo_sector_col, end_row=r, end_column=consumo_sector_col + 1)
            ws.merge_cells(start_row=r, start_column=inv_sector_col, end_row=r, end_column=inv_sector_col + 1)

    for i, name in enumerate(cons_sectors):
        r = start_row + i
        ws.cell(r, consumo_sector_col).value = name

    for i in range(len(cons_sectors)):
        r = start_row + i
        if i < len(inv_sectors):
            ws.cell(r, inv_sector_col).value = inv_sectors[i]
        else:
            ws.cell(r, inv_sector_col).value = None


def _write_resumen_formulas_punta(ws, totals_ref: Dict[str, Dict[str, str]]):
    consumo_hdr = _find_cell_any(ws, "CONSUMO")
    inv_hdr = _find_cell_any(ws, "INVENTARIO")

    consumo_sector_col = consumo_hdr[1] if consumo_hdr else 2
    inv_sector_col = inv_hdr[1] if inv_hdr else 7
    consumo_hdr_row = consumo_hdr[0] if consumo_hdr else 2
    inv_hdr_row = inv_hdr[0] if inv_hdr else 2

    consumo_amt_col = consumo_sector_col + 2
    inv_amt_col = inv_sector_col + 2

    consumo_out_col = consumo_amt_col + 1
    inv_out_col = inv_amt_col + 1

    cons_sectors = [
        "PUNTA ALMACEN",
        "PUNTA APERITIVOS",
        "PUNTA BODEGA",
        "PUNTA CAMARA",
        "PUNTA COCINA-EVENTOS",
        "PUNTA GASEOSAS",
        "CATERING",
    ]
    inv_sectors = [
        "PUNTA ALMACEN",
        "PUNTA APERITIVOS",
        "PUNTA BODEGA",
        "PUNTA CAMARA",
        "PUNTA COCINA-EVENTOS",
        "PUNTA GASEOSAS",
    ]

    r_total_cons = _find_row_in_col(ws, consumo_sector_col, "TOTAL")
    if r_total_cons:
        for r in range(consumo_hdr_row + 1, r_total_cons + 2):
            if not _is_merged(ws, r, consumo_amt_col):
                ws.cell(r, consumo_amt_col).value = None
            if consumo_out_col <= ws.max_column and not _is_merged(ws, r, consumo_out_col):
                ws.cell(r, consumo_out_col).value = None

    r_total_inv = _find_row_in_col(ws, inv_sector_col, "TOTAL")
    if r_total_inv:
        for r in range(inv_hdr_row + 1, r_total_inv + 2):
            if not _is_merged(ws, r, inv_amt_col):
                ws.cell(r, inv_amt_col).value = None
            if inv_out_col <= ws.max_column and not _is_merged(ws, r, inv_out_col):
                ws.cell(r, inv_out_col).value = None

    cons_cells_for_sum: List[str] = []
    for s in cons_sectors:
        r = _find_row_in_col(ws, consumo_sector_col, s)
        if not r:
            continue
        ref = totals_ref.get(s, {}).get("cons_ref", "")
        ws.cell(r, consumo_amt_col).value = ref if ref else "=0"
        cons_cells_for_sum.append(f"{get_column_letter(consumo_amt_col)}{r}")

    inv_cells_for_sum: List[str] = []
    for s in inv_sectors:
        r = _find_row_in_col(ws, inv_sector_col, s)
        if not r:
            continue
        ref = totals_ref.get(s, {}).get("inv_ref", "")
        ws.cell(r, inv_amt_col).value = ref if ref else "=0"
        inv_cells_for_sum.append(f"{get_column_letter(inv_amt_col)}{r}")

    if r_total_cons:
        val_row = r_total_cons + 1
        target_cell = ws.cell(val_row, consumo_sector_col) if _is_merged(ws, val_row, consumo_amt_col) else ws.cell(val_row, consumo_amt_col)
        target_cell.value = "=SUM(" + ",".join(cons_cells_for_sum) + ")" if cons_cells_for_sum else "=0"

    if r_total_inv:
        val_row = r_total_inv + 1
        target_cell = ws.cell(val_row, inv_sector_col) if _is_merged(ws, val_row, inv_amt_col) else ws.cell(val_row, inv_amt_col)
        target_cell.value = "=SUM(" + ",".join(inv_cells_for_sum) + ")" if inv_cells_for_sum else "=0"


def export_punta_with_template(
    template_bytes: bytes,
    tables_by_sector: Optional[Dict[str, dict]] = None,
    sector_tables: Optional[Dict[str, dict]] = None,
    cost_rows: Optional[List[Tuple[str, float]]] = None,
    resumen_rows: Optional[List[dict]] = None,
) -> bytes:
    wb = load_workbook(io.BytesIO(template_bytes))

    _rename_sheet(wb, "BAR CONEXION", "BAR CONEXIÓN")

    sector_tables = sector_tables or tables_by_sector or {}
    cost_rows = cost_rows or []

    required = [
        "PUNTA ALMACEN",
        "PUNTA APERITIVOS",
        "PUNTA BODEGA",
        "PUNTA CAMARA",
        "PUNTA COCINA-EVENTOS",
        "PUNTA GASEOSAS",
        "CATERING",
    ]
    keep = ["RESUMEN", *required, "COSTO"]

    base_name = None
    for cand in ("CERES ALMACEN", "CERES COCINA", "BAR CONEXIÓN", "MERCURIO BODEGA", "MERCURIO CAMARA-ALMACEN"):
        if cand in wb.sheetnames:
            base_name = cand
            break
    if base_name is None:
        for sh in wb.sheetnames:
            if sh not in ("RESUMEN", "COSTO"):
                base_name = sh
                break

    header_styles = _capture_header_styles(wb[base_name]) if base_name else {}

    # Crear hojas PUNTA si no existen
    if base_name is not None:
        for sh in required:
            if sh not in wb.sheetnames:
                ws_new = wb.copy_worksheet(wb[base_name])
                ws_new.title = sh

    # Asegurar COSTO
    if "COSTO" not in wb.sheetnames:
        wb.create_sheet("COSTO")

    # Dejar solo las hojas necesarias
    for sh in list(wb.sheetnames):
        if sh not in keep:
            wb.remove(wb[sh])

    _write_cost_sheet(wb, cost_rows)
    if "COSTO" in wb.sheetnames:
        wb["COSTO"].sheet_state = "hidden"

    if "RESUMEN" in wb.sheetnames:
        _prepare_resumen_punta(wb["RESUMEN"])

    totals_ref: Dict[str, Dict[str, str]] = {}
    for sh in required:
        t = sector_tables.get(sh, {"consumo": [], "inventario": []})
        consumo = t.get("consumo", []) or []
        invent = None if sh == "CATERING" else (t.get("inventario", []) or [])
        totals_ref[sh] = _write_sector_sheet(wb[sh], consumo, invent, header_styles=header_styles)

    if "RESUMEN" in wb.sheetnames:
        _write_resumen_formulas_punta(wb["RESUMEN"], totals_ref)

    desired = [s for s in SHEET_ORDER_PUNTA if s in wb.sheetnames]
    wb._sheets = [wb[s] for s in desired]

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()