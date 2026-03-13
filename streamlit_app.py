from __future__ import annotations

from pathlib import Path

import pandas as pd
import streamlit as st

from parsing import read_manual_inventory, read_odoo_costs, read_odoo_quant
from logic import build_sector_tables, build_sector_tables_punta
from excel_export import (
    SHEET_ORDER,
    SHEET_ORDER_PUNTA,
    export_punta_with_template,
    export_with_template,
)

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = BASE_DIR / "Inventario BCR Diciembre.xlsx"


def _load_template_bytes(path: Path) -> bytes:
    try:
        return path.read_bytes()
    except FileNotFoundError:
        raise FileNotFoundError(
            f"No se encontró la plantilla estándar: '{path.name}'. "
            "Poné el archivo en la misma carpeta que streamlit_app.py."
        )


LABEL_TO_KEY = {"CERES": "CERES/Stock", "PUNTA": "PUNTA/Stock"}
KEY_TO_LABEL = {v: k for k, v in LABEL_TO_KEY.items()}


st.set_page_config(page_title="Inventario CERES / PUNTA", layout="wide")
st.title("Reporte de Inventario")
st.caption(
    "Carga: INVENTARIO PLM → stock.quant → product.template → Preview → Export Excel (igual a plantilla)"
)

if "sector_tables" not in st.session_state:
    st.session_state.sector_tables = None
if "cost_map" not in st.session_state:
    st.session_state.cost_map = {}
if "template_bytes" not in st.session_state:
    st.session_state.template_bytes = None
if "unidad_operativa_key" not in st.session_state:
    st.session_state.unidad_operativa_key = "CERES/Stock"

if st.session_state.template_bytes is None:
    try:
        st.session_state.template_bytes = _load_template_bytes(TEMPLATE_PATH)
    except FileNotFoundError as e:
        st.error(str(e))
        st.stop()

with st.sidebar:
    st.subheader("Unidad operativa")
    current_label = KEY_TO_LABEL.get(st.session_state.unidad_operativa_key, "CERES")

    unidad_label = st.selectbox(
        "Elegí la unidad",
        options=["CERES", "PUNTA"],
        index=0 if current_label == "CERES" else 1,
    )
    unidad_key = LABEL_TO_KEY[unidad_label]

    if unidad_key != st.session_state.unidad_operativa_key:
        st.session_state.unidad_operativa_key = unidad_key
        st.session_state.sector_tables = None
        st.session_state.cost_map = {}

    st.subheader("Archivos de entrada")
    f_manual = st.file_uploader("INVENTARIO PLM.xlsx", type=["xlsx"], key="manual")
    f_quant = st.file_uploader("Cantidades (stock.quant).xlsx", type=["xlsx"], key="quant")
    f_costs = st.file_uploader("Producto (product.template).xlsx", type=["xlsx"], key="costs")

    go = st.button(
        "Generar previsualización",
        type="primary",
        disabled=not (f_manual and f_quant and f_costs),
    )

if go:
    quant_rows = read_odoo_quant(f_quant.read())
    manual_rows = read_manual_inventory(f_manual.read())
    cost_map = read_odoo_costs(f_costs.read())
    st.session_state.cost_map = cost_map

    if st.session_state.unidad_operativa_key == "CERES/Stock":
        sector_tables = build_sector_tables(quant_rows, manual_rows)
    else:
        sector_tables = build_sector_tables_punta(quant_rows, manual_rows)

    st.session_state.sector_tables = sector_tables
    st.success("Previsualización generada ✅")

sector_tables = st.session_state.sector_tables
cost_map = st.session_state.cost_map
template_bytes = st.session_state.template_bytes

if not sector_tables:
    st.info("Cargá los 3 archivos y luego tocá **Generar previsualización**.")
    st.stop()

sheet_order = (
    SHEET_ORDER
    if st.session_state.unidad_operativa_key == "CERES/Stock"
    else SHEET_ORDER_PUNTA
)

st.subheader(
    f"Previsualización (tablas por hoja) — {KEY_TO_LABEL[st.session_state.unidad_operativa_key]}"
)

preview_sheets = [name for name in sheet_order if name not in ("RESUMEN", "COSTO")]
tabs = st.tabs(preview_sheets)
for tab, sector in zip(tabs, preview_sheets):
    with tab:
        t = sector_tables.get(sector, {"consumo": [], "inventario": []})
        st.markdown(f"### {sector} — CONSUMO (stock.quant → consumo = sistema - inventario)")
        st.dataframe(pd.DataFrame(t["consumo"]), use_container_width=True)

        if sector != "CATERING":
            st.markdown(f"### {sector} — INVENTARIO (INVENTARIO PLM, qty>0)")
            st.dataframe(pd.DataFrame(t["inventario"]), use_container_width=True)
        else:
            st.info("CATERING no tiene inventario (solo consumo).")

st.subheader("COSTO (preview)")

products = set(cost_map.keys())
for sec in sector_tables.values():
    for r in sec["consumo"]:
        products.add(r.get("Producto", ""))
    for r in sec["inventario"]:
        products.add(r.get("Producto", ""))

products = sorted([p for p in products if p])

cost_rows = [(p, float(cost_map.get(p, 0.0))) for p in products]
st.dataframe(pd.DataFrame(cost_rows, columns=["Nombre", "Coste"]), use_container_width=True)


def total_cost(rows: list[dict]) -> float:
    s = 0.0
    for r in rows:
        p = r.get("Producto", "")
        q = float(r.get("Cantidad", 0.0) or 0.0)
        s += q * float(cost_map.get(p, 0.0))
    return float(s)


resumen_rows = []
for sector in preview_sheets:
    t = sector_tables.get(sector, {"consumo": [], "inventario": []})
    resumen_rows.append(
        {
            "Sector": sector,
            "ConsumoTotal": total_cost(t["consumo"]),
            "InventarioTotal": 0.0 if sector == "CATERING" else total_cost(t["inventario"]),
        }
    )

st.subheader("RESUMEN (preview)")
st.dataframe(pd.DataFrame(resumen_rows), use_container_width=True)

st.divider()
st.subheader("Exportación Excel (estándar)")

if st.session_state.unidad_operativa_key == "CERES/Stock":
    xlsx_bytes = export_with_template(
        template_bytes=template_bytes,
        sector_tables=sector_tables,
        cost_rows=cost_rows,
        resumen_rows=resumen_rows,
    )
else:
    xlsx_bytes = export_punta_with_template(
        template_bytes=template_bytes,
        sector_tables=sector_tables,
        cost_rows=cost_rows,
        resumen_rows=resumen_rows,
    )

st.download_button(
    "Descargar Excel final",
    data=xlsx_bytes,
    file_name=(
        "Inventario_CERES_Final.xlsx"
        if st.session_state.unidad_operativa_key == "CERES/Stock"
        else "Inventario_PUNTA_Final.xlsx"
    ),
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
