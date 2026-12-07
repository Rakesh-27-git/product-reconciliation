"""Streamlit web UI for the Product Catalogue Reconciliation System."""

from __future__ import annotations

import json
import logging
import tempfile
from datetime import datetime
from pathlib import Path

import openpyxl
import streamlit as st

from src.main import run_reconciliation
from src.matcher import MatchConfig


STATE_DIR = Path("output")
META_FILE = STATE_DIR / "last_run.json"
OUT_PRODUCTS_FILE = STATE_DIR / "Updated_Product_Details.xlsx"
OUT_REPORT_FILE = STATE_DIR / "Reconciliation_Report.xlsx"

st.set_page_config(page_title="Product Catalogue Reconciliation", page_icon="📦", layout="wide")
st.title("📦 Product Catalogue Reconciliation")
st.caption("Upload the Product Catalogue and Farmer Extract Excel files to reconcile pricing and stock.")


def _sheet_to_rows(ws: openpyxl.worksheet.worksheet.Worksheet) -> list[dict]:
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    rows = []
    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if any(v is not None for v in vals):
            rows.append(dict(zip(headers, vals)))
    return rows


def _load_saved_run() -> None:
    """Restore the most recent reconciliation results from disk after a page refresh."""
    if "summary" in st.session_state:
        return
    if META_FILE.exists() and OUT_PRODUCTS_FILE.exists() and OUT_REPORT_FILE.exists():
        meta = json.loads(META_FILE.read_text(encoding="utf-8"))
        st.session_state["summary"] = meta["summary"]
        st.session_state["run_info"] = meta
        st.session_state["updated_bytes"] = OUT_PRODUCTS_FILE.read_bytes()
        st.session_state["report_bytes"] = OUT_REPORT_FILE.read_bytes()
        rep_wb = openpyxl.load_workbook(OUT_REPORT_FILE, data_only=True)
        st.session_state["sheets"] = {name: _sheet_to_rows(rep_wb[name]) for name in rep_wb.sheetnames}


_load_saved_run()

col1, col2 = st.columns(2)
with col1:
    prod_file = st.file_uploader("1. Product Catalogue Excel (.xls / .xlsx)", type=["xls", "xlsx"])
with col2:
    farmer_file = st.file_uploader("2. Farmer Extract Excel (.xls / .xlsx)", type=["xls", "xlsx"])

st.caption("Tip: Always upload the **original** Product Catalogue so delivered stock is not added twice.")

with st.expander("⚙️ Advanced Settings", expanded=False):
    s1, s2, s3 = st.columns(3)
    with s1:
        high_threshold = st.slider(
            "High Confidence Threshold",
            min_value=50.0, max_value=100.0, value=85.0, step=1.0,
            help="Minimum name similarity (0–100) to auto-update a matching pack size.",
        )
    with s2:
        medium_threshold = st.slider(
            "Medium Confidence Threshold",
            min_value=30.0, max_value=95.0, value=65.0, step=1.0,
            help="Scores between Medium and High go to 'Needs Your Review'; below Medium go to 'Not in Catalogue'.",
        )
    with s3:
        competing_margin = st.slider(
            "Competing Candidate Margin",
            min_value=1.0, max_value=20.0, value=5.0, step=0.5,
            help="If multiple products score within this margin of the top match, flag for manual review.",
        )


if st.button("Run Reconciliation", type="primary", disabled=not (prod_file and farmer_file)):
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        tmp_dir = Path(tmp)
        prod_path = tmp_dir / prod_file.name
        farmer_path = tmp_dir / farmer_file.name
        log_path = Path("logs/reconciliation.log")

        prod_path.write_bytes(prod_file.getvalue())
        farmer_path.write_bytes(farmer_file.getvalue())

        config = MatchConfig(
            high_threshold=high_threshold,
            medium_threshold=medium_threshold,
            competing_margin=competing_margin,
        )
        summary = run_reconciliation(
            products_path=prod_path,
            farmer_path=farmer_path,
            out_products_path=OUT_PRODUCTS_FILE,
            out_report_path=OUT_REPORT_FILE,
            log_path=log_path,
            config=config,
        )

        # Release log file handle for clean cleanup on Windows
        logger = logging.getLogger("reconciliation")
        for h in logger.handlers:
            h.close()
        logger.handlers.clear()

        run_info = {
            "summary": summary,
            "products_file": prod_file.name,
            "farmer_file": farmer_file.name,
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        META_FILE.write_text(json.dumps(run_info, indent=2), encoding="utf-8")

        st.session_state["summary"] = summary
        st.session_state["run_info"] = run_info
        st.session_state["updated_bytes"] = OUT_PRODUCTS_FILE.read_bytes()
        st.session_state["report_bytes"] = OUT_REPORT_FILE.read_bytes()

        rep_wb = openpyxl.load_workbook(OUT_REPORT_FILE, data_only=True)
        st.session_state["sheets"] = {name: _sheet_to_rows(rep_wb[name]) for name in rep_wb.sheetnames}

if "summary" in st.session_state:
    h_left, h_right = st.columns([4, 1])
    with h_left:
        if "run_info" in st.session_state:
            info = st.session_state["run_info"]
            st.caption(f"Last run: `{info['products_file']}` + `{info['farmer_file']}` at {info['timestamp']}")
    with h_right:
        if st.button("Clear Saved Results"):
            if META_FILE.exists():
                META_FILE.unlink()
            for k in ("summary", "run_info", "updated_bytes", "report_bytes", "sheets"):
                st.session_state.pop(k, None)
            st.rerun()
    s = st.session_state["summary"]
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Updated Products", s["updated"])
    m2.metric("Ambiguous (Review)", s["ambiguous"])
    m3.metric("Unmatched", s["unmatched"])
    m4.metric("Validation Errors", s["validation_errors"])

    d1, d2 = st.columns(2)
    with d1:
        st.download_button(
            "Download Updated_Product_Details.xlsx",
            data=st.session_state["updated_bytes"],
            file_name="Updated_Product_Details.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with d2:
        st.download_button(
            "Download Reconciliation_Report.xlsx",
            data=st.session_state["report_bytes"],
            file_name="Reconciliation_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    TAB_META = {
        "Updated Products": (
            "✅ Updated Products",
            "These products matched automatically. Sale Price, MRP, and Stock were updated in the new catalogue.",
        ),
        "Ambiguous Manual Review": (
            "⚠️ Needs Your Review",
            "A possible match was found, but the pack size or name wasn't 100% certain. Nothing was changed—please check these manually.",
        ),
        "Unmatched Additional Products": (
            "➕ Not in Catalogue",
            "These items from the farmer sheet were not found in your existing catalogue. Add them as new products if needed.",
        ),
        "Validation Errors": (
            "❌ Skipped (Invalid Data)",
            "These rows had missing, negative, or invalid values and were safely skipped.",
        ),
    }

    sheet_names = list(st.session_state["sheets"].keys())
    tab_labels = [TAB_META.get(name, (name, ""))[0] for name in sheet_names]
    tabs = st.tabs(tab_labels)
    for tab, name in zip(tabs, sheet_names):
        rows = st.session_state["sheets"][name]
        _, desc = TAB_META.get(name, (name, ""))
        with tab:
            if desc:
                st.caption(desc)
            if rows:
                st.dataframe(rows, use_container_width=True)
            else:
                st.success(f"No items in {TAB_META.get(name, (name, ''))[0]}.")
