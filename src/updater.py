"""Catalogue updater and 4-sheet reconciliation report generator."""

from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

import openpyxl

from src.matcher import MatchResult
from src.validator import ValidationErrorRecord


def _format_num(val: float) -> int | float:
    return int(val) if float(val).is_integer() else round(val, 4)


def apply_updates_and_generate_report(
    prod_wb: openpyxl.Workbook,
    prod_ws: openpyxl.worksheet.worksheet.Worksheet,
    col_idx: dict[str, int],
    match_results: list[MatchResult],
    validation_errors: list[ValidationErrorRecord],
    out_products_path: Path,
    out_report_path: Path,
    logger: logging.Logger,
) -> dict[str, int]:
    """Apply matched updates to catalogue and write Updated_Product_Details.xlsx & Reconciliation_Report.xlsx."""
    updated_rows: list[list[Any]] = []
    ambiguous_rows: list[list[Any]] = []
    unmatched_rows: list[list[Any]] = []

    for res in match_results:
        f = res.farmer
        if res.status == "matched" and res.matched_catalogue is not None:
            cat = res.matched_catalogue
            new_stock = _format_num(cat.stock + f.delivered_qnty)
            new_price = _format_num(f.sale_price)
            new_mrp = _format_num(f.mrp)

            # Modify ONLY price, mrp_price, and stock
            prod_ws.cell(cat.row_idx, col_idx["price"]).value = new_price
            prod_ws.cell(cat.row_idx, col_idx["mrp_price"]).value = new_mrp
            prod_ws.cell(cat.row_idx, col_idx["stock"]).value = new_stock

            updated_rows.append([
                f.product_name,
                cat.parent_name,
                cat.product_id,
                cat.item_code,
                _format_num(cat.price),
                new_price,
                _format_num(cat.mrp_price),
                new_mrp,
                _format_num(cat.stock),
                _format_num(f.delivered_qnty),
                new_stock,
                res.score,
                res.method,
            ])
        elif res.status == "ambiguous":
            cands = res.candidates or []
            cand_names = "; ".join(f"{c.parent_name} ({c.qty} {c.unit})" for _, c in cands)
            cand_ids = "; ".join(c.product_id for _, c in cands)
            cand_codes = "; ".join(c.item_code for _, c in cands)
            cand_scores = "; ".join(f"{s:.1f}" for s, _ in cands)
            ambiguous_rows.append([
                f.product_name,
                f.category,
                f"{_format_num(f.pack_size)} {f.unit}",
                _format_num(f.sale_price),
                _format_num(f.mrp),
                cand_names,
                cand_ids,
                cand_codes,
                cand_scores,
                res.reason,
            ])
        else:
            unmatched_rows.append([
                f.product_name,
                f.category,
                _format_num(f.delivered_qnty),
                f.unit,
                _format_num(f.pack_size),
                _format_num(f.sale_price),
                _format_num(f.mrp),
                res.reason,
            ])

    out_products_path.parent.mkdir(parents=True, exist_ok=True)
    prod_wb.save(out_products_path)
    logger.info("Saved updated catalogue to %s", out_products_path)

    # Build 4-sheet Reconciliation Report
    rep_wb = openpyxl.Workbook()

    ws1 = rep_wb.active
    ws1.title = "Updated Products"
    ws1.append([
        "Farmer Product Name", "Matched Catalogue Product Name", "Product ID", "Item Code",
        "Old Sale Price", "New Sale Price", "Old MRP", "New MRP",
        "Old Stock", "Delivered Quantity", "New Stock", "Matching Score", "Matching Method",
    ])
    for row in updated_rows:
        ws1.append(row)

    ws2 = rep_wb.create_sheet("Ambiguous Manual Review")
    ws2.append([
        "Farmer Product Name", "Category", "Farmer Pack Size", "Sale Price", "MRP",
        "Suggested Catalogue Products", "Product IDs", "Item Codes", "Similarity Scores", "Reason for Ambiguity",
    ])
    for row in ambiguous_rows:
        ws2.append(row)

    ws3 = rep_wb.create_sheet("Unmatched Additional Products")
    ws3.append([
        "Farmer Product Name", "Category", "Delivered Quantity", "Unit",
        "Pack Size", "Sale Price", "MRP", "Reason",
    ])
    for row in unmatched_rows:
        ws3.append(row)

    ws4 = rep_wb.create_sheet("Validation Errors")
    ws4.append(["Source", "Row Number", "Product Name", "Field", "Invalid Value", "Explanation"])
    for err in validation_errors:
        ws4.append([err.source, err.row_number, err.product_name, err.field, str(err.value), err.reason])

    out_report_path.parent.mkdir(parents=True, exist_ok=True)
    rep_wb.save(out_report_path)
    logger.info("Saved reconciliation report to %s", out_report_path)

    return {
        "updated": len(updated_rows),
        "ambiguous": len(ambiguous_rows),
        "unmatched": len(unmatched_rows),
        "validation_errors": len(validation_errors),
    }
