"""Input validation and structured data loading for catalogue and farmer extracts."""

from __future__ import annotations

import logging
from dataclasses import dataclass
from typing import Any

import openpyxl

from src.utils import normalize_name, normalize_pack_size, to_float


@dataclass
class ValidationErrorRecord:
    source: str
    row_number: int
    product_name: str
    field: str
    value: Any
    reason: str


@dataclass
class CatalogueRecord:
    row_idx: int
    product_id: str
    parent_name: str
    child_name: str
    item_code: str
    norm_parent: str
    qty: float | None
    unit: str
    pack_norm: tuple[str, float] | None
    price: float
    mrp_price: float
    stock: float


@dataclass
class FarmerRecord:
    row_idx: int
    product_name: str
    category: str
    delivered_qnty: float
    unit: str
    pack_size: float
    pack_norm: tuple[str, float] | None
    sale_price: float
    mrp: float


def validate_and_load_catalogue(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    logger: logging.Logger,
) -> tuple[list[CatalogueRecord], dict[str, int], list[ValidationErrorRecord]]:
    """Validate catalogue rows and return valid records, column index map, and errors."""
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col_idx = {str(h): i + 1 for i, h in enumerate(headers) if h is not None}

    required = ["product_id", "parent_product_name", "price", "mrp_price", "stock", "quantity", "unit"]
    missing_cols = [c for c in required if c not in col_idx]
    if missing_cols:
        raise ValueError(f"Catalogue missing required columns: {missing_cols}")

    records: list[CatalogueRecord] = []
    errors: list[ValidationErrorRecord] = []
    seen_keys: set[tuple[str, str, str]] = set()

    for r in range(2, ws.max_row + 1):
        parent = ws.cell(r, col_idx["parent_product_name"]).value
        pid = ws.cell(r, col_idx["product_id"]).value
        if parent is None and pid is None:
            continue  # Blank trailing row

        if not parent or not str(parent).strip():
            errors.append(ValidationErrorRecord("Catalogue", r, "", "parent_product_name", parent, "Missing product name"))
            continue
        if not pid or not str(pid).strip():
            errors.append(ValidationErrorRecord("Catalogue", r, str(parent), "product_id", pid, "Missing product ID"))
            continue

        price = to_float(ws.cell(r, col_idx["price"]).value)
        mrp = to_float(ws.cell(r, col_idx["mrp_price"]).value)
        stock = to_float(ws.cell(r, col_idx["stock"]).value)
        qty = to_float(ws.cell(r, col_idx["quantity"]).value)
        unit = str(ws.cell(r, col_idx["unit"]).value or "").strip()

        if price is None or mrp is None or stock is None:
            errors.append(ValidationErrorRecord(
                "Catalogue", r, str(parent), "price/mrp_price/stock",
                f"price={price}, mrp={mrp}, stock={stock}", "Missing or invalid numeric value"
            ))
            continue

        dup_key = (str(pid).strip(), str(parent).strip().lower(), f"{qty}_{unit.lower()}")
        if dup_key in seen_keys:
            errors.append(ValidationErrorRecord("Catalogue", r, str(parent), "product_id", pid, "Duplicate catalogue product"))
            logger.warning("Duplicate catalogue row %d: %s (%s)", r, parent, pid)
            continue
        seen_keys.add(dup_key)

        child = str(ws.cell(r, col_idx.get("child_product_name", 0)).value or "") if "child_product_name" in col_idx else ""
        item_code = str(ws.cell(r, col_idx.get("item_code", 0)).value or "") if "item_code" in col_idx else ""

        records.append(CatalogueRecord(
            row_idx=r,
            product_id=str(pid).strip(),
            parent_name=str(parent).strip(),
            child_name=child.strip(),
            item_code=item_code.strip(),
            norm_parent=normalize_name(str(parent)),
            qty=qty,
            unit=unit,
            pack_norm=normalize_pack_size(qty, unit),
            price=price,
            mrp_price=mrp,
            stock=stock,
        ))

    logger.info("Loaded %d valid catalogue records (%d validation errors).", len(records), len(errors))
    return records, col_idx, errors


def validate_and_load_farmer(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    logger: logging.Logger,
) -> tuple[list[FarmerRecord], list[ValidationErrorRecord]]:
    """Validate farmer extract rows and return valid records and errors."""
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col_idx = {str(h): i + 1 for i, h in enumerate(headers) if h is not None}

    required = ["Product name", "Delivered Qnty", "Unit", "Pack Size", "Sale Price", "MRP"]
    missing_cols = [c for c in required if c not in col_idx]
    if missing_cols:
        raise ValueError(f"Farmer extract missing required columns: {missing_cols}")

    records: list[FarmerRecord] = []
    errors: list[ValidationErrorRecord] = []
    seen_farmer: set[tuple[str, str, float | None]] = set()

    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, col_idx["Product name"]).value
        if name is None or not str(name).strip():
            # Skip completely empty rows
            if all(ws.cell(r, c).value is None for c in range(1, ws.max_column + 1)):
                continue
            errors.append(ValidationErrorRecord("Farmer Extract", r, "", "Product name", name, "Missing product name"))
            continue

        pname = str(name).strip()
        delivered = to_float(ws.cell(r, col_idx["Delivered Qnty"]).value)
        sale_price = to_float(ws.cell(r, col_idx["Sale Price"]).value)
        mrp = to_float(ws.cell(r, col_idx["MRP"]).value)
        pack_size = to_float(ws.cell(r, col_idx["Pack Size"]).value)
        unit = str(ws.cell(r, col_idx["Unit"]).value or "").strip()
        category = str(ws.cell(r, col_idx.get("Product Category", 0)).value or "") if "Product Category" in col_idx else ""

        if delivered is None or delivered < 0:
            errors.append(ValidationErrorRecord("Farmer Extract", r, pname, "Delivered Qnty", delivered, "Missing, invalid, or negative delivered quantity"))
            continue
        if sale_price is None or sale_price < 0:
            errors.append(ValidationErrorRecord("Farmer Extract", r, pname, "Sale Price", sale_price, "Missing, invalid, or negative Sale Price"))
            continue
        if mrp is None or mrp < 0:
            errors.append(ValidationErrorRecord("Farmer Extract", r, pname, "MRP", mrp, "Missing, invalid, or negative MRP"))
            continue
        if pack_size is None or pack_size <= 0 or not unit:
            errors.append(ValidationErrorRecord("Farmer Extract", r, pname, "Pack Size / Unit", f"{pack_size} {unit}", "Invalid or missing pack size/unit"))
            continue

        dup_key = (pname.lower(), unit.lower(), pack_size)
        if dup_key in seen_farmer:
            errors.append(ValidationErrorRecord("Farmer Extract", r, pname, "Product name", pname, "Duplicate farmer record"))
            logger.warning("Duplicate farmer row %d: %s", r, pname)
            continue
        seen_farmer.add(dup_key)

        records.append(FarmerRecord(
            row_idx=r,
            product_name=pname,
            category=category.strip(),
            delivered_qnty=delivered,
            unit=unit,
            pack_size=pack_size,
            pack_norm=normalize_pack_size(pack_size, unit),
            sale_price=sale_price,
            mrp=mrp,
        ))

    logger.info("Loaded %d valid farmer records (%d validation errors).", len(records), len(errors))
    return records, errors
