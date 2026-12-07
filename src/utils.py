"""Shared utilities for workbook loading, text/unit normalization, and logging."""

from __future__ import annotations

import io
import logging
import re
from pathlib import Path
from typing import Any

import openpyxl


UNIT_TO_BASE = {
    "kg": ("weight", 1000.0),
    "kgs": ("weight", 1000.0),
    "gm": ("weight", 1.0),
    "g": ("weight", 1.0),
    "gram": ("weight", 1.0),
    "grams": ("weight", 1.0),
    "ltr": ("volume", 1000.0),
    "l": ("volume", 1000.0),
    "litre": ("volume", 1000.0),
    "liter": ("volume", 1000.0),
    "ml": ("volume", 1.0),
}

UNIT_ALIASES = {
    "pc": "piece",
    "pcs": "piece",
    "piece": "piece",
    "pieces": "piece",
    "bundle": "bundle",
    "bundles": "bundle",
    "pack": "pack",
    "packs": "pack",
}


def setup_logging(log_path: Path) -> logging.Logger:
    """Configure file and console logging for reconciliation."""
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("reconciliation")
    logger.setLevel(logging.INFO)
    for h in logger.handlers:
        h.close()
    logger.handlers.clear()

    fmt = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler()
    sh.setFormatter(fmt)

    logger.addHandler(fh)
    logger.addHandler(sh)
    return logger


def load_workbook_safe(path: Path, data_only: bool = False) -> openpyxl.Workbook:
    """Load .xlsx or .xls-named-xlsx workbooks safely via BytesIO."""
    with open(path, "rb") as f:
        return openpyxl.load_workbook(io.BytesIO(f.read()), data_only=data_only)


def to_float(value: Any) -> float | None:
    """Safely parse a numeric value without silently converting invalid strings to 0."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def normalize_name(text: str | None) -> str:
    """Normalize product names by removing noise, Hindi script, and punctuation."""
    if not text:
        return ""
    s = str(text).lower()
    s = re.sub(r"\([^)]*\)", " ", s)
    s = re.sub(r"[^\x00-\x7F]+", " ", s)
    s = re.sub(r"\b(natural|organic|fresh|1\s*pc|1\s*piece)\b", " ", s)
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    return " ".join(s.split())


def normalize_aliases(text: str | None) -> list[str]:
    """Return normalized slash-separated aliases (e.g., 'Palak / Spinach' -> ['palak', 'spinach'])."""
    if not text:
        return []
    parts = [normalize_name(part) for part in str(text).split("/")]
    return [p for p in parts if p]


def normalize_pack_size(qty: Any, unit: Any) -> tuple[str, float] | None:
    """Convert quantity + unit to a canonical (dimension, value) tuple for comparison."""
    val = to_float(qty)
    if val is None or unit is None:
        return None
    u = str(unit).strip().lower()
    if not u:
        return None
    if u in UNIT_TO_BASE:
        dim, factor = UNIT_TO_BASE[u]
        return (dim, round(val * factor, 4))
    return (UNIT_ALIASES.get(u, u), round(val, 4))
