# Automated Product Catalogue Reconciliation System

## Problem Statement
Reconcile daily/batch **Farmer Extract** deliveries (`Farmer Extract XL.xls`) against the existing **Product Catalogue** (`Product Details XL.xls`) by:
- Overwriting `price` (Sale Price) and `mrp_price` (MRP)
- Incrementing `stock` (`New Stock = Existing Stock + Delivered Qnty`)
- Preserving all other catalogue columns, IDs, and formatting
- Flagging ambiguous matches for manual review and reporting unmatched/invalid records separately

## Technical Approach
- **Workbook Handling (`src/utils.py`):** Both `.xls` inputs are OOXML (`.xlsx`) internally; `load_workbook_safe` loads them via `io.BytesIO` using `openpyxl` (`data_only=False` for catalogue to preserve structure, `data_only=True` for farmer extract to read evaluated formula values).
- **Validation (`src/validator.py`):** Validates required columns, missing/negative/non-numeric values, and duplicate records without silently coercing invalid values to `0`.
- **Intelligent Matching (`src/matcher.py`):**
  1. **Text Normalization:** Lowercases, strips parentheticals, non-ASCII/Hindi labels, and noise tokens (`natural`, `1 pc`), and splits slash-separated aliases (e.g., `Palak / Spinach - Natural`).
  2. **Fuzzy Scoring (`rapidfuzz`):** Uses `token_sort_ratio` and `token_set_ratio` with a length-ratio guard to prevent short-token false positives.
  3. **Variant & Unit Normalization:** Converts units to canonical base dimensions (`0.25 kg` ↔ `250 gm`, `1 ltr` ↔ `1000 ml`, `1 pc` ↔ `1 piece`) so only matching pack sizes are updated.
- **Updates & Reporting (`src/updater.py`):** Modifies only `price`, `mrp_price`, and `stock` for matched rows and generates a 4-sheet `Reconciliation_Report.xlsx`.

## Confidence Thresholds (Configurable)
- `--high-threshold` (default `85.0`): Auto-update eligible if a single parent matches and pack size/unit aligns.
- `--medium-threshold` (default `65.0`): Scores between `65.0` and `85.0` are routed to **Ambiguous Manual Review**.
- `--competing-margin` (default `5.0`): Multiple distinct parent products within `5.0` points of the top score are routed to **Ambiguous Manual Review**.
- Below `65.0`: Classified as **Unmatched Additional Products**.

## Installation
```bash
pip install -r requirements.txt
```

## Execution
Run from the `product-reconciliation/` directory:

**Option 1 — Web UI (for operations team):**
```bash
streamlit run app.py
```

**Option 2 — CLI (for automation / cron):**
```bash
python -m src.main
```
> **Idempotency Note:** Always pass the **original** catalogue as `--products` for each reconciliation run to avoid double-adding stock on repeated executions.

Run tests:
```bash
python -m unittest discover -s tests -v
```

## Outputs
- `output/Updated_Product_Details.xlsx` — Updated catalogue with all other fields preserved.
- `output/Reconciliation_Report.xlsx` — 4 worksheets:
  1. `Updated Products`
  2. `Ambiguous Manual Review`
  3. `Unmatched Additional Products`
  4. `Validation Errors`
- `logs/reconciliation.log` — Execution and error log.

## Known Limitations
- **Unit Mismatch Across Dimensions:** Products sold by weight in one sheet and by piece in the other (e.g., `Papaya` `1 kg` vs `1 Piece`) are intentionally flagged for manual review rather than auto-matched.
- **New Catalogue Additions:** Unmatched farmer products are reported for review/onboarding rather than auto-inserted into the catalogue.
