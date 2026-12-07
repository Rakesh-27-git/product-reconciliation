"""CLI entrypoint for Automated Product Catalogue Reconciliation."""

from __future__ import annotations

import argparse
from pathlib import Path

from src.matcher import MatchConfig, match_farmer_record
from src.updater import apply_updates_and_generate_report
from src.utils import load_workbook_safe, setup_logging
from src.validator import validate_and_load_catalogue, validate_and_load_farmer


def run_reconciliation(
    products_path: Path,
    farmer_path: Path,
    out_products_path: Path,
    out_report_path: Path,
    log_path: Path,
    config: MatchConfig,
) -> dict[str, int]:
    """Execute end-to-end catalogue reconciliation."""
    logger = setup_logging(log_path)
    logger.info("Starting reconciliation run.")
    logger.info("Catalogue input: %s", products_path)
    logger.info("Farmer extract input: %s", farmer_path)

    prod_wb = load_workbook_safe(products_path, data_only=False)
    prod_ws = prod_wb[prod_wb.sheetnames[0]]

    farmer_wb = load_workbook_safe(farmer_path, data_only=True)
    farmer_ws = farmer_wb[farmer_wb.sheetnames[0]]

    catalogue, col_idx, cat_errors = validate_and_load_catalogue(prod_ws, logger)
    farmer_records, farmer_errors = validate_and_load_farmer(farmer_ws, logger)
    all_errors = cat_errors + farmer_errors

    results = [match_farmer_record(f, catalogue, config) for f in farmer_records]

    summary = apply_updates_and_generate_report(
        prod_wb=prod_wb,
        prod_ws=prod_ws,
        col_idx=col_idx,
        match_results=results,
        validation_errors=all_errors,
        out_products_path=out_products_path,
        out_report_path=out_report_path,
        logger=logger,
    )
    logger.info("Reconciliation finished: %s", summary)
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="Automated Product Catalogue Reconciliation System")
    parser.add_argument("--products", type=Path, default=Path("input/Product Details XL.xls"))
    parser.add_argument("--farmer", type=Path, default=Path("input/Farmer Extract XL.xls"))
    parser.add_argument("--out-products", type=Path, default=Path("output/Updated_Product_Details.xlsx"))
    parser.add_argument("--out-report", type=Path, default=Path("output/Reconciliation_Report.xlsx"))
    parser.add_argument("--log-file", type=Path, default=Path("logs/reconciliation.log"))
    parser.add_argument("--high-threshold", type=float, default=85.0)
    parser.add_argument("--medium-threshold", type=float, default=65.0)
    parser.add_argument("--competing-margin", type=float, default=5.0)
    args = parser.parse_args()

    config = MatchConfig(
        high_threshold=args.high_threshold,
        medium_threshold=args.medium_threshold,
        competing_margin=args.competing_margin,
    )
    summary = run_reconciliation(
        products_path=args.products,
        farmer_path=args.farmer,
        out_products_path=args.out_products,
        out_report_path=args.out_report,
        log_path=args.log_file,
        config=config,
    )
    print(
        f"Reconciliation Complete | Updated: {summary['updated']} | "
        f"Ambiguous: {summary['ambiguous']} | Unmatched: {summary['unmatched']} | "
        f"Validation Errors: {summary['validation_errors']}"
    )


if __name__ == "__main__":
    main()
