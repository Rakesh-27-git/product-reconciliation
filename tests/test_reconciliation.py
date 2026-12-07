"""Unit and integration tests for the Product Catalogue Reconciliation System."""

from __future__ import annotations

import logging
import tempfile
import unittest
from pathlib import Path

import openpyxl

from src.main import run_reconciliation
from src.matcher import MatchConfig, match_farmer_record
from src.utils import normalize_name, normalize_pack_size
from src.validator import CatalogueRecord, FarmerRecord


class TestNormalization(unittest.TestCase):
    def test_unit_normalization(self) -> None:
        self.assertEqual(normalize_pack_size(0.25, "kg"), ("weight", 250.0))
        self.assertEqual(normalize_pack_size(250, "gm"), ("weight", 250.0))
        self.assertEqual(normalize_pack_size(1, "ltr"), ("volume", 1000.0))
        self.assertEqual(normalize_pack_size(1000, "ml"), ("volume", 1000.0))
        self.assertEqual(normalize_pack_size(1, "pc"), ("piece", 1.0))
        self.assertEqual(normalize_pack_size(1, "Piece"), ("piece", 1.0))

    def test_name_normalization(self) -> None:
        self.assertEqual(normalize_name("Raw Banana (For Curry) - Natural"), "raw banana")
        self.assertEqual(normalize_name("Cauliflower, 1 pc"), "cauliflower")


class TestMatcher(unittest.TestCase):
    def setUp(self) -> None:
        self.config = MatchConfig(high_threshold=85.0, medium_threshold=65.0, competing_margin=5.0)
        self.catalogue = [
            CatalogueRecord(2, "1", "Yellow Capsicum - Natural", "250g", "IC1", "yellow capsicum", 250.0, "gm", ("weight", 250.0), 69, 70, 0),
            CatalogueRecord(3, "2", "Yellow Capsicum - Natural", "500g", "IC2", "yellow capsicum", 500.0, "gm", ("weight", 500.0), 125, 130, 2),
            CatalogueRecord(4, "3", "Rose Apple/Panneer - Natural", "500g", "IC3", "rose apple panneer", 500.0, "gm", ("weight", 500.0), 145, 150, 0),
            CatalogueRecord(5, "4", "Green Grapes - Natural", "500g", "IC4", "green grapes", 500.0, "gm", ("weight", 500.0), 145, 145, 10),
            CatalogueRecord(6, "5", "Black Grapes - Natural", "500g", "IC5", "black grapes", 500.0, "gm", ("weight", 500.0), 150, 160, 10),
        ]

    def test_exact_and_variant_match(self) -> None:
        farmer = FarmerRecord(2, "Yellow Capsicum", "Vegetables", 2.0, "kg", 0.25, ("weight", 250.0), 55, 55)
        res = match_farmer_record(farmer, self.catalogue, self.config)
        self.assertEqual(res.status, "matched")
        self.assertIsNotNone(res.matched_catalogue)
        self.assertEqual(res.matched_catalogue.product_id, "1")

    def test_word_order_difference(self) -> None:
        farmer = FarmerRecord(2, "Capsicum Yellow", "Vegetables", 2.0, "kg", 0.25, ("weight", 250.0), 55, 55)
        res = match_farmer_record(farmer, self.catalogue, self.config)
        self.assertEqual(res.status, "matched")
        self.assertEqual(res.matched_catalogue.product_id, "1")

    def test_spelling_variation(self) -> None:
        farmer = FarmerRecord(2, "Yelow Capcicum", "Vegetables", 2.0, "kg", 0.25, ("weight", 250.0), 55, 55)
        res = match_farmer_record(farmer, self.catalogue, self.config)
        self.assertEqual(res.status, "matched")
        self.assertEqual(res.matched_catalogue.product_id, "1")

    def test_ambiguous_pack_size_mismatch(self) -> None:
        farmer = FarmerRecord(3, "Rose Apple", "Fruits", 2.0, "kg", 0.25, ("weight", 250.0), 45, 50)
        res = match_farmer_record(farmer, self.catalogue, self.config)
        self.assertEqual(res.status, "ambiguous")

    def test_ambiguous_competing_parents(self) -> None:
        farmer = FarmerRecord(4, "Grapes", "Fruits", 2.0, "kg", 0.5, ("weight", 500.0), 140, 150)
        res = match_farmer_record(farmer, self.catalogue, self.config)
        self.assertEqual(res.status, "ambiguous")

    def test_unmatched_product(self) -> None:
        farmer = FarmerRecord(5, "Dragon Fruit", "Fruits", 3.0, "kg", 1.0, ("weight", 1000.0), 120, 140)
        res = match_farmer_record(farmer, self.catalogue, self.config)
        self.assertEqual(res.status, "unmatched")


class TestEndToEndValidationAndPreservation(unittest.TestCase):
    def test_validation_idempotency_and_excel_preservation(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            prod_path = tmp_dir / "products.xlsx"
            farm_path = tmp_dir / "farmer.xlsx"
            out_prod_1 = tmp_dir / "out1.xlsx"
            out_rep_1 = tmp_dir / "rep1.xlsx"
            out_prod_2 = tmp_dir / "out2.xlsx"
            out_rep_2 = tmp_dir / "rep2.xlsx"
            log_path = tmp_dir / "test.log"

            wb_p = openpyxl.Workbook()
            ws_p = wb_p.active
            ws_p.append(["product_id", "parent_product_name", "child_product_name", "item_code", "price", "mrp_price", "stock", "quantity", "unit", "Brand"])
            ws_p.append(["P1", "Palak / Spinach - Natural", "-", "C1", 29, 30, 10, 1, "Bundle", "Sudh Desi"])
            wb_p.save(prod_path)

            wb_f = openpyxl.Workbook()
            ws_f = wb_f.active
            ws_f.append(["Product name", "Product Category", "Delivered Qnty", "Unit", "Pack Size", "Sale Price", "MRP"])
            ws_f.append(["Palak", "Leafy", 5, "Bundle", 1, 25, 28])
            ws_f.append(["Palak", "Leafy", 5, "Bundle", 1, 25, 28])       # Duplicate farmer record
            ws_f.append(["Bad Qty", "Leafy", -3, "Bundle", 1, 25, 28])    # Negative quantity
            ws_f.append(["Bad Num", "Leafy", "abc", "Bundle", 1, 25, 28]) # Invalid numeric
            ws_f.append([None, "Leafy", 2, "Bundle", 1, 25, 28])          # Missing name
            wb_f.save(farm_path)

            cfg = MatchConfig()
            s1 = run_reconciliation(prod_path, farm_path, out_prod_1, out_rep_1, log_path, cfg)
            s2 = run_reconciliation(prod_path, farm_path, out_prod_2, out_rep_2, log_path, cfg)

            self.assertEqual(s1, {"updated": 1, "ambiguous": 0, "unmatched": 0, "validation_errors": 4})
            self.assertEqual(s1, s2)

            wb_out1 = openpyxl.load_workbook(out_prod_1)
            ws_out1 = wb_out1.active
            self.assertEqual(ws_out1.cell(2, 5).value, 25)         # price updated
            self.assertEqual(ws_out1.cell(2, 6).value, 28)         # mrp_price updated
            self.assertEqual(ws_out1.cell(2, 7).value, 15)         # stock = 10 + 5
            self.assertEqual(ws_out1.cell(2, 10).value, "Sudh Desi")  # Brand preserved

            for h in logging.getLogger("reconciliation").handlers:
                h.close()
            logging.getLogger("reconciliation").handlers.clear()


if __name__ == "__main__":
    unittest.main()
