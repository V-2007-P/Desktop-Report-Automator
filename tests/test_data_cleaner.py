"""Unit tests for data validation, cleaning, and CSV error logging."""

from __future__ import annotations

import csv
import tempfile
import unittest
from pathlib import Path

from modules.data_cleaner import (
    ERROR_LOG_COLUMNS,
    clean_and_log_errors,
    clean_records,
    validate_record,
)


class TestDataCleaner(unittest.TestCase):
    """Tests for record validation, revenue calculation, and error_log.csv output."""

    def test_valid_record_and_revenue_calculation(self) -> None:
        """Valid record passes cleaning and computes Total_Revenue accurately."""
        raw = {
            "Source_Branch": "Pune",
            "Source_File": "pune_sales.xlsx",
            "Row_Number": 2,
            "Product_Code": " PRD-1001 ",
            "Product_Name": " Enterprise Router X200 ",
            "Quantity": 12,
            "Unit_Price": 14500.00,
        }
        cleaned, error = validate_record(raw)
        self.assertIsNone(error)
        self.assertEqual(
            cleaned,
            {
                "Branch": "Pune",
                "Product_Code": "PRD-1001",
                "Product_Name": "Enterprise Router X200",
                "Quantity": 12,
                "Unit_Price": 14500.0,
                "Total_Revenue": 174000.0,
            },
        )

    def test_blank_product_code_rejected(self) -> None:
        """Blank or whitespace-only Product_Code produces an error entry."""
        raw = {
            "Source_Branch": "Mumbai",
            "Source_File": "mumbai_sales.xlsx",
            "Row_Number": 3,
            "Product_Code": "   ",
            "Product_Name": "Managed Switch",
            "Quantity": 4,
            "Unit_Price": 22000.0,
        }
        cleaned, error = validate_record(raw)
        self.assertIsNone(cleaned)
        self.assertIsNotNone(error)
        self.assertIn("Product_Code", error["Error_Reason"])

    def test_missing_product_name_rejected(self) -> None:
        """Missing Product_Name produces an error entry."""
        raw = {
            "Source_Branch": "Delhi",
            "Source_File": "delhi_sales.xlsx",
            "Row_Number": 4,
            "Product_Code": "PRD-1002",
            "Product_Name": None,
            "Quantity": 5,
            "Unit_Price": 1000.0,
        }
        cleaned, error = validate_record(raw)
        self.assertIsNone(cleaned)
        self.assertIsNotNone(error)
        self.assertIn("Product_Name", error["Error_Reason"])

    def test_negative_quantity_rejected(self) -> None:
        """Negative Quantity is rejected while zero quantity is allowed."""
        neg_raw = {
            "Source_Branch": "Bangalore",
            "Source_File": "bangalore_sales.xlsx",
            "Row_Number": 5,
            "Product_Code": "PRD-1003",
            "Product_Name": "Patch Cable",
            "Quantity": -3,
            "Unit_Price": 350.0,
        }
        cleaned, error = validate_record(neg_raw)
        self.assertIsNone(cleaned)
        self.assertIsNotNone(error)
        self.assertIn("Quantity", error["Error_Reason"])

        zero_raw = {**neg_raw, "Quantity": 0}
        cleaned_zero, error_zero = validate_record(zero_raw)
        self.assertIsNone(error_zero)
        self.assertEqual(cleaned_zero["Quantity"], 0)
        self.assertEqual(cleaned_zero["Total_Revenue"], 0.0)

    def test_invalid_unit_price_rejected(self) -> None:
        """Non-numeric, negative, or boolean Unit_Price is rejected."""
        for bad_price in ("free", -10.5, True, None):
            raw = {
                "Source_Branch": "Pune",
                "Source_File": "pune_sales.xlsx",
                "Row_Number": 6,
                "Product_Code": "PRD-1004",
                "Product_Name": "UPS 2kVA",
                "Quantity": 2,
                "Unit_Price": bad_price,
            }
            cleaned, error = validate_record(raw)
            self.assertIsNone(cleaned)
            self.assertIsNotNone(error)
            self.assertIn("Unit_Price", error["Error_Reason"])

    def test_multiple_errors_in_single_record(self) -> None:
        """All validation failures for one row are captured in Error_Reason."""
        raw = {
            "Source_Branch": "Delhi",
            "Source_File": "delhi_sales.xlsx",
            "Row_Number": 7,
            "Product_Code": "",
            "Product_Name": "",
            "Quantity": -1,
            "Unit_Price": "invalid",
        }
        cleaned, error = validate_record(raw)
        self.assertIsNone(cleaned)
        self.assertIsNotNone(error)
        reason = error["Error_Reason"]
        self.assertIn("Product_Code", reason)
        self.assertIn("Product_Name", reason)
        self.assertIn("Quantity", reason)
        self.assertIn("Unit_Price", reason)

    def test_clean_and_log_errors_writes_csv_and_handles_empty_input(self) -> None:
        """CSV error log is written with expected columns even on empty input."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            log_path = Path(tmp_dir) / "error_log.csv"
            valid, errors = clean_and_log_errors([], error_log_path=log_path)
            self.assertEqual(valid, [])
            self.assertEqual(errors, [])
            self.assertTrue(log_path.exists())

            with log_path.open("r", encoding="utf-8", newline="") as handle:
                rows = list(csv.reader(handle))
            self.assertEqual(rows, [list(ERROR_LOG_COLUMNS)])

    def test_clean_records_separates_valid_and_invalid_rows(self) -> None:
        """Invalid rows do not enter valid_records and are logged to CSV."""
        records = [
            {
                "Source_Branch": "Pune",
                "Source_File": "pune_sales.xlsx",
                "Row_Number": 2,
                "Product_Code": "PRD-1",
                "Product_Name": "Router",
                "Quantity": 3,
                "Unit_Price": 100.0,
            },
            {
                "Source_Branch": "Pune",
                "Source_File": "pune_sales.xlsx",
                "Row_Number": 3,
                "Product_Code": "",
                "Product_Name": "Bad Row",
                "Quantity": -5,
                "Unit_Price": 50.0,
            },
        ]
        with tempfile.TemporaryDirectory() as tmp_dir:
            log_path = Path(tmp_dir) / "error_log.csv"
            valid, errors = clean_and_log_errors(records, error_log_path=log_path)
            self.assertEqual(len(valid), 1)
            self.assertEqual(len(errors), 1)

            with log_path.open("r", encoding="utf-8", newline="") as handle:
                csv_rows = list(csv.DictReader(handle))
            self.assertEqual(len(csv_rows), 1)
            self.assertEqual(csv_rows[0]["Source_Branch"], "Pune")
            self.assertEqual(csv_rows[0]["Source_File"], "pune_sales.xlsx")
            self.assertEqual(csv_rows[0]["Row_Number"], "3")
            self.assertIn("Product_Code", csv_rows[0]["Error_Reason"])
            self.assertIn("Quantity", csv_rows[0]["Error_Reason"])

    def test_fractional_quantities_and_decimal_revenue_precision(self) -> None:
        """Fractional quantities are preserved and revenue uses exact Decimal rounding."""
        records = [
            {
                "Source_Branch": "Pune",
                "Source_File": "pune_sales.xlsx",
                "Worksheet": "Sales",
                "Row_Number": 2,
                "Product_Code": "PRD-10",
                "Product_Name": "Bulk Cable (m)",
                "Quantity": 2.5,
                "Unit_Price": 19.99,
            },
            {
                "Source_Branch": "Pune",
                "Source_File": "pune_sales.xlsx",
                "Worksheet": "Sales",
                "Row_Number": 3,
                "Product_Code": "PRD-10",
                "Product_Name": "Bulk Cable (m)",
                "Quantity": 0.125,
                "Unit_Price": 100.0,
            },
        ]
        valid, errors = clean_records(records)
        self.assertEqual(errors, [])
        self.assertEqual(len(valid), 2)
        self.assertEqual(valid[0]["Quantity"], 2.5)
        self.assertEqual(valid[0]["Total_Revenue"], 49.98)
        self.assertEqual(valid[1]["Quantity"], 0.125)
        self.assertEqual(valid[1]["Total_Revenue"], 12.5)

    def test_nan_and_infinity_rejected(self) -> None:
        """NaN and Infinity (both float and string) are rejected."""
        bad_values = [float("nan"), float("inf"), float("-inf"), "nan", "inf", "-Infinity"]
        for idx, bad_val in enumerate(bad_values, start=2):
            raw = {
                "Source_Branch": "Delhi",
                "Source_File": "delhi_sales.xlsx",
                "Worksheet": "Sales",
                "Row_Number": idx,
                "Product_Code": "PRD-1",
                "Product_Name": "Router",
                "Quantity": bad_val,
                "Unit_Price": bad_val,
            }
            cleaned, error = validate_record(raw)
            self.assertIsNone(cleaned)
            self.assertIsNotNone(error)
            self.assertEqual(error["Error_Category"], "Row_Validation")
            self.assertIn("Quantity", error["Error_Reason"])
            self.assertIn("Unit_Price", error["Error_Reason"])


if __name__ == "__main__":
    unittest.main()
