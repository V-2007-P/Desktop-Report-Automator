"""Unit tests for ERP entry validation and CSV persistence (no display required)."""

from __future__ import annotations

import csv
import tempfile
import unittest
from pathlib import Path

from erp_app import ERP_CSV_COLUMNS, save_erp_entry, validate_erp_entry


class TestERPValidationAndStorage(unittest.TestCase):
    """Tests for Daily Sales Entry System validation and CSV saving logic."""

    def test_valid_erp_entry(self) -> None:
        """Valid inputs produce a normalized entry dictionary with no errors."""
        cleaned, errors = validate_erp_entry(
            report_date="2026-12-02",
            branch_name="  Pune  ",
            total_products_sold="5",
            total_quantity="193",
            total_revenue="772800.50",
        )
        self.assertEqual(errors, [])
        self.assertEqual(
            cleaned,
            {
                "Report_Date": "2026-12-02",
                "Branch_Name": "Pune",
                "Total_Products_Sold": 5,
                "Total_Quantity": 193,
                "Total_Revenue": "772800.50",
            },
        )

    def test_empty_required_fields_rejected(self) -> None:
        """Blank required fields produce clear validation errors."""
        cleaned, errors = validate_erp_entry(
            report_date="   ",
            branch_name="",
            total_products_sold="",
            total_quantity=" ",
            total_revenue="",
        )
        self.assertIsNone(cleaned)
        self.assertEqual(len(errors), 5)

    def test_invalid_date_format_rejected(self) -> None:
        """Non-ISO and duplicated date formats are rejected."""
        for bad_date in ("02/12/2026", "2026-12-022026-12-02"):
            cleaned, errors = validate_erp_entry(
                report_date=bad_date,
                branch_name="Mumbai",
                total_products_sold="5",
                total_quantity="10",
                total_revenue="1000",
            )
            self.assertIsNone(cleaned)
            self.assertTrue(any("YYYY-MM-DD" in err for err in errors))

    def test_invalid_numeric_values_rejected(self) -> None:
        """Negative, non-numeric, boolean, NaN, Inf, and fractional product counts fail."""
        cleaned, errors = validate_erp_entry(
            report_date="2026-12-02",
            branch_name="Delhi",
            total_products_sold="12.5",
            total_quantity="-3",
            total_revenue="abc",
        )
        self.assertIsNone(cleaned)
        self.assertEqual(len(errors), 3)

        cleaned_nan, nan_errors = validate_erp_entry(
            report_date="2026-12-02",
            branch_name="Delhi",
            total_products_sold=True,
            total_quantity="nan",
            total_revenue="inf",
        )
        self.assertIsNone(cleaned_nan)
        self.assertEqual(len(nan_errors), 3)

    def test_fractional_quantity_accepted_and_persisted(self) -> None:
        """ERP validation and CSV storage preserve fractional quantities."""
        cleaned, errors = validate_erp_entry(
            report_date="2026-12-02",
            branch_name="Consolidated",
            total_products_sold="20",
            total_quantity="704.5",
            total_revenue="4141900.25",
        )
        self.assertEqual(errors, [])
        assert cleaned is not None
        self.assertEqual(cleaned["Total_Quantity"], 704.5)
        self.assertEqual(cleaned["Total_Revenue"], "4141900.25")

        with tempfile.TemporaryDirectory() as tmp_dir:
            csv_path = Path(tmp_dir) / "erp_entries.csv"
            save_erp_entry(cleaned, output_path=csv_path)
            with csv_path.open("r", encoding="utf-8", newline="") as handle:
                rows = list(csv.DictReader(handle))
            self.assertEqual(rows[0]["Total_Quantity"], "704.5")
            self.assertEqual(rows[0]["Total_Revenue"], "4141900.25")

    def test_save_erp_entry_creates_and_appends_csv(self) -> None:
        """Saving entries creates header once and appends subsequent rows."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            csv_path = Path(tmp_dir) / "erp_entries.csv"
            entry_one, _ = validate_erp_entry(
                "2026-12-02", "Pune", "5", "193", "772800.00"
            )
            entry_two, _ = validate_erp_entry(
                "2026-12-02", "Mumbai", "5", "315", "1174000.00"
            )
            assert entry_one is not None and entry_two is not None

            save_erp_entry(entry_one, output_path=csv_path)
            save_erp_entry(entry_two, output_path=csv_path)

            with csv_path.open("r", encoding="utf-8", newline="") as handle:
                rows = list(csv.DictReader(handle))
            self.assertEqual(len(rows), 2)
            self.assertEqual(tuple(rows[0].keys()), ERP_CSV_COLUMNS)
            self.assertEqual(rows[0]["Branch_Name"], "Pune")
            self.assertEqual(rows[1]["Branch_Name"], "Mumbai")
            self.assertEqual(rows[1]["Total_Revenue"], "1174000.00")


if __name__ == "__main__":
    unittest.main()
