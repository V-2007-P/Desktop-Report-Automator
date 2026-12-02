"""Unit tests for the master consolidated Excel report generator."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from unittest.mock import patch

from openpyxl import load_workbook

from modules.report_generator import (
    REPORT_COLUMNS,
    calculate_report_totals,
    generate_master_report,
    read_consolidated_report_summary,
)


class TestReportGenerator(unittest.TestCase):
    """Tests for Daily_Consolidated_Report.xlsx generation and formatting."""

    def test_calculate_report_totals(self) -> None:
        """Totals accurately sum quantities and line-item revenues."""
        records = [
            {
                "Branch": "Pune",
                "Product_Code": "PRD-1",
                "Product_Name": "Router",
                "Quantity": 2,
                "Unit_Price": 1500.50,
            },
            {
                "Branch": "Mumbai",
                "Product_Code": "PRD-2",
                "Product_Name": "Switch",
                "Quantity": 3,
                "Unit_Price": 2000.00,
            },
        ]
        totals = calculate_report_totals(records)
        self.assertEqual(totals["record_count"], 2)
        self.assertEqual(totals["total_quantity"], 5)
        self.assertEqual(totals["total_revenue"], 9001.00)

    def test_generate_master_report_structure_formulas_and_formatting(self) -> None:
        """Generated workbook has headers, formulas, grand total, freeze panes, and filters."""
        records = [
            {
                "Branch": "Pune",
                "Product_Code": "PRD-1",
                "Product_Name": "Router",
                "Quantity": 4,
                "Unit_Price": 1200.0,
            },
            {
                "Branch": "Delhi",
                "Product_Code": "PRD-2",
                "Product_Name": "Switch",
                "Quantity": 6,
                "Unit_Price": 2500.0,
            },
        ]
        with tempfile.TemporaryDirectory() as tmp_dir:
            report_path = Path(tmp_dir) / "Daily_Consolidated_Report.xlsx"
            generate_master_report(records, output_path=report_path)
            self.assertTrue(report_path.exists())

            wb = load_workbook(report_path, data_only=False)
            try:
                ws = wb.active
                headers = [ws.cell(row=1, column=i).value for i in range(1, 7)]
                self.assertEqual(tuple(headers), REPORT_COLUMNS)

                # Bold headers & freeze panes & auto filter
                self.assertTrue(ws.cell(row=1, column=1).font.bold)
                self.assertEqual(ws.freeze_panes, "A2")
                self.assertEqual(ws.auto_filter.ref, "A1:F3")

                # Line-item revenue formulas
                self.assertEqual(ws.cell(row=2, column=6).value, "=D2*E2")
                self.assertEqual(ws.cell(row=3, column=6).value, "=D3*E3")

                # Grand total row
                self.assertEqual(ws.cell(row=4, column=1).value, "Grand Total")
                self.assertEqual(ws.cell(row=4, column=4).value, "=SUM(D2:D3)")
                self.assertEqual(ws.cell(row=4, column=6).value, "=SUM(F2:F3)")
                self.assertTrue(ws.cell(row=4, column=1).font.bold)
                self.assertTrue(ws.cell(row=4, column=6).font.bold)
            finally:
                wb.close()

    def test_generate_master_report_empty_input(self) -> None:
        """Empty input still produces a valid formatted workbook with zero totals."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            report_path = Path(tmp_dir) / "Daily_Consolidated_Report.xlsx"
            generate_master_report([], output_path=report_path)
            self.assertTrue(report_path.exists())

            wb = load_workbook(report_path, data_only=False)
            try:
                ws = wb.active
                self.assertEqual(ws.cell(row=2, column=1).value, "Grand Total")
                self.assertEqual(ws.cell(row=2, column=4).value, 0)
                self.assertEqual(ws.cell(row=2, column=6).value, 0.0)
                self.assertEqual(ws.freeze_panes, "A2")
            finally:
                wb.close()

    def test_read_consolidated_report_summary_extracts_exact_totals(self) -> None:
        """Summary reader computes product count, quantity, and revenue from Excel."""
        records = [
            {
                "Branch": "Pune",
                "Product_Code": "PRD-1",
                "Product_Name": "Router",
                "Quantity": 4,
                "Unit_Price": 1200.0,
            },
            {
                "Branch": "Delhi",
                "Product_Code": "PRD-2",
                "Product_Name": "Switch",
                "Quantity": 6,
                "Unit_Price": 2500.5,
            },
        ]
        with tempfile.TemporaryDirectory() as tmp_dir:
            report_path = Path(tmp_dir) / "Daily_Consolidated_Report.xlsx"
            generate_master_report(records, output_path=report_path)

            summary = read_consolidated_report_summary(
                report_path=report_path,
                report_date="2026-12-02",
            )
            self.assertEqual(
                summary,
                {
                    "report_date": "2026-12-02",
                    "branch_name": "Consolidated",
                    "total_products_sold": 2,
                    "total_quantity": 10,
                    "total_revenue": 19803.0,
                },
            )

    def test_read_consolidated_report_summary_missing_file_raises(self) -> None:
        """Missing consolidated report raises FileNotFoundError."""
        with self.assertRaises(FileNotFoundError):
            read_consolidated_report_summary(Path("/nonexistent/Daily_Consolidated_Report.xlsx"))

    def test_fractional_quantity_formatting_and_decimal_totals(self) -> None:
        """Fractional quantities use decimal number formatting and exact totals."""
        records = [
            {
                "Branch": "Pune",
                "Product_Code": "PRD-1",
                "Product_Name": "Cable",
                "Quantity": 2.5,
                "Unit_Price": 10.0,
            },
            {
                "Branch": "Mumbai",
                "Product_Code": "PRD-2",
                "Product_Name": "Router",
                "Quantity": 4,
                "Unit_Price": 100.0,
            },
        ]
        with tempfile.TemporaryDirectory() as tmp_dir:
            report_path = Path(tmp_dir) / "Daily_Consolidated_Report.xlsx"
            generate_master_report(records, output_path=report_path)

            wb = load_workbook(report_path, data_only=False)
            try:
                ws = wb.active
                self.assertEqual(ws.cell(row=2, column=4).value, 2.5)
                self.assertEqual(ws.cell(row=2, column=4).number_format, "#,##0.####")
                self.assertEqual(ws.cell(row=3, column=4).number_format, "#,##0")
                self.assertEqual(ws.cell(row=4, column=4).number_format, "#,##0.####")
            finally:
                wb.close()

            summary = read_consolidated_report_summary(report_path, report_date="2026-12-02")
            self.assertEqual(summary["total_quantity"], 6.5)
            self.assertEqual(summary["total_revenue"], 425.0)

    def test_row_limit_exceeded_raises_value_error(self) -> None:
        """Exceeding MAX_REPORT_DATA_ROWS raises ValueError instead of dropping rows."""
        records = [
            {
                "Branch": "Pune",
                "Product_Code": f"PRD-{i}",
                "Product_Name": "Item",
                "Quantity": 1,
                "Unit_Price": 10.0,
            }
            for i in range(3)
        ]
        with tempfile.TemporaryDirectory() as tmp_dir:
            report_path = Path(tmp_dir) / "Daily_Consolidated_Report.xlsx"
            with patch("modules.report_generator.MAX_REPORT_DATA_ROWS", 2):
                with self.assertRaises(ValueError):
                    generate_master_report(records, output_path=report_path)


if __name__ == "__main__":
    unittest.main()
