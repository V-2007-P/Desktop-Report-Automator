"""Unit tests for Excel ingestion and sample data generation."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from config import REQUIRED_COLUMNS, SAMPLE_BRANCH_FILES
from modules.excel_reader import (
    discover_excel_files,
    extract_branch_name,
    ingest_branch_sheets,
    ingest_branch_sheets_detailed,
    read_workbook,
)
from modules.sample_data import generate_sample_branch_files


class TestExcelIngestion(unittest.TestCase):
    """Tests for branch Excel file discovery, validation, and ingestion."""

    def test_generate_sample_branch_files(self) -> None:
        """Generator creates all four branch files with required headers."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            output_dir = Path(tmp_dir)
            created = generate_sample_branch_files(output_dir)
            created_names = sorted(path.name for path in created)
            self.assertEqual(created_names, sorted(SAMPLE_BRANCH_FILES))

            for file_path in created:
                wb = load_workbook(file_path, read_only=True)
                try:
                    ws = wb.active
                    header = next(ws.iter_rows(values_only=True))
                    self.assertEqual(tuple(header), REQUIRED_COLUMNS)
                finally:
                    wb.close()

    def test_discover_excel_files_filters_non_xlsx_and_temp_files(self) -> None:
        """Discovery returns only valid .xlsx files and ignores lock/other files."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            (base / "alpha_sales.xlsx").write_bytes(b"")
            (base / "~$alpha_sales.xlsx").write_bytes(b"")
            (base / "._alpha_sales.xlsx").write_bytes(b"")
            (base / "notes.txt").write_text("ignore", encoding="utf-8")
            (base / "subdir").mkdir()

            found = discover_excel_files(base)
            self.assertEqual([p.name for p in found], ["alpha_sales.xlsx"])

    def test_discover_excel_files_missing_directory(self) -> None:
        """Discovery returns an empty list when directory does not exist."""
        missing_dir = Path("/nonexistent/path/branch_sheets")
        self.assertEqual(discover_excel_files(missing_dir), [])

    def test_extract_branch_name_is_dynamic(self) -> None:
        """Branch name extraction works for arbitrary filenames."""
        self.assertEqual(extract_branch_name(Path("pune_sales.xlsx")), "Pune")
        self.assertEqual(extract_branch_name(Path("new_delhi_sales.xlsx")), "New Delhi")
        self.assertEqual(extract_branch_name(Path("hyd-west.xlsx")), "Hyd West")

    def test_read_workbook_multiple_worksheets_and_validation(self) -> None:
        """All worksheets are read, valid rows converted, and invalid rows skipped."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            wb_path = Path(tmp_dir) / "chennai_sales.xlsx"
            wb = Workbook()
            ws1 = wb.active
            ws1.title = "Retail"
            ws1.append(list(REQUIRED_COLUMNS))
            ws1.append(["PRD-01", "Router", 5, 1200.5])
            ws1.append(["", "Missing Code", 2, 100])
            ws1.append(["PRD-02", "Switch", -3, 500])
            ws1.append(["PRD-03", "Cable", "abc", 100])
            ws1.append(["PRD-04", "Adapter", True, 100])

            ws2 = wb.create_sheet("Enterprise")
            ws2.append(list(REQUIRED_COLUMNS))
            ws2.append(["PRD-05", "Firewall", 2, 45000])
            wb.save(wb_path)
            wb.close()

            records = read_workbook(wb_path)
            self.assertEqual(len(records), 2)
            self.assertEqual(
                records[0],
                {
                    "Branch": "Chennai",
                    "Product_Code": "PRD-01",
                    "Product_Name": "Router",
                    "Quantity": 5,
                    "Unit_Price": 1200.5,
                },
            )
            self.assertEqual(records[1]["Branch"], "Chennai")
            self.assertEqual(records[1]["Product_Code"], "PRD-05")

    def test_read_workbook_handles_missing_and_corrupted_files(self) -> None:
        """Missing or corrupted workbooks return an empty list without raising."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            missing = base / "does_not_exist.xlsx"
            self.assertEqual(read_workbook(missing), [])

            corrupted = base / "corrupted_sales.xlsx"
            corrupted.write_text("not a valid xlsx zip archive", encoding="utf-8")
            self.assertEqual(read_workbook(corrupted), [])

    def test_ingest_branch_sheets_aggregates_all_files(self) -> None:
        """Ingesting generated sample files returns records from all four branches."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            generate_sample_branch_files(base)
            records = ingest_branch_sheets(base)

            self.assertEqual(len(records), 20)
            branches = {record["Branch"] for record in records}
            self.assertEqual(branches, {"Pune", "Mumbai", "Delhi", "Bangalore"})

    def test_case_whitespace_reordered_and_extra_columns_handled(self) -> None:
        """Case-insensitive, whitespace-tolerant, reordered, and extra columns work."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            wb_path = base / "jaipur_sales.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Main"
            ws.append(["Notes", " unit price ", "QUANTITY", "Product Name", "Extra", "product_code"])
            ws.append(["ignore", 19.99, 2.5, "Cable", "x", "PRD-99"])
            wb.save(wb_path)
            wb.close()

            result = ingest_branch_sheets_detailed(base)
            self.assertEqual(result.files_discovered, 1)
            self.assertEqual(result.files_processed, 1)
            self.assertEqual(result.files_failed, 0)
            self.assertEqual(len(result.raw_records), 1)
            rec = result.raw_records[0]
            self.assertEqual(rec["Branch"], "Jaipur")
            self.assertEqual(rec["Worksheet"], "Main")
            self.assertEqual(rec["Product_Code"], "PRD-99")
            self.assertEqual(rec["Quantity"], 2.5)
            self.assertEqual(rec["Unit_Price"], 19.99)

    def test_detailed_ingestion_tracks_corrupt_empty_and_missing_column_workbooks(self) -> None:
        """Bad workbooks/sheets are recorded in ingestion_errors without blocking valid ones."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            # Valid workbook with one valid sheet and one bad-header sheet
            wb1 = Workbook()
            ws_ok = wb1.active
            ws_ok.title = "ValidSheet"
            ws_ok.append(list(REQUIRED_COLUMNS))
            ws_ok.append(["PRD-1", "Router", 3, 100.0])
            ws_bad = wb1.create_sheet("BadSheet")
            ws_bad.append(["Code", "Name", "Qty"])
            ws_bad.append(["PRD-2", "Switch", 1])
            wb1.save(base / "pune_sales.xlsx")
            wb1.close()

            # Empty workbook
            wb_empty = Workbook()
            wb_empty.save(base / "empty_sales.xlsx")
            wb_empty.close()

            # Corrupt workbook
            (base / "corrupt_sales.xlsx").write_text("not a zip", encoding="utf-8")

            result = ingest_branch_sheets_detailed(base)
            self.assertEqual(result.files_discovered, 3)
            self.assertEqual(result.files_processed, 1)
            self.assertEqual(result.files_failed, 2)
            self.assertEqual(len(result.raw_records), 1)

            categories = {err["Error_Category"] for err in result.ingestion_errors}
            self.assertIn("Missing_Columns", categories)
            self.assertIn("Empty_Worksheet", categories)
            self.assertIn("Workbook_Error", categories)


if __name__ == "__main__":
    unittest.main()
