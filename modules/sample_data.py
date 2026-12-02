"""Sample branch sales Excel file generator."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from openpyxl import Workbook

from config import BRANCH_SHEETS_DIR, REQUIRED_COLUMNS

_SAMPLE_CATALOG: dict[str, list[tuple[str, str, int, float]]] = {
    "pune_sales.xlsx": [
        ("PRD-1001", "Enterprise Router X200", 12, 14500.00),
        ("PRD-1002", "Managed Switch 24-Port", 8, 22000.00),
        ("PRD-1003", "Cat6A Patch Cable 5m", 150, 350.00),
        ("PRD-1004", "Rackmount UPS 2kVA", 5, 18500.00),
        ("PRD-1005", "Wireless Access Point Pro", 18, 9200.00),
    ],
    "mumbai_sales.xlsx": [
        ("PRD-1001", "Enterprise Router X200", 20, 14500.00),
        ("PRD-1006", "Firewall Appliance F50", 6, 48000.00),
        ("PRD-1007", "Fiber Transceiver SFP+", 45, 2800.00),
        ("PRD-1003", "Cat6A Patch Cable 5m", 240, 350.00),
        ("PRD-1008", "Network Attached Storage 4-Bay", 4, 52000.00),
    ],
    "delhi_sales.xlsx": [
        ("PRD-1002", "Managed Switch 24-Port", 14, 22000.00),
        ("PRD-1004", "Rackmount UPS 2kVA", 9, 18500.00),
        ("PRD-1005", "Wireless Access Point Pro", 25, 9200.00),
        ("PRD-1009", "VoIP Desk Phone V10", 30, 6400.00),
        ("PRD-1010", "Server Rack 42U", 3, 68000.00),
    ],
    "bangalore_sales.xlsx": [
        ("PRD-1001", "Enterprise Router X200", 16, 14500.00),
        ("PRD-1006", "Firewall Appliance F50", 10, 48000.00),
        ("PRD-1007", "Fiber Transceiver SFP+", 60, 2800.00),
        ("PRD-1008", "Network Attached Storage 4-Bay", 7, 52000.00),
        ("PRD-1009", "VoIP Desk Phone V10", 22, 6400.00),
    ],
}


def generate_branch_workbook(
    file_path: Path,
    rows: list[tuple[Any, ...]],
    sheet_name: str = "Sales",
) -> Path:
    """Create a single branch sales Excel workbook at the given path."""
    file_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = sheet_name
    worksheet.append(list(REQUIRED_COLUMNS))
    for row in rows:
        worksheet.append(list(row))
    workbook.save(file_path)
    workbook.close()
    return file_path


def generate_sample_branch_files(
    output_dir: Path = BRANCH_SHEETS_DIR,
) -> list[Path]:
    """Generate the four standard branch sales Excel files in output_dir."""
    output_dir.mkdir(parents=True, exist_ok=True)
    created_files: list[Path] = []
    for filename, rows in _SAMPLE_CATALOG.items():
        target_path = output_dir / filename
        generate_branch_workbook(target_path, rows)
        created_files.append(target_path)
    return created_files
