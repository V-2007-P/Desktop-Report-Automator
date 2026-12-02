"""Master consolidated Excel report generator with Decimal totals and enterprise formatting."""

from __future__ import annotations

import logging
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Mapping, Sequence

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config import EXCEL_MAX_ROWS, MASTER_REPORT_FILE
from modules.data_cleaner import normalize_numeric_value

logger = logging.getLogger(__name__)

REPORT_COLUMNS: tuple[str, ...] = (
    "Branch",
    "Product_Code",
    "Product_Name",
    "Quantity",
    "Unit_Price",
    "Total_Revenue",
)

MAX_REPORT_DATA_ROWS: int = EXCEL_MAX_ROWS - 2  # Header row + Grand Total row
_TWO_PLACES = Decimal("0.01")

# Restrained enterprise slate palette (reused across cells for speed)
_HEADER_FILL = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

_ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
_DATA_FONT = Font(name="Calibri", size=10, color="0F172A")

_TOTAL_FILL = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
_TOTAL_FONT = Font(name="Calibri", size=11, bold=True, color="0F172A")

_THIN_SIDE = Side(border_style="thin", color="CBD5E1")
_TOTAL_TOP_SIDE = Side(border_style="thin", color="475569")
_TOTAL_BOTTOM_SIDE = Side(border_style="double", color="475569")

_DATA_BORDER = Border(
    left=_THIN_SIDE,
    right=_THIN_SIDE,
    top=_THIN_SIDE,
    bottom=_THIN_SIDE,
)
_TOTAL_BORDER = Border(
    left=_THIN_SIDE,
    right=_THIN_SIDE,
    top=_TOTAL_TOP_SIDE,
    bottom=_TOTAL_BOTTOM_SIDE,
)

_ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
_ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")


def _quantity_number_format(value: int | float | Decimal) -> str:
    """Return integer format for whole numbers and decimal format for fractions."""
    dec = Decimal(str(value))
    return "#,##0" if dec == dec.to_integral_value() else "#,##0.####"


def calculate_report_totals(
    records: Sequence[Mapping[str, Any]],
) -> dict[str, float | int]:
    """Compute aggregate quantity and total revenue using Decimal arithmetic."""
    total_qty = Decimal("0")
    total_revenue = Decimal("0.00")

    for record in records:
        qty_dec = Decimal(str(record.get("Quantity", 0)))
        price_dec = Decimal(str(record.get("Unit_Price", 0))).quantize(
            _TWO_PLACES, rounding=ROUND_HALF_UP
        )
        total_qty += qty_dec
        total_revenue += (qty_dec * price_dec).quantize(
            _TWO_PLACES, rounding=ROUND_HALF_UP
        )

    return {
        "record_count": len(records),
        "total_quantity": normalize_numeric_value(total_qty),
        "total_revenue": float(total_revenue.quantize(_TWO_PLACES, rounding=ROUND_HALF_UP)),
    }


def generate_master_report(
    records: Sequence[Mapping[str, Any]],
    output_path: Path = MASTER_REPORT_FILE,
    sheet_name: str = "Consolidated_Sales",
) -> Path:
    """Create the formatted Daily_Consolidated_Report.xlsx workbook."""
    if len(records) > MAX_REPORT_DATA_ROWS:
        raise ValueError(
            f"Record count ({len(records)}) exceeds Excel worksheet data limit "
            f"({MAX_REPORT_DATA_ROWS} rows)."
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = sheet_name

    # Header row
    worksheet.append(list(REPORT_COLUMNS))
    worksheet.row_dimensions[1].height = 24
    for col_idx in range(1, len(REPORT_COLUMNS) + 1):
        cell = worksheet.cell(row=1, column=col_idx)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = _ALIGN_RIGHT if col_idx >= 4 else _ALIGN_LEFT
        cell.border = _DATA_BORDER

    # Track column widths inline to avoid an extra full-table scan
    max_lens = [len(header) for header in REPORT_COLUMNS]
    total_qty_dec = Decimal("0")

    # Data rows
    for row_offset, record in enumerate(records, start=2):
        branch = str(record.get("Branch", ""))
        code = str(record.get("Product_Code", ""))
        name = str(record.get("Product_Name", ""))
        qty_dec = Decimal(str(record.get("Quantity", 0)))
        qty = normalize_numeric_value(qty_dec)
        total_qty_dec += qty_dec
        price = float(
            Decimal(str(record.get("Unit_Price", 0))).quantize(
                _TWO_PLACES, rounding=ROUND_HALF_UP
            )
        )

        worksheet.append([branch, code, name, qty, price, f"=D{row_offset}*E{row_offset}"])
        worksheet.row_dimensions[row_offset].height = 20

        if row_offset <= 1001:
            max_lens[0] = max(max_lens[0], len(branch))
            max_lens[1] = max(max_lens[1], len(code))
            max_lens[2] = max(max_lens[2], len(name))
            max_lens[3] = max(max_lens[3], len(str(qty)))
            max_lens[4] = max(max_lens[4], len(f"{price:,.2f}"))

        is_odd = row_offset % 2 == 1
        qty_fmt = _quantity_number_format(qty_dec)
        for col_idx in range(1, len(REPORT_COLUMNS) + 1):
            cell = worksheet.cell(row=row_offset, column=col_idx)
            cell.font = _DATA_FONT
            cell.border = _DATA_BORDER
            if is_odd:
                cell.fill = _ZEBRA_FILL

            if col_idx == 4:
                cell.number_format = qty_fmt
                cell.alignment = _ALIGN_RIGHT
            elif col_idx in (5, 6):
                cell.number_format = "#,##0.00"
                cell.alignment = _ALIGN_RIGHT
            else:
                cell.alignment = _ALIGN_LEFT

    # Grand total row
    last_data_row = len(records) + 1
    total_row = last_data_row + 1
    qty_formula = f"=SUM(D2:D{last_data_row})" if records else 0
    rev_formula = f"=SUM(F2:F{last_data_row})" if records else 0.0
    total_qty_fmt = _quantity_number_format(total_qty_dec) if records else "#,##0"

    worksheet.append(["Grand Total", "", "", qty_formula, "", rev_formula])
    worksheet.row_dimensions[total_row].height = 22
    for col_idx in range(1, len(REPORT_COLUMNS) + 1):
        cell = worksheet.cell(row=total_row, column=col_idx)
        cell.fill = _TOTAL_FILL
        cell.font = _TOTAL_FONT
        cell.border = _TOTAL_BORDER
        if col_idx == 4:
            cell.number_format = total_qty_fmt
            cell.alignment = _ALIGN_RIGHT
        elif col_idx == 6:
            cell.number_format = "#,##0.00"
            cell.alignment = _ALIGN_RIGHT
        else:
            cell.alignment = _ALIGN_LEFT

    # Freeze header row and enable filters on data range
    worksheet.freeze_panes = "A2"
    filter_end_row = last_data_row if records else 1
    worksheet.auto_filter.ref = f"A1:{get_column_letter(len(REPORT_COLUMNS))}{filter_end_row}"

    # Apply column widths
    for col_idx, max_len in enumerate(max_lens, start=1):
        min_width = 16 if col_idx >= 4 else 12
        worksheet.column_dimensions[get_column_letter(col_idx)].width = min(
            max(max_len + 4, min_width), 40
        )

    workbook.save(output_path)
    workbook.close()
    logger.info("Master report generated at %s (%d records).", output_path, len(records))
    return output_path


def read_consolidated_report_summary(
    report_path: Path = MASTER_REPORT_FILE,
    report_date: str | None = None,
    branch_name: str = "Consolidated",
) -> dict[str, Any]:
    """Read summary figures directly from Daily_Consolidated_Report.xlsx."""
    if not report_path.exists() or not report_path.is_file():
        raise FileNotFoundError(f"Consolidated report not found: {report_path}")

    workbook = load_workbook(filename=report_path, read_only=True, data_only=False)
    try:
        worksheet = workbook.active
        rows_iter = worksheet.iter_rows(values_only=True)
        header_row = next(rows_iter, None)
        if header_row is None:
            raise ValueError(f"Consolidated report has no header row: {report_path}")

        col_index = {
            str(cell).strip(): idx
            for idx, cell in enumerate(header_row)
            if cell is not None and str(cell).strip()
        }
        for required_col in ("Branch", "Product_Code", "Quantity", "Unit_Price"):
            if required_col not in col_index:
                raise ValueError(
                    f"Consolidated report missing column '{required_col}': {report_path}"
                )

        parsed_rows: list[dict[str, Any]] = []
        for row in rows_iter:
            if not row or all(cell is None for cell in row):
                continue
            branch_val = row[col_index["Branch"]]
            if isinstance(branch_val, str) and branch_val.strip().lower() == "grand total":
                continue

            qty_val = row[col_index["Quantity"]]
            price_val = row[col_index["Unit_Price"]]
            if qty_val is None or price_val is None:
                continue

            parsed_rows.append(
                {
                    "Quantity": qty_val,
                    "Unit_Price": price_val,
                }
            )

        totals = calculate_report_totals(parsed_rows)
        return {
            "report_date": report_date or date.today().isoformat(),
            "branch_name": branch_name,
            "total_products_sold": totals["record_count"],
            "total_quantity": totals["total_quantity"],
            "total_revenue": totals["total_revenue"],
        }
    finally:
        workbook.close()
