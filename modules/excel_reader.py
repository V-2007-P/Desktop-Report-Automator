"""Excel ingestion module for discovering and reading branch sales workbooks."""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Sequence
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.worksheet import Worksheet

from config import BRANCH_SHEETS_DIR, REQUIRED_COLUMNS

logger = logging.getLogger(__name__)


@dataclass
class IngestionResult:
    """Structured result from discovering and reading branch Excel workbooks."""

    files_discovered: int = 0
    files_processed: int = 0
    files_failed: int = 0
    raw_records: list[dict[str, Any]] = field(default_factory=list)
    ingestion_errors: list[dict[str, Any]] = field(default_factory=list)


def _normalize_header(value: Any) -> str:
    """Normalize a worksheet header cell for case/whitespace-tolerant matching."""
    if value is None:
        return ""
    collapsed = " ".join(str(value).strip().split())
    return collapsed.lower().replace(" ", "_")


def _build_ingestion_error(
    branch_name: str,
    source_file: str,
    worksheet_name: str,
    error_category: str,
    error_reason: str,
) -> dict[str, Any]:
    """Create a structured file/worksheet error record compatible with error_log.csv."""
    return {
        "Source_Branch": branch_name,
        "Source_File": source_file,
        "Worksheet": worksheet_name,
        "Row_Number": "",
        "Product_Code": "",
        "Product_Name": "",
        "Quantity": "",
        "Unit_Price": "",
        "Error_Category": error_category,
        "Error_Reason": error_reason,
    }


def discover_excel_files(directory: Path) -> list[Path]:
    """Discover all readable .xlsx files inside the given directory.

    Temporary Excel lock files ('~$') and macOS AppleDouble files ('._') are ignored.
    """
    if not directory.exists():
        logger.warning("Branch sheets directory does not exist: %s", directory)
        return []
    if not directory.is_dir():
        logger.warning("Branch sheets path is not a directory: %s", directory)
        return []

    files = [
        path
        for path in directory.iterdir()
        if path.is_file()
        and path.suffix.lower() == ".xlsx"
        and not path.name.startswith(("~$", "._"))
    ]
    return sorted(files, key=lambda p: p.name.lower())


def extract_branch_name(file_path: Path) -> str:
    """Derive a clean branch name from an Excel file's stem."""
    stem = file_path.stem.strip()
    if stem.lower().endswith("_sales") and len(stem) > 6:
        stem = stem[:-6]
    cleaned = stem.replace("_", " ").replace("-", " ").strip()
    return cleaned.title() if cleaned else file_path.stem


def _parse_positive_int(value: Any) -> int | None:
    """Parse a positive integer value, rejecting booleans and non-integers."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return value if value > 0 else None
    if isinstance(value, float):
        if value.is_integer() and value > 0:
            return int(value)
        return None
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None
        try:
            parsed = float(text)
        except ValueError:
            return None
        if parsed.is_integer() and parsed > 0:
            return int(parsed)
    return None


def _parse_non_negative_float(value: Any) -> float | None:
    """Parse a non-negative numeric price, rejecting booleans."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value) if value >= 0 else None
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None
        try:
            parsed = float(text)
        except ValueError:
            return None
        return parsed if parsed >= 0 else None
    return None


def _parse_non_empty_str(value: Any) -> str | None:
    """Convert a cell value to a stripped non-empty string."""
    if value is None:
        return None
    text = str(value).strip()
    return text if text else None


def read_worksheet_records(
    worksheet: Worksheet,
    branch_name: str,
    required_columns: Sequence[str] = REQUIRED_COLUMNS,
) -> list[dict[str, Any]]:
    """Read and validate sales records from a single worksheet."""
    rows_iter = worksheet.iter_rows(values_only=True)
    header_row = next(rows_iter, None)
    if header_row is None:
        return []

    column_index: dict[str, int] = {}
    for idx, cell in enumerate(header_row):
        if cell is not None:
            name = str(cell).strip()
            if name and name not in column_index:
                column_index[name] = idx

    missing_columns = [col for col in required_columns if col not in column_index]
    if missing_columns:
        logger.warning(
            "Worksheet '%s' for branch '%s' is missing required columns: %s",
            worksheet.title,
            branch_name,
            ", ".join(missing_columns),
        )
        return []

    records: list[dict[str, Any]] = []
    for row_number, row in enumerate(rows_iter, start=2):
        if not row or all(cell is None or str(cell).strip() == "" for cell in row):
            continue

        def _get(col_name: str) -> Any:
            idx = column_index[col_name]
            return row[idx] if idx < len(row) else None

        product_code = _parse_non_empty_str(_get("Product_Code"))
        product_name = _parse_non_empty_str(_get("Product_Name"))
        quantity = _parse_positive_int(_get("Quantity"))
        unit_price = _parse_non_negative_float(_get("Unit_Price"))

        if (
            product_code is None
            or product_name is None
            or quantity is None
            or unit_price is None
        ):
            logger.warning(
                "Skipping invalid row %d in worksheet '%s' (branch '%s').",
                row_number,
                worksheet.title,
                branch_name,
            )
            continue

        records.append(
            {
                "Branch": branch_name,
                "Product_Code": product_code,
                "Product_Name": product_name,
                "Quantity": quantity,
                "Unit_Price": unit_price,
            }
        )

    return records


def read_workbook(
    file_path: Path,
    required_columns: Sequence[str] = REQUIRED_COLUMNS,
) -> list[dict[str, Any]]:
    """Load an Excel workbook and extract valid records from all worksheets."""
    if not file_path.exists() or not file_path.is_file():
        logger.warning("Workbook not found: %s", file_path)
        return []

    branch_name = extract_branch_name(file_path)
    workbook = None
    try:
        workbook = load_workbook(filename=file_path, read_only=True, data_only=True)
        all_records: list[dict[str, Any]] = []
        for worksheet in workbook.worksheets:
            all_records.extend(
                read_worksheet_records(
                    worksheet=worksheet,
                    branch_name=branch_name,
                    required_columns=required_columns,
                )
            )
        return all_records
    except (FileNotFoundError, PermissionError, InvalidFileException, BadZipFile, OSError) as exc:
        logger.error("Failed to read workbook '%s': %s", file_path, exc)
        return []
    except Exception as exc:  # pragma: no cover - defensive fallback for malformed XML
        logger.error("Unexpected error reading workbook '%s': %s", file_path, exc)
        return []
    finally:
        if workbook is not None:
            workbook.close()


def read_raw_worksheet_records(
    worksheet: Worksheet,
    branch_name: str,
    source_file: str = "",
    required_columns: Sequence[str] = REQUIRED_COLUMNS,
    errors_out: list[dict[str, Any]] | None = None,
) -> list[dict[str, Any]]:
    """Read non-empty rows from a worksheet without filtering invalid records.

    Header matching is case-insensitive and whitespace-tolerant. Extra columns
    are ignored. Missing required columns are recorded in `errors_out`.
    """
    rows_iter = worksheet.iter_rows(values_only=True)
    header_row = next(rows_iter, None)
    if header_row is None or all(cell is None or str(cell).strip() == "" for cell in header_row):
        if errors_out is not None:
            errors_out.append(
                _build_ingestion_error(
                    branch_name=branch_name,
                    source_file=source_file,
                    worksheet_name=worksheet.title,
                    error_category="Empty_Worksheet",
                    error_reason=f"Worksheet '{worksheet.title}' has no header row.",
                )
            )
        return []

    column_index: dict[str, int] = {}
    for idx, cell in enumerate(header_row):
        norm = _normalize_header(cell)
        if norm and norm not in column_index:
            column_index[norm] = idx

    required_map = {col: _normalize_header(col) for col in required_columns}
    missing_columns = [
        col for col, norm in required_map.items() if norm not in column_index
    ]
    if missing_columns:
        reason = (
            f"Worksheet '{worksheet.title}' for branch '{branch_name}' is missing "
            f"required columns: {', '.join(missing_columns)}"
        )
        logger.warning("%s", reason)
        if errors_out is not None:
            errors_out.append(
                _build_ingestion_error(
                    branch_name=branch_name,
                    source_file=source_file,
                    worksheet_name=worksheet.title,
                    error_category="Missing_Columns",
                    error_reason=reason,
                )
            )
        return []

    raw_records: list[dict[str, Any]] = []
    for row_number, row in enumerate(rows_iter, start=2):
        if not row or all(cell is None or str(cell).strip() == "" for cell in row):
            continue

        def _get(col_name: str) -> Any:
            idx = column_index[required_map[col_name]]
            return row[idx] if idx < len(row) else None

        raw_records.append(
            {
                "Branch": branch_name,
                "Source_Branch": branch_name,
                "Source_File": source_file,
                "Worksheet": worksheet.title,
                "Row_Number": row_number,
                "Product_Code": _get("Product_Code"),
                "Product_Name": _get("Product_Name"),
                "Quantity": _get("Quantity"),
                "Unit_Price": _get("Unit_Price"),
            }
        )

    return raw_records


def read_raw_workbook(
    file_path: Path,
    required_columns: Sequence[str] = REQUIRED_COLUMNS,
    errors_out: list[dict[str, Any]] | None = None,
) -> list[dict[str, Any]]:
    """Load an Excel workbook and extract raw row records from all worksheets."""
    branch_name = extract_branch_name(file_path)

    if not file_path.exists() or not file_path.is_file():
        reason = f"Workbook not found: {file_path}"
        logger.warning("%s", reason)
        if errors_out is not None:
            errors_out.append(
                _build_ingestion_error(
                    branch_name=branch_name,
                    source_file=file_path.name,
                    worksheet_name="",
                    error_category="Workbook_Error",
                    error_reason=reason,
                )
            )
        return []

    if file_path.suffix.lower() != ".xlsx":
        reason = f"Unsupported file format '{file_path.suffix}' for '{file_path.name}'; expected .xlsx."
        logger.error("%s", reason)
        if errors_out is not None:
            errors_out.append(
                _build_ingestion_error(
                    branch_name=branch_name,
                    source_file=file_path.name,
                    worksheet_name="",
                    error_category="Unsupported_Format",
                    error_reason=reason,
                )
            )
        return []

    workbook = None
    try:
        workbook = load_workbook(filename=file_path, read_only=True, data_only=True)
        if not workbook.worksheets:
            reason = f"Workbook '{file_path.name}' contains no worksheets."
            logger.warning("%s", reason)
            if errors_out is not None:
                errors_out.append(
                    _build_ingestion_error(
                        branch_name=branch_name,
                        source_file=file_path.name,
                        worksheet_name="",
                        error_category="Empty_Workbook",
                        error_reason=reason,
                    )
                )
            return []

        all_records: list[dict[str, Any]] = []
        sheet_errors_before = len(errors_out) if errors_out is not None else 0
        for worksheet in workbook.worksheets:
            all_records.extend(
                read_raw_worksheet_records(
                    worksheet=worksheet,
                    branch_name=branch_name,
                    source_file=file_path.name,
                    required_columns=required_columns,
                    errors_out=errors_out,
                )
            )
        if not all_records and errors_out is not None and len(errors_out) == sheet_errors_before:
            errors_out.append(
                _build_ingestion_error(
                    branch_name=branch_name,
                    source_file=file_path.name,
                    worksheet_name="",
                    error_category="Empty_Workbook",
                    error_reason=f"Workbook '{file_path.name}' contains no data rows.",
                )
            )
        return all_records
    except (FileNotFoundError, PermissionError, InvalidFileException, BadZipFile, OSError) as exc:
        reason = f"Failed to read workbook '{file_path.name}': {exc}"
        logger.error("%s", reason)
        if errors_out is not None:
            errors_out.append(
                _build_ingestion_error(
                    branch_name=branch_name,
                    source_file=file_path.name,
                    worksheet_name="",
                    error_category="Workbook_Error",
                    error_reason=reason,
                )
            )
        return []
    except Exception as exc:  # pragma: no cover - defensive fallback for malformed XML
        reason = f"Unexpected error reading workbook '{file_path.name}': {exc}"
        logger.error("%s", reason)
        if errors_out is not None:
            errors_out.append(
                _build_ingestion_error(
                    branch_name=branch_name,
                    source_file=file_path.name,
                    worksheet_name="",
                    error_category="Workbook_Error",
                    error_reason=reason,
                )
            )
        return []
    finally:
        if workbook is not None:
            workbook.close()


def ingest_branch_sheets_detailed(
    directory: Path = BRANCH_SHEETS_DIR,
    required_columns: Sequence[str] = REQUIRED_COLUMNS,
) -> IngestionResult:
    """Discover all .xlsx files in directory and ingest raw records with error tracking."""
    excel_files = discover_excel_files(directory)
    result = IngestionResult(files_discovered=len(excel_files))
    if not excel_files:
        logger.info("No .xlsx files found in %s", directory)
        return result

    for file_path in excel_files:
        file_errors: list[dict[str, Any]] = []
        records = read_raw_workbook(
            file_path,
            required_columns=required_columns,
            errors_out=file_errors,
        )
        result.raw_records.extend(records)
        result.ingestion_errors.extend(file_errors)

        has_fatal = any(
            err["Error_Category"] in {"Workbook_Error", "Unsupported_Format", "Empty_Workbook"}
            for err in file_errors
        )
        if has_fatal or not records:
            result.files_failed += 1
        else:
            result.files_processed += 1

    return result


def ingest_raw_branch_sheets(
    directory: Path = BRANCH_SHEETS_DIR,
    required_columns: Sequence[str] = REQUIRED_COLUMNS,
) -> list[dict[str, Any]]:
    """Discover all .xlsx files in directory and ingest raw records for cleaning."""
    excel_files = discover_excel_files(directory)
    if not excel_files:
        logger.info("No .xlsx files found in %s", directory)
        return []

    all_records: list[dict[str, Any]] = []
    for file_path in excel_files:
        all_records.extend(
            read_raw_workbook(file_path, required_columns=required_columns)
        )
    return all_records


def ingest_branch_sheets(
    directory: Path = BRANCH_SHEETS_DIR,
    required_columns: Sequence[str] = REQUIRED_COLUMNS,
) -> list[dict[str, Any]]:
    """Discover all .xlsx files in directory and ingest all valid sales records."""
    excel_files = discover_excel_files(directory)
    if not excel_files:
        logger.info("No .xlsx files found in %s", directory)
        return []

    all_records: list[dict[str, Any]] = []
    for file_path in excel_files:
        records = read_workbook(file_path, required_columns=required_columns)
        all_records.extend(records)
    return all_records
