"""Data validation, Decimal-safe cleaning, and CSV error logging."""

from __future__ import annotations

import csv
import logging
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

from config import ERROR_LOG_FILE

logger = logging.getLogger(__name__)

ERROR_LOG_COLUMNS: tuple[str, ...] = (
    "Source_Branch",
    "Source_File",
    "Worksheet",
    "Row_Number",
    "Product_Code",
    "Product_Name",
    "Quantity",
    "Unit_Price",
    "Error_Category",
    "Error_Reason",
)

_TWO_PLACES = Decimal("0.01")


def _clean_text(value: Any) -> str | None:
    """Return stripped non-empty string, or None if blank/missing."""
    if value is None:
        return None
    text = str(value).strip()
    return text if text else None


def _parse_non_negative_decimal(value: Any) -> Decimal | None:
    """Parse a finite non-negative Decimal, rejecting booleans, NaN, and Inf."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, Decimal):
        return value if value.is_finite() and value >= 0 else None
    if isinstance(value, int):
        dec = Decimal(value)
        return dec if dec >= 0 else None
    if isinstance(value, float):
        try:
            dec = Decimal(str(value))
        except InvalidOperation:
            return None
        return dec if dec.is_finite() and dec >= 0 else None
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None
        try:
            dec = Decimal(text)
        except InvalidOperation:
            return None
        return dec if dec.is_finite() and dec >= 0 else None
    return None


def normalize_numeric_value(dec: Decimal) -> int | float:
    """Convert a Decimal to int when integral, otherwise normalized float."""
    if dec == dec.to_integral_value():
        return int(dec)
    return float(dec.normalize())


def validate_record(
    record: Mapping[str, Any],
) -> tuple[dict[str, Any] | None, dict[str, Any] | None]:
    """Validate a single raw sales record using Decimal arithmetic.

    Returns a tuple of (cleaned_record, error_record). Exactly one element is
    populated and the other is None.
    """
    errors: list[str] = []

    raw_code = record.get("Product_Code")
    raw_name = record.get("Product_Name")
    raw_qty = record.get("Quantity")
    raw_price = record.get("Unit_Price")

    product_code = _clean_text(raw_code)
    if product_code is None:
        errors.append("Product_Code is blank or missing")

    product_name = _clean_text(raw_name)
    if product_name is None:
        errors.append("Product_Name is blank or missing")

    qty_dec = _parse_non_negative_decimal(raw_qty)
    if qty_dec is None:
        errors.append("Quantity must be numeric and non-negative")

    price_dec = _parse_non_negative_decimal(raw_price)
    if price_dec is None:
        errors.append("Unit_Price must be numeric and non-negative")

    branch = _clean_text(record.get("Source_Branch") or record.get("Branch")) or ""

    if errors:
        error_entry: dict[str, Any] = {
            "Source_Branch": branch,
            "Source_File": record.get("Source_File", ""),
            "Worksheet": record.get("Worksheet", ""),
            "Row_Number": record.get("Row_Number", ""),
            "Product_Code": "" if raw_code is None else raw_code,
            "Product_Name": "" if raw_name is None else raw_name,
            "Quantity": "" if raw_qty is None else raw_qty,
            "Unit_Price": "" if raw_price is None else raw_price,
            "Error_Category": "Row_Validation",
            "Error_Reason": "; ".join(errors),
        }
        return None, error_entry

    assert product_code is not None
    assert product_name is not None
    assert qty_dec is not None
    assert price_dec is not None

    price_rounded = price_dec.quantize(_TWO_PLACES, rounding=ROUND_HALF_UP)
    revenue_rounded = (qty_dec * price_rounded).quantize(_TWO_PLACES, rounding=ROUND_HALF_UP)

    cleaned: dict[str, Any] = {
        "Branch": branch,
        "Product_Code": product_code,
        "Product_Name": product_name,
        "Quantity": normalize_numeric_value(qty_dec),
        "Unit_Price": float(price_rounded),
        "Total_Revenue": float(revenue_rounded),
    }
    return cleaned, None


def clean_records(
    records: Iterable[Mapping[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Validate an iterable of raw records into (valid_records, error_records)."""
    valid_records: list[dict[str, Any]] = []
    error_records: list[dict[str, Any]] = []

    for record in records:
        try:
            cleaned, error_entry = validate_record(record)
        except Exception as exc:  # pragma: no cover - defensive guard
            logger.error("Unexpected error validating record %r: %s", record, exc)
            error_records.append(
                {
                    "Source_Branch": record.get("Source_Branch") or record.get("Branch", ""),
                    "Source_File": record.get("Source_File", ""),
                    "Worksheet": record.get("Worksheet", ""),
                    "Row_Number": record.get("Row_Number", ""),
                    "Product_Code": record.get("Product_Code", ""),
                    "Product_Name": record.get("Product_Name", ""),
                    "Quantity": record.get("Quantity", ""),
                    "Unit_Price": record.get("Unit_Price", ""),
                    "Error_Category": "Row_Validation",
                    "Error_Reason": f"Unexpected validation error: {exc}",
                }
            )
            continue

        if cleaned is not None:
            valid_records.append(cleaned)
        elif error_entry is not None:
            error_records.append(error_entry)

    return valid_records, error_records


def write_error_log(
    error_records: Sequence[Mapping[str, Any]],
    output_path: Path = ERROR_LOG_FILE,
) -> Path:
    """Write file, worksheet, and row validation errors to a CSV file."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=ERROR_LOG_COLUMNS)
        writer.writeheader()
        for entry in error_records:
            writer.writerow({col: entry.get(col, "") for col in ERROR_LOG_COLUMNS})
    return output_path


def clean_and_log_errors(
    records: Iterable[Mapping[str, Any]],
    error_log_path: Path = ERROR_LOG_FILE,
    ingestion_errors: Sequence[Mapping[str, Any]] = (),
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Validate records and persist ingestion + row errors to error_log.csv."""
    valid_records, row_errors = clean_records(records)
    all_errors = list(ingestion_errors) + row_errors
    write_error_log(all_errors, output_path=error_log_path)
    logger.info(
        "Validation complete: %d valid, %d row errors, %d file/sheet errors (logged to %s).",
        len(valid_records),
        len(row_errors),
        len(ingestion_errors),
        error_log_path,
    )
    return valid_records, all_errors
