"""Daily Sales Entry System — enterprise Tkinter desktop ERP application."""

from __future__ import annotations

import csv
import sys
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Mapping
import tkinter as tk
from tkinter import ttk

from config import ERP_ENTRIES_FILE

APP_TITLE = "Daily Sales Entry System"
ERP_CSV_COLUMNS: tuple[str, ...] = (
    "Submitted_At",
    "Report_Date",
    "Branch_Name",
    "Total_Products_Sold",
    "Total_Quantity",
    "Total_Revenue",
)

# Restrained enterprise color palette
_BG_OUTER = "#F8FAFC"
_BG_SURFACE = "#FFFFFF"
_BORDER_SUBTLE = "#E2E8F0"
_BORDER_INPUT = "#CBD5E1"
_TEXT_PRIMARY = "#0F172A"
_TEXT_SECONDARY = "#475569"
_ACCENT_PRIMARY = "#1E3A8A"
_ACCENT_HOVER = "#1E40AF"
_BTN_SECONDARY_BG = "#F1F5F9"
_BTN_SECONDARY_HOVER = "#E2E8F0"
_STATUS_SUCCESS = "#15803D"
_STATUS_ERROR = "#B91C1C"


def _parse_non_negative_int(value: Any) -> int | None:
    """Parse a non-negative integer from user input, rejecting booleans and decimals."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return value if value >= 0 else None
    text = str(value).strip()
    if not text:
        return None
    try:
        parsed = int(text)
    except ValueError:
        return None
    return parsed if parsed >= 0 else None


def _parse_non_negative_decimal(value: Any) -> Decimal | None:
    """Parse a finite non-negative Decimal from user input."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, Decimal):
        return value if value.is_finite() and value >= 0 else None
    if isinstance(value, int):
        dec = Decimal(value)
        return dec if dec >= 0 else None
    text = str(value).strip()
    if not text:
        return None
    try:
        dec = Decimal(text)
    except InvalidOperation:
        return None
    return dec if dec.is_finite() and dec >= 0 else None


def _format_quantity_decimal(dec: Decimal) -> int | float:
    """Return int for whole numbers and normalized float for fractional quantities."""
    if dec == dec.to_integral_value():
        return int(dec)
    return float(format(dec, "f").rstrip("0").rstrip("."))


def validate_erp_entry(
    report_date: Any,
    branch_name: Any,
    total_products_sold: Any,
    total_quantity: Any,
    total_revenue: Any,
) -> tuple[dict[str, Any] | None, list[str]]:
    """Validate ERP form fields and return (cleaned_entry, error_messages)."""
    errors: list[str] = []

    date_text = "" if report_date is None else str(report_date).strip()
    if not date_text:
        errors.append("Report Date is required (YYYY-MM-DD).")
    else:
        try:
            datetime.strptime(date_text, "%Y-%m-%d")
        except ValueError:
            errors.append("Report Date must be in YYYY-MM-DD format.")

    branch_text = "" if branch_name is None else str(branch_name).strip()
    if not branch_text:
        errors.append("Branch Name is required.")

    products_val = _parse_non_negative_int(total_products_sold)
    if products_val is None:
        errors.append("Total Products Sold must be a non-negative whole number.")

    quantity_dec = _parse_non_negative_decimal(total_quantity)
    if quantity_dec is None:
        errors.append("Total Quantity must be a non-negative number.")

    revenue_dec = _parse_non_negative_decimal(total_revenue)
    if revenue_dec is None:
        errors.append("Total Revenue must be a non-negative number.")

    if errors:
        return None, errors

    assert quantity_dec is not None
    assert revenue_dec is not None
    revenue_rounded = revenue_dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    return (
        {
            "Report_Date": date_text,
            "Branch_Name": branch_text,
            "Total_Products_Sold": products_val,
            "Total_Quantity": _format_quantity_decimal(quantity_dec),
            "Total_Revenue": f"{revenue_rounded:.2f}",
        },
        [],
    )


def save_erp_entry(
    entry: Mapping[str, Any],
    output_path: Path = ERP_ENTRIES_FILE,
) -> Path:
    """Append a validated ERP entry to the local CSV store."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    write_header = not output_path.exists() or output_path.stat().st_size == 0

    row = {
        "Submitted_At": datetime.now().isoformat(timespec="seconds"),
        "Report_Date": entry.get("Report_Date", ""),
        "Branch_Name": entry.get("Branch_Name", ""),
        "Total_Products_Sold": entry.get("Total_Products_Sold", ""),
        "Total_Quantity": entry.get("Total_Quantity", ""),
        "Total_Revenue": entry.get("Total_Revenue", ""),
    }

    with output_path.open("a", newline="", encoding="utf-8") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=ERP_CSV_COLUMNS)
        if write_header:
            writer.writeheader()
        writer.writerow(row)
    return output_path


class DailySalesEntryApp:
    """Enterprise Tkinter UI for daily branch sales summary entry."""

    def __init__(
        self,
        root: tk.Tk,
        output_path: Path = ERP_ENTRIES_FILE,
    ) -> None:
        self.root = root
        self.output_path = output_path

        self.report_date_var = tk.StringVar(value=date.today().isoformat())
        self.branch_name_var = tk.StringVar()
        self.products_sold_var = tk.StringVar()
        self.total_quantity_var = tk.StringVar()
        self.total_revenue_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Ready.")

        self._configure_styles()
        self._build_ui()
        self._configure_window()
        self._focus_first_field()

    def _configure_window(self) -> None:
        self.root.title(APP_TITLE)
        self.root.configure(bg=_BG_OUTER)
        self.root.resizable(True, True)
        self.root.update_idletasks()

        min_w = max(self.root.winfo_reqwidth(), 540)
        min_h = max(self.root.winfo_reqheight(), 480)
        self.root.minsize(min_w, min_h)

        width = max(min_w, 580)
        height = max(min_h, 510)
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        pos_x = max((screen_w - width) // 2, 0)
        pos_y = max((screen_h - height) // 3, 0)
        self.root.geometry(f"{width}x{height}+{pos_x}+{pos_y}")

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        style.theme_use("clam")

        style.configure("Outer.TFrame", background=_BG_OUTER)
        style.configure("Surface.TFrame", background=_BG_SURFACE)

        style.configure(
            "Title.TLabel",
            background=_BG_SURFACE,
            foreground=_TEXT_PRIMARY,
            font=("Helvetica Neue", 16, "bold"),
        )
        style.configure(
            "Subtitle.TLabel",
            background=_BG_SURFACE,
            foreground=_TEXT_SECONDARY,
            font=("Helvetica Neue", 10),
        )
        style.configure(
            "FieldLabel.TLabel",
            background=_BG_SURFACE,
            foreground=_TEXT_PRIMARY,
            font=("Helvetica Neue", 10, "bold"),
        )
        style.configure(
            "Enterprise.TEntry",
            fieldbackground=_BG_SURFACE,
            foreground=_TEXT_PRIMARY,
            bordercolor=_BORDER_INPUT,
            lightcolor=_BORDER_INPUT,
            darkcolor=_BORDER_INPUT,
            padding=(8, 6),
            font=("Helvetica Neue", 11),
        )
        style.configure(
            "Primary.TButton",
            background=_ACCENT_PRIMARY,
            foreground="#FFFFFF",
            borderwidth=0,
            focusthickness=2,
            focuscolor=_ACCENT_HOVER,
            padding=(16, 8),
            font=("Helvetica Neue", 10, "bold"),
        )
        style.map(
            "Primary.TButton",
            background=[("active", _ACCENT_HOVER), ("pressed", _ACCENT_HOVER)],
        )
        style.configure(
            "Secondary.TButton",
            background=_BTN_SECONDARY_BG,
            foreground=_TEXT_PRIMARY,
            bordercolor=_BORDER_INPUT,
            borderwidth=1,
            padding=(16, 8),
            font=("Helvetica Neue", 10),
        )
        style.map(
            "Secondary.TButton",
            background=[("active", _BTN_SECONDARY_HOVER), ("pressed", _BTN_SECONDARY_HOVER)],
        )

    def _build_ui(self) -> None:
        outer = ttk.Frame(self.root, style="Outer.TFrame", padding=18)
        outer.pack(fill=tk.BOTH, expand=True)

        surface = tk.Frame(
            outer,
            bg=_BG_SURFACE,
            highlightbackground=_BORDER_SUBTLE,
            highlightthickness=1,
            padx=24,
            pady=20,
        )
        surface.pack(fill=tk.BOTH, expand=True)
        surface.columnconfigure(0, weight=1)
        surface.rowconfigure(5, weight=1)

        header_frame = ttk.Frame(surface, style="Surface.TFrame")
        header_frame.grid(row=0, column=0, sticky=tk.EW, pady=(0, 12))
        ttk.Label(header_frame, text=APP_TITLE, style="Title.TLabel").pack(anchor=tk.W)
        ttk.Label(
            header_frame,
            text="Enter consolidated branch daily sales summary",
            style="Subtitle.TLabel",
        ).pack(anchor=tk.W, pady=(2, 0))

        divider = tk.Frame(surface, bg=_BORDER_SUBTLE, height=1)
        divider.grid(row=1, column=0, sticky=tk.EW, pady=(0, 14))

        form = ttk.Frame(surface, style="Surface.TFrame")
        form.grid(row=2, column=0, sticky=tk.EW)
        form.columnconfigure(0, weight=0, minsize=175)
        form.columnconfigure(1, weight=1)

        fields: list[tuple[str, tk.StringVar]] = [
            ("Report Date (YYYY-MM-DD)", self.report_date_var),
            ("Branch Name", self.branch_name_var),
            ("Total Products Sold", self.products_sold_var),
            ("Total Quantity", self.total_quantity_var),
            ("Total Revenue", self.total_revenue_var),
        ]

        self.entries: list[ttk.Entry] = []
        for row_idx, (label_text, var) in enumerate(fields):
            ttk.Label(form, text=label_text, style="FieldLabel.TLabel").grid(
                row=row_idx, column=0, sticky=tk.W, pady=5, padx=(0, 12)
            )
            entry = ttk.Entry(form, textvariable=var, style="Enterprise.TEntry")
            entry.grid(row=row_idx, column=1, sticky=tk.EW, pady=5)
            entry.bind("<Return>", lambda _event: self.submit_entry())
            for sequence in ("<Command-a>", "<Command-A>", "<Control-a>", "<Control-A>"):
                entry.bind(sequence, self._select_all)
            self.entries.append(entry)

        button_row = ttk.Frame(surface, style="Surface.TFrame")
        button_row.grid(row=3, column=0, sticky=tk.EW, pady=(16, 8))

        self.submit_btn = ttk.Button(
            button_row,
            text="Submit",
            style="Primary.TButton",
            command=self.submit_entry,
        )
        self.submit_btn.pack(side=tk.LEFT)
        self.submit_btn.bind("<Return>", lambda _event: self.submit_entry())

        self.clear_btn = ttk.Button(
            button_row,
            text="Clear",
            style="Secondary.TButton",
            command=self.clear_form,
        )
        self.clear_btn.pack(side=tk.LEFT, padx=(10, 0))
        self.clear_btn.bind("<Return>", lambda _event: self.clear_form())

        self.status_label = tk.Label(
            surface,
            textvariable=self.status_var,
            bg=_BG_SURFACE,
            fg=_TEXT_SECONDARY,
            font=("Helvetica Neue", 10),
            anchor=tk.NW,
            justify=tk.LEFT,
            wraplength=460,
        )
        self.status_label.grid(row=4, column=0, sticky=tk.EW, pady=(4, 0))
        surface.bind(
            "<Configure>",
            lambda event: self.status_label.configure(
                wraplength=max(event.width - 48, 240)
            ),
        )

    @staticmethod
    def _select_all(event: tk.Event[Any]) -> str:
        """Select all text in the focused Entry widget."""
        widget = event.widget
        if isinstance(widget, ttk.Entry):
            widget.selection_range(0, tk.END)
            widget.icursor(tk.END)
        return "break"

    def _focus_first_field(self) -> None:
        """Bring window to foreground and focus the first form field."""
        self.root.lift()
        self.root.attributes("-topmost", True)
        self.root.after(200, lambda: self.root.attributes("-topmost", False))
        self.root.focus_force()
        self.entries[0].focus_set()
        self.entries[0].selection_range(0, tk.END)

    def _set_status(self, message: str, is_error: bool = False, is_success: bool = False) -> None:
        if is_error:
            color = _STATUS_ERROR
        elif is_success:
            color = _STATUS_SUCCESS
        else:
            color = _TEXT_SECONDARY
        self.status_label.configure(fg=color)
        self.status_var.set(message)

    def submit_entry(self) -> bool:
        """Validate form fields and persist entry to CSV."""
        cleaned, errors = validate_erp_entry(
            report_date=self.report_date_var.get(),
            branch_name=self.branch_name_var.get(),
            total_products_sold=self.products_sold_var.get(),
            total_quantity=self.total_quantity_var.get(),
            total_revenue=self.total_revenue_var.get(),
        )
        if errors or cleaned is None:
            self._set_status(errors[0], is_error=True)
            print(f"[ERP_VALIDATION_ERROR] {'; '.join(errors)}", file=sys.stderr, flush=True)
            return False

        try:
            saved_path = save_erp_entry(cleaned, output_path=self.output_path)
        except OSError as exc:
            self._set_status(f"Failed to save entry: {exc}", is_error=True)
            return False

        self._set_status(
            f"Saved entry for {cleaned['Branch_Name']} ({cleaned['Report_Date']}) to {saved_path.name}.",
            is_success=True,
        )
        return True

    def clear_form(self) -> None:
        """Reset input fields and status message."""
        self.report_date_var.set(date.today().isoformat())
        self.branch_name_var.set("")
        self.products_sold_var.set("")
        self.total_quantity_var.set("")
        self.total_revenue_var.set("")
        self._set_status("Ready.")
        self.entries[0].focus_set()


def main() -> None:
    """Launch the Daily Sales Entry System desktop window."""
    root = tk.Tk()
    DailySalesEntryApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
