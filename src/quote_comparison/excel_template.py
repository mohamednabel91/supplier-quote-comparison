# =============================================================================
# Project     : Supplier Quote Comparison
# File        : excel_template.py
# Description : Creates and reads Excel quote templates.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Creates and reads Excel quote templates."""

import math
import re
from dataclasses import dataclass
from datetime import date, datetime, time
from pathlib import Path
from typing import Literal

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from quote_comparison import pricing, workbook_io
from quote_comparison.config import (
    COMMON_CURRENCIES,
    HEADER_COLOR,
    TEMPLATE_HEADERS,
    TEMPLATE_LAYOUTS,
    TEMPLATE_ROWS,
)


def build_template_workbook():
    """Build the current empty quote template."""
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Quotes"

    ws.append(TEMPLATE_HEADERS)
    header_fill = PatternFill("solid", fgColor=HEADER_COLOR)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
    for letter, width in zip("ABCDEF", (28, 14, 16, 18, 12, 17), strict=True):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A2"

    # Catch typing mistakes inside Excel before the file comes back
    last = TEMPLATE_ROWS + 1
    rules: list[
        tuple[
            Literal["decimal", "whole"],
            Literal["greaterThan", "greaterThanOrEqual"],
            str,
            str,
            str,
        ]
    ] = [
        (
            "decimal",
            "greaterThan",
            "0",
            f"B2:B{last}",
            "Unit price must be more than 0.",
        ),
        (
            "decimal",
            "greaterThanOrEqual",
            "0",
            f"C2:C{last}",
            "Delivery cost must be 0 or more.",
        ),
        (
            "whole",
            "greaterThanOrEqual",
            "1",
            f"D2:D{last}",
            "Lead time must be a whole number of days (1 or more).",
        ),
    ]
    for kind, operator, limit, cells, message in rules:
        rule = DataValidation(
            type=kind,
            operator=operator,
            formula1=limit,
            allow_blank=True,  # empty delivery cost means free delivery
            showErrorMessage=True,
            errorTitle="Invalid value",
            error=message,
        )
        rule.add(cells)
        ws.add_data_validation(rule)

    # A drop-down of common codes; other 3-letter codes only get a warning
    currency_rule = DataValidation(
        type="list",
        formula1='"' + ",".join(COMMON_CURRENCIES) + '"',
        allow_blank=True,
        errorStyle="warning",
        showErrorMessage=True,
        errorTitle="Currency code",
        error="Use a 3-letter currency code such as USD. Leave empty for KWD.",
    )
    currency_rule.add(f"E2:E{last}")
    ws.add_data_validation(currency_rule)
    ws.column_dimensions["F"].number_format = "yyyy-mm-dd"

    notes = wb.create_sheet("Instructions")
    notes.column_dimensions["A"].width = 90
    for line in [
        "How to fill in this template",
        "",
        "1. Enter one supplier per row in the Quotes sheet, starting from row 2.",
        "2. Leave Delivery Cost empty or 0 if delivery is free.",
        "3. Lead Time is the number of days until delivery (1 or more).",
        "4. Currency is the 3-letter code of the quote (USD, EUR, SAR...). Leave it empty for KWD.",
        "   Unit Price and Delivery Cost are both in that currency.",
        "   The program asks for the exchange rate of each currency to KWD.",
        "5. Valid Until is optional. Enter an Excel date without a time or YYYY-MM-DD.",
        "6. At least 2 suppliers are needed for a comparison.",
        "7. Do not change the headers in row 1.",
        "8. Save the file, then go back to the program and press Enter.",
    ]:
        notes.append([line])
    notes["A1"].font = Font(bold=True, size=12)

    return wb


def create_template(folder="."):
    """Save the current template with a generated file name."""
    wb = build_template_workbook()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    name = f"quote_template_{timestamp}.xlsx"
    return workbook_io._save_workbook(wb, Path(folder) / name)


def parse_optional_date(value):
    """Parse a blank, a date-only Excel value, or an ISO calendar date."""
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if type(value) is date:
        return value
    # Excel stores dates as datetimes at midnight.
    if isinstance(value, date) and value.time() == time.min:
        return value.date()
    if isinstance(value, str) and re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value):
        return date.fromisoformat(value)
    raise ValueError("Enter a date without a time in YYYY-MM-DD format.")


def _to_number(value):
    """Return value as a float, or None if it isn't a usable number."""
    if isinstance(value, bool):
        return None
    if isinstance(value, str):
        value = value.strip().replace(",", "")
    try:
        number = float(value)
    except (TypeError, ValueError, OverflowError):
        return None
    return number if math.isfinite(number) else None


def read_quotes_from_excel(filename):
    """Read a filled template.

    Returns (quotes, errors, warnings). If errors is not empty, quotes
    should not be used.
    """
    quotes, errors, warnings, _ = _read_quotes_from_excel(filename)
    return quotes, errors, warnings


def _read_quotes_from_excel(filename):
    """Also tell the CLI when the workbook must be recalculated before retrying."""
    result = inspect_quote_workbook(filename)
    return result.quotes, result.errors, result.warnings, result.needs_recalculation


@dataclass
class WorkbookImport:
    quotes: list[dict]
    errors: list[str]
    warnings: list[str]
    needs_recalculation: bool
    layout_version: str | None


def inspect_quote_workbook(filename):
    """Read a supported layout, preserving its version and diagnostics."""
    wb = load_workbook(filename, data_only=True)
    ws = wb["Quotes"] if "Quotes" in wb.sheetnames else wb.active
    assert ws is not None

    headers = [
        str(cell.value).strip().casefold() if cell.value is not None else ""
        for cell in ws[1]
    ]
    while headers and not headers[-1]:
        headers.pop()
    layout_version = next(
        (
            version
            for version, columns in TEMPLATE_LAYOUTS.items()
            if headers == [column.casefold() for column in columns]
        ),
        None,
    )
    if layout_version is None:
        expected = "\n".join(
            f"{version}: {' | '.join(columns)}"
            for version, columns in TEMPLATE_LAYOUTS.items()
        )
        return WorkbookImport(
            [],
            [f"This file doesn't match the template. Expected columns:\n{expected}"],
            [],
            False,
            None,
        )

    layout = TEMPLATE_LAYOUTS[layout_version]
    quotes, errors, warnings = [], [], []
    seen = {}
    formula_sheet = None
    needs_recalculation = False
    formula_columns = (2, 3, 4, 6) if layout == TEMPLATE_HEADERS else (2, 3, 4)
    for row_number, row in enumerate(
        ws.iter_rows(min_row=2, max_col=len(layout), values_only=True), start=2
    ):
        name, price, delivery, lead, currency, valid_until = row + (None,) * (
            len(TEMPLATE_HEADERS) - len(layout)
        )
        missing_columns = [
            column for column in formula_columns if row[column - 1] is None
        ]
        if missing_columns:
            if formula_sheet is None:
                formula_book = load_workbook(filename, data_only=False)
                formula_sheet = formula_book[ws.title]
            missing_formulas = [
                cell
                for column in missing_columns
                if (cell := formula_sheet.cell(row_number, column)).data_type == "f"
            ]
            if missing_formulas:
                needs_recalculation = True
                for cell in missing_formulas:
                    errors.append(
                        f"Row {row_number}, column {cell.column_letter} "
                        f"({layout[cell.column - 1]}): formula has no saved "
                        "result. Recalculate and save in Excel."
                    )
                continue

        if all(v is None or str(v).strip() == "" for v in row):
            continue  # empty row

        quote, row_errors = validate_quote_fields(
            name, price, delivery, lead, currency, valid_until
        )
        if row_errors:
            errors.append(f"Row {row_number}: " + ", ".join(row_errors))
            continue

        assert quote is not None
        name = quote["supplier"]
        key = name.lower()
        if key in seen:
            warnings.append(f"Row {row_number}: '{name}' is also in row {seen[key]}")
        else:
            seen[key] = row_number

        quote["source_row"] = row_number
        quotes.append(quote)

    if not errors and len(quotes) < 2:
        errors.append(f"Found {len(quotes)} supplier(s). At least 2 are needed.")
    return WorkbookImport(quotes, errors, warnings, needs_recalculation, layout_version)


def validate_quote_fields(name, price, delivery, lead, currency, valid_until):
    """Normalize a quote row using the same rules for Excel and desktop entry."""
    name = str(name).strip() if name is not None else ""
    unit_price = _to_number(price)
    delivery_cost = (
        0.0 if delivery is None or str(delivery).strip() == "" else _to_number(delivery)
    )
    lead_days = _to_number(lead)
    currency_code = pricing.normalize_currency(currency)

    row_errors = []
    if not name:
        row_errors.append("supplier name is empty")
    if unit_price is None or unit_price <= 0:
        row_errors.append("unit price must be a number more than 0")
    if delivery_cost is None or delivery_cost < 0:
        row_errors.append("delivery cost must be 0 or more")
    if lead_days is None or lead_days < 1 or lead_days != int(lead_days):
        row_errors.append("lead time must be a whole number of days (1 or more)")
    if currency_code is None:
        row_errors.append("currency must be a 3-letter code such as USD")
    try:
        expiry = parse_optional_date(valid_until)
    except ValueError:
        row_errors.append(
            "column F (Valid Until) must be a date in YYYY-MM-DD without a time"
        )

    if row_errors:
        return None, row_errors

    assert lead_days is not None
    return {
        "supplier": name,
        "unit_price": unit_price,
        "delivery_cost": delivery_cost,
        "lead_time_days": int(lead_days),
        "currency": currency_code,
        "valid_until": expiry,
    }, []
