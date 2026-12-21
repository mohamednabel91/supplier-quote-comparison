# =============================================================================
# Project     : Supplier Quote Comparison
# File        : commercial_matrix.py
# Description : Builds and saves the commercial comparison matrix.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Builds and saves the commercial comparison matrix."""

from decimal import Decimal

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from quote_comparison import workbook_io
from quote_comparison.config import BASE_CURRENCY, HEADER_COLOR

OFFER_COLUMNS = (
    ("source_row", "Input Row"),
    ("supplier", "Supplier"),
    ("unit_price", "Unit Price"),
    ("currency", "Currency"),
    ("total_cost", "Total Cost (KWD)"),
    ("rank", "Rank"),
    ("status", "Status"),
)
COMMERCIAL_COLUMNS = (
    ("quote_reference", "Quote Reference"),
    ("payment_terms", "Payment Terms"),
    ("delivery_terms", "Delivery Terms (Incoterms)"),
    ("warranty", "Warranty"),
    ("notes", "Notes / Exclusions"),
)
MATRIX_COLUMNS = OFFER_COLUMNS + COMMERCIAL_COLUMNS


def build_commercial_matrix(snapshot):
    """Return one row per evaluated offer, in the comparison's result order."""
    rows = []
    for offer in snapshot.offers:
        row = {key: offer[key] for key, _ in OFFER_COLUMNS}
        row["unit_price"] = Decimal(str(row["unit_price"]))
        row.update({key: offer.get(key) or "" for key, _ in COMMERCIAL_COLUMNS})
        rows.append(row)
    return tuple(rows)


def build_commercial_matrix_workbook(snapshot):
    """Build a separate fixed-value workbook from the evaluated offers."""
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Commercial Matrix"
    sheet.append([heading for _, heading in MATRIX_COLUMNS])
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor=HEADER_COLOR)

    for row in build_commercial_matrix(snapshot):
        sheet.append(
            [row[key] if row[key] != "" else None for key, _ in MATRIX_COLUMNS]
        )
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        if row["currency"] == BASE_CURRENCY:
            sheet[f"C{sheet.max_row}"].number_format = "0.000"
        sheet[f"E{sheet.max_row}"].number_format = "0.000"

    for column, width in enumerate(
        (12, 28, 15, 12, 20, 10, 24, 24, 32, 30, 28, 48), start=1
    ):
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    return workbook


def save_commercial_matrix(snapshot, filename):
    """Save a new Excel file to the selected path without replacing another file."""
    workbook = build_commercial_matrix_workbook(snapshot)
    return workbook_io._save_workbook(workbook, filename, unique=False)
