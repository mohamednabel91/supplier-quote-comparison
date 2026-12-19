# =============================================================================
# Project     : Supplier Quote Comparison
# File        : excel_report.py
# Description : Exports the comparison and eligibility reports to Excel.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Exports the comparison and eligibility reports to Excel."""

from datetime import datetime

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from quote_comparison import eligibility, pricing, workbook_io
from quote_comparison.config import (
    BASE_CURRENCY,
    BEST_COLOR,
    HEADER_COLOR,
    PRIORITY_PRESETS,
    RATE_DECIMALS,
    RATES_SHEET,
)


def build_comparison_workbook(sorted_quotes, qty, price_weight=70):
    """Build an interactive comparison workbook."""
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Supplier Quotes"
    bold = Font(bold=True)

    ws["A1"] = "Supplier Quote Comparison Report"
    ws["A1"].font = Font(size=14, bold=True)

    # Inputs: change the quantity or the price weight and everything below updates
    ws["A2"] = "Requested Quantity"
    ws["B2"] = qty
    ws["A3"] = "Priority"
    # The label follows B4, so it stays right if the weight is edited later
    label = '"Custom"'
    for name, weight in reversed(list(PRIORITY_PRESETS.values())):
        label = f'IF($B$4={weight},"{name}",{label})'
    ws["B3"] = f"={label}"
    ws["A4"] = "Price Weight %"
    ws["B4"] = price_weight
    ws["A5"] = "Lead Time Weight %"
    ws["B5"] = "=100-B4"
    for row in range(2, 6):
        ws.cell(row=row, column=1).font = bold
        ws.cell(row=row, column=2).alignment = Alignment(horizontal="left")
    ws["C4"] = f"Edit B2, B4 or the {RATES_SHEET} sheet to recalculate"
    ws["C4"].font = Font(italic=True, color="808080")

    quantity_rule = DataValidation(
        type="whole",
        operator="greaterThanOrEqual",
        formula1="1",
        allow_blank=False,
        errorStyle="stop",
        showErrorMessage=True,
        errorTitle="Invalid quantity",
        error="Quantity must be a whole number of 1 or more.",
    )
    quantity_rule.add("B2")
    ws.add_data_validation(quantity_rule)

    weight_rule = DataValidation(
        type="whole",
        operator="between",
        formula1="0",
        formula2="100",
        showErrorMessage=True,
        errorTitle="Invalid value",
        error="Price weight must be a whole number from 0 to 100.",
    )
    weight_rule.add("B4")
    ws.add_data_validation(weight_rule)

    # Exchange rates live on their own sheet; each row looks its rate up there,
    # so editing one rate updates every quote in that currency
    rates_ws = wb.create_sheet(RATES_SHEET)
    rates_ws.append(["Currency", f"{BASE_CURRENCY} per 1 unit"])
    for cell in rates_ws[1]:
        cell.font = bold
        cell.fill = PatternFill("solid", fgColor=HEADER_COLOR)
    rate_of = {}
    for q in sorted_quotes:
        rate_of.setdefault(q.get("currency", BASE_CURRENCY), q.get("rate", 1.0))
    for code in pricing.currencies_in(sorted_quotes):
        rates_ws.append([code, rate_of[code]])
        rates_ws.cell(row=rates_ws.max_row, column=2).number_format = (
            "0." + "0" * RATE_DECIMALS
        )
    rates_end = rates_ws.max_row
    rates_ws.column_dimensions["A"].width = 12
    rates_ws.column_dimensions["B"].width = 18
    rate_rule = DataValidation(
        type="decimal",
        operator="greaterThan",
        formula1="0",
        showErrorMessage=True,
        errorTitle="Invalid rate",
        error="Exchange rate must be more than 0.",
    )
    rate_rule.add(f"B2:B{rates_end}")
    rates_ws.add_data_validation(rate_rule)
    rates_range = f"'{RATES_SHEET}'!$A$2:$B${rates_end}"

    headers = [
        "Rank",
        "Supplier",
        "Currency",
        "Unit Price",
        "Delivery Cost",
        f"Rate to {BASE_CURRENCY}",
        "Lead Time (Days)",
        f"Total Cost ({BASE_CURRENCY})",
        "Cost Score",
        "Speed Score",
        "Score",
    ]
    header_row = 7
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col, value=header)
        cell.font = bold
        cell.fill = PatternFill("solid", fgColor=HEADER_COLOR)
        cell.border = Border(bottom=Side(style="thin"))

    start_row = header_row + 1
    end_row = start_row + len(sorted_quotes) - 1
    costs = f"$H${start_row}:$H${end_row}"
    days = f"$G${start_row}:$G${end_row}"
    scores = f"$K${start_row}:$K${end_row}"

    for offset, quote in enumerate(sorted_quotes):
        row = start_row + offset

        rank_cell = ws.cell(row=row, column=1, value=f"=RANK(K{row},{scores},0)")
        rank_cell.alignment = Alignment(horizontal="center")
        supplier_cell = ws.cell(row=row, column=2, value=quote["supplier"])
        supplier_cell.data_type = "s"  # keep names starting with "=" as text
        currency_cell = ws.cell(
            row=row, column=3, value=quote.get("currency", BASE_CURRENCY)
        )
        currency_cell.alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=4, value=quote["unit_price"])
        ws.cell(row=row, column=5, value=quote["delivery_cost"])
        ws.cell(row=row, column=6, value=f"=VLOOKUP(C{row},{rates_range},2,FALSE)")
        ws.cell(row=row, column=7, value=quote["lead_time_days"])
        ws.cell(row=row, column=8, value=f"=ROUND(((D{row}*$B$2)+E{row})*F{row},3)")
        # Same 0-100 scale as the terminal: best value gets 100, worst gets 0
        ws.cell(
            row=row,
            column=9,
            value=f"=IF(MAX({costs})=MIN({costs}),100,"
            f"(MAX({costs})-H{row})/(MAX({costs})-MIN({costs}))*100)",
        )
        ws.cell(
            row=row,
            column=10,
            value=f"=IF(MAX({days})=MIN({days}),100,"
            f"(MAX({days})-G{row})/(MAX({days})-MIN({days}))*100)",
        )
        ws.cell(row=row, column=11, value=f"=ROUND((I{row}*$B$4+J{row}*$B$5)/100,1)")

        for col in (4, 5, 8):
            ws.cell(row=row, column=col).number_format = "0.000"
        ws.cell(row=row, column=6).number_format = "0." + "0" * RATE_DECIMALS
        for col in (9, 10, 11):
            ws.cell(row=row, column=col).number_format = "0.0"

    # Highlight the top score; it moves on its own if the weight is edited
    ws.conditional_formatting.add(
        f"A{start_row}:K{end_row}",
        FormulaRule(
            formula=[f"$K{start_row}=MAX({scores})"],
            # Excel reads conditional fills from bgColor, LibreOffice from fgColor
            fill=PatternFill("solid", fgColor=BEST_COLOR, bgColor=BEST_COLOR),
        ),
    )

    summary_row = end_row + 2
    summary = [
        (
            "Best Overall",
            f"=INDEX($B${start_row}:$B${end_row},MATCH(MAX({scores}),{scores},0))",
            None,
        ),
        (f"Lowest Total Cost ({BASE_CURRENCY})", f"=MIN({costs})", "0.000"),
        (
            f"Max Savings vs. Highest ({BASE_CURRENCY})",
            f"=MAX({costs})-MIN({costs})",
            "0.000",
        ),
    ]
    for offset, (label, formula, number_format) in enumerate(summary):
        row = summary_row + offset
        ws.cell(row=row, column=2, value=label).font = bold
        cell = ws.cell(row=row, column=8, value=formula)
        cell.font = bold
        if number_format:
            cell.number_format = number_format

    longest_name = max(len(q["supplier"]) for q in sorted_quotes)
    widths = {"A": 20, "B": min(max(24, longest_name + 3), 40)}
    for letter in "CDEFGHIJK":
        widths[letter] = 14
    widths["C"] = 10
    widths["G"] = 17
    widths["H"] = 17
    for letter, width in widths.items():
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = ws.cell(row=start_row, column=1)

    return wb


def export_to_excel(sorted_quotes, qty, price_weight=70):
    wb = build_comparison_workbook(sorted_quotes, qty, price_weight)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = workbook_io._save_workbook(wb, f"quote_comparison_{timestamp}.xlsx")
    workbook_io.open_workbook(filename)

    print(f"\n✅ Excel report saved: {filename}")
    return filename


def build_eligibility_workbook(result, *, created_at=None):
    """Build a fixed workbook from the evaluated offers."""
    created_at = created_at or datetime.now().replace(microsecond=0)
    wb = Workbook()
    summary = wb.active
    assert summary is not None
    summary.title = "Eligibility"
    summary.append(["Quote Eligibility", "Fixed evaluation"])
    summary.append(["Created At (Local Time)", created_at])
    left = Alignment(horizontal="left")
    summary["B1"].alignment = left
    summary["B2"].alignment = left
    summary["B2"].number_format = "yyyy-mm-dd hh:mm:ss"
    for label, value in eligibility.eligibility_conditions(result) + result.summary:
        summary.append([label, value])
        cell = summary.cell(row=summary.max_row, column=2)
        cell.alignment = Alignment(horizontal="left", wrap_text=True)
        if label.endswith("(KWD)"):
            cell.number_format = "0.000"
        elif label == "Best Score":
            cell.number_format = "0.0"
    summary.column_dimensions["A"].width = 36
    summary.column_dimensions["B"].width = 76

    offers = wb.create_sheet("Offer Outcomes")
    offers.append(
        [
            "Input Row",
            "Supplier",
            "Status",
            "Reasons",
            "Valid Until",
            "Lead Time (Days)",
            "Currency",
            "Unit Price",
            "Delivery Cost",
            "Rate to KWD",
            "Total Cost (KWD)",
            "Rank",
            "Score",
        ]
    )
    for offer in result.offers:
        currency = offer.get("currency", BASE_CURRENCY)
        expiry = offer.get("valid_until")
        offers.append(
            [
                offer["source_row"],
                offer["supplier"],
                offer["status"],
                offer["reasons"],
                expiry.isoformat() if expiry else "Unknown",
                offer["lead_time_days"],
                currency,
                offer["unit_price"],
                offer["delivery_cost"],
                result.rates[currency],
                offer["total_cost"],
                offer["rank"],
                offer["score"],
            ]
        )
        row = offers.max_row
        offers[f"B{row}"].data_type = "s"
        offers[f"D{row}"].alignment = Alignment(wrap_text=True)
        for column in ("H", "I", "K"):
            offers[f"{column}{row}"].number_format = "0.000"
        offers[f"J{row}"].number_format = "0." + "0" * RATE_DECIMALS
        offers[f"M{row}"].number_format = "0.0"
    offers.freeze_panes = "A2"
    offers.auto_filter.ref = offers.dimensions
    for column, width in enumerate(
        (13, 28, 23, 64, 16, 18, 12, 14, 16, 16, 19, 10, 10), start=1
    ):
        offers.column_dimensions[get_column_letter(column)].width = width

    rates = wb.create_sheet(RATES_SHEET)
    rates.append(["Currency", "KWD per 1 unit"])
    for currency, rate in sorted(result.rates.items()):
        if currency != BASE_CURRENCY:
            rates.append([currency, rate])
            rates.cell(row=rates.max_row, column=2).number_format = (
                "0." + "0" * RATE_DECIMALS
            )
    rates.column_dimensions["B"].width = 20

    for sheet in (summary, offers, rates):
        for cell in sheet[1]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor=HEADER_COLOR)

    return wb


def export_eligibility_to_excel(result):
    created_at = datetime.now().replace(microsecond=0)
    wb = build_eligibility_workbook(result, created_at=created_at)
    filename = workbook_io._save_workbook(
        wb, f"quote_eligibility_{created_at:%Y%m%d_%H%M%S}.xlsx"
    )
    workbook_io.open_workbook(filename)
    print(f"\nExcel eligibility report saved: {filename}")
    return filename
