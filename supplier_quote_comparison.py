#!/usr/bin/env python3
# =============================================================================
# Project     : Supplier Quote Comparison
# File        : supplier_quote_comparison.py
# Description : CLI tool that ranks supplier quotes by total landed cost and delivery time.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""
Supplier Quote Comparison CLI Tool

Evaluates and ranks supplier quotations by a weighted score of total
landed cost (unit price * quantity + delivery cost) and lead time, and
highlights the best overall, cheapest, and fastest options.

Author: Mohamed Nabel
Version: 1.5.1
"""

import math
import os
import zipfile
from datetime import datetime
from itertools import count
from pathlib import Path
from typing import Literal

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.datavalidation import DataValidation

__version__ = "1.5.1"

# Request priority presets: (name, price weight %). Lead time gets the rest.
PRIORITY_PRESETS = {
    "1": ("Normal", 70),
    "2": ("Urgent", 40),
}
SCORE_DECIMALS = 1
HEADER_COLOR = "DDEBF7"  # light blue, shared by the template and the report
BEST_COLOR = "C6EFCE"  # light green for the top-scoring supplier
LINE_WIDTH = 76

TEMPLATE_HEADERS = [
    "Supplier",
    "Unit Price (KWD)",
    "Delivery Cost (KWD)",
    "Lead Time (Days)",
]
TEMPLATE_ROWS = 200  # rows that get number validation in the template

# Five suppliers with different trade-offs, so Normal and Urgent pick different winners
sample_quotes = [
    {
        "supplier": "Supplier A",
        "unit_price": 2.500,
        "delivery_cost": 5.000,
        "lead_time_days": 3,
    },
    {
        "supplier": "Supplier B",
        "unit_price": 2.400,
        "delivery_cost": 10.000,
        "lead_time_days": 6,
    },
    {
        "supplier": "Supplier C",
        "unit_price": 2.600,
        "delivery_cost": 0.000,
        "lead_time_days": 2,
    },
    {
        "supplier": "Supplier D",
        "unit_price": 2.450,
        "delivery_cost": 15.000,
        "lead_time_days": 4,
    },
    {
        "supplier": "Supplier E",
        "unit_price": 2.700,
        "delivery_cost": 0.000,
        "lead_time_days": 1,
    },
]


def calculate_total(quote, qty):
    return (quote["unit_price"] * qty) + quote["delivery_cost"]


def _scale(value, best, worst):
    """Turn a value into 0-100, where the best value gets 100."""
    if math.isclose(best, worst):
        return 100.0  # everyone is equal on this point
    return (worst - value) / (worst - best) * 100


def score_quotes(quotes, price_weight):
    """Add cost_score, speed_score and score (all 0-100) to each quote.

    Needs total_cost on every quote. price_weight is a percentage (0-100),
    and lead time gets the rest. Lower cost and fewer days score higher.
    """
    speed_weight = 100 - price_weight
    costs = [q["total_cost"] for q in quotes]
    days = [q["lead_time_days"] for q in quotes]

    for q in quotes:
        cost_score = _scale(q["total_cost"], min(costs), max(costs))
        speed_score = _scale(q["lead_time_days"], min(days), max(days))
        score = (cost_score * price_weight + speed_score * speed_weight) / 100
        # Rounded once here, so ranking, ties and the printed table all agree
        q["cost_score"] = round(cost_score, SCORE_DECIMALS)
        q["speed_score"] = round(speed_score, SCORE_DECIMALS)
        q["score"] = round(score, SCORE_DECIMALS)
    return quotes


def rank_by_score(quotes):
    """Highest score first. Equal scores go to the cheaper, then faster quote."""
    return sorted(
        quotes,
        key=lambda q: (-q["score"], q["total_cost"], q["lead_time_days"]),
    )


def tied_with(quotes, key, value):
    """Return the suppliers whose quote[key] equals value."""
    return [q["supplier"] for q in quotes if math.isclose(q[key], value, abs_tol=1e-6)]


def _save_workbook(workbook, filename):
    """Save to a new file, reserving its name before writing any workbook data."""
    base = Path(filename)
    for suffix in count():
        path = base.with_stem(f"{base.stem}_{suffix}") if suffix else base
        try:
            try:
                stream = path.open("xb")
            except FileExistsError:
                continue
            try:
                with stream:
                    workbook.save(stream)
            except BaseException:
                try:
                    path.unlink(missing_ok=True)
                except OSError as cleanup_error:
                    print(f"Could not remove incomplete file '{path}': {cleanup_error}")
                raise
        except OSError as error:
            raise OSError(
                f"Could not save '{path}': {error}. "
                "Check folder permissions and free disk space, then try again."
            ) from error
        return str(path)


def export_to_excel(sorted_quotes, qty, price_weight=70):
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
    ws["C4"] = "Edit B2 or B4 to recalculate"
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

    headers = [
        "Rank",
        "Supplier",
        "Unit Price",
        "Delivery Cost",
        "Lead Time (Days)",
        "Total Cost",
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
    costs = f"$F${start_row}:$F${end_row}"
    days = f"$E${start_row}:$E${end_row}"
    scores = f"$I${start_row}:$I${end_row}"

    for offset, quote in enumerate(sorted_quotes):
        row = start_row + offset

        rank_cell = ws.cell(row=row, column=1, value=f"=RANK(I{row},{scores},0)")
        rank_cell.alignment = Alignment(horizontal="center")
        supplier_cell = ws.cell(row=row, column=2, value=quote["supplier"])
        supplier_cell.data_type = "s"  # keep names starting with "=" as text
        ws.cell(row=row, column=3, value=quote["unit_price"])
        ws.cell(row=row, column=4, value=quote["delivery_cost"])
        ws.cell(row=row, column=5, value=quote["lead_time_days"])
        ws.cell(row=row, column=6, value=f"=(C{row}*$B$2)+D{row}")
        # Same 0-100 scale as the terminal: best value gets 100, worst gets 0
        ws.cell(
            row=row,
            column=7,
            value=f"=IF(MAX({costs})=MIN({costs}),100,"
            f"(MAX({costs})-F{row})/(MAX({costs})-MIN({costs}))*100)",
        )
        ws.cell(
            row=row,
            column=8,
            value=f"=IF(MAX({days})=MIN({days}),100,"
            f"(MAX({days})-E{row})/(MAX({days})-MIN({days}))*100)",
        )
        ws.cell(row=row, column=9, value=f"=ROUND((G{row}*$B$4+H{row}*$B$5)/100,1)")

        for col in (3, 4, 6):
            ws.cell(row=row, column=col).number_format = "0.000"
        for col in (7, 8, 9):
            ws.cell(row=row, column=col).number_format = "0.0"

    # Highlight the top score; it moves on its own if the weight is edited
    ws.conditional_formatting.add(
        f"A{start_row}:I{end_row}",
        FormulaRule(
            formula=[f"$I{start_row}=MAX({scores})"],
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
        ("Lowest Total Cost", f"=MIN({costs})", "0.000"),
        ("Max Savings vs. Highest", f"=MAX({costs})-MIN({costs})", "0.000"),
    ]
    for offset, (label, formula, number_format) in enumerate(summary):
        row = summary_row + offset
        ws.cell(row=row, column=2, value=label).font = bold
        cell = ws.cell(row=row, column=6, value=formula)
        cell.font = bold
        if number_format:
            cell.number_format = number_format

    longest_name = max(len(q["supplier"]) for q in sorted_quotes)
    widths = {"A": 20, "B": min(max(24, longest_name + 3), 40)}
    for letter in "CDEFGHI":
        widths[letter] = 14
    widths["E"] = 17
    for letter, width in widths.items():
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = ws.cell(row=start_row, column=1)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = _save_workbook(wb, f"quote_comparison_{timestamp}.xlsx")
    open_workbook(filename)

    print(f"\n✅ Excel report saved: {filename}")
    return filename


def open_workbook(filename):
    """Open a file in its default app (Excel on Windows)."""
    open_file = getattr(os, "startfile", None)
    try:
        if open_file is None:
            raise OSError("Opening files is not supported on this system")
        open_file(filename)
    except OSError:
        print(f"Open the file manually: {filename}")


def create_template(folder="."):
    """Create an empty quote template and return its file name."""
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Quotes"

    ws.append(TEMPLATE_HEADERS)
    header_fill = PatternFill("solid", fgColor=HEADER_COLOR)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
    for letter, width in zip("ABCD", (28, 18, 21, 18), strict=True):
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

    notes = wb.create_sheet("Instructions")
    notes.column_dimensions["A"].width = 90
    for line in [
        "How to fill in this template",
        "",
        "1. Enter one supplier per row in the Quotes sheet, starting from row 2.",
        "2. Prices are in KWD. Leave Delivery Cost empty or 0 if delivery is free.",
        "3. Lead Time is the number of days until delivery (1 or more).",
        "4. At least 2 suppliers are needed for a comparison.",
        "5. Do not change the headers in row 1.",
        "6. Save the file, then go back to the program and press Enter.",
    ]:
        notes.append([line])
    notes["A1"].font = Font(bold=True, size=12)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    name = f"quote_template_{timestamp}.xlsx"
    return _save_workbook(wb, Path(folder) / name)


def _to_number(value):
    """Return value as a float, or None if it isn't a usable number."""
    if isinstance(value, bool):
        return None
    if isinstance(value, str):
        value = value.strip().replace(",", "")
    try:
        number = float(value)
    except (TypeError, ValueError):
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
    wb = load_workbook(filename, data_only=True)
    ws = wb["Quotes"] if "Quotes" in wb.sheetnames else wb.active
    assert ws is not None

    headers = [
        str(cell.value).strip() if cell.value is not None else ""
        for cell in ws[1][: len(TEMPLATE_HEADERS)]
    ]
    if [h.lower() for h in headers] != [h.lower() for h in TEMPLATE_HEADERS]:
        return (
            [],
            ["This file doesn't match the template (check the headers in row 1)."],
            [],
            False,
        )

    quotes, errors, warnings = [], [], []
    seen = {}
    formula_sheet = None
    needs_recalculation = False
    for row_number, row in enumerate(
        ws.iter_rows(min_row=2, max_col=4, values_only=True), start=2
    ):
        name, price, delivery, lead = row
        missing_columns = [
            column for column, value in enumerate(row[1:], start=2) if value is None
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
                        f"({TEMPLATE_HEADERS[cell.column - 1]}): formula has no saved "
                        "result. Recalculate and save in Excel."
                    )
                continue

        if all(
            v is None or str(v).strip() == "" for v in (name, price, delivery, lead)
        ):
            continue  # empty row

        name = str(name).strip() if name is not None else ""
        unit_price = _to_number(price)
        delivery_cost = (
            0.0
            if delivery is None or str(delivery).strip() == ""
            else _to_number(delivery)
        )
        lead_days = _to_number(lead)

        row_errors = []
        if not name:
            row_errors.append("supplier name is empty")
        if unit_price is None or unit_price <= 0:
            row_errors.append("unit price must be a number more than 0")
        if delivery_cost is None or delivery_cost < 0:
            row_errors.append("delivery cost must be 0 or more")
        if lead_days is None or lead_days < 1 or lead_days != int(lead_days):
            row_errors.append("lead time must be a whole number of days (1 or more)")

        if row_errors:
            errors.append(f"Row {row_number}: " + ", ".join(row_errors))
            continue

        assert lead_days is not None
        key = name.lower()
        if key in seen:
            warnings.append(f"Row {row_number}: '{name}' is also in row {seen[key]}")
        else:
            seen[key] = row_number

        quotes.append(
            {
                "supplier": name,
                "unit_price": unit_price,
                "delivery_cost": delivery_cost,
                "lead_time_days": int(lead_days),
            }
        )

    if not errors and len(quotes) < 2:
        errors.append(f"Found {len(quotes)} supplier(s). At least 2 are needed.")
    return quotes, errors, warnings, needs_recalculation


def get_excel_quotes():
    """Export a template, wait for the user to fill it, then read it back.

    Returns the quotes, or None if the user goes back to the menu.
    """
    try:
        filename = create_template()
    except OSError as error:
        print(f"\n{error}")
        return None
    print(f"\n📄 Template created: {filename}")
    open_workbook(filename)

    while True:
        answer = (
            input(
                "✏️  Fill in your suppliers, save the file, then press Enter (b = back): "
            )
            .strip()
            .lower()
        )
        if answer == "b":
            return None

        try:
            quotes, errors, warnings, needs_recalculation = _read_quotes_from_excel(
                filename
            )
        except FileNotFoundError:
            print(f"❌ {filename} was not found. Was it moved or renamed?")
            continue
        except PermissionError:
            print("❌ The file is locked. Save it in Excel and try again.")
            continue
        except (InvalidFileException, zipfile.BadZipFile, KeyError):
            print("❌ The file can't be read as an Excel workbook (.xlsx).")
            continue

        if errors:
            if needs_recalculation:
                print(
                    "\nCannot compare quotes until the workbook has been recalculated."
                )
            else:
                print("\n❌ Please fix these rows, save, and press Enter again:")
            for error in errors:
                print(f"   - {error}")
            if needs_recalculation:
                print("Save the same workbook, then press Enter to retry (b = back).")
            continue

        for warning in warnings:
            print(f"⚠️  Duplicate supplier: {warning}")
        print(f"\n✅ Loaded {len(quotes)} supplier(s) from {filename}")
        return quotes


def get_priority():
    """Ask how urgent the request is. Returns (priority name, price weight %)."""
    presets = "  |  ".join(
        f"({key}) {name} {weight}/{100 - weight}"
        for key, (name, weight) in PRIORITY_PRESETS.items()
    )
    custom_key = str(len(PRIORITY_PRESETS) + 1)

    while True:
        choice = input(
            f"\nRequest priority (price/lead time): {presets}  |  "
            f"({custom_key}) Custom  [Enter = Normal]: "
        ).strip()
        if choice == "":
            choice = "1"
        if choice in PRIORITY_PRESETS:
            return PRIORITY_PRESETS[choice]
        if choice == custom_key:
            break
        print(f"Please enter a number from 1 to {custom_key}!")

    while True:
        try:
            weight = int(input("Price weight % (0-100, lead time gets the rest): "))
        except ValueError:
            print("Please enter a whole number from 0 to 100!")
            continue
        if 0 <= weight <= 100:
            return "Custom", weight
        print("Price weight must be between 0 and 100!")


def _names(suppliers):
    """'A' for one supplier, 'A, B (tie)' when more than one share the spot."""
    text = ", ".join(suppliers)
    return f"{text} (tie)" if len(suppliers) > 1 else text


def get_custom_quotes():
    custom_quotes = []
    while True:
        try:
            supplier_count = int(
                input("How many suppliers do you want to compare? (min 2): ")
            )
            if supplier_count < 2:
                print("Please enter at least 2 suppliers to compare!")
                continue
            break
        except ValueError:
            print("Please enter a valid whole number!")

    for i in range(1, supplier_count + 1):
        print(f"\n--- Supplier #{i} Details ---")

        while True:
            name = input("Supplier Name: ").strip()
            if name:
                break
            print("Supplier name cannot be empty!")

        while True:
            try:
                unit_price = float(input("Unit Price (KWD): "))
                if not math.isfinite(unit_price) or unit_price <= 0:
                    print("Enter a valid unit price greater than 0!")
                    continue
                break
            except ValueError:
                print("Please enter a valid price!")

        while True:
            try:
                delivery_cost = float(input("Delivery Cost (KWD) [0 if free]: "))
                if not math.isfinite(delivery_cost) or delivery_cost < 0:
                    print("Enter a valid delivery cost of 0 or more!")
                    continue
                break
            except ValueError:
                print("Please enter a valid delivery cost!")

        while True:
            try:
                lead_time = int(input("Lead Time (Days): "))
                if lead_time <= 0:
                    print("Lead time must be at least 1 day!")
                    continue
                break
            except ValueError:
                print("Please enter a valid number of days!")

        custom_quotes.append(
            {
                "supplier": name,
                "unit_price": unit_price,
                "delivery_cost": delivery_cost,
                "lead_time_days": lead_time,
            }
        )

    return custom_quotes


def main():
    try:
        _run_cli()
    except (EOFError, KeyboardInterrupt):
        print("\nExiting.")
        raise SystemExit(0) from None


def _run_cli():
    print("=" * LINE_WIDTH)
    print(f"🛒 SUPPLIER QUOTE COMPARISON TOOL (v{__version__})")
    print("=" * LINE_WIDTH)

    while True:
        while True:
            mode = input(
                "\nChoose mode: (1) Sample Quotes  |  (2) Enter New Quotes  |  "
                "(3) Import from Excel: "
            ).strip()
            if mode == "1":
                quotes = [q.copy() for q in sample_quotes]
                print("\n✅ Loaded sample supplier quotes.")
                break
            elif mode == "2":
                quotes = get_custom_quotes()
                print("\n✅ Custom supplier quotes loaded!")
                break
            elif mode == "3":
                quotes = get_excel_quotes()
                if quotes is not None:
                    break
            else:
                print("Please enter 1, 2 or 3!")

        while True:
            try:
                qty = int(input("\nPlease enter Quantity you need to check: "))
                if qty <= 0:
                    print("Quantity must be greater than 0!")
                    continue
            except ValueError:
                print("Please enter the right quantity!")
                continue

            priority, price_weight = get_priority()
            lead_weight = 100 - price_weight

            for quote in quotes:
                quote["total_cost"] = calculate_total(quote, qty)
            score_quotes(quotes, price_weight)
            sorted_quotes = rank_by_score(quotes)

            print("\n" + "=" * LINE_WIDTH)
            print(f"📊 QUOTATION COMPARISON SUMMARY (Requested Qty: {qty})")
            print(
                f"   Priority: {priority} "
                f"(Price {price_weight}% / Lead Time {lead_weight}%)"
            )
            print("=" * LINE_WIDTH)
            print(
                f"{'Rank':<6}{'Supplier':<15}{'Unit Price':<13}{'Delivery':<12}"
                f"{'Days':<7}{'Score':<8}{'Total Cost'}"
            )
            print("-" * LINE_WIDTH)

            for index, q in enumerate(sorted_quotes, start=1):
                print(
                    f"#{index:<5}"
                    f"{q['supplier'][:14]:<15}"
                    f"{q['unit_price']:<13.3f}"
                    f"{q['delivery_cost']:<12.3f}"
                    f"{q['lead_time_days']:<7}"
                    f"{q['score']:<8.1f}"
                    f"{q['total_cost']:.3f} KWD"
                )

            best = sorted_quotes[0]
            cheapest = min(quotes, key=lambda q: q["total_cost"])
            fastest = min(quotes, key=lambda q: q["lead_time_days"])
            most_expensive = max(quotes, key=lambda q: q["total_cost"])
            savings = most_expensive["total_cost"] - cheapest["total_cost"]

            best_names = tied_with(sorted_quotes, "score", best["score"])
            cheapest_names = tied_with(quotes, "total_cost", cheapest["total_cost"])
            fastest_names = tied_with(
                quotes, "lead_time_days", fastest["lead_time_days"]
            )

            print("-" * LINE_WIDTH)
            print(
                f"🏆 Best Overall : {_names(best_names)} "
                f"(score {best['score']:.1f}, {priority} {price_weight}/{lead_weight})"
            )
            print(
                f"💰 Best Price   : {_names(cheapest_names)} "
                f"({cheapest['total_cost']:.3f} KWD)"
            )
            print(
                f"⚡ Fastest Lead : {_names(fastest_names)} "
                f"({fastest['lead_time_days']} day(s))"
            )
            print(
                f"📉 Max Savings  : {savings:.3f} KWD (vs. {most_expensive['supplier']})"
            )
            if len(best_names) > 1:
                print(
                    "   Equal scores are ranked by lower total cost, then fewer days."
                )
            print("=" * LINE_WIDTH + "\n")

            while True:
                decision_make = (
                    input(
                        "Press (0) for new quantity | (m) to change suppliers | (e) to exit | (x) to export to Excel: "
                    )
                    .strip()
                    .lower()
                )

                if decision_make == "x":
                    try:
                        export_to_excel(sorted_quotes, qty, price_weight)
                    except OSError as error:
                        print(f"\n{error}")
                    continue
                elif decision_make in ("0", "m", "e"):
                    break
                else:
                    print("Please press (0), (m), (e), or (x)!")

            if decision_make == "e":
                print("👋 Thanks for using my app! 🎉")
                raise SystemExit
            elif decision_make == "m":
                break  # leave the quantity loop and go back to supplier selection


if __name__ == "__main__":
    main()
