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
highlights the best overall, cheapest, and fastest options. Quotes can be
in any currency; totals are converted to KWD with rates the user enters.

Author: Mohamed Nabel
Version: 1.7.1
"""

import math
import os
import re
import zipfile
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from itertools import count
from pathlib import Path
from textwrap import fill
from typing import Literal

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.datavalidation import DataValidation

__version__ = "1.7.1"

# Request priority presets: (name, price weight %). Lead time gets the rest.
PRIORITY_PRESETS = {
    "1": ("Normal", 70),
    "2": ("Urgent", 40),
}
SCORE_DECIMALS = 1
HEADER_COLOR = "DDEBF7"  # light blue, shared by the template and the report
BEST_COLOR = "C6EFCE"  # light green for the top-scoring supplier
LINE_WIDTH = 76

BASE_CURRENCY = "KWD"  # every total, score and saving is compared in this currency
# Offered in the template's Currency list; any other 3-letter code is accepted too
COMMON_CURRENCIES = [
    "KWD",
    "USD",
    "EUR",
    "GBP",
    "SAR",
    "AED",
    "QAR",
    "BHD",
    "OMR",
    "CNY",
]
RATE_DECIMALS = 4

CURRENCY_TEMPLATE_HEADERS = [
    "Supplier",
    "Unit Price",
    "Delivery Cost",
    "Lead Time (Days)",
    "Currency",
]
TEMPLATE_HEADERS = [*CURRENCY_TEMPLATE_HEADERS, "Valid Until"]
# Templates from v1.4 and v1.5 had no Currency column and were always in KWD
LEGACY_TEMPLATE_HEADERS = [
    "Supplier",
    "Unit Price (KWD)",
    "Delivery Cost (KWD)",
    "Lead Time (Days)",
]
TEMPLATE_LAYOUTS = {
    "v1.4/v1.5": LEGACY_TEMPLATE_HEADERS,
    "v1.6": CURRENCY_TEMPLATE_HEADERS,
    "v1.7": TEMPLATE_HEADERS,
}
TEMPLATE_ROWS = 200  # rows that get number validation in the template
RATES_SHEET = "Exchange Rates"

# Sample rates in KWD per unit. The user may replace them during the session.
SAMPLE_RATES = {"USD": 0.3070, "EUR": 0.3330, "SAR": 0.0818}
# Six offers in four currencies; C has no Valid Until and F has expired,
# so every eligibility status appears.
sample_quotes = [
    {
        "supplier": "Supplier A",
        "currency": "KWD",
        "unit_price": 2.500,
        "delivery_cost": 5.000,
        "lead_time_days": 3,
        "validity_days": 30,
    },
    {
        "supplier": "Supplier B",
        "currency": "USD",
        "unit_price": 7.800,
        "delivery_cost": 30.00,
        "lead_time_days": 6,
        "validity_days": 21,
    },
    {
        "supplier": "Supplier C",
        "currency": "EUR",
        "unit_price": 7.800,
        "delivery_cost": 0.00,
        "lead_time_days": 2,
        "validity_days": None,
    },
    {
        "supplier": "Supplier D",
        "currency": "SAR",
        "unit_price": 30.000,
        "delivery_cost": 180.00,
        "lead_time_days": 4,
        "validity_days": 14,
    },
    {
        "supplier": "Supplier E",
        "currency": "KWD",
        "unit_price": 2.700,
        "delivery_cost": 0.000,
        "lead_time_days": 1,
        "validity_days": 10,
    },
    {
        "supplier": "Supplier F",
        "currency": "USD",
        "unit_price": 7.000,
        "delivery_cost": 0.00,
        "lead_time_days": 5,
        "validity_days": -5,
    },
]


def load_sample_quotes(today):
    """Build fresh sample offers with expiration dates relative to today."""
    quotes = []
    for sample in sample_quotes:
        quote = sample.copy()
        days = quote.pop("validity_days")
        quote["valid_until"] = None if days is None else today + timedelta(days=days)
        quotes.append(quote)
    return quotes


def calculate_total(quote, qty):
    """Total landed cost in KWD. Quotes without a rate are already in KWD."""
    return ((quote["unit_price"] * qty) + quote["delivery_cost"]) * quote.get(
        "rate", 1.0
    )


def normalize_currency(value):
    """Return a 3-letter upper-case code, KWD for blank, or None if invalid."""
    code = "" if value is None else str(value).strip().upper()
    if not code:
        return BASE_CURRENCY
    return code if re.fullmatch(r"[A-Z]{3}", code) else None


def currencies_in(quotes):
    """Currencies used by the quotes, base currency first, then A-Z."""
    codes = {q.get("currency", BASE_CURRENCY) for q in quotes}
    return sorted(codes, key=lambda code: (code != BASE_CURRENCY, code))


def apply_rates(quotes, rates):
    """Set each quote's rate (KWD per 1 unit of its currency)."""
    for q in quotes:
        currency = q.setdefault("currency", BASE_CURRENCY)
        q["rate"] = 1.0 if currency == BASE_CURRENCY else rates[currency]
    return quotes


def format_rates(quotes):
    """'1 USD = 0.3070 KWD | 1 EUR = 0.3330 KWD', or '' when all are in KWD."""
    seen = {}
    for q in quotes:
        currency = q.get("currency", BASE_CURRENCY)
        if currency != BASE_CURRENCY:
            seen.setdefault(currency, q["rate"])
    return " | ".join(
        f"1 {code} = {seen[code]:.{RATE_DECIMALS}f} {BASE_CURRENCY}"
        for code in sorted(seen)
    )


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


@dataclass
class EligibilityResult:
    quantity: int
    priority: str
    price_weight: int
    decision_date: date | None
    max_lead_days: int | None
    offers: list[dict]
    rates: dict[str, float]
    summary: list[tuple[str, str | int | float]]


def evaluate_eligibility(
    quotes, qty, priority, price_weight, decision_date, max_lead_days
):
    """Evaluate each original row and rank only offers meeting every active check."""
    eligible, excluded = [], []
    rates = {}
    for input_row, quote in enumerate(quotes, start=1):
        offer = dict(quote)
        offer["source_row"] = quote.get("source_row", input_row)
        offer["total_cost"] = calculate_total(quote, qty)
        offer["score"] = None
        offer["rank"] = None
        rates[quote.get("currency", BASE_CURRENCY)] = quote.get("rate", 1.0)

        states, reasons = [], []
        expiry = quote.get("valid_until")
        if decision_date is not None:
            if expiry is None:
                states.append("Unconfirmed")
                reasons.append("Valid Until is missing")
            elif expiry < decision_date:
                states.append("Expired")
                reasons.append(f"Valid Until {expiry} is before the decision date")
        days = quote["lead_time_days"]
        if max_lead_days is not None and days > max_lead_days:
            states.append("Late")
            reasons.append(
                f"Lead time of {days} days exceeds the {max_lead_days}-day limit"
            )

        offer["status"] = " / ".join(states) if states else "Eligible"
        offer["reasons"] = "; ".join(reasons)
        (excluded if states else eligible).append(offer)

    if len(eligible) > 1:
        score_quotes(eligible, price_weight)
        eligible = rank_by_score(eligible)
        for rank, offer in enumerate(eligible, start=1):
            offer["rank"] = rank

    return EligibilityResult(
        qty,
        priority,
        price_weight,
        decision_date,
        max_lead_days,
        eligible + excluded,
        rates,
        summarize_eligibility(eligible),
    )


def _offer_label(offer):
    return f"Row {offer['source_row']}: {offer['supplier']}"


def summarize_eligibility(eligible):
    if not eligible:
        return [("Outcome", "No eligible offers. No recommendation.")]
    if len(eligible) == 1:
        return [
            (
                "Outcome",
                "One eligible offer. Competitive score and savings are unavailable.",
            ),
            ("Eligible Offer", _offer_label(eligible[0])),
            ("Eligible Cost (KWD)", eligible[0]["total_cost"]),
        ]

    best_score = eligible[0]["score"]
    lowest_cost = min(offer["total_cost"] for offer in eligible)
    highest_cost = max(offer["total_cost"] for offer in eligible)
    shortest_lead = min(offer["lead_time_days"] for offer in eligible)
    return [
        (
            "Best Overall",
            _names(
                [
                    _offer_label(offer)
                    for offer in eligible
                    if offer["score"] == best_score
                ]
            ),
        ),
        ("Best Score", best_score),
        (
            "Cheapest",
            _names(
                [
                    _offer_label(offer)
                    for offer in eligible
                    if math.isclose(offer["total_cost"], lowest_cost, abs_tol=1e-6)
                ]
            ),
        ),
        ("Lowest Total Cost (KWD)", lowest_cost),
        (
            "Fastest",
            _names(
                [
                    _offer_label(offer)
                    for offer in eligible
                    if offer["lead_time_days"] == shortest_lead
                ]
            ),
        ),
        ("Shortest Lead Time (Days)", shortest_lead),
        ("Max Savings vs. Highest (KWD)", highest_cost - lowest_cost),
    ]


def eligibility_conditions(result):
    return [
        (
            "Decision Date",
            result.decision_date.isoformat() if result.decision_date else "Off",
        ),
        ("Maximum Lead Time (Days)", result.max_lead_days or "Off"),
        ("Requested Quantity", result.quantity),
        ("Priority", result.priority),
        ("Price Weight %", result.price_weight),
        ("Lead Time Weight %", 100 - result.price_weight),
    ]


def _print_eligibility_table(offers):
    columns = "{:<4} {:<4} {:<14} {:<4} {:<11} {:<5} {:<6} {}"
    print(
        columns.format(
            "Rank",
            "Row",
            "Supplier",
            "Cur",
            "Valid Until",
            "Days",
            "Score",
            "Total Cost",
        )
    )
    print("-" * LINE_WIDTH)
    for offer in offers:
        rank = f"#{offer['rank']}" if offer["rank"] is not None else "-"
        score = f"{offer['score']:.1f}" if offer["score"] is not None else "-"
        row = columns.format(
            rank,
            offer["source_row"],
            offer["supplier"][:14],
            offer.get("currency", BASE_CURRENCY),
            str(offer.get("valid_until") or "Unknown"),
            offer["lead_time_days"],
            score,
            f"{offer['total_cost']:.3f} {BASE_CURRENCY}",
        )
        print(
            row
            if len(row) <= LINE_WIDTH
            else fill(row, width=LINE_WIDTH, subsequent_indent="   ")
        )
        if offer["reasons"]:
            statuses = offer["status"].split(" / ")
            reasons = offer["reasons"].split("; ")
            for status, reason in zip(statuses, reasons, strict=True):
                print(
                    fill(
                        f"   ↳ {status}: {reason}",
                        width=LINE_WIDTH,
                        subsequent_indent="      ",
                    )
                )


def print_eligibility(result):
    eligible = [offer for offer in result.offers if offer["status"] == "Eligible"]
    excluded = [offer for offer in result.offers if offer["status"] != "Eligible"]
    lead_weight = 100 - result.price_weight
    max_lead = (
        f"{result.max_lead_days} day(s)" if result.max_lead_days is not None else "Off"
    )

    print("\n" + "=" * LINE_WIDTH)
    for line in (
        f"✅ QUOTE ELIGIBILITY (Requested Qty: {result.quantity})",
        f"   Priority: {result.priority} (Price {result.price_weight}% / Lead Time {lead_weight}%)",
        f"   Decision Date: {result.decision_date or 'Off'}  |  Max Lead Time: {max_lead}",
    ):
        print(fill(line, width=LINE_WIDTH, subsequent_indent="   "))
    rate_line = format_rates(result.offers)
    if rate_line:
        print(
            fill(
                f"   Rates: {rate_line}",
                width=LINE_WIDTH,
                subsequent_indent="          ",
            )
        )
    print("=" * LINE_WIDTH)

    if eligible:
        _print_eligibility_table(eligible)
    if excluded:
        print(f"\n🚫 Excluded ({len(excluded)})")
        _print_eligibility_table(excluded)

    print("-" * LINE_WIDTH)
    if not eligible:
        print("⚠️ No eligible offers. No recommendation.")
    elif len(eligible) == 1:
        offer = eligible[0]
        print(
            fill(
                f"ℹ️ One eligible offer: {_offer_label(offer)} ({offer['total_cost']:.3f} KWD).",
                width=LINE_WIDTH,
                subsequent_indent="   ",
            )
        )
        print("   Score and savings need at least two eligible offers.")
    else:
        summary = dict(result.summary)
        highest_cost = max(offer["total_cost"] for offer in eligible)
        highest_names = _names(
            [
                _offer_label(offer)
                for offer in eligible
                if math.isclose(offer["total_cost"], highest_cost, abs_tol=1e-6)
            ]
        )
        for line in (
            (
                f"🏆 Best Overall : {summary['Best Overall']} "
                f"(score {summary['Best Score']:.1f}, {result.priority} {result.price_weight}/{lead_weight})"
            ),
            f"💰 Best Price   : {summary['Cheapest']} ({summary['Lowest Total Cost (KWD)']:.3f} KWD)",
            f"⚡ Fastest Lead : {summary['Fastest']} ({summary['Shortest Lead Time (Days)']} day(s))",
            f"📉 Max Savings  : {summary['Max Savings vs. Highest (KWD)']:.3f} KWD (vs. {highest_names})",
        ):
            print(fill(line, width=LINE_WIDTH, subsequent_indent="   "))
        if eligible[0]["score"] == eligible[1]["score"]:
            print("   Equal scores are ranked by lower total cost, then fewer days.")
    print("=" * LINE_WIDTH + "\n")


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
    for code in currencies_in(sorted_quotes):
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
        ws.cell(row=row, column=8, value=f"=((D{row}*$B$2)+E{row})*F{row}")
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

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = _save_workbook(wb, f"quote_comparison_{timestamp}.xlsx")
    open_workbook(filename)

    print(f"\n✅ Excel report saved: {filename}")
    return filename


def export_eligibility_to_excel(result):
    """Save a fixed record of the same evaluation shown in the terminal."""
    created_at = datetime.now().replace(microsecond=0)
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
    for label, value in eligibility_conditions(result) + result.summary:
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

    filename = _save_workbook(wb, f"quote_eligibility_{created_at:%Y%m%d_%H%M%S}.xlsx")
    open_workbook(filename)
    print(f"\nExcel eligibility report saved: {filename}")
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

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    name = f"quote_template_{timestamp}.xlsx"
    return _save_workbook(wb, Path(folder) / name)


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
        str(cell.value).strip().casefold() if cell.value is not None else ""
        for cell in ws[1]
    ]
    while headers and not headers[-1]:
        headers.pop()
    layout = next(
        (
            columns
            for columns in TEMPLATE_LAYOUTS.values()
            if headers == [column.casefold() for column in columns]
        ),
        None,
    )
    if layout is None:
        expected = "\n".join(
            f"{version}: {' | '.join(columns)}"
            for version, columns in TEMPLATE_LAYOUTS.items()
        )
        return (
            [],
            [f"This file doesn't match the template. Expected columns:\n{expected}"],
            [],
            False,
        )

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

        name = str(name).strip() if name is not None else ""
        unit_price = _to_number(price)
        delivery_cost = (
            0.0
            if delivery is None or str(delivery).strip() == ""
            else _to_number(delivery)
        )
        lead_days = _to_number(lead)
        currency_code = normalize_currency(currency)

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
                "currency": currency_code,
                "valid_until": expiry,
                "source_row": row_number,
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


def get_eligibility_conditions():
    """Ask for independent validity and delivery checks for this evaluation."""
    while True:
        validity = input("Check quote validity? [y/N]: ").strip().lower()
        if validity in ("", "n", "no", "y", "yes"):
            break
        print("Enter y or n.")

    decision_date = None
    if validity in ("y", "yes"):
        today = date.today()
        while True:
            answer = input(f"Decision date (YYYY-MM-DD) [Enter = {today}]: ").strip()
            try:
                decision_date = parse_optional_date(answer) or today
            except ValueError:
                print("Enter a valid decision date in YYYY-MM-DD format.")
                continue
            if decision_date >= today:
                break
            print(f"Warning: {decision_date} is before today's date ({today}).")
            confirm = input("Use this past decision date? [y/N]: ").strip().lower()
            if confirm in ("y", "yes"):
                break

    while True:
        answer = input("Maximum lead time in days [Enter = no limit]: ").strip()
        if not answer:
            return decision_date, None
        try:
            max_lead_days = int(answer)
        except ValueError:
            max_lead_days = 0
        if max_lead_days > 0:
            return decision_date, max_lead_days
        print("Enter a whole number of days (1 or more).")


def get_rates(quotes, known=None, *, defaults=None):
    """Apply rates to quotes and return only rates entered during the session."""
    rates = dict(known or {})
    defaults = defaults or {}
    applied_rates = {}
    foreign = [c for c in currencies_in(quotes) if c != BASE_CURRENCY]
    if foreign:
        print(f"\n💱 Exchange rates to {BASE_CURRENCY}")
    for code in foreign:
        previous = rates.get(code, defaults.get(code))
        hint = f" [Enter = {previous:.{RATE_DECIMALS}f}]" if previous else ""
        while True:
            answer = input(f"1 {code} = ? {BASE_CURRENCY}{hint}: ").strip()
            if not answer and previous:
                rate = previous
                break
            rate = _to_number(answer)
            if rate is None or rate <= 0:
                print("Enter a rate greater than 0, for example 0.307")
                continue
            rates[code] = rate
            break
        applied_rates[code] = rate
    apply_rates(quotes, applied_rates)
    return rates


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
            currency = normalize_currency(
                input(f"Currency (3 letters) [Enter = {BASE_CURRENCY}]: ")
            )
            if currency:
                break
            print("Please enter a 3-letter currency code such as USD, or press Enter!")

        while True:
            try:
                unit_price = float(input(f"Unit Price ({currency}): "))
                if not math.isfinite(unit_price) or unit_price <= 0:
                    print("Enter a valid unit price greater than 0!")
                    continue
                break
            except ValueError:
                print("Please enter a valid price!")

        while True:
            try:
                delivery_cost = float(
                    input(f"Delivery Cost ({currency}) [0 if free]: ")
                )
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

        while True:
            answer = input("Valid Until (YYYY-MM-DD) [Enter = unknown]: ").strip()
            try:
                valid_until = parse_optional_date(answer)
            except ValueError:
                print("Enter a valid expiry date in YYYY-MM-DD format.")
                continue
            break

        custom_quotes.append(
            {
                "supplier": name,
                "unit_price": unit_price,
                "delivery_cost": delivery_cost,
                "lead_time_days": lead_time,
                "currency": currency,
                "valid_until": valid_until,
            }
        )

    return custom_quotes


def print_comparison(quotes, sorted_quotes, qty, priority, price_weight):
    lead_weight = 100 - price_weight
    print("\n" + "=" * LINE_WIDTH)
    print(f"📊 QUOTATION COMPARISON SUMMARY (Requested Qty: {qty})")
    print(f"   Priority: {priority} (Price {price_weight}% / Lead Time {lead_weight}%)")
    rate_line = format_rates(quotes)
    if rate_line:
        print(f"   Rates: {rate_line}")
    print("=" * LINE_WIDTH)
    print(
        f"{'Rank':<6}{'Supplier':<15}{'Cur':<5}{'Unit Price':<12}{'Delivery':<11}"
        f"{'Days':<6}{'Score':<7}{'Total Cost'}"
    )
    print("-" * LINE_WIDTH)

    for index, q in enumerate(sorted_quotes, start=1):
        print(
            f"#{index:<5}"
            f"{q['supplier'][:14]:<15}"
            f"{q.get('currency', BASE_CURRENCY):<5}"
            f"{q['unit_price']:<12.3f}"
            f"{q['delivery_cost']:<11.3f}"
            f"{q['lead_time_days']:<6}"
            f"{q['score']:<7.1f}"
            f"{q['total_cost']:.3f} {BASE_CURRENCY}"
        )

    best = sorted_quotes[0]
    cheapest = min(quotes, key=lambda q: q["total_cost"])
    fastest = min(quotes, key=lambda q: q["lead_time_days"])
    most_expensive = max(quotes, key=lambda q: q["total_cost"])
    savings = most_expensive["total_cost"] - cheapest["total_cost"]

    best_names = tied_with(sorted_quotes, "score", best["score"])
    cheapest_names = tied_with(quotes, "total_cost", cheapest["total_cost"])
    fastest_names = tied_with(quotes, "lead_time_days", fastest["lead_time_days"])

    print("-" * LINE_WIDTH)
    print(
        f"🏆 Best Overall : {_names(best_names)} "
        f"(score {best['score']:.1f}, {priority} {price_weight}/{lead_weight})"
    )
    print(
        f"💰 Best Price   : {_names(cheapest_names)} ({cheapest['total_cost']:.3f} KWD)"
    )
    print(
        f"⚡ Fastest Lead : {_names(fastest_names)} "
        f"({fastest['lead_time_days']} day(s))"
    )
    print(f"📉 Max Savings  : {savings:.3f} KWD (vs. {most_expensive['supplier']})")
    if len(best_names) > 1:
        print("   Equal scores are ranked by lower total cost, then fewer days.")
    print("=" * LINE_WIDTH + "\n")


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

    rates = {}  # kept for the session, so the same rate isn't typed twice
    while True:
        while True:
            mode = input(
                "\nChoose mode: (1) Sample Quotes  |  (2) Enter New Quotes  |  "
                "(3) Import from Excel: "
            ).strip()
            if mode == "1":
                quotes = load_sample_quotes(date.today())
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

        rates = get_rates(quotes, rates, defaults=SAMPLE_RATES if mode == "1" else None)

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
            decision_date, max_lead_days = get_eligibility_conditions()
            eligibility = None
            if decision_date is not None or max_lead_days is not None:
                eligibility = evaluate_eligibility(
                    quotes, qty, priority, price_weight, decision_date, max_lead_days
                )
                print_eligibility(eligibility)
            else:
                for quote in quotes:
                    quote["total_cost"] = calculate_total(quote, qty)
                score_quotes(quotes, price_weight)
                sorted_quotes = rank_by_score(quotes)
                print_comparison(quotes, sorted_quotes, qty, priority, price_weight)

            while True:
                decision_make = (
                    input(
                        "Press (0) for new quantity/conditions | (m) to change suppliers | (e) to exit | (x) to export to Excel: "
                    )
                    .strip()
                    .lower()
                )

                if decision_make == "x":
                    try:
                        if eligibility is None:
                            export_to_excel(sorted_quotes, qty, price_weight)
                        else:
                            export_eligibility_to_excel(eligibility)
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
