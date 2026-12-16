# =============================================================================
# Project     : Supplier Quote Comparison
# File        : cli.py
# Description : Prompts for quotes and displays comparison results in the terminal.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Prompts for quotes and displays comparison results in the terminal."""

import math
import zipfile
from datetime import date
from textwrap import fill

from openpyxl.utils.exceptions import InvalidFileException

from quote_comparison import (
    __version__,
    config,
    excel_report,
    excel_template,
    pdf_report,
    pricing,
    workbook_io,
)
from quote_comparison import eligibility as eligibility_rules
from quote_comparison.config import (
    BASE_CURRENCY,
    LINE_WIDTH,
    PRIORITY_PRESETS,
    RATE_DECIMALS,
    SAMPLE_RATES,
)


def get_excel_quotes():
    """Export a template, wait for the user to fill it, then read it back.

    Returns the quotes, or None if the user goes back to the menu.
    """
    try:
        filename = excel_template.create_template()
    except OSError as error:
        print(f"\n{error}")
        return None
    print(f"\n📄 Template created: {filename}")
    workbook_io.open_workbook(filename)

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
            quotes, errors, warnings, needs_recalculation = (
                excel_template._read_quotes_from_excel(filename)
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
                decision_date = excel_template.parse_optional_date(answer) or today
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
    foreign = [c for c in pricing.currencies_in(quotes) if c != BASE_CURRENCY]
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
            rate = excel_template._to_number(answer)
            if rate is None or rate <= 0:
                print("Enter a rate greater than 0, for example 0.307")
                continue
            rates[code] = rate
            break
        applied_rates[code] = rate
    pricing.apply_rates(quotes, applied_rates)
    return rates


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
            currency = pricing.normalize_currency(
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
                valid_until = excel_template.parse_optional_date(answer)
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
    rate_line = pricing.format_rates(quotes)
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

    best_names = pricing.tied_with(sorted_quotes, "score", best["score"])
    cheapest_names = pricing.tied_with(quotes, "total_cost", cheapest["total_cost"])
    fastest_names = pricing.tied_with(
        quotes, "lead_time_days", fastest["lead_time_days"]
    )

    print("-" * LINE_WIDTH)
    print(
        f"🏆 Best Overall : {pricing._names(best_names)} "
        f"(score {best['score']:.1f}, {priority} {price_weight}/{lead_weight})"
    )
    print(
        f"💰 Best Price   : {pricing._names(cheapest_names)} ({cheapest['total_cost']:.3f} KWD)"
    )
    print(
        f"⚡ Fastest Lead : {pricing._names(fastest_names)} "
        f"({fastest['lead_time_days']} day(s))"
    )
    print(f"📉 Max Savings  : {savings:.3f} KWD (vs. {most_expensive['supplier']})")
    if len(best_names) > 1:
        print("   Equal scores are ranked by lower total cost, then fewer days.")
    print("=" * LINE_WIDTH + "\n")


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
    rate_line = pricing.format_rates(result.offers)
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
                f"ℹ️ One eligible offer: {eligibility_rules._offer_label(offer)} ({offer['total_cost']:.3f} KWD).",
                width=LINE_WIDTH,
                subsequent_indent="   ",
            )
        )
        print("   Score and savings need at least two eligible offers.")
    else:
        summary = dict(result.summary)
        highest_cost = max(offer["total_cost"] for offer in eligible)
        highest_names = pricing._names(
            [
                eligibility_rules._offer_label(offer)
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
                quotes = config.load_sample_quotes(date.today())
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
                eligibility = eligibility_rules.evaluate_eligibility(
                    quotes, qty, priority, price_weight, decision_date, max_lead_days
                )
                print_eligibility(eligibility)
            else:
                for quote in quotes:
                    quote["total_cost"] = pricing.calculate_total(quote, qty)
                pricing.score_quotes(quotes, price_weight)
                sorted_quotes = pricing.rank_by_score(quotes)
                print_comparison(quotes, sorted_quotes, qty, priority, price_weight)

            while True:
                decision_make = (
                    input(
                        "Press (0) for new quantity/conditions | (m) to change suppliers | (e) to exit | (x) to export to Excel | (p) to export to PDF: "
                    )
                    .strip()
                    .lower()
                )

                if decision_make == "x":
                    try:
                        if eligibility is None:
                            excel_report.export_to_excel(
                                sorted_quotes, qty, price_weight
                            )
                        else:
                            excel_report.export_eligibility_to_excel(eligibility)
                    except OSError as error:
                        print(f"\n{error}")
                    continue
                elif decision_make == "p":
                    try:
                        pdf_report.export_to_pdf(
                            pdf_report.from_sorted_quotes(
                                sorted_quotes,
                                qty,
                                priority,
                                price_weight,
                                quotes=quotes,
                            )
                            if eligibility is None
                            else eligibility
                        )
                    except OSError as error:
                        print(f"\n{error}")
                    continue
                elif decision_make in ("0", "m", "e"):
                    break
                else:
                    print("Please press (0), (m), (e), (x), or (p)!")

            if decision_make == "e":
                print("👋 Thanks for using my app! 🎉")
                raise SystemExit
            elif decision_make == "m":
                break  # leave the quantity loop and go back to supplier selection
