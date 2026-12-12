# =============================================================================
# Project     : Supplier Quote Comparison
# File        : test_eligibility.py
# Description : Tests quote eligibility rules and their Excel records.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Tests quote eligibility rules and their Excel records."""

from datetime import date, datetime, timedelta
from pathlib import Path
from unittest.mock import Mock

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

import supplier_quote_comparison as sqc

DECISION_DATE = date(2026, 12, 12)


def mock_input(monkeypatch, replies):
    remaining = iter(replies)
    prompts = []

    def answer(prompt):
        prompts.append(prompt)
        return next(remaining)

    monkeypatch.setattr("builtins.input", answer)
    return prompts


def workbook_with_quotes(tmp_path, headers, rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Quotes"
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    filename = tmp_path / "synthetic_quotes.xlsx"
    workbook.save(filename)
    return filename


@pytest.mark.parametrize(
    "tail, values, currency, expiry",
    [
        ([], [], "KWD", None),
        (["Currency"], ["USD"], "USD", None),
        (["Currency", "Valid Until"], ["EUR", "2026-12-12"], "EUR", DECISION_DATE),
        (["Currency", "Valid Until"], [None, DECISION_DATE], "KWD", DECISION_DATE),
    ],
)
def test_known_header_layouts_keep_currency_date_and_workbook_row(
    tmp_path, tail, values, currency, expiry
):
    headers = ["Supplier", "Unit Price", "Delivery Cost", "Lead Time (Days)", *tail]
    if not tail:
        headers[1:3] = ["Unit Price (KWD)", "Delivery Cost (KWD)"]
    path = workbook_with_quotes(
        tmp_path,
        headers,
        [["First", 2, 1, 3, *values], [], ["Second", 1, 0, 2, *values]],
    )
    quotes, errors, warnings = sqc.read_quotes_from_excel(path)
    assert not errors and not warnings
    assert [quote["source_row"] for quote in quotes] == [2, 4]
    assert [quote["currency"] for quote in quotes] == [currency] * 2
    assert [quote["valid_until"] for quote in quotes] == [expiry] * 2


@pytest.mark.parametrize(
    "headers",
    [
        [*sqc.TEMPLATE_HEADERS, "Unknown"],
        [*sqc.CURRENCY_TEMPLATE_HEADERS, "Expiry"],
        [*sqc.LEGACY_TEMPLATE_HEADERS, "Valid Until"],
        ["Supplier", "Delivery Cost", "Unit Price", "Lead Time (Days)", "Currency"],
    ],
)
def test_unknown_headers_report_expected_layouts_without_processing_rows(
    tmp_path, monkeypatch, headers
):
    path = workbook_with_quotes(tmp_path, headers, [["Broken", 0, 0, None]])
    iter_rows = Worksheet.iter_rows

    def only_headers(sheet, *args, **kwargs):
        assert kwargs.get("min_row") == kwargs.get("max_row") == 1
        return iter_rows(sheet, *args, **kwargs)

    monkeypatch.setattr(Worksheet, "iter_rows", only_headers)
    quotes, errors, warnings = sqc.read_quotes_from_excel(path)
    assert quotes == [] and warnings == []
    assert len(errors) == 1 and "Expected columns:" in errors[0]
    assert "Row 2" not in errors[0]
    for version, columns in sqc.TEMPLATE_LAYOUTS.items():
        assert f"{version}: {' | '.join(columns)}" in errors[0]


@pytest.mark.parametrize(
    "expiry",
    [
        "2026-2-12",
        "2026-02-30",
        "2026-12-12T00:00:00",
        " 2026-12-12 ",
        datetime(2026, 12, 12, 14),
        12345,
    ],
)
def test_excel_reports_bad_date_and_required_lead_time(tmp_path, expiry):
    path = workbook_with_quotes(
        tmp_path,
        sqc.TEMPLATE_HEADERS,
        [["A", 2, 0, None, "KWD", expiry]],
    )
    quotes, errors, _ = sqc.read_quotes_from_excel(path)
    assert quotes == []
    assert len(errors) == 1
    assert "Row 2" in errors[0]
    assert "column F (Valid Until)" in errors[0]
    assert "lead time must be a whole number of days" in errors[0]


def test_manual_date_retries_and_accepts_blank(monkeypatch, capsys):
    mock_input(
        monkeypatch,
        (
            "2",
            "A",
            "",
            "2",
            "0",
            "3",
            "2026-12-32",
            "2026-12-12",
            "B",
            "",
            "2",
            "0",
            "1",
            "",
        ),
    )
    offers = sqc.get_custom_quotes()
    assert [offer["valid_until"] for offer in offers] == [DECISION_DATE, None]
    assert "Enter a valid expiry date in YYYY-MM-DD format." in capsys.readouterr().out


def test_today_is_the_editable_default(monkeypatch):
    today = date.today()
    prompts = mock_input(monkeypatch, ("y", "", ""))
    assert sqc.get_eligibility_conditions() == (today, None)
    assert f"Enter = {today}" in prompts[1]


def test_past_date_requires_explicit_confirmation(monkeypatch, capsys):
    today = date.today()
    past = today - timedelta(days=1)
    prompts = mock_input(monkeypatch, ("y", str(past), "", str(past), "yes", "5"))
    assert sqc.get_eligibility_conditions() == (past, 5)
    assert sum("Use this past decision date?" in prompt for prompt in prompts) == 2
    assert capsys.readouterr().out.count(f"Warning: {past} is before") == 2


def test_future_date_and_lead_time_only_are_independent(monkeypatch, capsys):
    future = date.today() + timedelta(days=1)
    prompts = mock_input(monkeypatch, ("y", "2026-02-30", str(future), ""))
    assert sqc.get_eligibility_conditions() == (future, None)
    assert all("Use this past decision date?" not in prompt for prompt in prompts)
    prompts = mock_input(monkeypatch, ("n", "0", "2.5", "-1", "5"))
    assert sqc.get_eligibility_conditions() == (None, 5)
    assert all("Decision date" not in prompt for prompt in prompts)
    assert capsys.readouterr().out.count("Enter a whole number of days") == 3


def quote(name, price, days, *, expiry=DECISION_DATE, **fields):
    return {
        "supplier": name,
        "unit_price": price,
        "delivery_cost": 0,
        "lead_time_days": days,
        "valid_until": expiry,
        **fields,
    }


def test_inclusive_boundaries_and_all_exclusion_reasons():
    quotes = [
        quote("Boundary", 2, 5),
        quote("Unknown", 2, 6, expiry=None),
        quote("Old", 2, 7, expiry=DECISION_DATE - timedelta(days=1)),
    ]
    result = sqc.evaluate_eligibility(quotes, 100, "Normal", 70, DECISION_DATE, 5)
    boundary, unknown, expired = result.offers
    assert boundary["status"] == "Eligible" and boundary["reasons"] == ""
    assert unknown["status"] == "Unconfirmed / Late"
    assert "Valid Until is missing" in unknown["reasons"]
    assert "6 days exceeds the 5-day limit" in unknown["reasons"]
    assert expired["status"] == "Expired / Late"
    assert "2026-12-11 is before the decision date" in expired["reasons"]
    assert "7 days exceeds the 5-day limit" in expired["reasons"]
    assert all(
        offer["score"] is None and offer["rank"] is None for offer in result.offers
    )
    assert dict(result.summary)["Eligible Cost (KWD)"] == 200


def test_tied_scores_keep_cost_lead_time_and_original_input_order():
    quotes = [
        quote("Same Name", 2, 1, source_row=2),
        quote("Same Name", 1, 5, source_row=4),
        quote("Same Name", 1, 5, source_row=5),
    ]
    result = sqc.evaluate_eligibility(quotes, 100, "Custom", 50, DECISION_DATE, None)
    assert [offer["score"] for offer in result.offers] == [50.0] * 3
    assert [offer["source_row"] for offer in result.offers] == [4, 5, 2]
    assert dict(result.summary)["Best Overall"] == (
        "Row 4: Same Name, Row 5: Same Name, Row 2: Same Name (tie)"
    )

    quotes = [quote("A", 1, 5), quote("B", 1, 4), quote("C", 1, 4)]
    result = sqc.evaluate_eligibility(quotes, 100, "Custom", 100, DECISION_DATE, None)
    assert [offer["source_row"] for offer in result.offers] == [2, 3, 1]


@pytest.mark.parametrize(
    "conditions, expected_outcome, cost",
    [
        (("y", "", ""), "No eligible offers. No recommendation.", None),
        (("", "1"), "One eligible offer.", 1350),
    ],
)
def test_cli_exports_zero_or_one_eligible_offer(
    tmp_path, monkeypatch, capsys, conditions, expected_outcome, cost
):
    monkeypatch.chdir(tmp_path)
    opener = Mock()
    monkeypatch.setattr(sqc, "open_workbook", opener)
    mock_input(monkeypatch, ("1", "500", "", *conditions, "x", "e"))
    with pytest.raises(SystemExit):
        sqc.main()
    output = capsys.readouterr().out
    assert expected_outcome in output
    assert "Best Overall" not in output and "Max Savings" not in output
    if cost is None:
        assert "Unconfirmed (Valid Until is missing)" in output
    else:
        assert "Eligible Cost (KWD): 1350.000" in output
    path = Path(opener.call_args.args[0])
    assert path.name.startswith("quote_eligibility_")
    report = load_workbook(path)
    summary = dict(report["Eligibility"].values)
    assert expected_outcome in summary["Outcome"]
    assert summary.get("Eligible Cost (KWD)") == cost
    assert all(
        row[-2:] == (None, None)
        for row in report["Offer Outcomes"].iter_rows(min_row=2, values_only=True)
    )


def test_cli_and_fixed_excel_match_purchase_example_and_preserve_both_exports(
    tmp_path, monkeypatch, capsys
):
    monkeypatch.chdir(tmp_path)
    expiry = date.today()
    expired = expiry - timedelta(days=1)
    clock = Mock()
    clock.now.return_value = datetime(2026, 12, 12, 14, 25)
    monkeypatch.setattr(sqc, "datetime", clock)
    saved = {}

    def remember_workbook(filename):
        saved[filename] = Path(filename).read_bytes()

    monkeypatch.setattr(sqc, "open_workbook", remember_workbook)
    mock_input(
        monkeypatch,
        (
            "2",
            "3",
            "Global",
            "USD",
            "3.20",
            "10",
            "5",
            str(expiry),
            "Local",
            "",
            "1.05",
            "0",
            "3",
            str(expiry),
            "=Expired",
            "",
            "0.90",
            "0",
            "1",
            str(expired),
            "0.307",
            "100",
            "",
            "y",
            "",
            "5",
            "x",
            "x",
            "e",
        ),
    )
    with pytest.raises(SystemExit):
        sqc.main()
    output = capsys.readouterr().out
    assert "101.310 KWD | Rank #1 | Score 70.0" in output
    assert "105.000 KWD | Rank #2 | Score 30.0" in output
    assert "Row 3: =Expired | Expired" in output and "90.000 KWD" in output
    assert "Best Overall: Row 1: Global" in output
    assert "Cheapest: Row 1: Global" in output
    assert "Fastest: Row 2: Local" in output
    assert "Max Savings vs. Highest (KWD): 3.690" in output

    first = "quote_eligibility_20261212_142500.xlsx"
    second = "quote_eligibility_20261212_142500_1.xlsx"
    assert list(saved) == [first, second]
    assert {path.name for path in tmp_path.iterdir()} == {first, second}
    assert Path(first).read_bytes() == saved[first]
    for filename in (first, second):
        report = load_workbook(filename)
        summary = dict(report["Eligibility"].values)
        assert summary["Created At (Local Time)"] == clock.now.return_value
        assert summary["Decision Date"] == expiry.isoformat()
        assert summary["Maximum Lead Time (Days)"] == 5
        assert summary["Requested Quantity"] == 100
        assert summary["Price Weight %"] == 70 and summary["Lead Time Weight %"] == 30
        assert summary["Best Overall"] == "Row 1: Global"
        assert summary["Cheapest"] == "Row 1: Global"
        assert summary["Fastest"] == "Row 2: Local"
        assert summary["Max Savings vs. Highest (KWD)"] == pytest.approx(3.690)

        outcomes = report["Offer Outcomes"]
        rows = list(outcomes.values)[1:]
        assert [row[:3] for row in rows] == [
            (1, "Global", "Eligible"),
            (2, "Local", "Eligible"),
            (3, "=Expired", "Expired"),
        ]
        assert [row[10] for row in rows] == pytest.approx([101.310, 105, 90])
        assert [row[11:] for row in rows] == [(1, 70), (2, 30), (None, None)]
        assert rows[2][3] in output
        assert [row[4] for row in rows] == [
            expiry.isoformat(),
            expiry.isoformat(),
            expired.isoformat(),
        ]
        assert outcomes["K2"].number_format == "0.000"
        assert dict(list(report["Exchange Rates"].values)[1:]) == {
            "KWD": 1,
            "USD": 0.307,
        }
        assert all(
            cell.data_type != "f" for sheet in report for row in sheet for cell in row
        )


def test_cli_with_both_checks_off_keeps_normal_comparison_and_live_report(
    tmp_path, monkeypatch, capsys
):
    monkeypatch.chdir(tmp_path)
    opener = Mock()
    monkeypatch.setattr(sqc, "open_workbook", opener)
    mock_input(monkeypatch, ("1", "500", "", "", "", "x", "e"))
    with pytest.raises(SystemExit):
        sqc.main()
    output = capsys.readouterr().out
    assert (
        "QUOTATION COMPARISON SUMMARY" in output and "QUOTE ELIGIBILITY" not in output
    )
    assert "Best Overall : Supplier B (score 70.0, Normal 70/30)" in output
    assert "Max Savings  : 140.000 KWD" in output

    path = Path(opener.call_args.args[0])
    assert path.name.startswith("quote_comparison_")
    report = load_workbook(path)
    assert report.sheetnames == ["Supplier Quotes", "Exchange Rates"]
    assert report.active["B8"].value == "Supplier B"
    assert report.active["K8"].data_type == "f"
