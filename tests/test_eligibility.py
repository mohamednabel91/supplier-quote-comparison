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

from quote_comparison import (
    cli,
    config,
    eligibility,
    excel_report,
    excel_template,
    workbook_io,
)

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
    quotes, errors, warnings = excel_template.read_quotes_from_excel(path)
    assert not errors and not warnings
    assert [quote["source_row"] for quote in quotes] == [2, 4]
    assert [quote["currency"] for quote in quotes] == [currency] * 2
    assert [quote["valid_until"] for quote in quotes] == [expiry] * 2


@pytest.mark.parametrize(
    "headers",
    [
        [*config.TEMPLATE_HEADERS, "Unknown"],
        [*config.CURRENCY_TEMPLATE_HEADERS, "Expiry"],
        [*config.LEGACY_TEMPLATE_HEADERS, "Valid Until"],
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
    quotes, errors, warnings = excel_template.read_quotes_from_excel(path)
    assert quotes == [] and warnings == []
    assert len(errors) == 1 and "Expected columns:" in errors[0]
    assert "Row 2" not in errors[0]
    for version, columns in config.TEMPLATE_LAYOUTS.items():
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
        config.TEMPLATE_HEADERS,
        [["A", 2, 0, None, "KWD", expiry]],
    )
    quotes, errors, _ = excel_template.read_quotes_from_excel(path)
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
    offers = cli.get_custom_quotes()
    assert [offer["valid_until"] for offer in offers] == [DECISION_DATE, None]
    assert "Enter a valid expiry date in YYYY-MM-DD format." in capsys.readouterr().out


def test_today_is_the_editable_default(monkeypatch):
    today = date.today()
    prompts = mock_input(monkeypatch, ("y", "", ""))
    assert cli.get_eligibility_conditions() == (today, None)
    assert f"Enter = {today}" in prompts[1]


def test_past_date_requires_explicit_confirmation(monkeypatch, capsys):
    today = date.today()
    past = today - timedelta(days=1)
    prompts = mock_input(monkeypatch, ("y", str(past), "", str(past), "yes", "5"))
    assert cli.get_eligibility_conditions() == (past, 5)
    assert sum("Use this past decision date?" in prompt for prompt in prompts) == 2
    assert capsys.readouterr().out.count(f"Warning: {past} is before") == 2


def test_future_date_and_lead_time_only_are_independent(monkeypatch, capsys):
    future = date.today() + timedelta(days=1)
    prompts = mock_input(monkeypatch, ("y", "2026-02-30", str(future), ""))
    assert cli.get_eligibility_conditions() == (future, None)
    assert all("Use this past decision date?" not in prompt for prompt in prompts)
    prompts = mock_input(monkeypatch, ("n", "0", "2.5", "-1", "5"))
    assert cli.get_eligibility_conditions() == (None, 5)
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
    result = eligibility.evaluate_eligibility(
        quotes, 100, "Normal", 70, DECISION_DATE, 5
    )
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
    result = eligibility.evaluate_eligibility(
        quotes, 100, "Custom", 50, DECISION_DATE, None
    )
    assert [offer["score"] for offer in result.offers] == [50.0] * 3
    assert [offer["source_row"] for offer in result.offers] == [4, 5, 2]
    assert dict(result.summary)["Best Overall"] == (
        "Row 4: Same Name, Row 5: Same Name, Row 2: Same Name (tie)"
    )

    quotes = [quote("A", 1, 5), quote("B", 1, 4), quote("C", 1, 4)]
    result = eligibility.evaluate_eligibility(
        quotes, 100, "Custom", 100, DECISION_DATE, None
    )
    assert [offer["source_row"] for offer in result.offers] == [2, 3, 1]


def test_terminal_excluded_table_has_a_row_and_one_line_per_reason(capsys):
    quotes = [
        quote("Eligible Supplier", 2, 5),
        quote("Unknown", 2, 6, expiry=None),
        quote("Old", 2, 7, expiry=DECISION_DATE - timedelta(days=1)),
    ]
    result = eligibility.evaluate_eligibility(
        quotes, 100, "Normal", 70, DECISION_DATE, 5
    )
    cli.print_eligibility(result)
    output = capsys.readouterr().out
    assert "   Decision Date: 2026-12-12  |  Max Lead Time: 5 day(s)" in output
    assert "Rates:" not in output
    eligible, excluded = output.split("🚫 Excluded (2)\n")
    header = "Rank Row  Supplier       Cur  Valid Until Days  Score  Total Cost"
    assert header in eligible.splitlines()
    assert (
        "-    1    Eligible Suppl KWD  2026-12-12  5     -      200.000 KWD"
        in eligible.splitlines()
    )
    lines = excluded.splitlines()
    assert lines[0] == header
    assert (
        lines[2] == "-    2    Unknown        KWD  Unknown     6     -      200.000 KWD"
    )
    assert lines[3:5] == [
        "   ↳ Unconfirmed: Valid Until is missing",
        "   ↳ Late: Lead time of 6 days exceeds the 5-day limit",
    ]
    assert (
        lines[5] == "-    3    Old            KWD  2026-12-11  7     -      200.000 KWD"
    )
    assert lines[6:8] == [
        "   ↳ Expired: Valid Until 2026-12-11 is before the decision date",
        "   ↳ Late: Lead time of 7 days exceeds the 5-day limit",
    ]
    assert all(len(line) <= config.LINE_WIDTH for line in output.splitlines())


def test_terminal_eligibility_lists_tied_rows_and_hides_empty_excluded_section(capsys):
    quotes = [quote("A", 2, 5, source_row=12), quote("A", 2, 5, source_row=15)]
    result = eligibility.evaluate_eligibility(
        quotes, 100, "Normal", 70, DECISION_DATE, None
    )
    cli.print_eligibility(result)
    output = capsys.readouterr().out
    assert "   Decision Date: 2026-12-12  |  Max Lead Time: Off" in output
    assert "🚫 Excluded" not in output
    for label in ("Best Overall :", "Best Price   :", "Fastest Lead :"):
        assert f"{label} Row 12: A, Row 15: A (tie)" in output
    assert "📉 Max Savings  : 0.000 KWD (vs. Row 12: A, Row 15: A (tie))" in output
    assert "Equal scores are ranked by lower total cost, then fewer days." in output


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
    monkeypatch.setattr(workbook_io, "open_workbook", opener)
    monkeypatch.setattr(
        config,
        "load_sample_quotes",
        lambda today: [quote("A", 2, 3, expiry=None), quote("E", 2.7, 1, expiry=None)],
    )
    mock_input(monkeypatch, ("1", "500", "", *conditions, "x", "e"))
    with pytest.raises(SystemExit):
        cli.main()
    output = capsys.readouterr().out
    assert "✅ QUOTE ELIGIBILITY (Requested Qty: 500)" in output
    assert "Best Overall" not in output and "Max Savings" not in output
    if cost is None:
        assert "⚠️ No eligible offers. No recommendation." in output
        assert "🚫 Excluded (2)" in output
        assert output.count("   ↳ Unconfirmed: Valid Until is missing") == 2
        assert "Rank" not in output.split("🚫 Excluded (2)")[0]
    else:
        assert (
            "ℹ️ One eligible offer: Row 2: E (1350.000 KWD).\n"
            "   Score and savings need at least two eligible offers."
        ) in output
        assert "🚫 Excluded (1)" in output
        assert "   ↳ Late: Lead time of 3 days exceeds the 1-day limit" in output
        assert "Rank" in output.split("🚫 Excluded (1)")[0]
    path = Path(opener.call_args.args[0])
    assert path.name.startswith("quote_eligibility_")
    report = load_workbook(path)
    summary = dict(report["Eligibility"].values)
    assert expected_outcome in summary["Outcome"]
    assert summary.get("Eligible Cost (KWD)") == cost
    assert list(report["Exchange Rates"].values) == [("Currency", "KWD per 1 unit")]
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
    monkeypatch.setattr(excel_report, "datetime", clock)
    saved = {}

    def remember_workbook(filename):
        saved[filename] = Path(filename).read_bytes()

    monkeypatch.setattr(workbook_io, "open_workbook", remember_workbook)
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
        cli.main()
    output = capsys.readouterr().out
    lines = [line.split() for line in output.splitlines()]
    assert [
        "#1",
        "1",
        "Global",
        "USD",
        expiry.isoformat(),
        "5",
        "70.0",
        "101.310",
        "KWD",
    ] in lines
    assert [
        "#2",
        "2",
        "Local",
        "KWD",
        expiry.isoformat(),
        "3",
        "30.0",
        "105.000",
        "KWD",
    ] in lines
    assert [
        "-",
        "3",
        "=Expired",
        "KWD",
        expired.isoformat(),
        "1",
        "-",
        "90.000",
        "KWD",
    ] in lines
    assert "   ↳ Expired: " in output
    assert "🏆 Best Overall : Row 1: Global (score 70.0, Normal 70/30)" in output
    assert "💰 Best Price   : Row 1: Global (101.310 KWD)" in output
    assert "⚡ Fastest Lead : Row 2: Local (3 day(s))" in output
    assert "📉 Max Savings  : 3.690 KWD (vs. Row 2: Local)" in output
    assert [line for line in output.splitlines() if "Rates:" in line] == [
        "   Rates: 1 USD = 0.3070 KWD"
    ]

    first = "quote_eligibility_20261212_142500.xlsx"
    second = "quote_eligibility_20261212_142500_1.xlsx"
    assert list(saved) == [first, second]
    assert {path.name for path in tmp_path.iterdir()} == {first, second}
    assert Path(first).read_bytes() == saved[first]
    for filename in (first, second):
        report = load_workbook(filename)
        summary_sheet = report["Eligibility"]
        assert all(cell.alignment.horizontal == "left" for cell in summary_sheet["B"])
        assert summary_sheet["B2"].number_format == "yyyy-mm-dd hh:mm:ss"
        assert all(cell.alignment.wrap_text for cell in summary_sheet["B"][2:])
        summary = dict(summary_sheet.values)
        assert summary["Created At (Local Time)"] == clock.now.return_value
        assert summary["Decision Date"] == expiry.isoformat()
        assert summary["Maximum Lead Time (Days)"] == 5
        assert summary["Requested Quantity"] == 100
        assert summary["Price Weight %"] == 70 and summary["Lead Time Weight %"] == 30
        assert summary["Best Overall"] == "Row 1: Global"
        assert summary["Cheapest"] == "Row 1: Global"
        assert summary["Fastest"] == "Row 2: Local"
        assert summary["Max Savings vs. Highest (KWD)"] == pytest.approx(3.690)
        summary_formats = {
            label.value: value.number_format
            for label, value in summary_sheet.iter_rows()
        }
        assert summary_formats["Best Score"] == "0.0"
        assert summary_formats["Lowest Total Cost (KWD)"] == "0.000"
        assert summary_formats["Max Savings vs. Highest (KWD)"] == "0.000"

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
        rates = report["Exchange Rates"]
        assert dict(list(rates.values)[1:]) == {"USD": 0.307}
        assert rates["B2"].number_format == "0.0000"
        assert [outcomes[f"J{row}"].value for row in (2, 3, 4)] == [0.307, 1.0, 1.0]
        assert all(outcomes[f"J{row}"].number_format == "0.0000" for row in (2, 3, 4))
        assert all(
            cell.data_type != "f" for sheet in report for row in sheet for cell in row
        )


def test_cli_with_both_checks_off_keeps_normal_comparison_and_live_report(
    tmp_path, monkeypatch, capsys
):
    monkeypatch.chdir(tmp_path)
    opener = Mock()
    monkeypatch.setattr(workbook_io, "open_workbook", opener)
    mock_input(monkeypatch, ("1", "", "", "", "500", "", "", "", "x", "e"))
    with pytest.raises(SystemExit):
        cli.main()
    output = capsys.readouterr().out
    assert (
        "QUOTATION COMPARISON SUMMARY" in output and "QUOTE ELIGIBILITY" not in output
    )
    assert "Best Overall : Supplier F (score 76.0, Normal 70/30)" in output
    assert "Max Savings  : 275.500 KWD" in output

    path = Path(opener.call_args.args[0])
    assert path.name.startswith("quote_comparison_")
    report = load_workbook(path)
    assert report.sheetnames == ["Supplier Quotes", "Exchange Rates"]
    assert report.active["B8"].value == "Supplier F"
    assert report.active["K8"].data_type == "f"
