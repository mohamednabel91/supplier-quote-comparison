# =============================================================================
# Project     : Supplier Quote Comparison
# File        : test_currency.py
# Description : Tests quotes in other currencies, exchange rates and the report.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Tests quotes in other currencies, exchange rates and the report."""

import pytest
from openpyxl import Workbook, load_workbook

from quote_comparison import (
    cli,
    config,
    excel_report,
    excel_template,
    pricing,
    workbook_io,
)


def quote(name, price, delivery, days, currency="KWD"):
    return {
        "supplier": name,
        "unit_price": price,
        "delivery_cost": delivery,
        "lead_time_days": days,
        "currency": currency,
    }


def answers(monkeypatch, *replies):
    replies = iter(replies)
    monkeypatch.setattr("builtins.input", lambda prompt="": next(replies))


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (None, "KWD"),
        ("", "KWD"),
        (" usd ", "USD"),
        ("Eur", "EUR"),
        ("US", None),
        ("US$", None),
        ("DOLLAR", None),
        (12, None),
    ],
)
def test_normalize_currency(value, expected):
    assert pricing.normalize_currency(value) == expected


def test_total_is_converted_to_kwd():
    q = quote("Global", 10.0, 50.0, 5, "USD")
    q["rate"] = 0.3
    assert pricing.calculate_total(q, 100) == pytest.approx((10.0 * 100 + 50.0) * 0.3)


def test_quotes_without_a_rate_stay_in_kwd():
    assert pricing.calculate_total(quote("Local", 2.5, 5.0, 3), 500) == 1255.0


def test_scores_compare_converted_totals():
    local = quote("Local", 2.5, 0, 3)  # 1250.000 KWD at qty 500
    foreign = quote("Global", 8.0, 0, 3, "USD")  # 4000 USD = 1200.000 KWD
    pricing.apply_rates([local, foreign], {"USD": 0.3})
    for q in (local, foreign):
        q["total_cost"] = pricing.calculate_total(q, 500)
    ranked = pricing.rank_by_score(pricing.score_quotes([local, foreign], 100))
    assert [q["supplier"] for q in ranked] == ["Global", "Local"]


def test_get_rates_asks_once_per_foreign_currency(monkeypatch):
    quotes = [
        quote("A", 1, 0, 1),
        quote("B", 1, 0, 1, "USD"),
        quote("C", 1, 0, 1, "USD"),
        quote("D", 1, 0, 1, "EUR"),
    ]
    asked = []
    replies = iter(["0.333", "abc", "-1", "0.307"])

    def fake_input(prompt=""):
        asked.append(prompt)
        return next(replies)

    monkeypatch.setattr("builtins.input", fake_input)
    rates = cli.get_rates(quotes)

    assert rates == {"EUR": 0.333, "USD": 0.307}
    assert [q["rate"] for q in quotes] == [1.0, 0.307, 0.307, 0.333]
    assert asked[0].startswith("1 EUR = ? KWD")
    assert sum(p.startswith("1 USD") for p in asked) == 3  # two bad answers retried


def test_get_rates_keeps_previous_rate_on_enter(monkeypatch):
    quotes = [quote("A", 1, 0, 1), quote("B", 1, 0, 1, "USD")]
    answers(monkeypatch, "")
    assert cli.get_rates(quotes, {"USD": 0.31}) == {"USD": 0.31}
    assert quotes[1]["rate"] == 0.31


def test_get_rates_asks_nothing_when_all_quotes_are_kwd(monkeypatch):
    monkeypatch.setattr("builtins.input", lambda prompt="": pytest.fail("asked"))
    quotes = [quote("A", 1, 0, 1), quote("B", 2, 0, 1)]
    assert cli.get_rates(quotes) == {}
    assert pricing.format_rates(quotes) == ""


def test_format_rates_lists_each_foreign_currency_once():
    quotes = pricing.apply_rates(
        [
            quote("A", 1, 0, 1, "USD"),
            quote("B", 1, 0, 1, "EUR"),
            quote("C", 1, 0, 1, "USD"),
        ],
        {"USD": 0.307, "EUR": 0.3331},
    )
    assert pricing.format_rates(quotes) == "1 EUR = 0.3331 KWD | 1 USD = 0.3070 KWD"


def test_manual_entry_asks_for_currency(monkeypatch):
    answers(
        monkeypatch,
        "2",
        "Local",
        "",
        "2.5",
        "5",
        "3",
        "",
        "Global",
        "usd",
        "8",
        "20",
        "7",
        "",
    )
    quotes = cli.get_custom_quotes()
    assert [q["currency"] for q in quotes] == ["KWD", "USD"]


def test_manual_entry_rejects_bad_currency_code(monkeypatch, capsys):
    answers(
        monkeypatch,
        "2",
        "Local",
        "",
        "2.5",
        "5",
        "3",
        "",
        "Global",
        "dollars",
        "USD",
        "8",
        "20",
        "7",
        "",
    )
    quotes = cli.get_custom_quotes()
    assert quotes[1]["currency"] == "USD"
    assert "3-letter currency code" in capsys.readouterr().out


def test_template_reads_currency_column(tmp_path):
    path = excel_template.create_template(tmp_path)
    wb = load_workbook(path)
    ws = wb["Quotes"]
    ws.append(["Local", 2.5, 5, 3, None])
    ws.append(["Global", 8, 20, 7, " usd "])
    ws.append(["Broken", 8, 20, 7, "US"])
    wb.save(path)

    quotes, errors, _ = excel_template.read_quotes_from_excel(path)

    assert errors == ["Row 4: currency must be a 3-letter code such as USD"]
    assert [q["currency"] for q in quotes] == ["KWD", "USD"]


def test_template_offers_currency_list(tmp_path):
    ws = load_workbook(excel_template.create_template(tmp_path))["Quotes"]
    rule = next(r for r in ws.data_validations.dataValidation if r.type == "list")
    assert str(rule.sqref).startswith("E2:")
    assert rule.errorStyle == "warning"  # other codes are still allowed
    assert "USD" in rule.formula1


def test_v15_template_without_currency_still_imports(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Quotes"
    ws.append(config.LEGACY_TEMPLATE_HEADERS)
    ws.append(["Supplier A", 2.5, 5, 3])
    ws.append(["Supplier B", 2.4, 10, 1])
    path = tmp_path / "old_template.xlsx"
    wb.save(path)

    quotes, errors, warnings = excel_template.read_quotes_from_excel(path)

    assert errors == [] and warnings == []
    assert [q["currency"] for q in quotes] == ["KWD", "KWD"]


def test_report_has_exchange_rates_sheet(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(workbook_io, "open_workbook", lambda filename: None)
    quotes = pricing.apply_rates(
        [
            quote("Local", 2.5, 5, 3),
            quote("Global", 8, 20, 7, "USD"),
            quote("Euro", 7, 0, 5, "EUR"),
        ],
        {"USD": 0.307, "EUR": 0.333},
    )
    for q in quotes:
        q["total_cost"] = pricing.calculate_total(q, 100)
    pricing.score_quotes(quotes, 70)
    filename = excel_report.export_to_excel(pricing.rank_by_score(quotes), 100, 70)
    wb = load_workbook(tmp_path / filename)

    rates = wb["Exchange Rates"]
    assert [[c.value for c in row] for row in rates.iter_rows()] == [
        ["Currency", "KWD per 1 unit"],
        ["KWD", 1.0],
        ["EUR", 0.333],
        ["USD", 0.307],
    ]
    report = wb["Supplier Quotes"]
    currencies = {report.cell(row=r, column=3).value for r in (8, 9, 10)}
    assert currencies == {"KWD", "USD", "EUR"}
    assert report["F8"].value == "=VLOOKUP(C8,'Exchange Rates'!$A$2:$B$4,2,FALSE)"
