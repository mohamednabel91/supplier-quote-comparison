# =============================================================================
# Project     : Supplier Quote Comparison
# File        : test_scoring.py
# Description : Tests total cost, weighted scoring, ranking, and tie checks.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Tests total cost, weighted scoring, ranking, and tie checks."""

import re
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path

import pytest

import quote_comparison
from quote_comparison import cli, config, eligibility, pricing
from quote_comparison.config import PRIORITY_PRESETS
from quote_comparison.pricing import (
    calculate_total,
    rank_by_score,
    score_quotes,
    tied_with,
)


def make_quotes(rows, qty):
    """rows: (name, unit price, delivery cost, lead time days)"""
    quotes = [
        {
            "supplier": name,
            "unit_price": price,
            "delivery_cost": delivery,
            "lead_time_days": days,
        }
        for name, price, delivery, days in rows
    ]
    for q in quotes:
        q["total_cost"] = calculate_total(q, qty)
    return quotes


def scores(quotes):
    return {q["supplier"]: round(q["score"], 3) for q in quotes}


def test_total_cost():
    quote = {"unit_price": 2.4, "delivery_cost": 10}
    assert calculate_total(quote, 500) == pytest.approx(1210)


def test_total_cost_multiplies_unit_price_before_adding_delivery():
    quote = {"unit_price": Decimal("2.345"), "delivery_cost": Decimal("1.250")}
    assert calculate_total(quote, 4) == Decimal("10.630")


def test_total_cost_with_zero_delivery_cost():
    quote = {"unit_price": Decimal("2.345"), "delivery_cost": 0}
    assert calculate_total(quote, 7) == Decimal("16.415")


def test_total_cost_uses_decimal():
    total = calculate_total({"unit_price": 0.1, "delivery_cost": 0}, 3)

    assert isinstance(total, Decimal)
    assert total == Decimal("0.300")


@pytest.mark.parametrize(
    "price, rate, expected",
    [
        (5, 0.2469, "1.235"),
        (100, 0.307056, "30.706"),
    ],
    ids=["half-up", "full-rate-precision"],
)
def test_total_cost_rounds_final_kwd_to_three_decimals(price, rate, expected):
    quote = {"unit_price": price, "delivery_cost": 0, "rate": rate}

    assert Decimal(str(calculate_total(quote, 1))) == Decimal(expected)


@pytest.mark.parametrize("field", ["unit_price", "delivery_cost", "rate"])
@pytest.mark.parametrize(
    "invalid",
    [float("nan"), float("inf"), float("-inf"), -0.001],
    ids=["nan", "positive-infinity", "negative-infinity", "negative"],
)
def test_total_cost_rejects_invalid_money_inputs(field, invalid):
    quote = {"unit_price": 10, "delivery_cost": 1, "rate": 1}
    quote[field] = invalid

    with pytest.raises(ValueError, match=re.escape(f"got {invalid!r}")):
        calculate_total(quote, 1)


def test_total_cost_rejects_zero_exchange_rate():
    with pytest.raises(ValueError, match="got 0$"):
        calculate_total({"unit_price": 10, "delivery_cost": 1, "rate": 0}, 1)


def test_total_cost_reports_overflow_in_the_calculation():
    quote = {"unit_price": "1e999999", "delivery_cost": 0, "rate": 1}

    with pytest.raises(OverflowError):
        calculate_total(quote, 10)


@pytest.fixture
def one_fils_apart():
    return make_quotes([("A", 1000010.000, 0, 1), ("B", 1000010.001, 0, 1)], 1)


def test_one_fils_difference_is_not_cost_tie(one_fils_apart):
    cheapest = min(quote["total_cost"] for quote in one_fils_apart)

    assert tied_with(one_fils_apart, "total_cost", cheapest) == ["A"]


def test_one_fils_difference_has_distinct_cost_scores_and_ranks(one_fils_apart):
    result = eligibility.evaluate_eligibility(
        one_fils_apart, 1, "Custom", 100, None, None
    )

    assert [
        (offer["supplier"], offer["rank"], offer["cost_score"], offer["score"])
        for offer in result.offers
    ] == [("A", 1, 100.0, 100.0), ("B", 2, 0.0, 0.0)]


def test_one_fils_difference_has_one_cheapest_supplier(one_fils_apart):
    result = eligibility.evaluate_eligibility(
        one_fils_apart, 1, "Custom", 100, None, None
    )

    assert dict(result.summary)["Cheapest"] == "Row 1: A"


SAMPLE_DATE = date(2026, 12, 12)


def test_load_sample_quotes_uses_fresh_rows_and_relative_dates():
    quotes = config.load_sample_quotes(SAMPLE_DATE)
    assert [
        (
            quote["currency"],
            quote["unit_price"],
            quote["delivery_cost"],
            quote["lead_time_days"],
        )
        for quote in quotes
    ] == [
        ("KWD", 2.500, 5.000, 3),
        ("USD", 7.800, 30.00, 6),
        ("EUR", 7.800, 0.00, 2),
        ("SAR", 30.000, 180.00, 4),
        ("KWD", 2.700, 0.000, 1),
        ("USD", 7.000, 0.00, 5),
    ]
    assert [quote["valid_until"] for quote in quotes] == [
        date(2027, 1, 11),
        date(2027, 1, 2),
        None,
        date(2026, 12, 26),
        date(2026, 12, 22),
        date(2026, 12, 7),
    ]
    quotes[0]["unit_price"] = 99
    later = config.load_sample_quotes(SAMPLE_DATE + timedelta(days=1))
    assert later[0]["unit_price"] == 2.500
    assert later[0]["valid_until"] == date(2027, 1, 12)
    assert later[-1]["valid_until"] == date(2026, 12, 8)


@pytest.mark.parametrize(
    "priority, expected_order, expected_score",
    [
        ("1", "FADCBE", 76.0),
        ("2", "ECFADB", 60.0),
    ],
    ids=["normal", "urgent"],
)
def test_sample_quotes_without_filters(priority, expected_order, expected_score):
    quotes = pricing.apply_rates(
        config.load_sample_quotes(SAMPLE_DATE), config.SAMPLE_RATES
    )
    for quote in quotes:
        quote["total_cost"] = calculate_total(quote, 500)
    _, price_weight = PRIORITY_PRESETS[priority]
    ranked = rank_by_score(score_quotes(quotes, price_weight))
    assert [quote["supplier"][-1] for quote in ranked] == list(expected_order)
    assert ranked[0]["score"] == expected_score


@pytest.mark.parametrize(
    "priority, max_days, winner, score",
    [
        ("1", None, "Supplier B", 70.0),
        ("1", 5, "Supplier A", 71.4),
        ("2", None, "Supplier A", 62.5),
        ("2", 5, "Supplier E", 60.0),
    ],
    ids=["normal-valid", "normal-with-cap", "urgent-valid", "urgent-with-cap"],
)
def test_sample_quotes_with_validity(priority, max_days, winner, score):
    quotes = pricing.apply_rates(
        config.load_sample_quotes(SAMPLE_DATE), config.SAMPLE_RATES
    )
    label, price_weight = PRIORITY_PRESETS[priority]
    result = eligibility.evaluate_eligibility(
        quotes, 500, label, price_weight, SAMPLE_DATE, max_days
    )

    assert result.offers[0]["supplier"] == winner
    assert result.offers[0]["score"] == score
    statuses = {quote["supplier"]: quote["status"] for quote in result.offers}
    assert statuses["Supplier C"] == "Unconfirmed"
    assert statuses["Supplier F"] == "Expired"
    assert statuses["Supplier B"] == ("Late" if max_days == 5 else "Eligible")
    assert all(
        quote["rank"] is None
        for quote in result.offers
        if quote["status"] != "Eligible"
    )


def test_sample_rate_defaults_preserve_rates_entered_in_other_modes(
    monkeypatch, capsys
):
    custom_quotes = [
        {"supplier": "Local", "unit_price": 2, "delivery_cost": 0, "lead_time_days": 1},
        {
            "supplier": "Global",
            "unit_price": 8,
            "delivery_cost": 0,
            "lead_time_days": 3,
            "currency": "USD",
        },
    ]
    monkeypatch.setattr(cli, "get_custom_quotes", lambda: custom_quotes)
    replies = iter(
        ("2", "0.3200", "500", "", "", "", "m", "1", "", "", "", "500", "", "", "", "e")
    )
    rate_prompts = []

    def answer(prompt):
        if " = ? KWD" in prompt:
            rate_prompts.append(prompt)
        return next(replies)

    monkeypatch.setattr("builtins.input", answer)
    with pytest.raises(SystemExit) as exit_info:
        cli.main()
    assert exit_info.value.code is None
    assert rate_prompts == [
        "1 USD = ? KWD: ",
        "1 EUR = ? KWD [Enter = 0.3330]: ",
        "1 SAR = ? KWD [Enter = 0.0818]: ",
        "1 USD = ? KWD [Enter = 0.3200]: ",
    ]
    assert (
        "Rates: 1 EUR = 0.3330 KWD | 1 SAR = 0.0818 KWD | 1 USD = 0.3200 KWD"
        in capsys.readouterr().out
    )


@pytest.mark.parametrize(
    "sample_usd, later_usd, later_prompt",
    [
        ("", "0.3200", "1 USD = ? KWD: "),
        ("0.3070", "", "1 USD = ? KWD [Enter = 0.3070]: "),
    ],
    ids=["defaults-do-not-leak", "typed-sample-rate-carries-over"],
)
def test_sample_only_remembers_typed_exchange_rates(
    monkeypatch, capsys, sample_usd, later_usd, later_prompt
):
    custom_quotes = [
        {"supplier": "Local", "unit_price": 2, "delivery_cost": 0, "lead_time_days": 1},
        {
            "supplier": "Global",
            "unit_price": 8,
            "delivery_cost": 0,
            "lead_time_days": 3,
            "currency": "USD",
        },
    ]
    monkeypatch.setattr(cli, "get_custom_quotes", lambda: custom_quotes)
    replies = iter(
        (
            "1",
            "",
            "",
            sample_usd,
            "500",
            "",
            "",
            "",
            "m",
            "2",
            later_usd,
            "500",
            "",
            "",
            "",
            "e",
        )
    )
    rate_prompts = []

    def answer(prompt):
        if " = ? KWD" in prompt:
            rate_prompts.append(prompt)
        return next(replies)

    monkeypatch.setattr("builtins.input", answer)
    with pytest.raises(SystemExit) as exit_info:
        cli.main()
    assert exit_info.value.code is None
    assert rate_prompts == [
        "1 EUR = ? KWD [Enter = 0.3330]: ",
        "1 SAR = ? KWD [Enter = 0.0818]: ",
        "1 USD = ? KWD [Enter = 0.3070]: ",
        later_prompt,
    ]
    assert custom_quotes[1]["rate"] == float(later_usd or sample_usd)
    assert (
        "Rates: 1 EUR = 0.3330 KWD | 1 SAR = 0.0818 KWD | 1 USD = 0.3070 KWD"
        in capsys.readouterr().out
    )


def test_urgent_priority_can_change_the_winner():
    # X is cheaper but slow, Y costs more but delivers fast
    quotes = make_quotes([("X", 2.0, 0, 7), ("Y", 2.2, 0, 2)], 500)

    score_quotes(quotes, PRIORITY_PRESETS["1"][1])  # Normal
    assert rank_by_score(quotes)[0]["supplier"] == "X"

    score_quotes(quotes, PRIORITY_PRESETS["2"][1])  # Urgent
    assert rank_by_score(quotes)[0]["supplier"] == "Y"


def test_same_lead_time_gives_everyone_full_speed_score():
    quotes = make_quotes([("A", 2.5, 0, 3), ("B", 2.4, 0, 3)], 100)
    score_quotes(quotes, 70)

    assert all(q["speed_score"] == 100 for q in quotes)
    assert scores(quotes) == {"A": 30, "B": 100}


def test_price_weight_100_ranks_by_cost_only():
    quotes = make_quotes([("A", 2.5, 5, 1), ("B", 2.4, 10, 9), ("C", 2.6, 0, 2)], 500)
    score_quotes(quotes, 100)

    by_score = [q["supplier"] for q in rank_by_score(quotes)]
    by_cost = [q["supplier"] for q in sorted(quotes, key=lambda q: q["total_cost"])]
    assert by_score == by_cost


def test_equal_scores_go_to_the_cheaper_quote():
    # 50/50: A wins on price, B wins on speed, so both end at 50
    quotes = make_quotes([("B", 2.2, 0, 2), ("A", 2.0, 0, 7)], 500)
    score_quotes(quotes, 50)

    ranked = rank_by_score(quotes)
    assert ranked[0]["score"] == pytest.approx(ranked[1]["score"])
    assert ranked[0]["supplier"] == "A"
    assert tied_with(quotes, "score", ranked[0]["score"]) == ["B", "A"]


def test_tied_with_finds_equal_costs_and_lead_times():
    quotes = make_quotes([("A", 2.4, 10, 1), ("B", 2.4, 10, 1), ("C", 3.0, 0, 5)], 500)

    assert tied_with(quotes, "total_cost", 1210) == ["A", "B"]
    assert tied_with(quotes, "lead_time_days", 5) == ["C"]


def test_docstring_version_matches_version_constant():
    assert quote_comparison.__version__ == "1.10.0"
    source = Path(quote_comparison.__file__).read_text(encoding="utf-8")
    match = re.search(r"^Version: (\S+)$", source, re.MULTILINE)
    assert match and match.group(1) == quote_comparison.__version__


def ask(monkeypatch, answers):
    replies = iter(answers)
    monkeypatch.setattr("builtins.input", lambda prompt="": next(replies))
    return cli.get_priority()


def test_priority_enter_means_normal(monkeypatch):
    assert ask(monkeypatch, [""]) == ("Normal", 70)


def test_priority_urgent(monkeypatch):
    assert ask(monkeypatch, ["2"]) == ("Urgent", 40)


def test_priority_custom_retries_until_valid(monkeypatch):
    # bad menu choice, then custom with a word, an out-of-range number, a valid one
    assert ask(monkeypatch, ["9", "3", "abc", "150", "55"]) == ("Custom", 55)


@pytest.mark.parametrize("end_input", [EOFError, KeyboardInterrupt])
@pytest.mark.parametrize(
    "answers", [(), ("1", "", "", "", "500")], ids=["menu", "priority"]
)
def test_cli_exits_cleanly_on_end_of_input(monkeypatch, capsys, answers, end_input):
    replies = iter(answers)

    def answer(prompt):
        reply = next(replies, None)
        if reply is None:
            assert ("Request priority" if answers else "Choose mode") in prompt
            raise end_input
        return reply

    monkeypatch.setattr("builtins.input", answer)

    with pytest.raises(SystemExit) as exit_info:
        cli.main()

    output = capsys.readouterr()
    assert exit_info.value.code == 0
    assert output.out.endswith("\nExiting.\n")
    assert output.err == ""
