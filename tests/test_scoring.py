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
from pathlib import Path

import pytest

import supplier_quote_comparison as sqc
from supplier_quote_comparison import (
    PRIORITY_PRESETS,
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


def sample(qty):
    rows = [
        (q["supplier"], q["unit_price"], q["delivery_cost"], q["lead_time_days"])
        for q in sqc.sample_quotes
    ]
    return make_quotes(rows, qty)


def test_sample_quotes_normal_priority():
    quotes = score_quotes(sample(500), 70)

    ranked = [q["supplier"][-1] for q in rank_by_score(quotes)]
    assert ranked == ["B", "D", "A", "C", "E"]  # cheapest wins
    assert scores(quotes)["Supplier B"] == 70


def test_sample_quotes_urgent_priority():
    quotes = score_quotes(sample(500), 40)

    ranked = [q["supplier"][-1] for q in rank_by_score(quotes)]
    # A wins on balance, not E (fastest but most expensive)
    assert ranked == ["A", "C", "E", "D", "B"]
    assert scores(quotes)["Supplier A"] == 63.1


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
    source = Path(sqc.__file__).read_text(encoding="utf-8")
    match = re.search(r"^Version: (\S+)$", source, re.MULTILINE)
    assert match and match.group(1) == sqc.__version__


def ask(monkeypatch, answers):
    replies = iter(answers)
    monkeypatch.setattr("builtins.input", lambda prompt="": next(replies))
    return sqc.get_priority()


def test_priority_enter_means_normal(monkeypatch):
    assert ask(monkeypatch, [""]) == ("Normal", 70)


def test_priority_urgent(monkeypatch):
    assert ask(monkeypatch, ["2"]) == ("Urgent", 40)


def test_priority_custom_retries_until_valid(monkeypatch):
    # bad menu choice, then custom with a word, an out-of-range number, a valid one
    assert ask(monkeypatch, ["9", "3", "abc", "150", "55"]) == ("Custom", 55)


@pytest.mark.parametrize("end_input", [EOFError, KeyboardInterrupt])
@pytest.mark.parametrize("answers", [(), ("1", "500")], ids=["menu", "priority"])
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
        sqc.main()

    output = capsys.readouterr()
    assert exit_info.value.code == 0
    assert output.out.endswith("\nExiting.\n")
    assert output.err == ""
