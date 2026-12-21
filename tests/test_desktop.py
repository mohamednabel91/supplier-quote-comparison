# =============================================================================
# Project     : Supplier Quote Comparison
# File        : test_desktop.py
# Description : Checks the desktop workflow without importing Qt.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Checks the desktop workflow without importing Qt."""

from dataclasses import FrozenInstanceError, replace
from datetime import date
from decimal import Decimal

import pytest
from openpyxl import Workbook, load_workbook

from quote_comparison import config, pricing, workbook_io
from quote_comparison.desktop import (
    ComparisonSession,
    Conditions,
    EligibilityCounts,
    InputError,
    Quote,
    ReportFormat,
    StaleResultError,
    import_quotes,
    sample_quotes,
    save_template,
)

EXAMPLE_DATE = date(2026, 12, 13)


@pytest.fixture
def session():
    session = ComparisonSession()
    session.set_quotes(sample_quotes(EXAMPLE_DATE))
    session.set_conditions(Conditions(100, decision_date=EXAMPLE_DATE, max_lead_days=5))
    return session


def test_preview_uses_only_eligibility_and_compare_requires_rates(session, monkeypatch):
    def unexpected_pricing(*args):
        pytest.fail("Preview must not calculate totals")

    with monkeypatch.context() as patch:
        patch.setattr(pricing, "calculate_total", unexpected_pricing)
        assert session.preview_counts() == EligibilityCounts(eligible=3, excluded=3)

    assert session.required_currencies() == ("EUR", "SAR", "USD")
    with pytest.raises(InputError) as missing:
        session.compare()
    assert all(code in str(missing.value) for code in session.required_currencies())
    assert session.snapshot is None


def test_pdf_example_and_stale_protection(session, tmp_path):
    rates = dict(config.SAMPLE_RATES)
    session.set_rates(rates)
    rates["SAR"] = 1
    assert [session.quotes[index].delivery_cost for index in (3, 4)] == [180, 0]

    result = session.compare()
    assert result.report_format is ReportFormat.FIXED
    assert [row["supplier"] for row in result.offers[:3]] == [
        "Supplier A",
        "Supplier D",
        "Supplier E",
    ]
    assert [row["total_cost"] for row in result.offers[:3]] == [
        Decimal("255.000"),
        Decimal("260.124"),
        Decimal("270.000"),
    ]
    assert [row["score"] for row in result.offers[:3]] == [80.0, 46.1, 30.0]
    assert result.summary["Max Savings vs. Highest (KWD)"] == 15.0
    assert [row["status"] for row in result.offers[3:]] == [
        "Late",
        "Unconfirmed",
        "Expired",
    ]
    assert all(row["total_cost"] > 0 for row in result.offers[3:])
    with pytest.raises(TypeError):
        result.offers[0]["total_cost"] = 0
    with pytest.raises(FrozenInstanceError):
        result.conditions.quantity = 101

    session.set_conditions(replace(session.conditions, quantity=101))
    session.set_rates({**session.rate_inputs, "SAR": 0.09})
    assert session.snapshot is result
    assert result.conditions.quantity == 100
    assert result.rates["SAR"] == config.SAMPLE_RATES["SAR"]
    assert session.is_stale and not session.can_export
    with pytest.raises(StaleResultError):
        session.export(tmp_path / "old.xlsx")
    assert not (tmp_path / "old.xlsx").exists()
    assert session.compare().conditions.quantity == 101
    assert session.can_export


@pytest.mark.parametrize("maximum, count", [(1, 1), (5, 0)])
def test_zero_or_one_eligible_remain_exportable(tmp_path, maximum, count):
    session = ComparisonSession()
    session.set_quotes(
        (
            Quote(
                "A", 1, 0, 1, valid_until=EXAMPLE_DATE if count else None, source_row=7
            ),
            Quote("B", 2, 0, 6, valid_until=date(2026, 12, 12), source_row=10),
        )
    )
    session.set_conditions(
        Conditions(100, decision_date=EXAMPLE_DATE, max_lead_days=maximum)
    )
    result = session.compare()
    assert session.preview_counts() == EligibilityCounts(count, 2 - count)
    assert "Outcome" in result.summary
    assert "Max Savings vs. Highest (KWD)" not in result.summary
    assert all(row["rank"] is None and row["score"] is None for row in result.offers)
    assert result.offers[1]["excel_row"] == 10
    assert result.offers[1]["status"] == "Expired / Late"
    assert "decision date" in result.offers[1]["reasons"]
    assert "exceeds" in result.offers[1]["reasons"]
    path = session.export(tmp_path / "eligibility.xlsx")
    workbook = load_workbook(path)
    assert workbook["Offer Outcomes"]["A3"].value == 10
    assert workbook["Offer Outcomes"]["C3"].value == "Expired / Late"
    workbook.close()


def test_tie_keeps_sequential_rank_and_cheaper_offer_first():
    session = ComparisonSession()
    session.set_quotes((Quote("Fast", 2, 0, 1), Quote("Cheap", 1, 0, 3)))
    session.set_conditions(Conditions(1, "Custom", 50))
    result = session.compare()
    assert [(row["supplier"], row["rank"], row["score"]) for row in result.offers] == [
        ("Cheap", 1, 50.0),
        ("Fast", 2, 50.0),
    ]
    assert "(tie)" in result.summary["Best Overall"]
    assert result.summary["Max Savings vs. Highest (KWD)"] == 1.0


@pytest.mark.parametrize("layout", ["v1.4/v1.5", "v1.6"])
def test_legacy_import_exposes_missing_expiry_and_row_errors(tmp_path, layout):
    path = tmp_path / "legacy.xlsx"
    workbook = Workbook()
    workbook.active.append(config.TEMPLATE_LAYOUTS[layout])
    workbook.active.append(["Offer A", 1, None, 2])
    workbook.active["A7"] = "Offer B"
    workbook.active["B7"] = -2
    workbook.active["D7"] = 3
    workbook.save(path)

    rejected = import_quotes(path)
    assert rejected.layout_version == layout
    assert rejected.legacy_without_expiry
    assert not rejected.quotes
    assert rejected.errors == ("Row 7: unit price must be a number more than 0",)

    workbook.active["B7"] = 2
    workbook.save(path)
    workbook.close()
    accepted = import_quotes(path)
    assert not accepted.errors
    assert [row.source_row for row in accepted.quotes] == [2, 7]
    assert all(row.valid_until is None for row in accepted.quotes)
    session = ComparisonSession()
    session.set_quotes(accepted.quotes)
    session.set_conditions(Conditions(decision_date=EXAMPLE_DATE))
    result = session.compare()
    assert [row["status"] for row in result.offers] == ["Unconfirmed", "Unconfirmed"]


def test_export_exact_path_without_opening_or_overwriting(tmp_path, monkeypatch):
    def no_open(*args):
        pytest.fail("Desktop saving must not open Excel")

    monkeypatch.setattr(workbook_io, "open_workbook", no_open)
    session = ComparisonSession()
    session.set_quotes((Quote("A", 1, "", 2), Quote("B", 2, 0, 1)))
    assert session.compare().report_format is ReportFormat.INTERACTIVE
    template = tmp_path / "Chosen Template.xlsx"
    output = tmp_path / "Chosen Report.xlsx"
    assert save_template(template) == template
    assert session.export(output) == output
    workbook = load_workbook(output)
    assert workbook["Supplier Quotes"]["A9"].data_type == "f"
    workbook.close()
    previous = output.read_bytes()
    with pytest.raises(FileExistsError):
        session.export(output)
    with pytest.raises(FileExistsError):
        save_template(template)
    assert output.read_bytes() == previous
    assert sorted(path.name for path in tmp_path.iterdir()) == [
        "Chosen Report.xlsx",
        "Chosen Template.xlsx",
    ]


def test_save_failure_keeps_result_and_removes_partial_file(
    tmp_path, session, monkeypatch
):
    session.set_rates(config.SAMPLE_RATES)
    result = session.compare()
    path = tmp_path / "retry.xlsx"

    def fail_save(self, stream):
        stream.write(b"incomplete")
        raise OSError("synthetic save failure")

    with monkeypatch.context() as patch:
        patch.setattr(Workbook, "save", fail_save)
        with pytest.raises(OSError, match="synthetic save failure"):
            session.export(path)
    assert not path.exists()
    assert session.snapshot is result and session.can_export
    assert session.export(path) == path


def test_rejects_unusable_amounts_before_publishing_result():
    session = ComparisonSession()
    session.set_quotes((Quote("A", 1e308, 0, 1), Quote("B", 2, 0, 2)))
    session.set_conditions(Conditions(quantity=10))
    with pytest.raises(InputError, match="supported number range"):
        session.compare()
    assert not session.can_export


def test_commercial_terms_are_per_quote_and_do_not_affect_comparison(tmp_path):
    session = ComparisonSession()
    quotes = (Quote("Synthetic A", 2, 0, 1), Quote("Synthetic A", 1, 0, 2))
    session.set_quotes(quotes)
    with pytest.raises(StaleResultError):
        session.export_commercial_matrix(tmp_path / "matrix.xlsx")
    before = session.compare()

    session.set_quotes(
        (
            replace(quotes[0], quote_reference="A-01", payment_terms="30 days"),
            replace(quotes[1], quote_reference="A-02", warranty="12 months"),
        )
    )
    assert session.is_stale and not session.can_export
    with pytest.raises(StaleResultError):
        session.export_commercial_matrix(tmp_path / "matrix.xlsx")

    after = session.compare()
    assert after.summary == before.summary
    assert [row["quote_reference"] for row in after.offers] == ["A-02", "A-01"]
    assert after.offers[0]["warranty"] == "12 months"
    assert after.offers[1]["payment_terms"] == "30 days"
    assert all(row["quote_reference"] == "" for row in before.offers)
    for original, updated in zip(before.offers, after.offers, strict=True):
        for key in ("source_row", "total_cost", "rank", "score", "status"):
            assert original[key] == updated[key]
