# =============================================================================
# Project     : Supplier Quote Comparison
# File        : test_pdf_report.py
# Description : Checks the PDF report against the Excel report for the same input.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Checks the PDF report against the Excel report for the same input."""

import io
import re
import subprocess
import sys
from datetime import date, datetime
from pathlib import Path

import pytest
from pypdf import PdfReader

from quote_comparison import (
    __version__,
    cli,
    config,
    eligibility,
    excel_report,
    pdf_report,
    pricing,
    workbook_io,
)
from quote_comparison.desktop import (
    ComparisonSession,
    Conditions,
    Quote,
    StaleResultError,
    sample_quotes,
)

EXAMPLE_DATE = date(2026, 12, 13)
CREATED = datetime(2026, 12, 16, 9, 30)
ARABIC_NAME = "شركة الخليج للتجارة"


def pdf_text(content):
    """Every page's text, without the control characters shaping leaves behind."""
    reader = PdfReader(io.BytesIO(content))
    pages = [page.extract_text() for page in reader.pages]
    return [re.sub(r"[\x00-\x09\x0b-\x1f]", "", text) for text in pages]


def compared(conditions, quotes=None, rates=None):
    session = ComparisonSession()
    session.set_quotes(quotes or sample_quotes(EXAMPLE_DATE))
    session.set_conditions(conditions)
    session.set_rates(config.SAMPLE_RATES if rates is None else rates)
    session.compare()
    return session


def test_pdf_code_does_not_import_qt():
    code = (
        "import sys; sys.path.insert(0, 'src'); import quote_comparison.pdf_report; "
        "assert not any(m.startswith('PySide6') for m in sys.modules)"
    )
    root = Path(__file__).resolve().parent.parent
    subprocess.run([sys.executable, "-c", code], cwd=root, check=True)


def test_interactive_result_matches_excel_inputs():
    session = compared(Conditions(100, priority="Urgent"))
    snapshot = session.snapshot
    content = pdf_report.build_pdf_report(snapshot, created_at=CREATED)
    assert content.startswith(b"%PDF")
    text = "\n".join(pdf_text(content))

    workbook = excel_report.build_comparison_workbook(
        snapshot.offers, 100, snapshot.price_weight
    )
    sheet = workbook["Supplier Quotes"]
    for row in range(8, 8 + len(snapshot.offers)):
        assert sheet.cell(row, 2).value in text
        assert f"{sheet.cell(row, 4).value:,.3f}" in text
        assert f"{sheet.cell(row, 5).value:,.3f}" in text

    best = snapshot.offers[0]
    assert best["rank"] == 1
    assert f"{best['total_cost']:,.3f}" in text
    summary = snapshot.summary
    for value in (
        f"{summary['Lowest Total Cost (KWD)']:,.3f} KWD",
        f"{summary['Max Savings vs. Highest (KWD)']:,.3f} KWD",
        f"Score {summary['Best Score']:.1f}",
        "Urgent (price 40%, lead time 60%)",
    ):
        assert value in text
    assert f"Created 2026-12-16 09:30  ·  Version {__version__}" in text
    assert "Decision date" not in text and "Excluded offers" not in text


def test_fixed_result_with_excluded_offers_matches_excel_report():
    quotes = list(sample_quotes(EXAMPLE_DATE))
    quotes[1] = Quote(ARABIC_NAME, 7.8, 30, 6, "USD", date(2027, 1, 3))
    session = compared(
        Conditions(100, decision_date=EXAMPLE_DATE, max_lead_days=5), quotes
    )
    snapshot = session.snapshot
    content = pdf_report.build_pdf_report(snapshot, created_at=CREATED)
    text = "\n".join(pdf_text(content))

    result = eligibility.EligibilityResult(
        100,
        "Normal",
        snapshot.price_weight,
        EXAMPLE_DATE,
        5,
        [dict(offer) for offer in snapshot.offers],
        dict(snapshot.rates),
        list(snapshot.summary.items()),
    )
    workbook = excel_report.build_eligibility_workbook(result, created_at=CREATED)
    offers = workbook["Offer Outcomes"]
    for row in range(2, offers.max_row + 1):
        supplier = offers[f"B{row}"].value
        if supplier == ARABIC_NAME:
            # Arabic comes out of a PDF in visual order: check each word
            assert all(word in text for word in supplier.split())
        else:
            assert supplier in text
        assert f"{offers[f'K{row}'].value:,.3f}" in text  # excluded too
        for reason in filter(None, (offers[f"D{row}"].value or "").split("; ")):
            assert reason in text

    excel_summary = {
        row[0].value: row[1].value for row in workbook["Eligibility"].iter_rows()
    }
    assert f"{excel_summary['Lowest Total Cost (KWD)']:,.3f} KWD" in text
    assert f"{excel_summary['Max Savings vs. Highest (KWD)']:,.3f} KWD" in text
    assert f"Score {excel_summary['Best Score']:.1f}" in text
    rank_one = next(
        row for row in range(2, offers.max_row + 1) if offers[f"L{row}"].value == 1
    )
    assert f"{offers[f'K{rank_one}'].value:,.3f}" in text
    assert "Excluded offers (3)" in text
    assert "Decision date" in text and "2026-12-13" in text
    assert "Maximum lead time" in text and "5 days" in text


def test_non_kwd_quotes_list_the_rates_used():
    quotes = [
        {"supplier": "Alpha", "currency": "USD", "unit_price": 7.8},
        {"supplier": "Beta", "currency": "KWD", "unit_price": 2.6},
    ]
    for quote in quotes:
        quote.update(delivery_cost=0.0, lead_time_days=3)
    pricing.apply_rates(quotes, {"USD": 0.307})
    for quote in quotes:
        quote["total_cost"] = pricing.calculate_total(quote, 10)
    pricing.score_quotes(quotes, 70)
    ranked = pricing.rank_by_score(quotes)
    data = pdf_report.from_sorted_quotes(ranked, 10, "Normal", 70, quotes=quotes)
    text = "\n".join(pdf_text(pdf_report.build_pdf_report(data, created_at=CREATED)))
    assert "Exchange rates used" in text
    assert "0.3070" in text
    assert f"{ranked[0]['total_cost']:,.3f}" in text

    kwd_only = pdf_report.from_sorted_quotes(
        ranked[1:], 10, "Normal", 70, quotes=quotes[1:]
    )
    text = "\n".join(pdf_text(pdf_report.build_pdf_report(kwd_only)))
    assert "Exchange rates used" not in text


def test_thousands_separators_and_terminal_rows_in_input_order():
    # Two offers share a name, so the summary names them by Row
    quotes = [
        {"supplier": "Same", "unit_price": 30.0, "lead_time_days": 9},
        {"supplier": "Other", "unit_price": 31.0, "lead_time_days": 9},
        {"supplier": "Same", "unit_price": 12.0, "lead_time_days": 2},
    ]
    for quote in quotes:
        quote.update(delivery_cost=0.0, currency="KWD", rate=1.0)
        quote["total_cost"] = pricing.calculate_total(quote, 1000)
    pricing.score_quotes(quotes, 70)
    ranked = pricing.rank_by_score(quotes)
    assert ranked[0] is quotes[2]
    data = pdf_report.from_sorted_quotes(ranked, 1000, "Normal", 70, quotes=quotes)
    assert data.summary["Best Overall"] == "Row 3: Same"
    assert data.summary["Cheapest"] == "Row 3: Same"
    assert quotes[0].get("source_row") is None  # the terminal's quotes are untouched
    text = "\n".join(pdf_text(pdf_report.build_pdf_report(data)))
    assert "Row 3: Same" in text
    assert "12,000.000" in text and "1,000" in text
    assert f"{data.summary['Max Savings vs. Highest (KWD)']:,.3f}" == "19,000.000"
    assert "19,000.000 KWD" in text


def test_arabic_name_in_summary_and_table():
    quotes = (
        Quote("مؤسسة النور", 2.7, 0, 1, "KWD"),
        Quote("Supplier A", 2.5, 5, 3, "KWD"),
    )
    session = compared(Conditions(100), quotes, rates={})
    text = "\n".join(pdf_text(pdf_report.build_pdf_report(session.snapshot)))
    assert "Fastest" in text
    assert all(word in text for word in ("مؤسسة", "النور"))
    assert "Supplier A" in text


def test_many_offers_repeat_the_header_on_the_next_page():
    quotes = [
        Quote(f"Supplier {index:02d}", 2 + index / 20, 1, 1 + index % 9)
        for index in range(1, 41)
    ]
    session = compared(Conditions(250), quotes, rates={})
    pages = pdf_text(pdf_report.build_pdf_report(session.snapshot))
    assert len(pages) >= 2
    assert all(f"Supplier {index:02d}" in "\n".join(pages) for index in range(1, 41))
    assert "Total Cost (KWD)" in pages[1]
    for number, page in enumerate(pages, start=1):
        assert f"Page {number} of {len(pages)}" in page
        assert f"Generated by Supplier Quote Comparison v{__version__}" in page


def test_one_eligible_offer_shows_the_outcome():
    session = compared(Conditions(100, decision_date=EXAMPLE_DATE, max_lead_days=1))
    text = "\n".join(pdf_text(pdf_report.build_pdf_report(session.snapshot)))
    assert "One eligible offer" in text
    assert "Best overall" not in text


def test_save_never_overwrites(tmp_path):
    target = tmp_path / "report.pdf"
    target.write_bytes(b"keep")
    with pytest.raises(FileExistsError):
        pdf_report.save_pdf(b"%PDF-new", target, unique=False)
    assert target.read_bytes() == b"keep"
    saved = pdf_report.save_pdf(b"%PDF-new", target)
    assert Path(saved) == tmp_path / "report_1.pdf"
    assert target.read_bytes() == b"keep"


def test_session_pdf_export_checks_stale_result(tmp_path):
    session = compared(Conditions(100))
    path = session.export_pdf(tmp_path / "chosen.pdf")
    assert path.read_bytes().startswith(b"%PDF")
    with pytest.raises(FileExistsError):
        session.export_pdf(path)

    session.set_conditions(Conditions(101))
    with pytest.raises(StaleResultError):
        session.export_pdf(tmp_path / "old.pdf")
    assert not (tmp_path / "old.pdf").exists()


@pytest.mark.parametrize(
    "checks", [("n", ""), ("y", "", "5")], ids=["interactive", "fixed"]
)
def test_terminal_p_writes_a_pdf(tmp_path, monkeypatch, capsys, checks):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(workbook_io, "open_workbook", lambda filename: None)
    answers = iter(("1", "", "", "", "100", "", *checks, "p", "e"))
    monkeypatch.setattr("builtins.input", lambda prompt="": next(answers))
    with pytest.raises(SystemExit):
        cli.main()
    files = list(tmp_path.glob("quote_comparison_*.pdf"))
    assert len(files) == 1
    assert re.fullmatch(r"quote_comparison_\d{8}_\d{6}\.pdf", files[0].name)
    text = "\n".join(pdf_text(files[0].read_bytes()))
    assert "Supplier A" in text
    assert "PDF report saved" in capsys.readouterr().out
