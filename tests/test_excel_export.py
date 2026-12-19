# =============================================================================
# Project     : Supplier Quote Comparison
# File        : test_excel_export.py
# Description : Tests the Excel report layout, formulas, and weight inputs.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Tests the Excel report layout, formulas, and weight inputs."""

from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path
from threading import Barrier
from unittest.mock import Mock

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


def export(tmp_path, monkeypatch, rows, qty, price_weight):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(workbook_io, "open_workbook", lambda filename: None)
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
        q["total_cost"] = pricing.calculate_total(q, qty)
    pricing.score_quotes(quotes, price_weight)
    filename = excel_report.export_to_excel(
        pricing.rank_by_score(quotes), qty, price_weight
    )
    return load_workbook(tmp_path / filename).active


def test_report_has_weight_inputs(tmp_path, monkeypatch):
    ws = export(tmp_path, monkeypatch, [("X", 2.0, 0, 7), ("Y", 2.2, 0, 2)], 500, 40)

    assert ws["B2"].value == 500
    assert ws["B4"].value == 40
    assert ws["B5"].value == "=100-B4"
    assert ws["B3"].value == ('=IF($B$4=70,"Normal",IF($B$4=40,"Urgent","Custom"))')
    rules = {str(rule.sqref): rule for rule in ws.data_validations.dataValidation}
    quantity = rules["B2"]
    assert (quantity.type, quantity.operator, quantity.formula1) == (
        "whole",
        "greaterThanOrEqual",
        "1",
    )
    assert quantity.errorStyle == "stop"
    assert quantity.showErrorMessage and not quantity.allowBlank
    weight = rules["B4"]
    assert (weight.type, weight.operator) == ("whole", "between")
    assert (weight.formula1, weight.formula2) == ("0", "100")
    assert weight.showErrorMessage


def test_rows_follow_score_order_with_live_formulas(tmp_path, monkeypatch):
    ws = export(tmp_path, monkeypatch, [("X", 2.0, 0, 7), ("Y", 2.2, 0, 2)], 500, 40)

    headers = [c.value for c in ws[7]]
    assert headers == [
        "Rank",
        "Supplier",
        "Currency",
        "Unit Price",
        "Delivery Cost",
        "Rate to KWD",
        "Lead Time (Days)",
        "Total Cost (KWD)",
        "Cost Score",
        "Speed Score",
        "Score",
    ]
    assert [ws["B8"].value, ws["B9"].value] == ["Y", "X"]  # urgent: Y first
    assert ws["A8"].value == "=RANK(K8,$K$8:$K$9,0)"
    assert ws["C8"].value == "KWD"
    assert ws["F8"].value == "=VLOOKUP(C8,'Exchange Rates'!$A$2:$B$2,2,FALSE)"
    assert ws["H8"].value == "=ROUND(((D8*$B$2)+E8)*F8,3)"
    assert ws["K8"].value == "=ROUND((I8*$B$4+J8*$B$5)/100,1)"


def test_live_total_formulas_round_to_three_decimal_places(tmp_path, monkeypatch):
    ws = export(
        tmp_path, monkeypatch, [("A", 1.2345, 0, 3), ("B", 1.2346, 0, 3)], 1, 100
    )

    for row in (8, 9):
        assert ws[f"H{row}"].value == f"=ROUND(((D{row}*$B$2)+E{row})*F{row},3)"


def test_summary_rows(tmp_path, monkeypatch):
    ws = export(tmp_path, monkeypatch, [("X", 2.0, 0, 7), ("Y", 2.2, 0, 2)], 500, 70)

    assert [ws.cell(row=r, column=2).value for r in (11, 12, 13)] == [
        "Best Overall",
        "Lowest Total Cost (KWD)",
        "Max Savings vs. Highest (KWD)",
    ]
    assert ws["H11"].value == "=INDEX($B$8:$B$9,MATCH(MAX($K$8:$K$9),$K$8:$K$9,0))"


def test_report_formatting(tmp_path, monkeypatch):
    ws = export(tmp_path, monkeypatch, [("X", 2.0, 0, 7), ("Y", 2.2, 0, 2)], 500, 70)

    assert ws["B7"].fill.fgColor.rgb.endswith(config.HEADER_COLOR)
    assert ws["B2"].alignment.horizontal == "left"
    assert ws["A8"].alignment.horizontal == "center"

    highlights = list(ws.conditional_formatting)
    assert [str(cf.sqref) for cf in highlights] == ["A8:K9"]
    assert highlights[0].rules[0].formula == ["$K8=MAX($K$8:$K$9)"]


@pytest.mark.parametrize("kind", ["comparison", "template"])
def test_same_second_concurrent_saves_preserve_existing_workbooks(
    tmp_path, monkeypatch, kind
):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(workbook_io, "open_workbook", lambda filename: None)
    clock = Mock()
    clock.now.return_value = datetime(2026, 12, 10, 18)
    monkeypatch.setattr(
        excel_template if kind == "template" else excel_report, "datetime", clock
    )

    def save(variant):
        if kind == "template":
            return excel_template.create_template(tmp_path)
        return excel_report.export_to_excel(config.sample_quotes, variant)

    first = Path(save(100))
    first_book = load_workbook(first)
    first_book.active["A20"] = "Keep this edit"
    first_book.save(first)
    first_bytes = first.read_bytes()

    # Both saves reach Workbook.save before either finishes writing.
    writing = Barrier(2)
    original_save = Workbook.save

    def save_together(book, stream):
        writing.wait(timeout=5)
        original_save(book, stream)

    monkeypatch.setattr(Workbook, "save", save_together)
    with ThreadPoolExecutor(max_workers=2) as pool:
        paths = list(pool.map(save, (200, 300)))

    assert first.name == f"quote_{kind}_20261210_180000.xlsx"
    assert first.read_bytes() == first_bytes
    assert {Path(path).name for path in paths} == {
        f"quote_{kind}_20261210_180000_1.xlsx",
        f"quote_{kind}_20261210_180000_2.xlsx",
    }
    sheets = [load_workbook(path).active for path in paths]
    if kind == "template":
        assert all(Path(path).parent == tmp_path for path in paths)
        assert all(sheet.title == "Quotes" and sheet.max_row == 1 for sheet in sheets)
    else:
        assert [sheet["B2"].value for sheet in sheets] == [200, 300]


def test_cli_can_retry_report_save_without_recalculating(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    opener = Mock()
    rank = Mock(wraps=pricing.rank_by_score)
    clock = Mock()
    clock.now.return_value = datetime(2026, 12, 10, 18)
    monkeypatch.setattr(excel_report, "datetime", clock)
    replies = iter(("1", "", "", "", "500", "", "", "", "x", "x", "e"))
    monkeypatch.setattr(workbook_io, "open_workbook", opener)
    monkeypatch.setattr(pricing, "rank_by_score", rank)
    monkeypatch.setattr("builtins.input", lambda prompt: next(replies))
    original_save = Workbook.save
    attempts = []

    def fail_once(book, stream):
        attempts.append(Path(stream.name))
        if len(attempts) == 1:
            stream.write(b"incomplete")
            raise PermissionError("access denied")
        original_save(book, stream)

    monkeypatch.setattr(Workbook, "save", fail_once)
    with pytest.raises(SystemExit) as exit_info:
        cli.main()

    output = capsys.readouterr()
    assert exit_info.value.code in (None, 0)
    assert attempts == [Path("quote_comparison_20261210_180000.xlsx")] * 2
    assert f"Could not save '{attempts[0]}'" in output.out
    assert "access denied" in output.out and "Check folder permissions" in output.out
    assert output.out.count("Excel report saved:") == 1
    assert list(tmp_path.glob("*.xlsx")) == [tmp_path / attempts[1]]
    opener.assert_called_once_with(str(attempts[1]))
    rank.assert_called_once()
    assert load_workbook(attempts[1]).active["B2"].value == 500


@pytest.mark.parametrize(
    "replies, pattern",
    [
        (("1", "", "", "", "500", "", "", "", "x"), "quote_comparison_"),
        (("3",), "quote_template_"),
    ],
    ids=["report", "template"],
)
def test_ctrl_c_during_save_removes_partial_workbook(
    tmp_path, monkeypatch, capsys, replies, pattern
):
    monkeypatch.chdir(tmp_path)
    opener = Mock()
    answers = iter(replies)
    monkeypatch.setattr(workbook_io, "open_workbook", opener)
    monkeypatch.setattr("builtins.input", lambda prompt: next(answers))

    def interrupt_save(book, stream):
        assert Path(stream.name).name.startswith(pattern)
        stream.write(b"incomplete")
        raise KeyboardInterrupt

    monkeypatch.setattr(Workbook, "save", interrupt_save)
    with pytest.raises(SystemExit) as exit_info:
        cli.main()

    output = capsys.readouterr()
    assert exit_info.value.code == 0
    assert output.out.endswith("\nExiting.\n")
    assert "Excel report saved:" not in output.out
    assert "Template created:" not in output.out
    assert output.err == ""
    assert list(tmp_path.iterdir()) == []
    opener.assert_not_called()
