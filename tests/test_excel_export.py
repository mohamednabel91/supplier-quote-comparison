# =============================================================================
# Project     : Supplier Quote Comparison
# File        : test_excel_export.py
# Description : Tests the Excel report layout, formulas, and weight inputs.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Tests the Excel report layout, formulas, and weight inputs."""

from openpyxl import load_workbook

import supplier_quote_comparison as sqc


def export(tmp_path, monkeypatch, rows, qty, price_weight):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sqc, "open_workbook", lambda filename: None)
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
        q["total_cost"] = sqc.calculate_total(q, qty)
    sqc.score_quotes(quotes, price_weight)
    filename = sqc.export_to_excel(sqc.rank_by_score(quotes), qty, price_weight)
    return load_workbook(tmp_path / filename).active


def test_report_has_weight_inputs(tmp_path, monkeypatch):
    ws = export(tmp_path, monkeypatch, [("X", 2.0, 0, 7), ("Y", 2.2, 0, 2)], 500, 40)

    assert ws["B2"].value == 500
    assert ws["B4"].value == 40
    assert ws["B5"].value == "=100-B4"
    assert ws["B3"].value == ('=IF($B$4=70,"Normal",IF($B$4=40,"Urgent","Custom"))')
    rule = ws.data_validations.dataValidation[0]
    assert str(rule.sqref) == "B4"
    assert (rule.formula1, rule.formula2) == ("0", "100")


def test_rows_follow_score_order_with_live_formulas(tmp_path, monkeypatch):
    ws = export(tmp_path, monkeypatch, [("X", 2.0, 0, 7), ("Y", 2.2, 0, 2)], 500, 40)

    headers = [c.value for c in ws[7]]
    assert headers == [
        "Rank",
        "Supplier",
        "Unit Price",
        "Delivery Cost",
        "Lead Time (Days)",
        "Total Cost",
        "Cost Score",
        "Speed Score",
        "Score",
    ]
    assert [ws["B8"].value, ws["B9"].value] == ["Y", "X"]  # urgent: Y first
    assert ws["A8"].value == "=RANK(I8,$I$8:$I$9,0)"
    assert ws["F8"].value == "=(C8*$B$2)+D8"
    assert ws["I8"].value == "=ROUND((G8*$B$4+H8*$B$5)/100,1)"


def test_summary_rows(tmp_path, monkeypatch):
    ws = export(tmp_path, monkeypatch, [("X", 2.0, 0, 7), ("Y", 2.2, 0, 2)], 500, 70)

    assert [ws.cell(row=r, column=2).value for r in (11, 12, 13)] == [
        "Best Overall",
        "Lowest Total Cost",
        "Max Savings vs. Highest",
    ]
    assert ws["F11"].value == "=INDEX($B$8:$B$9,MATCH(MAX($I$8:$I$9),$I$8:$I$9,0))"


def test_report_formatting(tmp_path, monkeypatch):
    ws = export(tmp_path, monkeypatch, [("X", 2.0, 0, 7), ("Y", 2.2, 0, 2)], 500, 70)

    assert ws["B7"].fill.fgColor.rgb.endswith(sqc.HEADER_COLOR)
    assert ws["B2"].alignment.horizontal == "left"
    assert ws["A8"].alignment.horizontal == "center"

    highlights = list(ws.conditional_formatting)
    assert [str(cf.sqref) for cf in highlights] == ["A8:I9"]
    assert highlights[0].rules[0].formula == ["$I8=MAX($I$8:$I$9)"]
