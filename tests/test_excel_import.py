# =============================================================================
# Project     : Supplier Quote Comparison
# File        : test_excel_import.py
# Description : Tests Excel template creation, quote import, and validation.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Tests Excel template creation, quote import, and validation."""

from datetime import datetime
from io import BytesIO
from pathlib import Path
from unittest.mock import Mock
from xml.etree import ElementTree
from zipfile import ZipFile

import pytest
from openpyxl import Workbook, load_workbook

from quote_comparison import cli, excel_template, pricing, workbook_io
from quote_comparison.config import TEMPLATE_HEADERS
from quote_comparison.excel_template import create_template, read_quotes_from_excel
from quote_comparison.pricing import calculate_total


def fill_template(path, rows):
    wb = load_workbook(path)
    ws = wb["Quotes"]
    for row in rows:
        ws.append(row)
    wb.save(path)


def save_formula_results(path, results):
    saved_workbook = BytesIO()
    with ZipFile(path) as workbook, ZipFile(saved_workbook, "w") as output:
        for entry in workbook.infolist():
            data = workbook.read(entry)
            if entry.filename == "xl/worksheets/sheet1.xml":
                # openpyxl cannot calculate formulas. Insert synthetic cached results.
                ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                sheet = ElementTree.fromstring(data)
                for cell, result in results.items():
                    value = sheet.find(f".//m:c[@r='{cell}']/m:v", ns)
                    assert value is not None and value.text is None
                    value.text = str(result)
                data = ElementTree.tostring(sheet)
            output.writestr(entry, data)
    path.write_bytes(saved_workbook.getvalue())


def test_template_has_headers_validation_and_instructions(tmp_path):
    path = create_template(tmp_path)
    wb = load_workbook(path)

    assert wb.sheetnames == ["Quotes", "Instructions"]
    ws = wb["Quotes"]
    assert [c.value for c in ws[1]] == TEMPLATE_HEADERS
    assert ws.max_row == 1  # no sample rows to delete
    assert (
        len(ws.data_validations.dataValidation) == 4
    )  # 3 number rules + currency list


def test_reads_filled_template(tmp_path):
    path = create_template(tmp_path)
    fill_template(path, [["Supplier A", 2.5, 5, 3], ["Supplier B", 2.4, 10, 1]])

    quotes, errors, warnings = read_quotes_from_excel(path)

    assert errors == [] and warnings == []
    assert quotes[0] == {
        "supplier": "Supplier A",
        "unit_price": 2.5,
        "delivery_cost": 5.0,
        "lead_time_days": 3,
        "currency": "KWD",
        "valid_until": None,
        "source_row": 2,
    }
    assert calculate_total(quotes[1], 500) == 1210.0


def test_skips_empty_rows_and_treats_blank_delivery_as_free(tmp_path):
    path = create_template(tmp_path)
    fill_template(
        path,
        [
            ["A", 1, None, 2],
            [None, None, None, None],
            ["B", "1,250.5", "", "4"],
            ["C", 3, 0, 2],
        ],
    )

    quotes, errors, _ = read_quotes_from_excel(path)

    assert errors == []
    assert [q["delivery_cost"] for q in quotes] == [0.0, 0.0, 0.0]
    assert quotes[1]["unit_price"] == 1250.5
    assert quotes[1]["lead_time_days"] == 4


def test_reports_bad_rows_with_row_numbers(tmp_path):
    path = create_template(tmp_path)
    fill_template(
        path,
        [
            ["Good", 2, 1, 2],
            [None, 2, 1, 2],
            ["Zero price", 0, 1, 2],
            ["Text price", "abc", 1, 2],
            ["Negative delivery", 2, -1, 2],
            ["Half day", 2, 1, 1.5],
        ],
    )

    _, errors, _ = read_quotes_from_excel(path)

    assert [e.split(":")[0] for e in errors] == [
        "Row 3",
        "Row 4",
        "Row 5",
        "Row 6",
        "Row 7",
    ]
    assert "supplier name is empty" in errors[0]
    assert "unit price" in errors[1] and "unit price" in errors[2]
    assert "delivery cost" in errors[3]
    assert "lead time" in errors[4]


def test_needs_at_least_two_suppliers(tmp_path):
    path = create_template(tmp_path)
    fill_template(path, [["Only one", 2, 1, 2]])

    _, errors, _ = read_quotes_from_excel(path)

    assert errors == ["Found 1 supplier(s). At least 2 are needed."]


def test_warns_about_duplicate_suppliers(tmp_path):
    path = create_template(tmp_path)
    fill_template(path, [["Al Noor", 2, 1, 2], ["al noor ", 3, 1, 2]])

    quotes, errors, warnings = read_quotes_from_excel(path)

    assert errors == [] and len(quotes) == 2
    assert warnings == ["Row 3: 'al noor' is also in row 2"]


def test_rejects_file_with_changed_headers(tmp_path):
    path = create_template(tmp_path)
    wb = load_workbook(path)
    wb["Quotes"]["B1"] = "Price"
    wb.save(path)

    quotes, errors, _ = read_quotes_from_excel(path)

    assert quotes == []
    assert "Expected columns:" in errors[0]


def test_cli_can_go_back_after_repeated_uncached_delivery_formula(
    tmp_path, monkeypatch, capsys
):
    monkeypatch.chdir(tmp_path)
    calculate = Mock()
    score = Mock()
    rank = Mock()
    replies = iter(
        [
            ("Choose mode", "3"),
            ("Fill in your suppliers", ""),
            ("Fill in your suppliers", ""),
            ("Fill in your suppliers", "b"),
            ("Choose mode", None),
        ]
    )

    def fill_generated_template(filename):
        fill_template(filename, [["A", 2.5, "=1+4", 3], ["B", 2.4, 1, 2]])

    def answer(prompt):
        expected_prompt, reply = next(replies)
        assert expected_prompt in prompt
        if reply is None:
            raise EOFError
        return reply

    monkeypatch.setattr(workbook_io, "open_workbook", fill_generated_template)
    monkeypatch.setattr(pricing, "calculate_total", calculate)
    monkeypatch.setattr(pricing, "score_quotes", score)
    monkeypatch.setattr(pricing, "rank_by_score", rank)
    monkeypatch.setattr("builtins.input", answer)
    with pytest.raises(SystemExit) as exit_info:
        cli.main()

    output = capsys.readouterr()
    assert exit_info.value.code == 0
    assert next(replies, None) is None
    assert "Row 2, column C (Delivery Cost): formula has no saved result." in (
        output.out
    )
    assert output.out.count("Recalculate and save in Excel.") == 2
    assert "QUOTATION COMPARISON SUMMARY" not in output.out
    assert "Best Overall" not in output.out
    calculate.assert_not_called()
    score.assert_not_called()
    rank.assert_not_called()


def test_cli_retries_same_workbook_in_place_after_delivery_formula_is_saved(
    tmp_path, monkeypatch, capsys
):
    monkeypatch.chdir(tmp_path)
    read = Mock(wraps=excel_template._read_quotes_from_excel)
    calculate = Mock(wraps=pricing.calculate_total)
    score = Mock(wraps=pricing.score_quotes)
    rank = Mock(wraps=pricing.rank_by_score)

    def fill_generated_template(filename):
        fill_template(filename, [["A", 2.5, "=1+4", 3], ["B", 2.6, 1, 3]])

    opener = Mock(side_effect=fill_generated_template)

    def recalculate_and_save():
        filename = opener.call_args.args[0]
        read.assert_called_once_with(filename)
        calculate.assert_not_called()
        score.assert_not_called()
        rank.assert_not_called()
        output = capsys.readouterr().out
        assert "Row 2, column C (Delivery Cost): formula has no saved result." in output
        assert "Recalculate and save in Excel." in output
        assert "QUOTATION COMPARISON SUMMARY" not in output
        save_formula_results(Path(filename), {"C2": 5})
        return ""

    replies = iter(
        [
            ("Choose mode", lambda: "3"),
            ("Fill in your suppliers", lambda: ""),
            ("Fill in your suppliers", recalculate_and_save),
            ("Quantity", lambda: "10"),
            ("Request priority", lambda: ""),
            ("Check quote validity", lambda: ""),
            ("Maximum lead time", lambda: ""),
            ("export to Excel", lambda: "e"),
        ]
    )

    def answer(prompt):
        expected_prompt, reply = next(replies)
        assert expected_prompt in prompt
        return reply()

    monkeypatch.setattr(workbook_io, "open_workbook", opener)
    monkeypatch.setattr(excel_template, "_read_quotes_from_excel", read)
    monkeypatch.setattr(pricing, "calculate_total", calculate)
    monkeypatch.setattr(pricing, "score_quotes", score)
    monkeypatch.setattr(pricing, "rank_by_score", rank)
    monkeypatch.setattr("builtins.input", answer)
    with pytest.raises(SystemExit) as exit_info:
        cli.main()

    output = capsys.readouterr()
    assert exit_info.value.code in (None, 0)
    assert next(replies, None) is None
    filename = opener.call_args.args[0]
    opener.assert_called_once_with(filename)
    assert [call.args for call in read.call_args_list] == [(filename,), (filename,)]
    assert list(tmp_path.iterdir()) == [tmp_path / filename]
    assert calculate.call_count == 2
    quote, quantity = calculate.call_args_list[0].args
    assert (quote["supplier"], quote["delivery_cost"], quantity) == ("A", 5, 10)
    assert score.call_count == rank.call_count == 1
    assert "QUOTATION COMPARISON SUMMARY" in output.out
    assert "Best Overall : B" in output.out
    assert "30.000 KWD" in output.out


@pytest.mark.parametrize("column", ["B", "C", "D"])
def test_reports_uncached_formula_in_numeric_columns(tmp_path, column):
    path = create_template(tmp_path)
    fill_template(path, [["A", 2.5, 0, 3], ["B", 2.4, 1, 2]])
    book = load_workbook(path)
    book["Quotes"][f"{column}2"] = "=1+4"
    book.save(path)

    quotes, errors, _ = read_quotes_from_excel(path)

    assert [quote["supplier"] for quote in quotes] == ["B"]
    assert len(errors) == 1
    assert errors[0].startswith(f"Row 2, column {column} ")
    assert errors[0].endswith("Recalculate and save in Excel.")


def test_reads_saved_numeric_formula_results(tmp_path):
    path = Path(create_template(tmp_path))
    fill_template(path, [["A", "=1+4", "=1+4", "=1+4"], ["B", 2.4, None, 2]])
    save_formula_results(path, {"B2": 5, "C2": 5, "D2": 5})

    quotes, errors, warnings = read_quotes_from_excel(path)

    assert errors == [] and warnings == []
    assert calculate_total(quotes[0], 10) == 55
    assert quotes[0]["lead_time_days"] == 5
    assert quotes[1]["delivery_cost"] == 0


def test_cli_can_retry_template_save_and_read_the_saved_path(
    tmp_path, monkeypatch, capsys
):
    monkeypatch.chdir(tmp_path)
    clock = Mock()
    clock.now.return_value = datetime(2026, 12, 10, 18)
    monkeypatch.setattr(excel_template, "datetime", clock)
    existing = Path(create_template(tmp_path))
    initial_bytes = existing.read_bytes()
    expected = existing.with_stem(f"{existing.stem}_1")
    original_save = Workbook.save
    attempts = []

    def fail_first_save(book, stream):
        if hasattr(stream, "write"):
            attempts.append(Path(stream.name).resolve())
            if len(attempts) == 1:
                stream.write(b"incomplete")
                raise OSError("disk full")
        original_save(book, stream)

    def fill_generated_template(filename):
        assert Path(filename).resolve() == expected
        fill_template(filename, [["A", 2.5, 0, 3], ["B", 2.4, 1, 2]])

    opener = Mock(side_effect=fill_generated_template)
    replies = iter(("3", "3", ""))
    prompts = []

    def answer(prompt):
        prompts.append(prompt)
        reply = next(replies, None)
        if reply is None:
            raise EOFError
        return reply

    monkeypatch.setattr(workbook_io, "open_workbook", opener)
    monkeypatch.setattr("builtins.input", answer)
    monkeypatch.setattr(Workbook, "save", fail_first_save)
    with pytest.raises(SystemExit) as exit_info:
        cli.main()

    output = capsys.readouterr()
    assert exit_info.value.code == 0
    assert "Choose mode" in prompts[0] and "Choose mode" in prompts[1]
    assert "Fill in your suppliers" in prompts[2] and "Quantity" in prompts[3]
    assert len(prompts) == 4
    assert attempts == [expected, expected]
    assert existing.read_bytes() == initial_bytes
    assert set(tmp_path.iterdir()) == {existing, expected}
    opener.assert_called_once_with(expected.name)
    assert f"Could not save '{expected.name}': disk full" in output.out
    assert output.out.count("Template created:") == 1
    assert f"Loaded 2 supplier(s) from {expected.name}" in output.out


def test_template_save_reports_missing_folder(tmp_path):
    folder = tmp_path / "missing"

    with pytest.raises(OSError, match="Check folder permissions") as error:
        create_template(folder)

    assert str(folder / "quote_template_") in str(error.value)
    assert not folder.exists()
