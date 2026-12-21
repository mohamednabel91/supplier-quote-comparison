"""Checks commercial matrix data and the separate Excel export."""

from decimal import Decimal

import pytest
from openpyxl import load_workbook

from quote_comparison.commercial_matrix import build_commercial_matrix
from quote_comparison.desktop import ComparisonSession, Conditions, InputError, Quote


@pytest.fixture
def session():
    comparison = ComparisonSession()
    comparison.set_quotes(
        (
            Quote(
                "Synthetic A",
                "0.900",
                0,
                7,
                source_row=12,
                quote_reference="A-12",
                notes="Installation excluded",
            ),
            Quote(
                "Synthetic A",
                "2.001",
                0,
                2,
                "USD",
                source_row=8,
                quote_reference="A-08",
                payment_terms="30 days",
                delivery_terms="EXW",
                warranty="12 months",
                notes="=Quoted terms",
            ),
            Quote("Synthetic B", "1.000", 0, 2, source_row=2),
        )
    )
    comparison.set_conditions(Conditions(max_lead_days=5))
    comparison.set_rates({"USD": "0.5"})
    comparison.compare()
    return comparison


def test_matrix_keeps_commercial_terms_with_each_evaluated_offer(session):
    rows = build_commercial_matrix(session.snapshot)
    assert [row["source_row"] for row in rows] == [2, 8, 12]
    assert [row["supplier"] for row in rows] == [
        "Synthetic B",
        "Synthetic A",
        "Synthetic A",
    ]
    assert [row["quote_reference"] for row in rows] == ["", "A-08", "A-12"]
    assert rows[1]["payment_terms"] == "30 days"
    assert rows[1]["delivery_terms"] == "EXW"
    assert rows[1]["warranty"] == "12 months"
    assert rows[1]["notes"] == "=Quoted terms"
    assert rows[2]["notes"] == "Installation excluded"
    assert all(
        rows[0][key] == ""
        for key in (
            "quote_reference",
            "payment_terms",
            "delivery_terms",
            "warranty",
            "notes",
        )
    )
    assert [row["rank"] for row in rows] == [1, 2, None]
    assert [row["status"] for row in rows] == ["Eligible", "Eligible", "Late"]
    assert [row["total_cost"] for row in rows] == [
        Decimal("1.000"),
        Decimal("1.001"),
        Decimal("0.900"),
    ]
    assert rows[1]["unit_price"] == Decimal("2.001")
    assert all(isinstance(row["total_cost"], Decimal) for row in rows)
    for row, offer in zip(rows, session.snapshot.offers, strict=True):
        assert row["total_cost"] == offer["total_cost"]
        assert row["rank"] == offer["rank"]


def test_export_commercial_matrix_values_and_safe_save(session, tmp_path):
    path = tmp_path / "quote-comparison-commercial-matrix.xlsx"
    assert session.export_commercial_matrix(path) == path
    workbook = load_workbook(path)
    try:
        assert workbook.sheetnames == ["Commercial Matrix"]
        sheet = workbook.active
        assert tuple(cell.value for cell in sheet[1]) == (
            "Input Row",
            "Supplier",
            "Unit Price",
            "Currency",
            "Total Cost (KWD)",
            "Rank",
            "Status",
            "Quote Reference",
            "Payment Terms",
            "Delivery Terms (Incoterms)",
            "Warranty",
            "Notes / Exclusions",
        )
        assert list(sheet.values)[1:] == [
            (
                2,
                "Synthetic B",
                1,
                "KWD",
                1,
                1,
                "Eligible",
                None,
                None,
                None,
                None,
                None,
            ),
            (
                8,
                "Synthetic A",
                2.001,
                "USD",
                1.001,
                2,
                "Eligible",
                "A-08",
                "30 days",
                "EXW",
                "12 months",
                "=Quoted terms",
            ),
            (
                12,
                "Synthetic A",
                0.9,
                "KWD",
                0.9,
                None,
                "Late",
                "A-12",
                None,
                None,
                None,
                "Installation excluded",
            ),
        ]
        assert sheet["L3"].data_type == "s"
        assert all(sheet[f"E{row}"].number_format == "0.000" for row in (2, 3, 4))
    finally:
        workbook.close()

    previous = path.read_bytes()
    with pytest.raises(FileExistsError):
        session.export_commercial_matrix(path)
    assert path.read_bytes() == previous
    with pytest.raises(InputError):
        session.export_commercial_matrix(tmp_path / "matrix.pdf")


@pytest.mark.parametrize(
    "maximum, statuses", [(1, ["Late", "Late"]), (2, ["Eligible", "Late"])]
)
def test_matrix_has_unranked_rows_with_fewer_than_two_eligible(
    maximum, statuses, tmp_path
):
    session = ComparisonSession()
    session.set_quotes((Quote("Synthetic A", 1, 0, 2), Quote("Synthetic B", 2, 0, 3)))
    session.set_conditions(Conditions(max_lead_days=maximum))
    snapshot = session.compare()
    rows = build_commercial_matrix(snapshot)
    assert [row["status"] for row in rows] == statuses
    assert all(row["rank"] is None for row in rows)
    path = session.export_commercial_matrix(tmp_path / "matrix.xlsx")
    workbook = load_workbook(path)
    try:
        assert workbook.active["F2"].value is None
        assert workbook.active["F3"].value is None
    finally:
        workbook.close()
