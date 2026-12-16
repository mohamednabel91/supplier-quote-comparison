# =============================================================================
# Project     : Supplier Quote Comparison
# File        : pdf_report.py
# Description : Builds a read-only PDF report of a comparison for approval.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Builds a read-only PDF report of a comparison for approval.

Values only, no formulas. Does not import Qt, so the terminal can use it too.
"""

from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from fpdf import FPDF, FontFace

from quote_comparison import __version__, eligibility, workbook_io
from quote_comparison.config import BASE_CURRENCY, RATE_DECIMALS
from quote_comparison.palette import THEMES

TITLE = "Supplier Quote Comparison"
FONTS = Path(__file__).resolve().parent / "assets" / "fonts"
COLORS = THEMES["light"]
DASH = "—"
MARGIN = 12  # mm
GAP = 5  # mm
TABLE_HEADERS = (
    "Rank",
    "Supplier",
    "Currency",
    "Unit Price",
    "Delivery Cost",
    f"Rate to {BASE_CURRENCY}",
    "Lead Time (Days)",
    f"Total Cost ({BASE_CURRENCY})",
    "Score",
)


@dataclass(frozen=True)
class ReportData:
    """One plain shape for every caller: the desktop and the terminal."""

    quantity: int
    priority: str
    price_weight: int
    decision_date: date | None
    max_lead_days: int | None
    offers: tuple[dict, ...]  # eligible offers by rank, then excluded ones
    rates: dict[str, float]
    summary: dict[str, str | int | float]

    @property
    def eligible(self):
        return [offer for offer in self.offers if offer["status"] == "Eligible"]

    @property
    def excluded(self):
        return [offer for offer in self.offers if offer["status"] != "Eligible"]


def report_data(source):
    """Convert a ComparisonSnapshot or an EligibilityResult to ReportData."""
    if isinstance(source, ReportData):
        return source
    if isinstance(source, eligibility.EligibilityResult):
        return ReportData(
            source.quantity,
            source.priority,
            source.price_weight,
            source.decision_date,
            source.max_lead_days,
            tuple(dict(offer) for offer in source.offers),
            dict(source.rates),
            dict(source.summary),
        )
    conditions = getattr(source, "conditions", None)
    if conditions is not None:  # desktop ComparisonSnapshot
        return ReportData(
            conditions.quantity,
            conditions.priority,
            source.price_weight,
            conditions.decision_date,
            conditions.max_lead_days,
            tuple(dict(offer) for offer in source.offers),
            dict(source.rates),
            dict(source.summary),
        )
    raise TypeError(f"Cannot build a PDF report from {type(source).__name__}")


def from_sorted_quotes(sorted_quotes, qty, priority, price_weight, *, quotes):
    """ReportData for the terminal's comparison without eligibility checks.

    sorted_quotes are already scored and sorted by rank; quotes are the same
    dicts in input order, which gives each offer its Row number. Nothing is
    recalculated except the summary, from the same function the checks use.
    """
    input_rows = {id(quote): row for row, quote in enumerate(quotes, start=1)}
    offers = []
    for rank, quote in enumerate(sorted_quotes, start=1):
        offer = dict(quote)
        # Same rule as evaluate_eligibility: keep an Excel row, else input order
        offer.setdefault("source_row", input_rows[id(quote)])
        offer["rank"] = rank
        offer["status"] = "Eligible"
        offer["reasons"] = ""
        offers.append(offer)
    rates = {}
    for offer in offers:
        rates.setdefault(offer.get("currency", BASE_CURRENCY), offer.get("rate", 1.0))
    return ReportData(
        qty,
        priority,
        price_weight,
        None,
        None,
        tuple(offers),
        rates,
        dict(eligibility.summarize_eligibility(offers)),
    )


def _rgb(name):
    value = COLORS[name].lstrip("#")
    return tuple(int(value[index : index + 2], 16) for index in (0, 2, 4))


def _money(value):
    return f"{value:,.3f}"


def _days(value):
    return f"{value:,} {'day' if value == 1 else 'days'}"


def summary_cards(data):
    """The four Results cards of the desktop app, from the existing summary."""
    summary, eligible = data.summary, data.eligible
    if "Best Score" not in summary:
        return []
    best_score = summary["Best Score"]
    best_detail = f"Score {best_score:.1f}"
    winners = [offer for offer in eligible if offer["score"] == best_score]
    if len(winners) == 1:
        best = winners[0]
        best_detail = (
            f"{_money(best['total_cost'])} {BASE_CURRENCY}  ·  "
            f"{_days(best['lead_time_days'])}  ·  {best_detail}"
        )
    return [
        (
            "Best overall",
            eligibility.plain_name(summary["Best Overall"], eligible),
            best_detail,
        ),
        (
            "Cheapest",
            eligibility.plain_name(summary["Cheapest"], eligible),
            f"{_money(summary['Lowest Total Cost (KWD)'])} {BASE_CURRENCY}",
        ),
        (
            "Fastest",
            eligibility.plain_name(summary["Fastest"], eligible),
            _days(summary["Shortest Lead Time (Days)"]),
        ),
        (
            "Max savings",
            f"{_money(summary['Max Savings vs. Highest (KWD)'])} {BASE_CURRENCY}",
            "Against the highest eligible offer",
        ),
    ]


class _ReportPDF(FPDF):
    def footer(self):
        self.set_y(-MARGIN + 2)
        self.set_font("NotoSans", size=8)
        self.set_text_color(*_rgb("muted"))
        width = self.epw / 2
        self.cell(width, 5, f"Generated by {TITLE} v{__version__}")
        self.cell(width, 5, f"Page {self.page_no()} of {{nb}}", align="R")


def _new_document(created_at):
    pdf = _ReportPDF(orientation="landscape", unit="mm", format="A4")
    pdf.set_margins(MARGIN, MARGIN, MARGIN)
    pdf.set_auto_page_break(True, margin=MARGIN + 4)
    for family, file_stem in (
        ("NotoSans", "NotoSans"),
        ("NotoArabic", "NotoSansArabic"),
    ):
        pdf.add_font(family, "", FONTS / f"{file_stem}-Regular.ttf")
        pdf.add_font(family, "B", FONTS / f"{file_stem}-Bold.ttf")
    pdf.set_font("NotoSans", size=10)
    # Arabic names: take the glyphs from Noto Sans Arabic, joined and right-to-left
    pdf.set_fallback_fonts(["NotoArabic"])
    pdf.set_text_shaping(True)
    pdf.set_title(TITLE)
    pdf.set_creator(f"{TITLE} v{__version__}")
    pdf.set_creation_date(created_at)
    pdf.add_page()
    return pdf


def _heading(pdf, text):
    pdf.ln(GAP - 2)
    if pdf.will_page_break(20):  # keep a heading with the first rows below it
        pdf.add_page()
    pdf.set_font("NotoSans", "B", 11)
    pdf.set_text_color(*_rgb("accent"))
    pdf.cell(0, 7, text, new_x="LMARGIN", new_y="NEXT")
    pdf.set_text_color(*_rgb("text"))


def _draw_header(pdf, created_at):
    pdf.set_font("NotoSans", "B", 16)
    pdf.set_text_color(*_rgb("accent"))
    pdf.cell(pdf.epw * 0.6, 9, TITLE)
    pdf.set_font("NotoSans", size=9)
    pdf.set_text_color(*_rgb("muted"))
    pdf.cell(
        0,
        9,
        f"Created {created_at:%Y-%m-%d %H:%M}  ·  Version {__version__}",
        align="R",
        new_x="LMARGIN",
        new_y="NEXT",
    )
    pdf.set_draw_color(*_rgb("accent"))
    pdf.set_line_width(0.5)
    pdf.line(MARGIN, pdf.get_y() + 1, MARGIN + pdf.epw, pdf.get_y() + 1)
    pdf.ln(2)


def _draw_conditions(pdf, data):
    pairs = [
        ("Quantity", f"{data.quantity:,}"),
        (
            "Priority",
            (
                f"{data.priority} (price {data.price_weight}%, "
                f"lead time {100 - data.price_weight}%)"
            ),
        ),
    ]
    if data.decision_date is not None:
        pairs.append(("Decision date", data.decision_date.isoformat()))
    if data.max_lead_days is not None:
        pairs.append(("Maximum lead time", _days(data.max_lead_days)))
    _heading(pdf, "Conditions")
    pdf.set_font("NotoSans", size=10)
    with pdf.table(
        borders_layout="NONE",
        headings_style=FontFace(size_pt=8, color=_rgb("muted")),
        line_height=5,
        padding=(0, 2),
        text_align="LEFT",
        align="LEFT",
        col_widths=(1, 3, 1.4, 1.4)[: len(pairs)],
        width=min(pdf.epw, 45 * len(pairs) + 40),
    ) as table:
        table.row([label for label, _ in pairs])
        values = table.row(style=FontFace(emphasis="BOLD"))
        for _, value in pairs:
            values.cell(value)


def _draw_summary(pdf, data):
    _heading(pdf, "Summary")
    cards = summary_cards(data)
    if not cards:
        pdf.set_font("NotoSans", size=10)
        lines = [str(data.summary.get("Outcome", ""))]
        if "Eligible Offer" in data.summary:
            offer = eligibility.plain_name(
                data.summary["Eligible Offer"], data.eligible
            )
            cost = _money(data.summary["Eligible Cost (KWD)"])
            lines.append(f"Eligible offer: {offer} ({cost} {BASE_CURRENCY})")
        pdf.multi_cell(0, 6, "\n".join(lines), new_x="LMARGIN", new_y="NEXT")
        return

    styles = (
        ("ribbon", "on_rail", "rail_muted"),  # best overall, like the desktop card
        ("surface", "text", "muted"),
        ("surface", "text", "muted"),
        ("ok", "on_rail", "rail_muted"),  # max savings
    )
    width = (pdf.epw - 3 * GAP) / 4
    pad = 3
    inner = width - 2 * pad

    def text_height(text, size, style=""):
        pdf.set_font("NotoSans", style, size)
        return pdf.multi_cell(inner, size * 0.5, text, dry_run=True, output="HEIGHT")

    height = (
        2 * pad
        + max(
            text_height(title, 8, "B")
            + text_height(value, 13, "B")
            + text_height(detail, 8)
            for title, value, detail in cards
        )
        + 2
    )
    if pdf.will_page_break(height):
        pdf.add_page()
    top = pdf.get_y()
    for index, ((title, value, detail), (fill, ink, caption)) in enumerate(
        zip(cards, styles, strict=True)
    ):
        left = MARGIN + index * (width + GAP)
        pdf.set_fill_color(*_rgb(fill))
        pdf.set_draw_color(*_rgb("line"))
        pdf.set_line_width(0.2)
        pdf.rect(
            left,
            top,
            width,
            height,
            style="DF" if fill == "surface" else "F",
            round_corners=True,
            corner_radius=2.5,
        )
        pdf.set_xy(left + pad, top + pad)
        for text, size, style, color in (
            (title, 8, "B", caption),
            (value, 13, "B", ink),
            (detail, 8, "", caption),
        ):
            pdf.set_font("NotoSans", style, size)
            pdf.set_text_color(*_rgb(color))
            pdf.multi_cell(inner, size * 0.5, text, new_x="LEFT", new_y="NEXT")
            if text is value:
                pdf.set_y(pdf.get_y() + 1)
                pdf.set_x(left + pad)
    pdf.set_text_color(*_rgb("text"))
    pdf.set_fill_color(255, 255, 255)  # tables fill the unstriped rows with this
    pdf.set_xy(MARGIN, top + height)


def _table(pdf, col_widths, text_align):
    return pdf.table(
        col_widths=col_widths,
        text_align=text_align,
        line_height=5,
        padding=(1, 2),
        repeat_headings=1,
        borders_layout="HORIZONTAL_LINES",
        headings_style=FontFace(
            emphasis="BOLD", size_pt=9, color=_rgb("text"), fill_color=_rgb("header")
        ),
        cell_fill_color=_rgb("stripe"),
        cell_fill_mode="ROWS",
        first_row_as_headings=True,
    )


def _draw_ranked(pdf, data):
    eligible = data.eligible
    _heading(pdf, f"Eligible offers by rank ({len(eligible)})")
    if not eligible:
        pdf.set_font("NotoSans", size=10)
        pdf.cell(0, 6, "No eligible offers.", new_x="LMARGIN", new_y="NEXT")
        return
    pdf.set_font("NotoSans", size=9)
    pdf.set_draw_color(*_rgb("line"))
    pdf.set_line_width(0.2)
    best = FontFace(emphasis="BOLD", fill_color=_rgb("success_bg"))
    with _table(
        pdf,
        (7, 28, 9, 11, 11, 11, 13, 13, 8),
        (
            "CENTER",
            "LEFT",
            "CENTER",
            "RIGHT",
            "RIGHT",
            "RIGHT",
            "RIGHT",
            "RIGHT",
            "RIGHT",
        ),
    ) as table:
        table.row(TABLE_HEADERS)
        for offer in eligible:
            currency = offer.get("currency", BASE_CURRENCY)
            rate = data.rates.get(currency, offer.get("rate", 1.0))
            score = offer.get("score")
            table.row(
                (
                    DASH if offer.get("rank") is None else str(offer["rank"]),
                    str(offer["supplier"]),
                    currency,
                    _money(offer["unit_price"]),
                    _money(offer["delivery_cost"]),
                    f"{rate:,.{RATE_DECIMALS}f}",
                    f"{offer['lead_time_days']:,}",
                    _money(offer["total_cost"]),
                    DASH if score is None else f"{score:.1f}",
                ),
                style=best if offer.get("rank") == 1 else None,
            )


def _draw_excluded(pdf, data):
    excluded = data.excluded
    if not excluded:
        return
    _heading(pdf, f"Excluded offers ({len(excluded)})")
    pdf.set_font("NotoSans", size=9)
    with _table(pdf, (26, 15, 17, 72), ("LEFT", "LEFT", "RIGHT", "LEFT")) as table:
        table.row(("Supplier", "Status", f"Total Cost ({BASE_CURRENCY})", "Reasons"))
        for offer in excluded:
            table.row(
                (
                    str(offer["supplier"]),
                    offer["status"],
                    _money(offer["total_cost"]),
                    "\n".join(offer["reasons"].split("; ")),
                )
            )


def _draw_rates(pdf, data):
    foreign = sorted(code for code in data.rates if code != BASE_CURRENCY)
    if not foreign:
        return
    if pdf.will_page_break(GAP + 5 + 7 * (len(foreign) + 1)):
        pdf.add_page()  # a short table reads better on one page
    _heading(pdf, "Exchange rates used")
    pdf.set_font("NotoSans", size=9)
    with pdf.table(
        width=90,
        align="LEFT",
        col_widths=(1, 2),
        text_align=("LEFT", "RIGHT"),
        line_height=5,
        padding=(1, 2),
        cell_fill_color=_rgb("stripe"),
        cell_fill_mode="ROWS",
        borders_layout="HORIZONTAL_LINES",
        headings_style=FontFace(
            emphasis="BOLD", size_pt=9, color=_rgb("text"), fill_color=_rgb("header")
        ),
    ) as table:
        table.row(("Currency", f"{BASE_CURRENCY} per 1 unit"))
        for code in foreign:
            table.row((code, f"{data.rates[code]:,.{RATE_DECIMALS}f}"))


def build_pdf_report(snapshot_like, *, created_at=None):
    """Return the PDF bytes for a snapshot, an eligibility result or ReportData."""
    data = report_data(snapshot_like)
    created_at = created_at or datetime.now().replace(microsecond=0)
    pdf = _new_document(created_at)
    pdf.set_text_color(*_rgb("text"))
    pdf.set_fill_color(255, 255, 255)
    _draw_header(pdf, created_at)
    _draw_conditions(pdf, data)
    _draw_summary(pdf, data)
    _draw_ranked(pdf, data)
    _draw_excluded(pdf, data)
    _draw_rates(pdf, data)
    return bytes(pdf.output())


class _PdfFile:
    """Lets the workbook saver write PDF bytes with the same safety rules."""

    def __init__(self, content):
        self.content = content

    def save(self, stream):
        stream.write(self.content)


def save_pdf(content, filename, *, unique=True):
    """Reserve a new file and write the PDF; never overwrite an existing one."""
    return workbook_io._save_workbook(_PdfFile(content), filename, unique=unique)


def export_to_pdf(source):
    """Terminal export: timestamped name, numeric suffix on collision, then open."""
    created_at = datetime.now().replace(microsecond=0)
    content = build_pdf_report(source, created_at=created_at)
    filename = save_pdf(content, f"quote_comparison_{created_at:%Y%m%d_%H%M%S}.pdf")
    workbook_io.open_workbook(filename)
    print(f"\n✅ PDF report saved: {filename}")
    return filename
