"""Read-only presentation of a comparison snapshot."""

import re
from collections import defaultdict

from PySide6.QtCore import QRectF, Qt, QVariantAnimation
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFrame,
    QGraphicsDropShadowEffect,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QProgressBar,
    QSizePolicy,
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from quote_comparison.desktop_theme import GAP, GAP_SMALL

RIGHT = Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter
DASH = "—"


def label(text="", role=None, wrap=False):
    widget = QLabel(text)
    widget.setTextFormat(Qt.TextFormat.PlainText)
    if role:
        widget.setProperty("role", role)
    widget.setWordWrap(wrap)
    return widget


def panel(role="panel"):
    frame = QFrame()
    frame.setProperty("role", role)
    layout = QVBoxLayout(frame)
    layout.setContentsMargins(GAP, GAP, GAP, GAP)
    layout.setSpacing(GAP_SMALL)
    return frame, layout


def lift(widget, blur=22, drop=3, alpha=38):
    """Give a card a soft shadow so the page has depth."""
    shadow = QGraphicsDropShadowEffect(widget)
    shadow.setBlurRadius(blur)
    shadow.setOffset(0, drop)
    shadow.setColor(QColor(20, 30, 80, alpha))
    widget.setGraphicsEffect(shadow)
    return widget


def section(title, hint):
    """Group related settings under a short heading."""
    box = QWidget()
    layout = QVBoxLayout(box)
    layout.setContentsMargins(0, 0, 0, 0)
    layout.setSpacing(2)
    layout.addWidget(label(title, "heading"))
    layout.addWidget(label(hint, "muted", wrap=True))
    return box


def fill_table(table, headers, rows, numeric_columns, supplier_column):
    table.setColumnCount(len(headers))
    table.setHorizontalHeaderLabels(headers)
    table.setRowCount(len(rows))
    for row, values in enumerate(rows):
        for column, value in enumerate(values):
            item = QTableWidgetItem(str(value))
            item.setToolTip(str(value))
            if column in numeric_columns:
                item.setTextAlignment(RIGHT)
            table.setItem(row, column, item)

    for column in numeric_columns:
        table.horizontalHeaderItem(column).setTextAlignment(RIGHT)
    header = table.horizontalHeader()
    header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
    header.setSectionResizeMode(supplier_column, QHeaderView.ResizeMode.Stretch)
    header.setMinimumSectionSize(54)


def table_view(name):
    table = QTableWidget()
    table.setAccessibleName(name)
    table.verticalHeader().hide()
    table.setWordWrap(False)
    table.setShowGrid(False)
    table.horizontalHeader().setDefaultAlignment(
        Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
    )
    table.verticalHeader().setDefaultSectionSize(39)
    table.horizontalHeader().setDefaultSectionSize(95)
    table.setAlternatingRowColors(True)
    table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
    table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
    return table


def plain_name(name, offers):
    """Drop the "Row N:" prefix unless two offers share the supplier name."""
    match = re.fullmatch(r"Row \d+: (.+)", str(name))
    if match and sum(o["supplier"] == match.group(1) for o in offers) == 1:
        return match.group(1)
    return str(name)


def refresh_style(widget):
    widget.style().unpolish(widget)
    widget.style().polish(widget)
    widget.updateGeometry()


def notice(widget, text="", level="info"):
    # QSS padding is ignored by word-wrapped QLabels, so inset with real margins.
    widget.setContentsMargins(12, 9, 12, 9)
    widget.setText(text)
    widget.setProperty("level", level)
    refresh_style(widget)
    widget.setVisible(bool(text))


class RowOnlyDelegate(QStyledItemDelegate):
    """Read-only grids highlight the whole row, not a focused cell box."""

    def initStyleOption(self, option, index):
        super().initStyleOption(option, index)
        option.state &= ~QStyle.StateFlag.State_HasFocus


class EligibleDelegate(RowOnlyDelegate):
    """Rank badges and an in-cell cost bar so the table reads at a glance."""

    def __init__(self, table):
        super().__init__(table)
        self.colors = {}
        self.highest = 1.0
        self.lowest = 0.0

    def paint(self, painter, option, index):
        if not self.colors or index.column() not in (0, 2):
            super().paint(painter, option, index)
            return
        styled = QStyleOptionViewItem(option)
        self.initStyleOption(styled, index)
        text = styled.text
        styled.text = ""
        styled.widget.style().drawControl(
            QStyle.ControlElement.CE_ItemViewItem, styled, painter, styled.widget
        )
        painter.save()
        painter.setClipRect(styled.rect)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        if index.column() == 0:
            best = text == "1"
            size = 24
            badge = QRectF(0, 0, size, size)
            badge.moveCenter(QRectF(styled.rect).center())
            painter.setBrush(QColor(self.colors["success_bg" if best else "header"]))
            painter.drawEllipse(badge)
            painter.setPen(QColor(self.colors["success" if best else "text"]))
            font = painter.font()
            font.setBold(True)
            painter.setFont(font)
            painter.drawText(badge, Qt.AlignmentFlag.AlignCenter, text)
        else:
            try:
                ratio = float(text.replace(",", "")) / self.highest
            except (ValueError, ZeroDivisionError):
                ratio = 0.0
            lane = QRectF(styled.rect).adjusted(6, 9, -6, -9)
            fill = QRectF(lane)
            fill.setWidth(max(4.0, lane.width() * min(ratio, 1.0)))
            best = text and float(text.replace(",", "")) == self.lowest
            tint = QColor(self.colors["success" if best else "accent"])
            tint.setAlpha(60 if best else 38)
            painter.setBrush(tint)
            painter.drawRoundedRect(fill, 5, 5)
            painter.setPen(QColor(self.colors["text"]))
            painter.drawText(
                lane.adjusted(0, 0, -6, 0),
                Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
                text,
            )
        painter.restore()


class ResultsView(QFrame):
    """Keep result layout and presentation separate from session state."""

    def __init__(self):
        super().__init__()
        self.setObjectName("scrollBody")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(GAP, GAP, GAP, GAP)
        layout.setSpacing(GAP_SMALL)
        layout.addWidget(label("Results", "title"))
        self.conditions = label(role="muted", wrap=True)
        self.rates = label(role="muted", wrap=True)
        self.message = label(wrap=True)
        self.ties = label(wrap=True)
        for widget in (self.conditions, self.message, self.ties):
            layout.addWidget(widget)

        self.kpis = QGridLayout()
        self.kpis.setSpacing(GAP)
        self.cards = []
        kinds = (
            ("Best overall", "kpiBest", "heroMetric", "\u2605"),
            ("Cheapest", "stat", "metric", "\u25bc"),
            ("Fastest", "stat", "metric", "\u25d4"),
            ("Max Savings", "kpiSave", "heroMetric", "\u2198"),
        )
        for title, role, metric, glyph in kinds:
            card, contents = panel(role)
            head = QHBoxLayout()
            head.addWidget(label(title, "cardTitle"))
            head.addStretch()
            head.addWidget(label(glyph, "kpiIcon"))
            contents.addLayout(head)
            value, detail = (
                label(role=metric, wrap=True),
                label(role="muted", wrap=True),
            )
            contents.addWidget(value)
            contents.addWidget(detail)
            contents.addStretch()
            self.cards.append((card, value, detail))
            lift(card, 26, 4, 55 if role != "stat" else 38)
        layout.addLayout(self.kpis)

        self.tables = QGridLayout()
        self.tables.setSpacing(GAP)
        self.eligible = table_view("Eligible offers by rank")
        self.excluded = table_view("Excluded offers and reasons")
        self.eligible_delegate = EligibleDelegate(self.eligible)
        self.eligible.setItemDelegate(self.eligible_delegate)
        for table in (self.eligible, self.excluded):
            table.setProperty("readonly", True)
            table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
            table.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.eligible_panel, contents = panel()
        contents.setAlignment(Qt.AlignmentFlag.AlignTop)
        self.eligible_title = label("Eligible offers", "heading")
        self.eligible_count = label(role="chipOk")
        head = QHBoxLayout()
        head.addWidget(self.eligible_title)
        head.addWidget(self.eligible_count)
        head.addStretch()
        contents.addLayout(head)
        contents.addWidget(self.eligible)
        self.excluded_panel, contents = panel()
        contents.setAlignment(Qt.AlignmentFlag.AlignTop)
        self.excluded_title = label("Excluded", "heading")
        self.excluded_count = label(role="chipWarn")
        head = QHBoxLayout()
        head.addWidget(self.excluded_title)
        head.addWidget(self.excluded_count)
        head.addStretch()
        contents.addLayout(head)
        contents.addWidget(self.excluded)
        layout.addLayout(self.tables)
        layout.addWidget(self.rates)
        layout.addStretch()
        self.arrange(True)

    def arrange(self, wide):
        grid = self.kpis
        if wide:
            places = ((0, 0, 1), (0, 1, 1), (0, 2, 1), (0, 3, 1))
            weights = (5, 3, 3, 4)
        else:
            places = ((0, 0, 1), (1, 0, 1), (1, 1, 1), (0, 1, 1))
            weights = (1, 1, 0, 0)
        for (card, _, _), (row, column, span) in zip(self.cards, places):
            grid.addWidget(card, row, column, 1, span)
        for column in range(4):
            grid.setColumnStretch(
                column, weights[column] if column < len(weights) else 0
            )
        self.tables.addWidget(self.eligible_panel, 0, 0)
        self.tables.addWidget(self.excluded_panel, 0 if wide else 1, 1 if wide else 0)
        self.tables.setColumnStretch(0, 6)
        self.tables.setColumnStretch(1, 5 if wide else 0)

    def show_snapshot(self, snapshot):
        settings = snapshot.conditions
        checks = (
            f"Decision date {settings.decision_date}"
            if settings.decision_date
            else "Validity check off",
            f"Lead time up to {settings.max_lead_days} days"
            if settings.max_lead_days
            else "Lead time limit off",
        )
        self.conditions.setText(
            f"{settings.quantity:,} units  ·  {settings.priority} "
            f"(price {snapshot.price_weight}%, lead time {100 - snapshot.price_weight}%)"
            f"  ·  {checks[0]}  ·  {checks[1]}"
        )
        rates = [
            f"1 {code} = {rate:.12g} KWD"
            for code, rate in snapshot.rates.items()
            if code != "KWD"
        ]
        self.rates.setText(
            "Exchange rates used: "
            + ("  ·  ".join(rates) if rates else "No conversion needed")
            + f"  ·  {snapshot.report_format.value} Excel report"
        )
        eligible = [offer for offer in snapshot.offers if offer["status"] == "Eligible"]
        excluded = [offer for offer in snapshot.offers if offer["status"] != "Eligible"]
        self._show_summary(snapshot.summary, eligible)
        self._show_tables(eligible, excluded)

    def set_stale(self, stale):
        notice(
            self.message,
            "Compare again before exporting. The results below use the previous inputs."
            if stale
            else self._outcome,
            "warning" if stale else "info",
        )

    def _show_summary(self, summary, eligible):
        count = len(eligible)
        self._outcome = str(summary.get("Outcome", ""))
        for card, _, _ in self.cards:
            card.setVisible(count > 1)
        if count > 1:
            days = summary["Shortest Lead Time (Days)"]
            best_score = summary["Best Score"]
            winners = [offer for offer in eligible if offer["score"] == best_score]
            best_name = summary["Best Overall"]
            best_detail = f"Score {best_score:.1f}"
            if len(winners) == 1:
                best = winners[0]
                if sum(item["supplier"] == best["supplier"] for item in eligible) == 1:
                    best_name = best["supplier"]
                lead = best["lead_time_days"]
                duration = f"{lead} {'day' if lead == 1 else 'days'}"
                best_detail = (
                    f"{best['total_cost']:,.3f} KWD  ·  {duration}  ·  {best_detail}"
                )
            values = (
                (best_name, best_detail),
                (
                    plain_name(summary["Cheapest"], eligible),
                    f"{summary['Lowest Total Cost (KWD)']:,.3f} KWD",
                ),
                (
                    plain_name(summary["Fastest"], eligible),
                    f"{days} {'day' if days == 1 else 'days'}",
                ),
                (
                    f"{summary['Max Savings vs. Highest (KWD)']:,.3f} KWD",
                    "Against the highest eligible offer",
                ),
            )
            for (_, value, detail), (headline, caption) in zip(self.cards, values):
                value.setText(str(headline))
                detail.setText(caption)

    def _show_tables(self, eligible, excluded):
        self.eligible_panel.setVisible(bool(eligible))
        self.eligible_title.setText("Eligible offers")
        self.eligible_count.setText(str(len(eligible)))
        self.excluded_panel.setVisible(bool(excluded))
        self.excluded_title.setText("Excluded")
        self.excluded_count.setText(str(len(excluded)))

        ranked = [
            (
                offer["rank"] or DASH,
                offer["supplier"],
                f"{offer['total_cost']:,.3f}",
                offer["lead_time_days"],
                DASH if offer["score"] is None else "",
            )
            for offer in eligible
        ]
        fill_table(
            self.eligible,
            ("Rank", "Supplier", "Total KWD", "Days", "Score"),
            ranked,
            (0, 2, 3, 4),
            1,
        )
        totals = [float(offer["total_cost"]) for offer in eligible]
        self.eligible_delegate.highest = max(totals, default=1.0) or 1.0
        self.eligible_delegate.lowest = round(min(totals, default=0.0), 3)
        for column, width in ((0, 64), (2, 120), (3, 60), (4, 112)):
            self.eligible.setColumnWidth(column, width)
        self.eligible.horizontalHeaderItem(4).setTextAlignment(
            Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
        )

        ties = defaultdict(list)
        for row, offer in enumerate(eligible):
            valid = offer.get("valid_until")
            self.eligible.item(row, 1).setToolTip(
                f"{offer['supplier']}\n{offer['currency']} · Valid until {valid or 'not given'}"
            )
            score = offer["score"]
            if score is None:
                continue
            ties[score].append(str(offer["supplier"]))
            bar = QProgressBar()
            bar.setRange(0, 1000)
            target = round(score * 10)
            bar.setValue(target)
            bar.setTextVisible(False)
            grow = QVariantAnimation(bar)
            grow.setDuration(550)
            grow.setStartValue(0)
            grow.setEndValue(target)
            grow.valueChanged.connect(bar.setValue)
            grow.start()
            score_widget = QWidget()
            score_layout = QVBoxLayout(score_widget)
            score_layout.setContentsMargins(GAP_SMALL, 0, GAP_SMALL, 2)
            score_layout.setSpacing(1)
            score_layout.addWidget(label(f"{score:.1f}"))
            score_layout.addWidget(bar)
            self.eligible.item(row, 4).setData(
                Qt.ItemDataRole.AccessibleTextRole, f"{score:.1f}"
            )
            self.eligible.item(row, 4).setData(
                Qt.ItemDataRole.AccessibleDescriptionRole,
                f"Score {score:.1f} out of 100",
            )
            self.eligible.setCellWidget(row, 4, score_widget)
        notice(
            self.ties,
            "\n".join(
                f"Score tie ({score:.1f}): {', '.join(names)}."
                for score, names in ties.items()
                if len(names) > 1
            ),
        )
        if eligible:
            self.eligible.selectRow(0)

        has_excel_rows = any(offer.get("excel_row") for offer in excluded)
        headers = (
            ("Supplier", "Row", "Total KWD", "Status and reason")
            if has_excel_rows
            else (
                "Supplier",
                "Total KWD",
                "Status and reason",
            )
        )
        status_col = len(headers) - 1
        total_col = status_col - 1
        rejected = [
            (offer["supplier"],)
            + ((offer.get("excel_row") or DASH,) if has_excel_rows else ())
            + (f"{offer['total_cost']:,.3f}", "")
            for offer in excluded
        ]
        fill_table(
            self.excluded,
            headers,
            rejected,
            (1, total_col) if has_excel_rows else (total_col,),
            status_col,
        )
        self.excluded.setColumnWidth(0, 95)
        self.excluded.setColumnWidth(total_col, 86)
        if has_excel_rows:
            self.excluded.setColumnWidth(1, 54)
        for row, offer in enumerate(excluded):
            status, reason = offer["status"], offer["reasons"]
            details = f"{status}: {reason}"
            item = self.excluded.item(row, status_col)
            item.setToolTip(details)
            item.setData(Qt.ItemDataRole.AccessibleTextRole, details)
            item.setData(Qt.ItemDataRole.AccessibleDescriptionRole, details)
            card = QWidget()
            card.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
            card.setToolTip(details)
            box = QVBoxLayout(card)
            box.setContentsMargins(GAP_SMALL, 5, GAP_SMALL, 5)
            box.setSpacing(2)
            role = "statusWarn" if status in {"Late", "Unconfirmed"} else "statusError"
            box.addWidget(label(status, role), 0, Qt.AlignmentFlag.AlignLeft)
            box.addWidget(label(reason, "muted", wrap=True), 1)
            self.excluded.setCellWidget(row, status_col, card)
            self.excluded.setRowHeight(row, 83 if " / " not in status else 109)
        if excluded:
            self.excluded.selectRow(0)
        for table in (self.eligible, self.excluded):
            visible_rows = min(table.rowCount(), 6)
            table.setFixedHeight(
                table.horizontalHeader().sizeHint().height()
                + sum(table.rowHeight(row) for row in range(visible_rows))
                + 10
            )

    def color_statuses(self, colors):
        self.eligible_delegate.colors = colors
        self.excluded.viewport().update()
        self.eligible.viewport().update()
