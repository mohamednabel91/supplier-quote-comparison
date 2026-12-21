"""Commercial quote editor and read-only comparison matrix."""

from html import escape
from unicodedata import category

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QAbstractItemView,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QVBoxLayout,
)

from quote_comparison.commercial_matrix import (
    COMMERCIAL_COLUMNS,
    build_commercial_matrix,
)
from quote_comparison.desktop_results import DASH, fill_table, label, notice, table_view
from quote_comparison.desktop_theme import CONTROL_HEIGHT, GAP, GAP_SMALL

MAX_COMMERCIAL_LENGTH = 32_767


def clean_commercial_text(value):
    """Keep Excel-compatible text, including tabs and line breaks."""
    value = value.replace("\x0b", "\n").replace("\x0c", "\n")
    return "".join(char for char in value if char in "\n\t" or category(char) != "Cc")


class CommercialNotesEdit(QPlainTextEdit):
    def insertFromMimeData(self, source):
        if source.hasText():
            # Qt normalizes carriage returns when inserting plain text.
            self.insertPlainText(clean_commercial_text(source.text()))
        else:
            super().insertFromMimeData(source)


class CommercialTermsDialog(QDialog):
    """Edit the optional terms of a single quote, committing only on Save."""

    def __init__(self, quote, row, parent=None):
        super().__init__(parent)
        self.setObjectName("commercialTerms")
        self.setWindowTitle(f"Commercial terms · Quote {row + 1}")
        self.setModal(True)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(GAP, GAP, GAP, GAP)
        layout.setSpacing(GAP_SMALL)
        supplier = label(quote.supplier or "Unnamed supplier", "heading", wrap=True)
        supplier.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        supplier.setToolTip(f"<qt>{escape(supplier.text())}</qt>")
        layout.addWidget(supplier)
        layout.addWidget(
            label(
                f"All fields are optional and do not affect scoring. "
                f"Maximum {MAX_COMMERCIAL_LENGTH:,} characters per field.",
                "muted",
                wrap=True,
            )
        )
        form = QFormLayout()
        form.setSpacing(GAP_SMALL)
        form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        form.setRowWrapPolicy(QFormLayout.RowWrapPolicy.WrapLongRows)
        self.fields = {}
        for key, heading in COMMERCIAL_COLUMNS:
            value = getattr(quote, key) or ""
            if key == "notes":
                field = CommercialNotesEdit(clean_commercial_text(value))
                field.setMinimumHeight(CONTROL_HEIGHT * 2)
                field.setMaximumHeight(CONTROL_HEIGHT * 3)
            else:
                field = QLineEdit()
                # Validate on Save instead of silently truncating pasted text.
                field.setMaxLength(2_147_483_647)
                field.setText(value)
            field.setAccessibleName(heading)
            caption = label(heading, "fieldLabel", wrap=True)
            caption.setBuddy(field)
            form.addRow(caption, field)
            self.fields[key] = field
        layout.addLayout(form)
        self.error = label(wrap=True)
        self.error.hide()
        layout.addWidget(self.error)
        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save
            | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Save).setProperty(
            "role", "primary"
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.fields["quote_reference"].setFocus()

    def values(self):
        values = {}
        for key, field in self.fields.items():
            value = clean_commercial_text(
                field.toPlainText() if key == "notes" else field.text()
            )
            values[key] = value if value.strip() else ""
        return values

    def accept(self):
        for key, value in self.values().items():
            if len(value) > MAX_COMMERCIAL_LENGTH:
                field = self.fields[key]
                notice(
                    self.error,
                    f"{field.accessibleName()} has {len(value):,} characters. "
                    f"Shorten it to {MAX_COMMERCIAL_LENGTH:,} or fewer before saving.",
                    "error",
                )
                field.setFocus()
                return
        super().accept()


class CommercialMatrixView(QFrame):
    """Show the commercial terms of every evaluated offer, in result order."""

    def __init__(self):
        super().__init__()
        self.setProperty("role", "panel")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(GAP, GAP, GAP, GAP)
        layout.setSpacing(GAP_SMALL)
        head = QHBoxLayout()
        head.addWidget(label("Commercial comparison", "heading", wrap=True), 1)
        self.export_button = QPushButton("Export Matrix")
        self.export_button.setAccessibleName("Export commercial matrix to Excel")
        self.export_button.setEnabled(False)
        head.addWidget(self.export_button)
        layout.addLayout(head)
        layout.addWidget(
            label(
                "All offers, including excluded quotes. Scroll across for terms; "
                "hover over a cell to read its full value. — means not provided or unavailable.",
                "muted",
                wrap=True,
            )
        )
        self.table = table_view("Commercial comparison matrix")
        self.table.setProperty("readonly", True)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setHorizontalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.table.setTextElideMode(Qt.TextElideMode.ElideRight)
        layout.addWidget(self.table)

    def show_snapshot(self, snapshot):
        rows = build_commercial_matrix(snapshot)
        values = [
            (
                row["source_row"],
                row["supplier"],
                row["rank"] or DASH,
                f"{row['total_cost']:,.3f}",
                row["status"],
                row["payment_terms"] or DASH,
                row["delivery_terms"] or DASH,
                row["warranty"] or DASH,
                row["quote_reference"] or DASH,
                row["notes"] or DASH,
                f"{row['unit_price']:,.3f}",
                row["currency"],
            )
            for row in rows
        ]
        fill_table(
            self.table,
            (
                "Input row",
                "Supplier",
                "Rank",
                "Total KWD",
                "Status",
                "Payment terms",
                "Incoterms",
                "Warranty",
                "Quote reference",
                "Notes / exclusions",
                "Unit price",
                "Currency",
            ),
            values,
            (0, 2, 3, 10),
            1,
        )
        self.table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Interactive
        )
        for column, width in enumerate(
            (88, 132, 64, 112, 128, 156, 128, 128, 144, 176, 112, 96)
        ):
            self.table.setColumnWidth(column, width)
        for row, record in enumerate(values):
            for column, value in enumerate(record):
                full_text = escape(str(value)).replace("\n", "<br>")
                self.table.item(row, column).setToolTip(f"<qt>{full_text}</qt>")
        self.table.setFixedHeight(
            self.table.horizontalHeader().sizeHint().height()
            + sum(self.table.rowHeight(row) for row in range(min(len(rows), 6)))
            + self.table.horizontalScrollBar().sizeHint().height()
            + GAP_SMALL
        )
