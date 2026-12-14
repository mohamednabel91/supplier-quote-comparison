"""Editors for quote currency and whole-number settings."""

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QAbstractSpinBox,
    QComboBox,
    QCompleter,
    QHBoxLayout,
    QListView,
    QPushButton,
    QSpinBox,
    QStyledItemDelegate,
    QWidget,
)

from quote_comparison.config import COMMON_CURRENCIES
from quote_comparison.desktop_theme import CONTROL_HEIGHT, GAP_SMALL

CURRENCY_NAMES = {
    "KWD": "Kuwaiti dinar",
    "USD": "US dollar",
    "EUR": "Euro",
    "GBP": "British pound",
    "SAR": "Saudi riyal",
    "AED": "UAE dirham",
    "QAR": "Qatari riyal",
    "BHD": "Bahraini dinar",
    "OMR": "Omani rial",
    "CNY": "Chinese yuan",
}


def numeric_input(name, minimum, maximum, value):
    control = QWidget()
    row = QHBoxLayout(control)
    row.setContentsMargins(0, 0, 0, 0)
    row.setSpacing(GAP_SMALL)
    field = QSpinBox()
    field.setAccessibleName(name)
    field.setRange(minimum, maximum)
    field.setValue(value)
    field.setButtonSymbols(QAbstractSpinBox.ButtonSymbols.NoButtons)
    row.addWidget(field, 1)
    decrease = QPushButton("−")
    increase = QPushButton("+")
    for button, action in ((decrease, "Decrease"), (increase, "Increase")):
        button.setMinimumWidth(CONTROL_HEIGHT)
        button.setProperty("role", "stepper")
        button.setAccessibleName(f"{action} {name.lower()}")
        row.addWidget(button)
    decrease.clicked.connect(field.stepDown)
    increase.clicked.connect(field.stepUp)

    def update_buttons(current):
        decrease.setEnabled(current > minimum)
        increase.setEnabled(current < maximum)

    field.valueChanged.connect(update_buttons)
    update_buttons(value)
    return control, field


class CurrencyCombo(QComboBox):
    """Open the list wide enough to read "USD · US dollar" inside a narrow cell."""

    POPUP_WIDTH = 280

    def showPopup(self):
        super().showPopup()
        container = self.view().window()
        if container.width() < self.POPUP_WIDTH:
            container.resize(self.POPUP_WIDTH, container.height())


class CurrencyOptionDelegate(QStyledItemDelegate):
    def initStyleOption(self, option, index):
        super().initStyleOption(option, index)
        code = index.data(Qt.ItemDataRole.DisplayRole)
        editor = self.parent()
        selected = code == editor.currentText().strip().upper()
        name = CURRENCY_NAMES.get(code)
        description = f"{code}  ·  {name}" if name else code
        option.text = f"{'✓' if selected else '  '}   {description}"


class CurrencyDelegate(QStyledItemDelegate):
    """Offer common currencies and keep editable codes for custom quotes."""

    def createEditor(self, parent, option, index):
        editor = CurrencyCombo(parent)
        editor.setEditable(True)
        editor.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        options = [f"{code} · {CURRENCY_NAMES[code]}" for code in COMMON_CURRENCIES]
        completer = QCompleter(options, editor)
        completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        completer.setFilterMode(Qt.MatchFlag.MatchContains)
        completer.popup().setMinimumWidth(CurrencyCombo.POPUP_WIDTH)
        completer.popup().setAccessibleName("Matching currencies")
        editor.setCompleter(completer)
        editor.lineEdit().setPlaceholderText("Code or currency name")
        completer.activated[str].connect(
            lambda text: self._commit_selection(editor, text.split(" · ", 1)[0])
        )
        editor.setAccessibleName("Quote currency")
        editor.setAccessibleDescription(
            "Search by currency code or name. Unlisted three-letter codes are accepted."
        )
        popup = QListView(editor)
        popup.setMinimumWidth(CurrencyCombo.POPUP_WIDTH)
        popup.setMouseTracking(True)
        editor.setView(popup)
        editor.setItemDelegate(CurrencyOptionDelegate(editor))
        for code in COMMON_CURRENCIES:
            editor.addItem(code)
            editor.setItemData(
                editor.count() - 1,
                f"{code}, {CURRENCY_NAMES.get(code, code)}",
                Qt.ItemDataRole.AccessibleTextRole,
            )
        editor.activated.connect(lambda _index: self._commit_selection(editor))
        editor.lineEdit().returnPressed.connect(lambda: self._commit_selection(editor))
        return editor

    def _commit_selection(self, editor, code=None):
        if code is not None:
            editor.setEditText(code)
        self.commitData.emit(editor)
        self.closeEditor.emit(editor)

    def setEditorData(self, editor, index):
        code = str(index.data(Qt.ItemDataRole.EditRole)).strip()
        editor.setCurrentIndex(editor.findText(code.upper()))
        editor.setEditText(code)
        editor.lineEdit().selectAll()

    def setModelData(self, editor, model, index):
        model.setData(
            index,
            editor.currentText().split(" · ", 1)[0].strip().upper(),
            Qt.ItemDataRole.EditRole,
        )
