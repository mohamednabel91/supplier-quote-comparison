"""The three-step Supplier Quote Comparison desktop application."""

import sys
from dataclasses import replace
from datetime import date
from pathlib import Path

from openpyxl.utils.exceptions import IllegalCharacterError
from PySide6.QtCore import (
    QDate,
    QEasingCurve,
    QPropertyAnimation,
    QSettings,
    QSignalBlocker,
    QSize,
    Qt,
    Signal,
)
from PySide6.QtGui import QColor, QFont, QIcon, QTextCharFormat
from PySide6.QtWidgets import (
    QApplication,
    QBoxLayout,
    QButtonGroup,
    QCalendarWidget,
    QCheckBox,
    QComboBox,
    QDateEdit,
    QDialog,
    QFileDialog,
    QFrame,
    QGraphicsOpacityEffect,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from quote_comparison.config import RATE_DECIMALS, SAMPLE_RATES
from quote_comparison.desktop import (
    ComparisonSession,
    Conditions,
    InputError,
    Quote,
    StaleResultError,
    import_quotes,
    sample_quotes,
    save_template,
)
from quote_comparison.desktop_about import AboutDialog
from quote_comparison.desktop_art import empty_pixmap, logo_pixmap, sidebar_icon
from quote_comparison.desktop_commercial import CommercialTermsDialog
from quote_comparison.desktop_fields import CurrencyDelegate, numeric_input
from quote_comparison.desktop_results import (
    ResultsView,
    fill_table,
    label,
    lift,
    notice,
    panel,
    refresh_style,
    section,
    table_view,
)
from quote_comparison.desktop_theme import (
    GAP,
    GAP_SMALL,
    SIDEBAR_WIDTH,
    THEMES,
    apply_theme,
)

TITLE = "Supplier Quote Comparison"
STEPS = ("Quotes", "Rates and Conditions", "Results")
STEP_HINTS = (
    "Step 1 of 3  ·  Add at least two quotes to compare.",
    "Step 2 of 3  ·  Set the quantity, what matters most, and which offers are acceptable.",
    "Step 3 of 3  ·  Review the ranking and commercial matrix, then export.",
)
PRIORITY_HINTS = {
    "Normal": "Balanced: price counts most, lead time still matters.",
    "Urgent": "Speed first: lead time counts almost as much as price.",
    "Custom": "Choose your own price weight below.",
}
SETTINGS_KEY = "appearance/theme"
QUOTE_COLUMNS = (
    ("Supplier", "supplier"),
    ("Currency", "currency"),
    ("Unit price", "unit_price"),
    ("Shipping cost", "delivery_cost"),
    ("Lead time (days)", "lead_time_days"),
    ("Valid until", "valid_until"),
)


def button(text, callback=None, primary=False):
    control = QPushButton(text)
    if primary:
        control.setProperty("role", "primary")
    if callback is not None:
        control.clicked.connect(callback)
    return control


def segment(values, callback):
    group = QButtonGroup()
    layout = QHBoxLayout()
    layout.setSpacing(GAP_SMALL)
    buttons = {}
    for value in values:
        control = button(value)
        control.setCheckable(True)
        control.clicked.connect(lambda _checked=False, name=value: callback(name))
        layout.addWidget(control)
        group.addButton(control)
        buttons[value] = control
    return layout, group, buttons


def scroll(widget):
    area = QScrollArea()
    area.setWidgetResizable(True)
    area.setWidget(widget)
    return area


class StepItem(QFrame):
    """One numbered entry of the sidebar stepper; finished steps are clickable."""

    clicked = Signal()

    def __init__(self):
        super().__init__()
        self.setProperty("role", "stepItem")
        self.setProperty("state", "todo")
        policy = QSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Preferred)
        policy.setHeightForWidth(True)
        self.setSizePolicy(policy)
        row = QHBoxLayout(self)
        row.setContentsMargins(10, 8, 10, 8)
        row.setSpacing(10)
        self.badge = label(role="stepBadge")
        self.name = label(role="stepName", wrap=True)
        row.addWidget(self.badge)
        row.addWidget(self.name, 1)

    def show_state(self, number, name, state, accessible):
        self.badge.setText("\u2713" if state == "done" else str(number))
        self.name.setText(name)
        for widget in (self, self.badge, self.name):
            widget.setProperty("state", state)
            refresh_style(widget)
        self.layout().invalidate()
        self.updateGeometry()
        self.setCursor(
            Qt.CursorShape.PointingHandCursor
            if state == "done"
            else Qt.CursorShape.ArrowCursor
        )
        self.setAccessibleName(accessible)

    def mousePressEvent(self, event):
        super().mousePressEvent(event)
        self.clicked.emit()


class DesktopWindow(QMainWindow):
    """Bind the editable pages to one comparison session."""

    def __init__(self, settings=None):
        super().__init__()
        self.setWindowTitle(TITLE)
        self.resize(1160, 780)
        self.setMinimumSize(680, 460)
        self.settings = (
            settings
            if settings is not None
            else QSettings("SupplierQuoteComparison", "Desktop")
        )
        self.session = ComparisonSession()
        self.legacy_layout = None
        self.sample_rate_codes = set()
        self.rate_fields = {}
        self.rate_errors = {}
        self.rate_controls = []
        self._wide = None

        self.shell = QWidget()
        self.shell.setObjectName("shell")
        self.setCentralWidget(self.shell)
        self.layout = QBoxLayout(QBoxLayout.Direction.LeftToRight, self.shell)
        self.layout.setContentsMargins(GAP_SMALL, GAP_SMALL, GAP_SMALL, GAP_SMALL)
        self.layout.setSpacing(GAP_SMALL)
        self.sidebar = self._build_header()
        self.layout.addWidget(self.sidebar)
        content = QWidget()
        layout = QVBoxLayout(content)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(GAP_SMALL)
        self.pages = QStackedWidget()
        self.pages.addWidget(self._build_quotes())
        self.pages.addWidget(self._build_conditions())
        self.results = ResultsView()
        self.export_matrix = self.results.commercial.export_button
        self.export_matrix.clicked.connect(self._export_matrix)
        layout.addWidget(self.pages, 1)
        self.pages.addWidget(scroll(self.results))
        layout.addWidget(self._build_footer())
        self.layout.addWidget(content, 1)

        preferred = self.settings.value(SETTINGS_KEY, "light", type=str)
        self._apply_theme(preferred if preferred in THEMES else "light")
        self._load_grid()
        self._show_step(0)
        self._arrange()

    def _build_header(self):
        header = QFrame()
        header.setObjectName("header")
        self.sidebar_layout = QBoxLayout(QBoxLayout.Direction.TopToBottom, header)
        self.sidebar_layout.setContentsMargins(GAP, GAP, GAP, GAP)
        self.sidebar_layout.setSpacing(GAP)
        self.brand_row = QWidget()
        brand_layout = QHBoxLayout(self.brand_row)
        brand_layout.setContentsMargins(0, 0, 0, 0)
        brand_layout.setSpacing(GAP_SMALL + 4)
        logo = QLabel()
        logo.setPixmap(logo_pixmap(38))
        logo.setFixedSize(38, 38)
        self.brand = label(TITLE, "brand", wrap=True)
        brand_layout.addWidget(logo)
        brand_layout.addWidget(self.brand, 1)
        self.sidebar_layout.addWidget(self.brand_row)
        self.step_layout = QBoxLayout(QBoxLayout.Direction.TopToBottom)
        self.step_layout.setSpacing(GAP_SMALL)
        self.step_labels = []
        for index in range(len(STEPS)):
            indicator = StepItem()
            indicator.clicked.connect(lambda step=index: self._goto_step(step))
            self.step_labels.append(indicator)
            self.step_layout.addWidget(indicator)
        self.sidebar_layout.addLayout(self.step_layout)
        self.summary_card = QFrame()
        self.summary_card.setProperty("role", "railCard")
        summary_layout = QVBoxLayout(self.summary_card)
        summary_layout.setContentsMargins(12, 10, 12, 10)
        self.sidebar_summary = label(role="sidebarLabel", wrap=True)
        summary_layout.addWidget(self.sidebar_summary)
        self.sidebar_layout.addWidget(self.summary_card)
        self.sidebar_layout.addStretch()
        tools = QFrame()
        tools.setObjectName("sidebarTools")
        tool_layout = QHBoxLayout(tools)
        tool_layout.setContentsMargins(5, 5, 5, 5)
        tool_layout.setSpacing(4)
        theme_layout, self.theme_group, self.theme_buttons = segment(
            ("Light", "Dark"), lambda name: self._apply_theme(name.lower())
        )
        theme_layout.setSpacing(3)
        for name, control in self.theme_buttons.items():
            control.setText("")
            control.setToolTip(f"{name} mode")
            control.setAccessibleName(f"{name} appearance")
            control.setFixedSize(32, 32)
            control.setIconSize(QSize(17, 17))
            control.setProperty("role", "appearanceTool")
        tool_layout.addLayout(theme_layout)
        self.about_button = QPushButton("About")
        self.about_button.setProperty("role", "sidebarAbout")
        self.about_button.setAccessibleName("About this app")
        self.about_button.setToolTip("About this app")
        self.about_button.setCursor(Qt.CursorShape.PointingHandCursor)
        self.about_button.setIconSize(QSize(16, 16))
        self.about_button.setFixedHeight(32)
        self.about_button.clicked.connect(self._show_about)
        tool_layout.addWidget(self.about_button, 1)
        self.sidebar_layout.addWidget(tools)
        return header

    def _show_about(self):
        dialog = AboutDialog(self, self.theme)
        dialog.setStyleSheet(self.shell.styleSheet())
        dialog.exec()

    def _goto_step(self, step):
        if step < self.pages.currentIndex():
            self._show_step(step)

    def _build_footer(self):
        footer = QFrame()
        footer.setObjectName("footer")
        layout = QHBoxLayout(footer)
        layout.setContentsMargins(GAP, GAP_SMALL, GAP, GAP_SMALL)
        self.back = button("Back", self._back)
        self.action = button("Next", self._advance, primary=True)
        self.export_pdf = button("Export PDF", self._export_pdf)
        self.export_pdf.setAccessibleName("Export PDF report")
        self.footer_message = label(role="muted", wrap=True)
        self.footer_message.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse
        )
        layout.addWidget(self.back)
        layout.addWidget(self.footer_message, 1)
        layout.addWidget(self.export_pdf)
        layout.addWidget(self.action)
        return footer

    def _build_quotes(self):
        page = QWidget()
        page.setObjectName("page")
        layout = QVBoxLayout(page)
        layout.setContentsMargins(GAP, GAP_SMALL, GAP, GAP_SMALL)
        layout.setSpacing(GAP)
        layout.addWidget(label("Quotes", "title"))
        self.quote_count = label(role="heading", wrap=True)
        self.quote_help = label(role="muted", wrap=True)
        self.quote_tools = QWidget()
        tools = QVBoxLayout(self.quote_tools)
        tools.setContentsMargins(0, 0, 0, 0)
        tools.setSpacing(GAP)
        band = QFrame()
        band.setProperty("role", "highlight")
        band_layout = QHBoxLayout(band)
        band_layout.setContentsMargins(GAP, GAP_SMALL, GAP, GAP_SMALL)
        details = QVBoxLayout()
        details.setSpacing(0)
        details.addWidget(self.quote_count)
        details.addWidget(self.quote_help)
        band_layout.addLayout(details, 1)
        self.edit_terms = button("Commercial terms…", self._edit_terms)
        self.edit_terms.setAccessibleName(
            "Edit commercial terms for the selected quote"
        )
        band_layout.addWidget(self.edit_terms)
        tools.addWidget(band)
        toolbar = QHBoxLayout()
        toolbar.addWidget(button("Add quote", self._add_quote, primary=True))
        for text, callback in (
            ("Import Excel", self._choose_import),
            ("Download template", self._choose_template),
        ):
            control = button(text, callback)
            control.setProperty("role", "excel")
            toolbar.addWidget(control)
        toolbar.addWidget(button("Load sample", self._load_sample))
        toolbar.addStretch()
        self.remove_quote = button("Remove row", self._remove_quote)
        self.remove_quote.setProperty("role", "quiet")
        toolbar.addWidget(self.remove_quote)
        tools.addLayout(toolbar)
        layout.addWidget(self.quote_tools)
        self.quote_message = label(wrap=True)
        self.quote_message.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse
        )
        self.quote_message.setAlignment(Qt.AlignmentFlag.AlignTop)
        self.quote_messages = scroll(self.quote_message)
        self.quote_messages.hide()
        layout.addWidget(self.quote_messages)
        self.legacy_message = label(wrap=True)
        layout.addWidget(self.legacy_message)
        self.quote_table = table_view("Editable supplier quotes")
        self.quote_table.setAccessibleDescription(
            "Use arrow keys to move between cells, F2 to edit, and Tab to continue."
        )
        self.quote_table.setItemDelegateForColumn(1, CurrencyDelegate(self.quote_table))
        self.quote_table.cellClicked.connect(self._open_currency_editor)
        self.quote_table.itemChanged.connect(self._quote_changed)
        self.quote_table.itemSelectionChanged.connect(self._update_remove)
        self.quote_table.currentCellChanged.connect(self._update_remove)
        self.quote_stack = QStackedWidget()
        self.quote_stack.addWidget(self._build_empty_state())
        self.quote_stack.addWidget(self.quote_table)
        layout.addWidget(self.quote_stack, 1)
        return page

    def _build_empty_state(self):
        frame = QFrame()
        frame.setProperty("role", "empty")
        box = QVBoxLayout(frame)
        box.setContentsMargins(GAP * 2, GAP * 2, GAP * 2, GAP * 2)
        box.setSpacing(GAP_SMALL + 4)
        box.addStretch()
        centre = Qt.AlignmentFlag.AlignHCenter
        art = QLabel()
        art.setPixmap(empty_pixmap(128))
        art.setFixedSize(128, 128)
        box.addWidget(art, 0, centre)
        title = label("Compare supplier quotes in one place", "emptyTitle")
        box.addWidget(title, 0, centre)
        text = label(
            "Add the offers you received, say what you need, and see the best "
            "choice in KWD with every exclusion explained.",
            "muted",
            wrap=True,
        )
        text.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        text.setFixedSize(500, 48)
        box.addWidget(text, 0, centre)
        actions = QHBoxLayout()
        actions.setSpacing(GAP_SMALL + 4)
        actions.addStretch()
        actions.addWidget(button("Add quote manually", self._add_quote, primary=True))
        actions.addWidget(button("Load sample quotes", self._load_sample))
        actions.addStretch()
        box.addLayout(actions)
        excel = QFrame()
        excel.setProperty("role", "excelStrip")
        excel.setFixedWidth(760)
        strip = QHBoxLayout(excel)
        strip.setContentsMargins(GAP, 12, 12, 12)
        strip.setSpacing(GAP_SMALL + 2)
        words = QVBoxLayout()
        words.setSpacing(2)
        words.addWidget(label("Quotes in Excel?", "heading"))
        words.addWidget(
            label(
                "Fill in the template, one quote per row, then import it.",
                "muted",
            )
        )
        strip.addLayout(words, 1)
        self.empty_template = button("\u2193  Download template", self._choose_template)
        self.empty_template.setProperty("role", "excel")
        self.empty_import = button("\u2191  Import Excel", self._choose_import)
        self.empty_import.setProperty("role", "excel")
        strip.addWidget(self.empty_template)
        strip.addWidget(self.empty_import)
        box.addSpacing(4)
        box.addWidget(excel, 0, centre)
        box.addStretch()
        return frame

    def _build_conditions(self):
        page = QWidget()
        page.setObjectName("scrollBody")
        layout = QVBoxLayout(page)
        layout.setSpacing(GAP)
        layout.setContentsMargins(GAP, GAP_SMALL, GAP, GAP_SMALL)
        layout.addWidget(label(STEPS[1], "title"))

        self.condition_grid = QGridLayout()
        self.condition_grid.setSpacing(GAP)

        self.request_panel, request = panel()
        request.setSpacing(GAP_SMALL)
        request.addWidget(section("Quantity", "How many units do you need?"))
        quantity_control, self.quantity = numeric_input(
            "Quantity", 1, 2_147_483_647, 100
        )
        self.quantity.setSuffix(" units")
        quantity_label = label("Quantity needed", "fieldLabel")
        quantity_label.setBuddy(self.quantity)
        request.addWidget(quantity_label)
        request.addWidget(quantity_control)
        presets = QHBoxLayout()
        presets.setSpacing(GAP_SMALL)
        for amount in (50, 100, 500, 1000):
            chip = button(f"{amount:,}")
            chip.setProperty("role", "chip")
            chip.setAccessibleName(f"Set quantity to {amount}")
            chip.clicked.connect(lambda _c=False, n=amount: self.quantity.setValue(n))
            presets.addWidget(chip)
        presets.addStretch()
        request.addWidget(label("Quick amounts", "muted"))
        request.addLayout(presets)
        request.addSpacing(GAP_SMALL)
        request.addWidget(
            label(
                "Each offer total is unit price \u00d7 quantity + shipping, "
                "converted to KWD.",
                "muted",
                wrap=True,
            )
        )
        request.addStretch()

        self.priority_panel, priority = panel()
        priority.setSpacing(GAP_SMALL)
        priority.addWidget(
            section("Priority", "What matters more when ranking the offers?")
        )
        priorities, self.priority_group, self.priority_buttons = segment(
            ("Normal", "Urgent", "Custom"), self._priority_changed
        )
        self.priority = "Normal"
        self.priority_buttons[self.priority].setChecked(True)
        priority.addLayout(priorities)
        self.priority_hint = label(role="muted", wrap=True)
        priority.addWidget(self.priority_hint)
        self.weights = label(role="fieldLabel")
        self.weight_bar = QProgressBar()
        self.weight_bar.setRange(0, 100)
        self.weight_bar.setTextVisible(False)
        self.weight_bar.setAccessibleName("Price weight")
        priority.addWidget(self.weights)
        priority.addWidget(self.weight_bar)
        priority.addWidget(
            label(
                "The weights decide how much cost counts against delivery speed "
                "in each offer's score.",
                "muted",
                wrap=True,
            )
        )
        self.custom_control, self.custom_weight = numeric_input(
            "Custom price weight", 0, 100, 70
        )
        self.custom_weight.setSuffix("%")
        self.custom_label = label("Custom price weight", "fieldLabel")
        self.custom_label.setBuddy(self.custom_weight)
        priority.addWidget(self.custom_label)
        priority.addWidget(self.custom_control)
        priority.addStretch()

        self.eligibility_panel, conditions = panel()
        conditions.setSpacing(GAP_SMALL)
        conditions.addWidget(
            section(
                "Eligibility rules",
                "Offers that fail a rule are excluded from the ranking.",
            )
        )
        self.check_expiry = QCheckBox("Check quote &validity")
        self.decision_date = QDateEdit(QDate.currentDate())
        self.decision_date.setDisplayFormat("yyyy-MM-dd")
        self.decision_date.setCalendarPopup(True)
        calendar = QCalendarWidget(self.decision_date)
        calendar.setFirstDayOfWeek(Qt.DayOfWeek.Monday)
        calendar.setVerticalHeaderFormat(
            QCalendarWidget.VerticalHeaderFormat.NoVerticalHeader
        )
        calendar.setGridVisible(False)
        calendar.setMinimumSize(340, 270)
        for name, arrow in (
            ("qt_calendar_prevmonth", "\u2039"),
            ("qt_calendar_nextmonth", "\u203a"),
        ):
            nav = calendar.findChild(QToolButton, name)
            if nav is not None:
                nav.setIcon(QIcon())
                nav.setText(arrow)
        self.decision_date.setCalendarWidget(calendar)
        self.decision_date.setAccessibleName("Decision date")
        self.check_lead = QCheckBox("Limit &lead time")
        self.lead_control, self.lead_days = numeric_input(
            "Maximum lead time", 1, 2_147_483_647, 5
        )
        self.lead_days.setSuffix(" days")
        self.validity_rule = QWidget()
        validity = QVBoxLayout(self.validity_rule)
        validity.setContentsMargins(0, 0, 0, 0)
        validity.setSpacing(GAP_SMALL)
        for widget in (
            self.check_expiry,
            label("Decision date", "fieldLabel"),
            self.decision_date,
        ):
            validity.addWidget(widget)
        self.lead_rule = QWidget()
        lead = QVBoxLayout(self.lead_rule)
        lead.setContentsMargins(0, 0, 0, 0)
        lead.setSpacing(GAP_SMALL)
        for widget in (
            self.check_lead,
            label("Maximum lead time", "fieldLabel"),
            self.lead_control,
        ):
            lead.addWidget(widget)
        self.rules_grid = QGridLayout()
        self.rules_grid.setSpacing(GAP)
        conditions.addLayout(self.rules_grid)
        conditions.addStretch()
        for card in (self.request_panel, self.priority_panel, self.eligibility_panel):
            lift(card)

        layout.addLayout(self.condition_grid)
        rates_panel, rates = panel()
        rates.addWidget(
            section(
                "Exchange rates",
                "KWD for 1 unit. Only currencies used in your quotes are listed.",
            )
        )
        self.sample_rate_notice = label(
            "Sample rates · Replace these with your approved rates for live quotes.",
            wrap=True,
        )
        self.sample_rate_notice.setProperty("level", "warning")
        self.sample_rate_notice.hide()
        rates.addWidget(self.sample_rate_notice)
        self.rates_grid = QGridLayout()
        self.rates_grid.setSpacing(GAP_SMALL)
        rates.addLayout(self.rates_grid)
        layout.addWidget(lift(rates_panel))

        self.preview = label(role="eligibilityPreview", wrap=True)
        self.conditions_message = label(wrap=True)
        self.conditions_message.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse
        )
        layout.addWidget(self.preview)
        layout.addWidget(self.conditions_message)
        layout.addStretch()
        for signal in (
            self.quantity.valueChanged,
            self.custom_weight.valueChanged,
            self.decision_date.dateChanged,
            self.check_expiry.toggled,
            self.check_lead.toggled,
            self.lead_days.valueChanged,
        ):
            signal.connect(self._sync_conditions)
        return scroll(page)

    def _apply_theme(self, theme):
        self.theme = theme
        self.theme_buttons[theme.title()].setChecked(True)
        self.settings.setValue(SETTINGS_KEY, theme)
        self.settings.sync()
        apply_theme(self.shell, theme)
        colors = THEMES[theme]
        for name, control in self.theme_buttons.items():
            color = colors["on_accent"] if control.isChecked() else colors["side_text"]
            control.setIcon(QIcon(sidebar_icon(name, color)))
        self.about_button.setIcon(QIcon(sidebar_icon("About", colors["side_text"], 16)))
        self.results.color_statuses(colors)
        weekend = QTextCharFormat()
        weekend.setForeground(QColor(colors["muted"]))
        calendar = self.decision_date.calendarWidget()
        for day in (Qt.DayOfWeek.Saturday, Qt.DayOfWeek.Sunday):
            calendar.setWeekdayTextFormat(day, weekend)

    def _arrange(self):
        wide = self.width() >= 1080
        if wide == self._wide:
            return
        self._wide = wide
        horizontal = QBoxLayout.Direction.LeftToRight
        vertical = QBoxLayout.Direction.TopToBottom
        self.layout.setDirection(horizontal if wide else vertical)
        self.sidebar.setMinimumWidth(SIDEBAR_WIDTH if wide else 0)
        self.sidebar.setMaximumWidth(SIDEBAR_WIDTH if wide else self.maximumWidth())
        self.sidebar_layout.setDirection(vertical if wide else horizontal)
        self.step_layout.setDirection(vertical if wide else horizontal)
        self.sidebar_layout.setStretch(1, int(not wide))
        self.sidebar_layout.setStretch(3, int(wide))
        self.summary_card.setVisible(wide)
        for index, step in enumerate(self.step_labels):
            self.step_layout.setStretch(index, 0 if wide else 1)
            self._set_step_label(step, index, self.pages.currentIndex())
        self.brand_row.setVisible(wide)
        grid = self.condition_grid
        grid.addWidget(self.request_panel, 0, 0)
        if wide:
            grid.addWidget(self.priority_panel, 0, 1)
            grid.addWidget(self.eligibility_panel, 0, 2)
        else:
            grid.addWidget(self.priority_panel, 1, 0)
            grid.addWidget(self.eligibility_panel, 2, 0)
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, int(wide))
        grid.setColumnStretch(2, int(wide))
        self.rules_grid.addWidget(self.validity_rule, 0, 0)
        self.rules_grid.addWidget(self.lead_rule, 1, 0)
        self.results.arrange(wide)
        self._arrange_rates()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if hasattr(self, "results"):
            self._arrange()

    def _set_step_label(self, widget, step, current):
        state = "current" if step == current else "done" if step < current else "todo"
        name = "Conditions" if step == 1 and not self._wide else STEPS[step]
        widget.show_state(
            step + 1,
            name,
            state,
            f"Step {step + 1}: {STEPS[step]}"
            + (", current step" if step == current else ""),
        )

    def _fade_in(self, page):
        effect = QGraphicsOpacityEffect(page)
        page.setGraphicsEffect(effect)
        fade = QPropertyAnimation(effect, b"opacity", page)
        fade.setDuration(240)
        fade.setStartValue(0.0)
        fade.setEndValue(1.0)
        fade.setEasingCurve(QEasingCurve.Type.OutCubic)
        fade.finished.connect(lambda: page.setGraphicsEffect(None))
        fade.start()

    def _show_step(self, index):
        changed = index != self.pages.currentIndex()
        self.pages.setCurrentIndex(index)
        if changed and self.isVisible():
            self._fade_in(self.pages.currentWidget())
        for step, widget in enumerate(self.step_labels):
            self._set_step_label(widget, step, index)
        self.back.setVisible(index > 0)
        self.action.setText(("Next", "Compare", "Export Excel report")[index])
        self.action.setEnabled(
            len(self.session.quotes) >= 2
            if index == 0
            else index == 1 or self.session.can_export
        )
        self.export_pdf.setVisible(index == 2)
        self.export_pdf.setEnabled(index == 2 and self.session.can_export)
        self.export_matrix.setEnabled(index == 2 and self.session.can_export)
        self.footer_message.setText(STEP_HINTS[index])
        if index == 0:
            self.quote_table.setFocus()
        elif index == 1:
            self.quantity.setFocus()
            if self.session.is_stale:
                self.footer_message.setText(
                    "Compare again to update the previous result."
                )
        else:
            self.results.set_stale(self.session.is_stale)
            (
                self.results.eligible
                if self.results.eligible.isVisible()
                else self.results.excluded
            ).setFocus()

    def _advance(self):
        index = self.pages.currentIndex()
        if index == 0:
            try:
                currencies = self.session.required_currencies()
            except InputError as error:
                self._show_quote_message(str(error), "error")
                self._focus_invalid_quote(error)
                return
            self._build_rates(currencies)
            self._sync_conditions()
            self._show_step(1)
        elif index == 1:
            self._compare()
        else:
            self._save_selected(export=True)

    def _back(self):
        self._show_step(self.pages.currentIndex() - 1)

    def _focus_invalid_quote(self, error):
        issue = error.issues[0]
        location = issue.split(":", 1)[0]
        for index, quote in enumerate(self.session.quotes):
            if location in (f"Quote {index + 1}", f"Excel row {quote.source_row}"):
                fields = (
                    "supplier",
                    "currency",
                    "unit price",
                    "delivery",
                    "lead time",
                    "valid until",
                )
                column = next(
                    (i for i, field in enumerate(fields) if field in issue.lower()), 0
                )
                self.quote_table.setCurrentCell(index, column)
                break
        self.quote_table.setFocus()

    def _load_grid(self):
        rows = []
        for quote in self.session.quotes:
            row = []
            for _, field in QUOTE_COLUMNS:
                value = getattr(quote, field)
                row.append(
                    f"{value:.3f}"
                    if isinstance(value, float) and value == round(value, 3)
                    else ""
                    if value is None
                    else value
                )
            rows.append(row)
        with QSignalBlocker(self.quote_table):
            fill_table(
                self.quote_table,
                [name for name, _ in QUOTE_COLUMNS],
                rows,
                (2, 3, 4),
                0,
            )
            for column, width in ((1, 96), (2, 112), (3, 140), (4, 164), (5, 132)):
                self.quote_table.setColumnWidth(column, width)
        if rows:
            self.quote_table.selectRow(0)
        self._refresh_quotes()
        self._update_remove()

    def _show_quote_message(self, text="", level="info"):
        notice(self.quote_message, text, level)
        if text:
            width = max(300, self.quote_table.width() - 16)
            height = self.quote_message.heightForWidth(width)
            self.quote_messages.setFixedHeight(max(38, min(height + 4, 138)))
        self.quote_messages.setVisible(bool(text))

    def _refresh_quotes(self):
        count = len(self.session.quotes)
        self.quote_stack.setCurrentIndex(int(count > 0))
        self.quote_tools.setVisible(count > 0)
        self.quote_count.setText(f"{count} {'quote' if count == 1 else 'quotes'}")
        if self.pages.currentIndex() == 0:
            self.action.setEnabled(count >= 2)
            self.footer_message.setText(
                "Step 1 of 3  ·  Continue to rates and conditions."
                if count >= 2
                else STEP_HINTS[0]
            )
        currencies = {quote.currency for quote in self.session.quotes if quote.currency}
        self.sidebar_summary.setText(
            f"{count} {'quote' if count == 1 else 'quotes'}  ·  "
            f"{len(currencies)} {'currency' if len(currencies) == 1 else 'currencies'}"
            if count
            else "No quotes yet"
        )
        self.quote_help.setText(
            "Prices and shipping use the row currency. Dates use YYYY-MM-DD. "
            "Select a row to edit its commercial terms."
            if count
            else "No quotes yet. Add a quote, load the sample, or import an Excel workbook."
        )
        notice(
            self.legacy_message,
            f"Template {self.legacy_layout} has no Valid Until column. "
            "Enter dates before using the validity check."
            if self.legacy_layout
            else "",
            "warning",
        )

    def _open_currency_editor(self, row, column):
        if QUOTE_COLUMNS[column][1] != "currency":
            return
        self.quote_table.editItem(self.quote_table.item(row, column))
        for editor in self.quote_table.findChildren(QComboBox):
            if editor.isVisible():
                editor.showPopup()
                break

    def _quote_changed(self, item):
        records = list(self.session.quotes)
        field = QUOTE_COLUMNS[item.column()][1]
        records[item.row()] = replace(
            records[item.row()], **{field: item.text().strip()}
        )
        item.setToolTip(item.text())
        self.session.set_quotes(records)
        self._refresh_quotes()
        self._show_quote_message()

    def _update_remove(self):
        selected = bool(self.quote_table.selectedItems())
        self.remove_quote.setEnabled(selected)
        row = self.quote_table.currentRow()
        self.edit_terms.setEnabled(selected and 0 <= row < len(self.session.quotes))
        if self.edit_terms.isEnabled():
            self.edit_terms.setToolTip(
                f"Edit optional commercial terms for quote {row + 1}"
            )

    def _edit_terms(self):
        row = self.quote_table.currentRow()
        records = list(self.session.quotes)
        if not 0 <= row < len(records):
            return
        dialog = CommercialTermsDialog(records[row], row, self)
        dialog.setStyleSheet(self.shell.styleSheet())
        if dialog.exec() == QDialog.DialogCode.Accepted:
            records[row] = replace(records[row], **dialog.values())
            self.session.set_quotes(records)

    def _add_quote(self):
        row = len(self.session.quotes)
        self.session.set_quotes((*self.session.quotes, Quote()))
        self._load_grid()
        self._show_quote_message()
        self.quote_table.setCurrentCell(row, 0)
        self.quote_table.setFocus()
        self.quote_table.editItem(self.quote_table.item(row, 0))

    def _remove_quote(self):
        row = self.quote_table.currentRow()
        records = list(self.session.quotes)
        if not 0 <= row < len(records):
            return
        del records[row]
        self.session.set_quotes(records)
        self._load_grid()
        if records:
            self.quote_table.selectRow(min(row, len(records) - 1))
        self._show_quote_message()

    def _load_sample(self):
        self.session.set_quotes(sample_quotes())
        self.sample_rate_codes = set(SAMPLE_RATES)
        self.legacy_layout = None
        self.session.set_rates(
            {code: f"{rate:.{RATE_DECIMALS}f}" for code, rate in SAMPLE_RATES.items()}
        )
        self.quantity.setValue(100)
        self.priority_buttons["Normal"].setChecked(True)
        self._priority_changed("Normal")
        self.decision_date.setDate(QDate.currentDate())
        self.lead_days.setValue(5)
        self.check_expiry.setChecked(True)
        self.check_lead.setChecked(True)
        self._load_grid()
        self._show_quote_message()
        self.quote_count.setText(f"{len(self.session.quotes)} sample quotes loaded")
        self.quote_help.setText(
            "Sample exchange rates are available in the next step. "
            "Select a row to edit its commercial terms."
        )

    def _choose_import(self):
        filename, _ = QFileDialog.getOpenFileName(
            self, "Import Excel quotes", "", "Excel workbooks (*.xlsx)"
        )
        if filename:
            self._import_file(filename)

    def _import_file(self, filename):
        try:
            result = import_quotes(filename)
        except (InputError, OSError) as error:
            self._show_quote_message(f"Could not import workbook: {error}", "error")
            return
        if result.errors:
            messages = [
                *result.errors,
                "Correct the rejected rows in Excel, save, then import again.",
            ]
            if result.needs_recalculation:
                messages.append("Recalculate the formulas in Excel before saving.")
            self._show_quote_message("\n".join(messages), "error")
            return

        self.session.set_quotes(result.quotes)
        self.session.set_rates({})
        self.sample_rate_codes.clear()
        self.legacy_layout = (
            result.layout_version if result.legacy_without_expiry else None
        )
        self._load_grid()
        self._show_quote_message(
            "\n".join(
                [
                    f"Imported {len(result.quotes)} quotes from {Path(filename).name}.",
                    *result.warnings,
                ]
            ),
            "warning" if result.warnings else "info",
        )

    def _choose_template(self):
        self._save_selected(export=False)

    def _export_pdf(self):
        self._save_selected(export=True, pdf=True)

    def _export_matrix(self):
        try:
            self._save_selected(export=True, matrix=True)
        except IllegalCharacterError:
            QMessageBox.warning(
                self,
                "Export Matrix",
                "The matrix contains a character Excel cannot store. Review the quote text and commercial terms.",
            )

    def _save_selected(self, export, pdf=False, matrix=False):
        if pdf:
            caption, suggested = "Export PDF", "quote-comparison.pdf"
            file_filter, suffix = "PDF documents (*.pdf)", ".pdf"
        elif matrix:
            caption, suggested = "Export Matrix", "commercial-matrix.xlsx"
            file_filter, suffix = "Excel workbooks (*.xlsx)", ".xlsx"
        else:
            caption = "Export Excel report" if export else "Save Excel template"
            suggested = (
                "quote-comparison.xlsx" if export else "supplier-quotes-template.xlsx"
            )
            file_filter, suffix = "Excel workbooks (*.xlsx)", ".xlsx"
        options = QFileDialog.Option.DontConfirmOverwrite
        while True:
            filename, _ = QFileDialog.getSaveFileName(
                self, caption, suggested, file_filter, options=options
            )
            if not filename:
                return
            path = Path(filename)
            if not path.suffix:
                path = path.with_suffix(suffix)
            try:
                if pdf:
                    saved = self.session.export_pdf(path)
                elif matrix:
                    saved = self.session.export_commercial_matrix(path)
                else:
                    saved = self.session.export(path) if export else save_template(path)
            except FileExistsError:
                QMessageBox.warning(
                    self, caption, "That file already exists. Choose a different name."
                )
                suggested = str(path)
                continue
            except (InputError, OSError, StaleResultError) as error:
                QMessageBox.warning(self, caption, str(error))
                return
            self.footer_message.setText(f"Saved to {saved}")
            break

    def _priority_changed(self, name):
        self.priority = name
        self._sync_conditions()

    def _sync_conditions(self, *_):
        custom = self.priority == "Custom"
        self.custom_control.setVisible(custom)
        self.custom_label.setVisible(custom)
        self.decision_date.setEnabled(self.check_expiry.isChecked())
        self.lead_control.setEnabled(self.check_lead.isChecked())
        conditions = Conditions(
            quantity=self.quantity.value(),
            priority=self.priority,
            custom_price_weight=self.custom_weight.value() if custom else None,
            decision_date=self.decision_date.date().toPython()
            if self.check_expiry.isChecked()
            else None,
            max_lead_days=self.lead_days.value()
            if self.check_lead.isChecked()
            else None,
        )
        self.session.set_conditions(conditions)
        self.weights.setText(
            f"Price {conditions.price_weight}%  ·  Lead time {100 - conditions.price_weight}%"
        )
        self.weight_bar.setValue(conditions.price_weight)
        self.priority_hint.setText(PRIORITY_HINTS[self.priority])
        notice(self.conditions_message)
        if (
            self.legacy_layout
            and conditions.decision_date is not None
            and any(not quote.valid_until for quote in self.session.quotes)
        ):
            notice(
                self.conditions_message,
                "This workbook has no expiry column. Offers with missing dates are Unconfirmed.",
                "warning",
            )
        try:
            counts = self.session.preview_counts()
        except InputError:
            notice(self.preview)
        else:
            notice(
                self.preview,
                f"Live preview  ·  {counts.eligible} eligible  ·  "
                f"{counts.excluded} excluded with these checks",
            )
        self._show_stale_if_editing()

    def _show_stale_if_editing(self):
        if self.pages.currentIndex() == 1 and self.session.is_stale:
            self.footer_message.setText("Compare again to update the previous result.")

    def _build_rates(self, currencies):
        while self.rates_grid.count():
            child = self.rates_grid.takeAt(0).widget()
            child.hide()
            child.deleteLater()
        self.rate_fields.clear()
        self.rate_errors.clear()
        self.rate_controls.clear()
        self.sample_rate_notice.setVisible(
            bool(self.sample_rate_codes.intersection(currencies))
        )
        if not currencies:
            self.rates_grid.addWidget(label("All quotes are in KWD.", "muted"), 0, 0)
        for code in currencies:
            field = QLineEdit(str(self.session.rate_inputs.get(code, "")))
            field.setPlaceholderText("Enter a positive rate")
            field.setAccessibleName(f"{code} to KWD exchange rate")
            field.textChanged.connect(
                lambda value, currency=code: self._rate_changed(currency, value)
            )
            control = QWidget()
            layout = QVBoxLayout(control)
            layout.setContentsMargins(0, 0, 0, 0)
            layout.setSpacing(GAP_SMALL)
            source = label("Sample rate", "sampleRate")
            source.setVisible(code in self.sample_rate_codes)
            amount = QHBoxLayout()
            amount.setSpacing(GAP_SMALL)
            caption = label(f"1 {code} =", "fieldLabel")
            caption.setBuddy(field)
            amount.addWidget(caption)
            amount.addWidget(field, 1)
            amount.addWidget(label("KWD", "fieldLabel"))
            error = label(role="fieldError", wrap=True)
            error.hide()
            layout.addLayout(amount)
            layout.addWidget(source, 0, Qt.AlignmentFlag.AlignLeft)
            layout.addWidget(error)
            layout.addStretch()
            self.rate_fields[code] = field
            self.rate_errors[code] = error
            source.setObjectName(f"sampleRate_{code}")
            self.rate_controls.append(control)
        self._arrange_rates()

    def _arrange_rates(self):
        columns = 3 if self._wide else 1
        for index, control in enumerate(self.rate_controls):
            self.rates_grid.addWidget(control, index // columns, index % columns)

    def _rate_changed(self, code, value):
        self.sample_rate_codes.discard(code)
        self.findChild(QLabel, f"sampleRate_{code}").hide()
        self.sample_rate_notice.setVisible(
            bool(self.sample_rate_codes.intersection(self.rate_fields))
        )
        self.session.set_rates(dict(self.session.rate_inputs) | {code: value.strip()})
        self._set_rate_error(code)
        if self.conditions_message.property("level") == "error":
            self.conditions_message.hide()

        self._show_stale_if_editing()

    def _set_rate_error(self, code, message=""):
        field = self.rate_fields[code]
        field.setProperty("invalid", bool(message))
        field.setAccessibleDescription(message)
        refresh_style(field)
        error = self.rate_errors[code]
        error.setText(message)
        error.setVisible(bool(message))

    def _compare(self):
        decision = self.session.conditions.decision_date
        if decision is not None and decision < date.today():
            answer = QMessageBox.question(
                self,
                "Confirm decision date",
                f"{decision} is before today. Compare using this date?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if answer != QMessageBox.StandardButton.Yes:
                self.decision_date.setFocus()
                return
        try:
            snapshot = self.session.compare()
        except InputError as error:
            remaining_issues = list(error.issues)
            first_invalid = None
            for code, field in self.rate_fields.items():
                issue = next(
                    (
                        issue
                        for issue in remaining_issues
                        if issue.endswith(f"for {code}.")
                    ),
                    None,
                )
                self._set_rate_error(
                    code, "Enter a positive exchange rate." if issue else ""
                )
                if issue:
                    remaining_issues.remove(issue)
                    if first_invalid is None:
                        first_invalid = field
            notice(
                self.conditions_message,
                "\n".join(remaining_issues) or str(error),
                "error",
            )
            self.conditions_message.setVisible(bool(remaining_issues))
            if first_invalid is not None:
                first_invalid.setFocus()
            return
        self.results.show_snapshot(snapshot)
        self.results.color_statuses(THEMES[self.theme])
        self._show_step(2)


def main():
    """Start the optional Qt application."""
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setFont(QFont("Segoe UI", 10))
    app.setApplicationName(TITLE)
    window = DesktopWindow()
    window.show()
    return app.exec()
