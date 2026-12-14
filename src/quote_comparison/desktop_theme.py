"""Shared desktop palette and Qt widget styles for both appearances."""

import tempfile
from pathlib import Path
from string import Template

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QColor, QPainter, QPalette, QPen, QPixmap, QPolygonF
from PySide6.QtWidgets import QApplication

THEMES = {
    "light": {
        "canvas": "#F7F2E9",
        "surface": "#FFFDF8",
        "header": "#F1E7DC",
        "text": "#33251F",
        "muted": "#6B554B",
        "line": "#DDCFC2",
        "edge": "#A38175",
        "accent": "#741D37",
        "on_accent": "#FFFFFF",
        "hover": "#F9EEE7",
        "selected": "#F3E1E6",
        "focus": "#8B2B48",
        "rail": "#741D37",
        "rail_end": "#862B46",
        "on_rail": "#FFFFFF",
        "rail_muted": "#FAE5EB",
        "side": "#FFFDF8",
        "side_end": "#F8EFE4",
        "side_text": "#38251F",
        "side_muted": "#70574C",
        "side_item": "#741D37",
        "side_active_text": "#FFFFFF",
        "side_item_edge": "#8D3150",
        "side_card": "#F5EBE0",
        "side_card_edge": "#E3D2C3",
        "side_badge_on": "#FAE8ED",
        "side_badge_on_text": "#67172F",
        "ribbon": "#741D37",
        "ribbon_end": "#862B46",
        "warning": "#854716",
        "warning_bg": "#FFF0D9",
        "error": "#9B3049",
        "error_bg": "#FAE8ED",
        "stripe": "#FAF4EC",
        "success": "#2F7A4F",
        "success_bg": "#DDF0E4",
        "on_success": "#FFFFFF",
        "ok": "#2F7A4F",
        "ok_end": "#2F7A4F",
    },
    "dark": {
        "canvas": "#161214",
        "surface": "#211B1E",
        "header": "#2B2327",
        "text": "#F5EDF0",
        "muted": "#C4B4BA",
        "line": "#3B3035",
        "edge": "#9A8890",
        "accent": "#E8A0B4",
        "on_accent": "#3A0F1E",
        "hover": "#2C2428",
        "selected": "#3A2A30",
        "focus": "#F0B8C8",
        "rail": "#741D37",
        "rail_end": "#862B46",
        "on_rail": "#FFFFFF",
        "rail_muted": "#FAE5EB",
        "side": "#1B1518",
        "side_end": "#231B1F",
        "side_text": "#F5EDF0",
        "side_muted": "#B9A8AF",
        "side_item": "#4A2232",
        "side_active_text": "#F5EDF0",
        "side_item_edge": "#E8A0B4",
        "side_card": "rgba(255,255,255,0.05)",
        "side_card_edge": "rgba(255,255,255,0.11)",
        "side_badge_on": "#E8A0B4",
        "side_badge_on_text": "#3A0F1E",
        "ribbon": "#7A2440",
        "ribbon_end": "#7A2440",
        "warning": "#FFCE91",
        "warning_bg": "#4C3424",
        "error": "#FFB3C1",
        "error_bg": "#492B37",
        "stripe": "#251E21",
        "success": "#7DDBA5",
        "success_bg": "#183526",
        "on_success": "#06210F",
        "ok": "#2A6B46",
        "ok_end": "#2A6B46",
    },
}

FOCUS_WIDTH = 2
RADIUS = 8
PANEL_RADIUS = 12
CONTROL_HEIGHT = 38
SIDEBAR_WIDTH = 216
GAP_SMALL = 8
GAP = 16


def arrow_url(color):
    """Draw a small drop-down chevron in the theme colour and return its QSS url."""
    folder = Path(tempfile.gettempdir()) / "quote_comparison_icons"
    folder.mkdir(exist_ok=True)
    path = folder / f"arrow_{color.lstrip('#')}.png"
    if not path.exists():
        pixmap = QPixmap(24, 16)
        pixmap.fill(Qt.GlobalColor.transparent)
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(color))
        painter.drawPolygon(QPolygonF([QPointF(4, 4), QPointF(20, 4), QPointF(12, 13)]))
        painter.end()
        pixmap.save(str(path))
    return f'url("{path.as_posix()}")'


def check_url(color):
    """Draw a check mark for ticked boxes and return its QSS url."""
    folder = Path(tempfile.gettempdir()) / "quote_comparison_icons"
    folder.mkdir(exist_ok=True)
    path = folder / f"check_{color.lstrip('#')}.png"
    if not path.exists():
        pixmap = QPixmap(36, 36)
        pixmap.fill(Qt.GlobalColor.transparent)
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        pen = QPen(QColor(color), 5)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        painter.setPen(pen)
        painter.drawPolyline(
            QPolygonF([QPointF(8, 19), QPointF(15, 26), QPointF(28, 10)])
        )
        painter.end()
        pixmap.save(str(path))
    return f'url("{path.as_posix()}")'


def apply_theme(widget, name):
    """Set explicit palette roles and shared styles for the window's content."""
    colors = THEMES[name]
    palette = widget.palette()
    for role, token in {
        "Window": "canvas",
        "WindowText": "text",
        "Base": "surface",
        "AlternateBase": "header",
        "Text": "text",
        "Button": "surface",
        "ButtonText": "text",
        "Highlight": "selected",
        "HighlightedText": "text",
        "Link": "accent",
        "PlaceholderText": "muted",
    }.items():
        palette.setColor(getattr(QPalette.ColorRole, role), QColor(colors[token]))
    palette.setColor(
        QPalette.ColorGroup.Disabled, QPalette.ColorRole.Text, QColor(colors["muted"])
    )
    palette.setColor(
        QPalette.ColorGroup.Disabled,
        QPalette.ColorRole.ButtonText,
        QColor(colors["muted"]),
    )
    QApplication.instance().setPalette(palette)
    widget.setPalette(palette)
    widget.setStyleSheet(
        Template("""
        QWidget#shell, QWidget#page, QWidget#scrollBody {
            background: $canvas;
            color: $text;
        }
        QLabel { color: $text; background: transparent; }
        QLabel[role="brand"] { font-size: 19pt; font-weight: bold; }
        QLabel[role="title"] { font-size: 24pt; font-weight: bold; }
        QLabel[role="heading"] { font-size: 13pt; font-weight: bold; }
        QLabel[role="muted"] { color: $muted; }
        QLabel[role="fieldLabel"] { color: $text; font-weight: bold; padding-top: 4px; }
        QLabel[role="badge"] {
            background: $accent; color: $on_accent; font-weight: bold;
            border-radius: 14px; min-width: 28px; max-width: 28px;
            min-height: 28px; max-height: 28px; qproperty-alignment: AlignCenter;
        }
        QFrame[role="rule"] { background: $line; max-height: 1px; min-height: 1px; border: 0; }
        QLabel[role="metric"] { font-size: 16pt; font-weight: bold; }
        QLabel[role="accent"] { color: $accent; font-weight: bold; }
        QFrame[role="panel"], QFrame#footer {
            background: $surface;
            border: 1px solid $line;
            border-radius: ${panel_radius}px;
        }
        QFrame[role="kpiBest"] {
            background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 $ribbon, stop:1 $ribbon_end);
            border-radius: ${panel_radius}px;
        }
        QFrame[role="kpiSave"] {
            background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 $ok, stop:1 $ok_end);
            border-radius: ${panel_radius}px;
        }
        QFrame[role="kpiBest"] QLabel, QFrame[role="kpiSave"] QLabel { color: $on_rail; }
        QFrame[role="kpiBest"] QLabel[role="cardTitle"],
        QFrame[role="kpiSave"] QLabel[role="cardTitle"] { color: $rail_muted; }
        QLabel[role="kpiIcon"] {
            min-width: 34px; max-width: 34px; min-height: 34px; max-height: 34px;
            border-radius: 17px; background: $selected; color: $accent;
            font-size: 13pt; font-weight: bold; qproperty-alignment: AlignCenter;
        }
        QFrame[role="kpiBest"] QLabel[role="kpiIcon"],
        QFrame[role="kpiSave"] QLabel[role="kpiIcon"] {
            background: rgba(255, 255, 255, 0.22); color: #FFFFFF;
        }
        QLabel[role="chipOk"], QLabel[role="chipWarn"] {
            min-width: 26px; max-width: 40px; min-height: 22px; max-height: 22px;
            border-radius: 11px; font-weight: bold; qproperty-alignment: AlignCenter;
        }
        QLabel[role="chipOk"] { background: $success_bg; color: $success; }
        QLabel[role="chipWarn"] { background: $warning_bg; color: $warning; }
        QLabel[role="statusWarn"], QLabel[role="sampleRate"] {
            background: $warning_bg; color: $warning;
        }
        QLabel[role="statusError"] { background: $error_bg; color: $error; }
        QLabel[role="statusWarn"], QLabel[role="statusError"], QLabel[role="sampleRate"] {
            border-radius: 5px; padding: 2px 6px; font-weight: bold;
        }
        QPushButton[role="chip"] {
            min-height: 20px; padding: 2px 12px; border-radius: 14px;
            background: $header; border: 1px solid $line; color: $text;
        }
        QPushButton[role="chip"]:hover { background: $selected; border-color: $accent; }
        QFrame[role="empty"] {
            background: $surface; border: 2px dashed $line;
            border-radius: ${panel_radius}px;
        }
        QLabel[role="emptyTitle"] { font-size: 18pt; font-weight: bold; }
        QLabel[role="stepChip"] {
            background: $header; color: $text; border: 1px solid $line;
            border-radius: 14px; min-height: 26px; min-width: 120px;
            font-weight: bold; qproperty-alignment: AlignCenter;
        }
        QFrame[role="stepItem"] { background: transparent; border-radius: 8px; }
        QFrame[role="stepItem"][state="current"] {
            background: $side_item; border-left: 3px solid $side_item_edge;
        }
        QLabel[role="stepName"] { color: $side_muted; font-weight: bold; background: transparent; }
        QFrame[role="stepItem"][state="current"] QLabel[role="stepName"],
        QFrame[role="stepItem"][state="done"] QLabel[role="stepName"] { color: $side_text; }
        QFrame[role="stepItem"][state="current"] QLabel[role="stepName"] { color: $side_active_text; }
        QLabel[role="stepBadge"] {
            min-width: 22px; max-width: 22px; min-height: 22px; max-height: 22px;
            border-radius: 12px; border: 2px solid $side_muted; color: $side_muted;
            font-weight: bold; background: transparent; qproperty-alignment: AlignCenter;
        }
        QFrame[role="stepItem"][state="current"] QLabel[role="stepBadge"] {
            background: $side_badge_on; color: $side_badge_on_text; border-color: $side_badge_on;
        }
        QFrame[role="stepItem"][state="done"] QLabel[role="stepBadge"] {
            background: $success; color: $on_success; border-color: $success;
        }
        QFrame[role="railCard"] {
            background: $side_card; border-radius: 10px;
            border: 1px solid $side_card_edge;
        }
        QFrame[role="stat"] {
            background: $surface;
            border: 1px solid $line;
            border-radius: ${panel_radius}px;
        }
        QLabel[role="cardTitle"] { color: $muted; font-weight: bold; }
        QFrame[role="highlight"] {
            background: $selected;
            border-radius: ${panel_radius}px;
        }
        QFrame#header {
            background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 $side, stop:1 $side_end);
            border-radius: ${panel_radius}px;
            border: 1px solid $side_card_edge;
        }
        QFrame[role="resultHero"] {
            background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 $ribbon, stop:1 $ribbon_end);
            border-radius: ${panel_radius}px;
        }
        QFrame[role="resultHero"] QLabel { color: $on_rail; }
        QLabel[role="heroMetric"] { font-size: 18pt; font-weight: bold; }
        QFrame[role="resultHero"] QLabel[role="cardTitle"] { color: $rail_muted; }
        QLabel[role="brand"] { color: $side_text; font-size: 13pt; font-weight: bold; }
        QLabel[role="sidebarLabel"] { color: $side_muted; }
        QLabel[role="step"], QLabel[role="currentStep"] {
            padding: 10px 8px; font-weight: bold; color: $rail_muted;
        }
        QLabel[role="currentStep"] {
            color: $on_rail; background: $ribbon_end;
            border-left: 3px solid $rail_muted;
            border-radius: ${radius}px;
        }
        QLabel[role="fieldError"] { color: $error; font-weight: bold; }
        QLabel[level="info"], QLabel[level="warning"], QLabel[level="error"] {
            min-height: 20px;
            border: 1px solid $line;
            border-radius: ${radius}px;
        }
        QLabel[level="info"] {
            color: $text; background: $surface; border-left: 3px solid $accent;
        }
        QLabel[level="warning"] { color: $warning; background: $warning_bg; }
        QLabel[level="error"] { color: $error; background: $error_bg; }
        QPushButton, QLineEdit, QSpinBox, QDateEdit, QComboBox {
            min-height: ${inner_height}px; padding: 5px 10px;
            color: $text; background-color: $surface;
            border: 1px solid $edge;
            border-radius: ${radius}px;
        }
        QPushButton:hover, QLineEdit:hover, QSpinBox:hover, QDateEdit:hover,
        QComboBox:hover { background: $hover; }
        QPushButton[role="stepper"] { padding-left: 0; padding-right: 0; }
        QPushButton[role="quiet"] {
            color: $error; border-color: $line; background: transparent;
        }
        QPushButton[role="quiet"]:hover { background: $error_bg; border-color: $error; }
        QPushButton[role="quiet"]:disabled { color: $muted; background: transparent; }
        QComboBox QLineEdit { border: 0; padding: 0; background: transparent; }
        QComboBox::drop-down, QDateEdit::drop-down {
            subcontrol-origin: padding; subcontrol-position: center right;
            width: 30px; border: 0;
        }
        QComboBox::down-arrow, QDateEdit::down-arrow {
            image: $arrow; width: 12px; height: 8px;
        }
        QComboBox QListView {
            background: $surface; color: $text; border: 1px solid $edge;
            border-radius: ${radius}px; padding: 4px;
            outline: 0; selection-background-color: $selected; selection-color: $accent;
        }
        QComboBox QListView::item { min-height: ${control_height}px; padding: 0 8px; }
        QComboBox QListView::item:hover { background: $hover; color: $text; }
        QCalendarWidget QWidget { alternate-background-color: $header; }
        QCalendarWidget QWidget#qt_calendar_navigationbar { background: $selected; }
        QCalendarWidget QToolButton {
            color: $text; background: $selected; padding: 4px 8px;
            border: 0; border-radius: 6px; font-weight: bold;
        }
        QCalendarWidget QToolButton::menu-indicator { image: none; }
        QCalendarWidget QToolButton#qt_calendar_prevmonth,
        QCalendarWidget QToolButton#qt_calendar_nextmonth {
            font-size: 16pt; color: $accent; min-width: 28px;
        }
        QCalendarWidget QSpinBox {
            min-height: 22px; padding: 2px 6px; border: 1px solid $line;
            background: $surface;
        }
        QCalendarWidget QAbstractItemView { font-size: 10pt; outline: 0; }
        QCalendarWidget QToolButton:hover { background: $hover; }
        QCalendarWidget QAbstractItemView {
            color: $text; background: $surface;
            selection-color: $on_accent; selection-background-color: $accent;
        }
        QPushButton[role="primary"], QPushButton:checked {
            color: $on_accent; background: $accent;
            border-color: $accent; font-weight: bold;
        }
        QPushButton[role="primary"]:hover, QPushButton:checked:hover {
            text-decoration: underline;
        }
        QPushButton:disabled, QLineEdit:disabled, QSpinBox:disabled, QDateEdit:disabled {
            color: $muted; background: $header; border-color: $line;
        }
        QPushButton:focus, QLineEdit:focus, QSpinBox:focus, QDateEdit:focus,
        QComboBox:focus, QTableView:focus {
            border: ${focus_width}px solid $focus; padding: 4px 9px;
        }
        QTableView:focus { padding: 0; }
        QTableView[readonly="true"]:focus { border: 1px solid $edge; }
        QLineEdit[invalid="true"], QLineEdit[invalid="true"]:focus {
            border-color: $error;
        }
        QFrame#header QPushButton:!checked {
            background: transparent; color: $side_text; border-color: $side_card_edge;
        }
        QFrame#header QPushButton:!checked:hover { background: $side_card; }
        QFrame#header QPushButton:focus { border-color: $side_text; }
        QFrame#sidebarTools {
            background: $side_card; border: 1px solid $side_card_edge; border-radius: 10px;
        }
        QFrame#sidebarTools QPushButton {
            min-height: 30px; max-height: 30px; border: 1px solid transparent; border-radius: 6px;
        }
        QFrame#sidebarTools QPushButton[role="appearanceTool"] { padding: 0; }
        QFrame#sidebarTools QPushButton[role="appearanceTool"]:checked {
            background: $accent; border-color: $accent; color: $on_accent;
        }
        QFrame#sidebarTools QPushButton[role="sidebarAbout"] {
            padding: 0 6px; border-left: 1px solid $side_card_edge; font-weight: 600;
        }
        QFrame#sidebarTools QPushButton:!checked:hover { background: $hover; }
        QFrame#sidebarTools QPushButton:focus { border: 1px solid $focus; }

        QPushButton[role="link"] {
            background: transparent; border: 0; padding: 0; min-height: 0;
            color: $side_text; text-decoration: underline; text-align: left;
        }
        QFrame[role="excelStrip"] {
            background: $success_bg; border: 1px solid $success; border-radius: 10px;
        }
        QFrame[role="excelStrip"] QLabel { background: transparent; }
        QPushButton[role="excel"] {
            background: $surface; color: $success; border: 1px solid $success;
            font-weight: bold; padding: 5px 14px;
        }
        QPushButton[role="excel"]:hover { background: $success; color: $on_success; }
        QDialog#about { background: $canvas; }
        QPushButton[role="aboutLink"] {
            background: $surface; border: 1px solid $line; color: $text;
            min-height: 23px; padding: 2px 8px; font-size: 9pt;
        }
        QPushButton[role="aboutLink"]:hover { background: $hover; border-color: $accent; }
        QPushButton[role="aboutLink"]:focus { padding: 2px 8px; border-color: $focus; }

        QLabel[role="aboutTitle"] { font-size: 17pt; font-weight: bold; }
        QLabel[role="versionChip"] {
            background: $selected; color: $accent; font-weight: bold;
            border-radius: 11px; padding: 2px 10px; min-height: 18px;
        }
        QLabel[role="bullet"] { color: $text; }
        QLabel[role="tag"] {
            background: $accent; color: $on_accent; font-weight: bold;
            border-radius: 6px; min-width: 52px; max-width: 52px;
            min-height: 22px; max-height: 22px; qproperty-alignment: AlignCenter;
        }
        QLabel[role="tagOld"] {
            background: $header; color: $muted; font-weight: bold; border: 1px solid $line;
            border-radius: 6px; min-width: 50px; max-width: 50px;
            min-height: 20px; max-height: 20px; qproperty-alignment: AlignCenter;
        }
        QPushButton[role="social"] { font-weight: bold; padding: 5px 14px; }
        QPushButton[brand="github"] { background: #24292F; color: #FFFFFF; border-color: #57606A; }
        QPushButton[brand="github"]:hover { background: #3A4048; }
        QPushButton[brand="linkedin"] { background: #0A66C2; color: #FFFFFF; border-color: #0A66C2; }
        QPushButton[brand="linkedin"]:hover { background: #004182; }
        QPushButton[brand="web"] { background: $accent; color: $on_accent; border-color: $accent; }
        QPushButton[brand="web"]:hover { background: $focus; }
        QLabel[role="copyright"] { color: $muted; font-size: 9pt; }
        QPushButton:checked:focus, QPushButton[role="primary"]:focus {
            border: ${focus_width}px solid $canvas; padding: 4px 9px;
            text-decoration: underline;
        }
        QCheckBox {
            color: $text; font-weight: bold; spacing: 10px;
            padding: 6px 8px; border: 2px solid transparent;
        }
        QCheckBox::indicator {
            width: 18px; height: 18px; border-radius: 5px;
            border: 2px solid $edge; background: $surface;
        }
        QCheckBox:hover { background: $hover; border-radius: ${radius}px; }
        QCheckBox::indicator:hover { border-color: $accent; }
        QCheckBox::indicator:checked {
            background: $accent; border-color: $accent; image: $check;
        }
        QCheckBox::indicator:disabled { border-color: $line; background: $header; }
        QCheckBox:focus { border-color: $focus; border-radius: ${radius}px; }
        QProgressBar {
            background: $header; border: 1px solid $line;
            border-radius: 3px; min-height: 5px; max-height: 5px;
        }
        QProgressBar::chunk { background: $accent; border-radius: 2px; }
        QTableView {
            alternate-background-color: $stripe;
            color: $text; background: $surface; gridline-color: $line;
            border: ${focus_width}px solid $line;
            border-radius: ${radius}px;
            selection-background-color: $selected;
            selection-color: $text;
        }
        QTableWidget::item { padding: 4px; border-bottom: 1px solid $line; }
        QTableWidget QLineEdit { min-height: 0; padding: 2px 4px; }
        QTableWidget QComboBox { min-height: 0; padding: 2px 6px; }
        QTableWidget::item:hover { background: $hover; }
        QTableWidget::item:selected { border-bottom: 2px solid $accent; }
        QTableWidget::item:focus { border: 2px solid $focus; background: transparent; }
        QTableWidget::item:selected:focus { background: $selected; }
        QTableWidget[readonly="true"]::item:focus { border: 0; border-bottom: 2px solid $accent; }
        QHeaderView::section {
            background: $header; color: $text;
            border: 0; border-bottom: 1px solid $line;
            padding: 8px; font-weight: bold;
        }
        QScrollArea { background: transparent; border: 0; }
        QScrollBar:vertical, QScrollBar:horizontal { background: $header; border: 0; }
        QScrollBar:vertical { width: 11px; }
        QScrollBar:horizontal { height: 11px; }
        QScrollBar::handle { background: $edge; border-radius: 4px; min-height: 24px; min-width: 24px; }
        QScrollBar::handle:hover { background: $accent; }
        QScrollBar::add-line, QScrollBar::sub-line { width: 0; height: 0; }
        QScrollBar::add-page, QScrollBar::sub-page { background: transparent; }
        """).substitute(
            colors
            | {
                "radius": RADIUS,
                "panel_radius": PANEL_RADIUS,
                "focus_width": FOCUS_WIDTH,
                "control_height": CONTROL_HEIGHT,
                "inner_height": CONTROL_HEIGHT - 2 * FOCUS_WIDTH - GAP_SMALL,
                "arrow": arrow_url(colors["muted"]),
                "check": check_url(colors["on_accent"]),
            }
        )
    )
