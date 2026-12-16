"""Headless checks of the desktop workflow and its binding to the engine."""

from datetime import date

import pytest
from openpyxl import Workbook, load_workbook

pytest.importorskip("PySide6", reason="Desktop dependencies are optional")

from PySide6.QtCore import QSettings, Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QFileDialog, QLabel, QMessageBox

from quote_comparison.config import LEGACY_TEMPLATE_HEADERS, TEMPLATE_HEADERS
from quote_comparison.desktop_fields import CurrencyCombo
from quote_comparison.desktop_ui import SETTINGS_KEY, DesktopWindow


@pytest.fixture(scope="module")
def app():
    return QApplication.instance() or QApplication(
        ["desktop-tests", "-platform", "offscreen"]
    )


@pytest.fixture
def window(app, tmp_path):
    settings = QSettings(str(tmp_path / "theme.ini"), QSettings.Format.IniFormat)
    widget = DesktopWindow(settings)
    widget.show()
    app.processEvents()
    yield widget
    widget.close()


def test_sample_navigation_stale_guard_and_persisted_theme(window, app):
    assert not window.action.isEnabled()
    assert "at least two" in window.footer_message.text()
    window._load_sample()
    window.action.click()
    assert window.pages.currentIndex() == 1
    assert "3 eligible  ·  3 excluded" in window.preview.text()
    window.action.click()
    assert window.pages.currentIndex() == 2
    snapshot = window.session.snapshot
    assert snapshot.summary["Max Savings vs. Highest (KWD)"] == 15.0
    assert (
        window.results.eligible.item(1, 4).data(Qt.ItemDataRole.AccessibleTextRole)
        == "46.1"
    )
    assert window.results.excluded.rowCount() == 3
    excluded = window.results.excluded
    assert excluded.columnCount() == 3
    assert "exceeds" in excluded.item(0, 2).toolTip()
    assert any(
        "exceeds" in label.text()
        for label in excluded.cellWidget(0, 2).findChildren(QLabel)
    )
    assert window.action.isEnabled()

    window.theme_buttons["Dark"].click()
    window.results.excluded.selectRow(1)
    assert "missing" in excluded.item(1, 2).toolTip()
    assert window.session.can_export
    stored = QSettings(window.settings.fileName(), QSettings.Format.IniFormat)
    reopened = DesktopWindow(stored)
    assert stored.value(SETTINGS_KEY) == "dark"
    assert reopened.theme_buttons["Dark"].isChecked()
    reopened.close()

    window.activateWindow()
    app.processEvents()
    window.back.click()
    app.processEvents()
    assert window.quantity.hasFocus()
    QTest.keyClick(window.quantity, Qt.Key.Key_Up)
    assert window.session.is_stale
    assert not window.session.can_export
    assert "Compare again" in window.footer_message.text()
    window.action.click()
    assert window.action.isEnabled()
    assert window.session.snapshot.conditions.quantity == 101
    assert snapshot.conditions.quantity == 100


def test_quote_grid_add_edit_remove_and_back_preserve_inputs(window):
    window._load_sample()
    window._add_quote()
    assert window.quote_table.rowCount() == 7
    window._remove_quote()
    assert window.quote_table.rowCount() == 6
    window.quote_table.item(0, 0).setText("Synthetic supplier")
    window.action.click()
    window.rate_fields["USD"].setText("0.401")
    window.back.click()
    assert window.quote_table.item(0, 0).text() == "Synthetic supplier"
    window.action.click()
    assert window.rate_fields["USD"].text() == "0.401"
    window.rate_fields["USD"].clear()
    window.action.click()
    assert window.pages.currentIndex() == 1
    assert "positive exchange rate" in window.conditions_message.text()
    assert window.session.snapshot is None
    assert "3 eligible" in window.preview.text()


def write_quotes(path, headers, records):
    workbook = Workbook()
    workbook.active.append(headers)
    for record in records:
        workbook.active.append(record)
    workbook.save(path)


def test_import_feedback_and_one_or_zero_eligible(window, tmp_path):
    legacy = tmp_path / "legacy.xlsx"
    write_quotes(legacy, LEGACY_TEMPLATE_HEADERS, [("A", 1, 0, 3), ("B", 2, 0, 2)])
    broken = tmp_path / "broken.xlsx"
    write_quotes(broken, TEMPLATE_HEADERS, [("A", -2, 0, 3, "KWD", None)])
    window._import_file(legacy)
    assert "no Valid Until column" in window.legacy_message.text()
    window._import_file(broken)
    assert "row 2" in window.quote_message.text().lower()
    assert "correct" in window.quote_message.text().lower()
    assert window.quote_table.rowCount() == 2

    window.action.click()
    window.check_expiry.setChecked(True)
    assert "Unconfirmed" in window.conditions_message.text()
    window.action.click()
    assert "No eligible offers" in window.results.message.text()
    assert window.results.excluded.item(0, 1).text() == "2"
    assert window.results.excluded.item(0, 2).text() == "100.000"
    assert window.action.isEnabled()

    window.back.click()
    window.back.click()
    window.quote_table.item(0, 5).setText(date.today().isoformat())
    window.action.click()
    window.action.click()
    assert "One eligible offer" in window.results.message.text()
    assert window.results.eligible.item(0, 0).text() == "—"
    assert window.results.eligible.item(0, 4).text() == "—"
    assert not window.results.cards[3][0].isVisible()
    assert window.action.isEnabled()


def test_named_tie_and_exact_save_paths(window, tmp_path, monkeypatch):
    source = tmp_path / "ties.xlsx"
    write_quotes(
        source,
        TEMPLATE_HEADERS,
        [("Synthetic A", 1, 0, 5, "KWD", None), ("Synthetic B", 2, 0, 1, "KWD", None)],
    )
    template = tmp_path / "chosen-template.xlsx"
    report = tmp_path / "chosen-report.xlsx"
    paths = iter((template, template, report))
    monkeypatch.setattr(
        QFileDialog, "getSaveFileName", lambda *_args, **_kwargs: (str(next(paths)), "")
    )
    monkeypatch.setattr(
        QMessageBox, "warning", lambda *_args: QMessageBox.StandardButton.Ok
    )
    window._choose_template()
    assert template.exists()
    window._import_file(source)
    window.action.click()
    window.priority_buttons["Custom"].click()
    window.custom_weight.setValue(50)
    window.action.click()
    assert "Synthetic A, Synthetic B" in window.results.ties.text()
    assert [window.results.eligible.item(row, 0).text() for row in range(2)] == [
        "1",
        "2",
    ]
    window.action.click()
    assert report.exists()
    assert str(report) in window.footer_message.text()
    workbook = load_workbook(report)
    assert "Exchange Rates" in workbook.sheetnames
    workbook.close()


def test_pdf_button_follows_can_export_and_never_overwrites(
    window, app, tmp_path, monkeypatch
):
    assert not window.export_pdf.isVisible()
    window._load_sample()
    window.action.click()
    assert not window.export_pdf.isVisible()
    window.action.click()
    assert window.pages.currentIndex() == 2
    assert window.export_pdf.isVisible()
    assert window.session.can_export
    assert window.export_pdf.isEnabled()

    existing = tmp_path / "taken.pdf"
    existing.write_bytes(b"keep")
    chosen = tmp_path / "approval"
    answers = iter((str(existing), str(chosen)))
    asked = []

    def save_dialog(_parent, caption, suggested, file_filter, **_kwargs):
        asked.append((caption, suggested, file_filter))
        return next(answers), ""

    warnings = []
    monkeypatch.setattr(QFileDialog, "getSaveFileName", save_dialog)
    monkeypatch.setattr(
        QMessageBox,
        "warning",
        lambda *args: warnings.append(args[2]) or QMessageBox.StandardButton.Ok,
    )
    window.export_pdf.click()
    assert asked[0] == ("Export PDF", "quote-comparison.pdf", "PDF documents (*.pdf)")
    assert asked[1][1] == str(existing)
    assert "already exists" in warnings[0]
    assert existing.read_bytes() == b"keep"
    saved = tmp_path / "approval.pdf"
    assert saved.read_bytes().startswith(b"%PDF")
    assert f"Saved to {saved}" in window.footer_message.text()

    window.back.click()
    window.quantity.setValue(window.quantity.value() + 1)
    assert not window.session.can_export
    assert not window.export_pdf.isVisible()
    window.action.click()
    assert window.session.can_export and window.export_pdf.isEnabled()


def test_narrow_layout_stacks_panels(window, app):
    window._load_sample()
    window.action.click()
    window.action.click()
    window.resize(700, 520)
    app.processEvents()
    assert not window._wide
    assert window.results.excluded_panel.y() > window.results.eligible_panel.y()
    assert window.action.isVisible()
    assert window.action.isEnabled()


def test_currency_search_commits_code_and_preserves_custom_code(window, app):
    window._load_sample()
    table = window.quote_table
    table.editItem(table.item(0, 1))
    app.processEvents()
    editor = next(
        editor for editor in table.findChildren(CurrencyCombo) if editor.isVisible()
    )
    field = editor.lineEdit()
    field.selectAll()
    QTest.keyClicks(field, "dollar")
    completer = editor.completer()
    assert completer.completionCount() == 1
    assert completer.currentCompletion().startswith("USD")
    QTest.keyClick(completer.popup(), Qt.Key.Key_Down)
    QTest.keyClick(completer.popup(), Qt.Key.Key_Return)
    app.processEvents()
    assert table.item(0, 1).text() == "USD"

    table.editItem(table.item(0, 1))
    app.processEvents()
    editor = next(
        editor for editor in table.findChildren(CurrencyCombo) if editor.isVisible()
    )
    field = editor.lineEdit()
    field.selectAll()
    QTest.keyClicks(field, "jpy")
    QTest.keyClick(field, Qt.Key.Key_Return)
    app.processEvents()
    assert table.item(0, 1).text() == "JPY"


def test_edited_rates_lose_sample_label(window):
    window._load_sample()
    window.action.click()
    assert window.sample_rate_notice.isVisible()
    assert window.findChild(QLabel, "sampleRate_USD").isVisible()
    window.rate_fields["USD"].setText("0.3100")
    assert not window.findChild(QLabel, "sampleRate_USD").isVisible()
    assert window.findChild(QLabel, "sampleRate_EUR").isVisible()


@pytest.mark.parametrize("width", [680, 1160])
def test_sidebar_tools_fit_in_both_themes(window, app, width):
    window.resize(width, 760)
    app.processEvents()
    for theme in ("Dark", "Light"):
        window.theme_buttons[theme].click()
        controls = (*window.theme_buttons.values(), window.about_button)
        parent = window.about_button.parentWidget()
        for control in controls:
            assert control.isVisible()
            assert parent.rect().contains(control.geometry())
            assert control.height() >= control.iconSize().height() + 8
            assert not control.icon().isNull()
            assert control.accessibleName()
        assert window.theme_buttons[theme].isChecked()


def test_about_displays_version_and_opens_developer_links(window, monkeypatch):
    from quote_comparison import __version__, desktop_about

    opened = []
    monkeypatch.setattr(
        desktop_about.QDesktopServices,
        "openUrl",
        lambda url: opened.append(url.toString()),
    )
    dialog = desktop_about.AboutDialog(window)
    labels = [control.text() for control in dialog.findChildren(QLabel)]
    assert f"Version {__version__}" in labels
    assert "What you can do" in labels
    assert "© 2026 Mohamed Nabel" in labels
    for _, brand, target in desktop_about.LINKS:
        control = dialog.link_buttons[brand]
        assert not control.icon().isNull()
        control.click()
        assert opened[-1] == target
    dialog.close()


def test_about_shows_developer_logo_for_each_theme(window, app):
    from PySide6.QtSvgWidgets import QSvgWidget

    from quote_comparison import desktop_about

    for theme in ("light", "dark"):
        window._apply_theme(theme)
        dialog = desktop_about.AboutDialog(window, window.theme)
        dialog.show()
        app.processEvents()
        logo = dialog.findChild(QSvgWidget, "aboutLogo")
        assert logo is not None and logo.isVisible()
        assert logo.renderer().isValid()
        assert logo.accessibleName() == "Mohamed Nabel logo"
        assert logo.height() == 28
        assert logo.width() >= 48
        assert dialog.logo_theme == theme
        text = next(
            control
            for control in dialog.findChildren(QLabel)
            if control.text() == "Developed by Mohamed Nabel"
        )
        assert (
            logo.mapTo(dialog, logo.rect().topLeft()).x()
            < text.mapTo(dialog, text.rect().topLeft()).x()
        )
        dialog.close()


def test_about_logo_follows_theme_change(app):
    from quote_comparison import desktop_about

    dialog = desktop_about.AboutDialog(theme="light")
    assert dialog.logo_theme == "light"
    dialog.set_theme("dark")
    assert dialog.logo_theme == "dark"
    assert dialog.developer_logo.renderer().isValid()
    dialog.set_theme("unknown")
    assert dialog.logo_theme == "light"
    dialog.close()
