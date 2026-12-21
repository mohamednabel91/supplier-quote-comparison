"""About window: what the tool does, its version and links to the author."""

from pathlib import Path

from PySide6.QtCore import QSize, Qt, QUrl
from PySide6.QtGui import QDesktopServices, QIcon
from PySide6.QtSvgWidgets import QSvgWidget
from PySide6.QtWidgets import (
    QDialog,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
)

from quote_comparison import __version__
from quote_comparison.desktop_art import about_link_icon, logo_pixmap
from quote_comparison.desktop_results import label, panel
from quote_comparison.desktop_theme import GAP, GAP_SMALL

TITLE = "Supplier Quote Comparison"
AUTHOR = "Mohamed Nabel"
ROLE = "Procurement & Operations Professional | Python Automation"
COPYRIGHT = f"© 2026 {AUTHOR}"
WHATS_NEW = (
    "New in 1.10.1: Improved the sidebar and About window.",
    "New in 1.10.0: Added the commercial comparison matrix.",
    "New in 1.9.1: Totals are exact to the fils.",
    "New in 1.9.0: Added PDF report export.",
    "New in 1.8.1: Added the developer logo.",
    "New in 1.8.0: desktop app with Light and Dark themes.",
)
LINKS = (
    ("GitHub", "github", "https://github.com/mohamednabel91"),
    (
        "LinkedIn",
        "linkedin",
        "https://www.linkedin.com/in/mohamed-nabel-abdeldayem-b80174a5/",
    ),
    ("Website", "web", "https://mohamed-nabel.pages.dev/"),
)

# The author's personal mark, copied unchanged from the brand kit.
ASSETS = Path(__file__).resolve().parent / "assets"
DEVELOPER_LOGOS = {
    "light": ASSETS / "mn-logo-light.svg",
    "dark": ASSETS / "mn-logo-dark.svg",
}
DEVELOPER_LOGO_SIZE = QSize(40, 40)


class AboutDialog(QDialog):
    def __init__(self, parent=None, theme=None):
        super().__init__(parent)
        self.setObjectName("about")
        self.setWindowTitle(f"About {TITLE}")
        self.setMinimumWidth(455)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(GAP + 4, GAP + 4, GAP + 4, GAP)
        layout.setSpacing(GAP_SMALL + 4)

        head = QHBoxLayout()
        head.setSpacing(14)
        logo = QLabel()
        logo.setPixmap(logo_pixmap(52))
        logo.setFixedSize(52, 52)
        head.addWidget(logo)
        titles = QVBoxLayout()
        titles.setSpacing(4)
        titles.addWidget(label(TITLE, "aboutTitle"))
        chips = QHBoxLayout()
        chips.addWidget(label(f"Version {__version__}", "versionChip"))
        chips.addStretch()
        titles.addLayout(chips)
        head.addLayout(titles, 1)
        layout.addLayout(head)
        updates = QVBoxLayout()
        updates.setSpacing(2)
        for line in WHATS_NEW:
            updates.addWidget(label(line, "muted"))
        layout.addLayout(updates)
        developer = QHBoxLayout()
        developer.setSpacing(GAP_SMALL + 4)
        self.developer_logo = QSvgWidget()
        self.developer_logo.setObjectName("aboutLogo")
        self.developer_logo.setAccessibleName(f"{AUTHOR} logo")
        self.developer_logo.setFixedSize(DEVELOPER_LOGO_SIZE)
        self.developer_logo.renderer().setAspectRatioMode(
            Qt.AspectRatioMode.KeepAspectRatio
        )
        developer.addWidget(self.developer_logo, 0, Qt.AlignmentFlag.AlignVCenter)
        developer_text = QVBoxLayout()
        developer_text.setSpacing(2)
        developer_text.addWidget(label(f"Developed by {AUTHOR}", "heading"))
        developer_text.addWidget(label(ROLE, "muted"))
        developer.addLayout(developer_text, 1)
        layout.addLayout(developer)
        self.set_theme(theme or getattr(parent, "theme", "light"))
        features, contents = panel()
        contents.addWidget(label("What you can do", "heading"))
        for feature in (
            "Enter supplier quotes manually or import an Excel template.",
            "Compare total costs in KWD using the exchange rates you enter.",
            "Rank offers by price and delivery, and check quote validity and lead time.",
            "Record commercial terms for each quote and export the comparison matrix.",
            "See why quotes were excluded and export the comparison to Excel.",
            "Send a one-page PDF report of the result to a manager for approval.",
        ):
            row = QHBoxLayout()
            row.setSpacing(GAP_SMALL)
            row.addWidget(label("•", "accent"), 0, Qt.AlignmentFlag.AlignTop)
            row.addWidget(label(feature, wrap=True), 1)
            contents.addLayout(row)
        layout.addWidget(features)

        links = QHBoxLayout()
        links.setSpacing(GAP_SMALL)
        links.addStretch()
        self.link_buttons = {}
        for text, brand, url in LINKS:
            control = QPushButton(QIcon(about_link_icon(brand)), text)
            control.setProperty("role", "aboutLink")
            control.setIconSize(QSize(17, 17))
            control.setAccessibleName(f"Open {text}")
            control.setToolTip(url)
            control.setCursor(Qt.CursorShape.PointingHandCursor)
            control.clicked.connect(
                lambda _=False, target=url: QDesktopServices.openUrl(QUrl(target))
            )
            links.addWidget(control)
            self.link_buttons[brand] = control
        links.addStretch()
        layout.addLayout(links)

        foot = QGridLayout()
        copyright_text = label(COPYRIGHT, "copyright")
        close = QPushButton("Close")
        close.setProperty("role", "primary")
        close.setDefault(True)
        close.clicked.connect(self.accept)
        side_width = close.sizeHint().width()
        for column in (0, 2):
            foot.setColumnMinimumWidth(column, side_width)
            foot.setColumnStretch(column, 1)
        foot.addWidget(copyright_text, 0, 0, 1, 3, Qt.AlignmentFlag.AlignCenter)
        foot.addWidget(close, 0, 2, Qt.AlignmentFlag.AlignRight)
        layout.addLayout(foot)

    def set_theme(self, theme):
        """Show the logo file that matches the Light or Dark theme."""
        self.logo_theme = theme if theme in DEVELOPER_LOGOS else "light"
        self.developer_logo.load(str(DEVELOPER_LOGOS[self.logo_theme]))
