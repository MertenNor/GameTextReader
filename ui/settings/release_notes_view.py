"""Shows release notes (written in Markdown on GitHub) the way GitHub's release page does: a big title, a rule under
the headings, bullet lists, code in grey, and a line between releases."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QTextBrowser

STYLE = """
h1 { font-size: 22px; font-weight: 600; }
h2 { font-size: 18px; font-weight: 600; }
h3 { font-size: 15px; font-weight: 600; }
code, pre { font-family: Consolas, monospace; background-color: #e2e2e2; }
a { color: #0969da; }
"""


def show_markdown(view: QTextBrowser, markdown: str) -> None:
    # A text field with a cursor: click in it or Tab to it, then arrow keys, select and copy (a screen reader reads it by line).
    view.setTextInteractionFlags(Qt.TextInteractionFlag.TextBrowserInteraction | Qt.TextInteractionFlag.TextSelectableByKeyboard)
    view.document().setDefaultStyleSheet(STYLE)
    view.setMarkdown(markdown)
