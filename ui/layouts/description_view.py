"""A layout's description as read-only words, with each [[hotkey]] drawn as key caps in the line (see
services/layouts/description_markup.py for what a maker may write). It grows to the height of its words."""
import html

from PySide6.QtCore import QRectF, QSize, QUrl, Qt
from PySide6.QtGui import QColor, QPainter, QPen, QPixmap, QTextDocument
from PySide6.QtWidgets import QFrame, QSizePolicy, QTextBrowser, QWidget

from services.layouts import description_markup
from ui.hotkeys.hotkey_button import cap_height, caps_of, caps_width, paint_caps


CAP_SCALE = 4  # The caps are drawn this many times larger than they are shown, so they stay sharp.


class DescriptionView(QTextBrowser):
    """Words with key caps in them. Same small interface as the label it replaces: setText() and text() (the plain words)."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setOpenLinks(False)
        self.setStyleSheet("background: transparent;")
        self.viewport().setAutoFillBackground(False)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.document().setDocumentMargin(0)
        self.setViewportMargins(12, 0, 0, 0)  # The words start a little in from the title above them.
        self._source = ""
        self._plain = ""
        self._pictures = 0

    def setText(self, text: str) -> None:
        """Shows the description: titles, lists, dividers, bold and italic words, and each [[hotkey]] as key caps."""
        self._source = text or ""
        self._plain = description_markup.plain(self._source)
        self._pictures = 0
        parts: list[str] = []
        in_list = ""  # "ul" or "ol" while a list is open
        for block in description_markup.blocks(self._source):
            wanted = {"bullet": "ul", "number": "ol"}.get(block.kind, "")
            if in_list and in_list != wanted:
                parts.append(f"</{in_list}>")
                in_list = ""
            line = self._line_html(block.pieces)
            if block.kind == "divider":
                parts.append('<hr style="margin: 6px 0;">')
            elif block.kind == "title":
                parts.append(f'<p style="margin: 8px 0 2px 0;"><span style="font-size: 13px; font-weight: bold;">{line}</span></p>')
            elif wanted:
                if not in_list:
                    parts.append(f'<{wanted} style="margin: 2px 0 2px 0;">')
                    in_list = wanted
                parts.append(f"<li>{line}</li>")
            else:
                parts.append(f'<p style="margin: 0 0 2px 0;">{line or "&nbsp;"}</p>')
        if in_list:
            parts.append(f"</{in_list}>")
        self.setHtml("".join(parts))
        self.setAccessibleName(self._plain)
        self._fit_height()

    def _line_html(self, pieces: list) -> str:
        """One line as the page's own markup. Words are escaped, so nothing typed in a description is ever taken as markup."""
        out: list[str] = []
        for piece in pieces:
            if piece.text:
                words = html.escape(piece.text)
                words = f'<span style="white-space: pre-wrap;">{words}</span>'  # Several spaces show as typed.
                words = f"<b>{words}</b>" if piece.bold else words
                out.append(f"<i>{words}</i>" if piece.italic else words)
                continue
            caps = caps_of(piece.hotkey)
            if caps is None:
                out.append(html.escape(description_markup.spoken(piece.hotkey)))
                continue
            name = f"cap{self._pictures}"
            self._pictures += 1
            picture, width, height = self._cap_picture(piece.hotkey)
            self.document().addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), picture)
            # The size is said in the tag: the picture is drawn several times larger, and the page shrinks it smoothly to this.
            out.append(f'<img src="{name}" width="{width}" height="{height}" style="vertical-align: middle;">')
        return "".join(out)

    def text(self) -> str:
        """The description as plain words (each hotkey written out), for reading aloud."""
        return self._plain

    def _cap_picture(self, hotkey: str) -> tuple[QPixmap, int, int]:
        """The key caps of a hotkey as a picture, and the size (in pixels on screen) it is shown at."""
        caps = caps_of(hotkey)
        font = self.font()
        width, height = caps_width(caps, font) + 12, cap_height(font) + 6
        picture = QPixmap(width * CAP_SCALE, height * CAP_SCALE)
        picture.fill(Qt.GlobalColor.transparent)
        painter = QPainter(picture)
        painter.scale(CAP_SCALE, CAP_SCALE)
        # The button the keys sit on: a light box with square corners and a thin edge, like the hotkey buttons elsewhere in the app.
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(QPen(QColor("#9aa1a9"), 1))
        painter.setBrush(QColor("#eef0f2"))
        painter.drawRect(QRectF(0.5, 0.5, width - 1, height - 1))
        paint_caps(painter, QRectF(0, 0, width, height), caps, font, QColor(self.palette().buttonText().color()))
        painter.end()
        return picture, width, height

    def _fit_height(self) -> None:
        width = max(self.viewport().width(), 100)
        self.document().setTextWidth(width)
        self.setFixedHeight(int(self.document().size().height()) + 2)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._fit_height()

    def sizeHint(self) -> QSize:
        return QSize(200, int(self.document().size().height()) + 2)
