"""The document editor: Qt's rich text editor, kept to what a .docx of ours holds (styles Title, Subtitle,
Heading 1-3, Quote, Normal; bold, italic, underline, links; bulleted and numbered lists in three levels; tables;
pictures; page breaks), and turned to and from bludocs.docmodel for saving and opening."""

from __future__ import annotations

from PyQt6.QtCore import Qt, QUrl
from PyQt6.QtGui import (QAction, QColor, QFont, QImage, QKeySequence, QTextBlockFormat, QTextCharFormat,
                         QTextCursor, QTextDocument, QTextFormat, QTextImageFormat, QTextListFormat,
                         QTextTableFormat, QTextLength)
from PyQt6.QtWidgets import QComboBox, QInputDialog, QTextEdit, QToolBar, QVBoxLayout

from .. import docmodel, docx, ooxml
from ..docmodel import Cell, Document, Image, PageBreak, Paragraph, Run, Table
from ..i18n import tr
from .common import Editor, tell

STYLE_PROPERTY = QTextFormat.Property.UserProperty.value + 1
STYLE_ORDER = ["normal", "title", "subtitle", "h1", "h2", "h3", "quote"]
LOOK = {   # point size, bold, italic, colour, space before, space after
    "normal": (11, False, False, None, 0, 6),
    "title": (26, False, False, "#1F4E79", 0, 8),
    "subtitle": (14, False, False, "#595959", 0, 12),
    "h1": (16, True, False, "#2F5496", 14, 4),
    "h2": (13, True, False, "#2F5496", 10, 4),
    "h3": (12, True, False, "#1F3763", 8, 4),
    "quote": (11, False, True, "#404040", 8, 8),
}
PX_PER_EMU = 1 / ooxml.EMU_PER_PX
MAX_PICTURE_PX = 620


def char_format(style: str) -> QTextCharFormat:
    size, bold, italic, color, _b, _a = LOOK[style]
    fmt = QTextCharFormat()
    fmt.setFontPointSize(size)
    fmt.setFontWeight(QFont.Weight.Bold if bold else QFont.Weight.Normal)
    fmt.setFontItalic(italic)
    fmt.setForeground(QColor(color) if color else QColor("#000000"))
    return fmt


def block_format(style: str, align: str = "left") -> QTextBlockFormat:
    fmt = QTextBlockFormat()
    _size, _bold, _italic, _color, before, after = LOOK[style]
    fmt.setProperty(STYLE_PROPERTY, style)
    fmt.setHeadingLevel(int(style[1]) if style in ("h1", "h2", "h3") else 0)
    fmt.setTopMargin(before)
    fmt.setBottomMargin(after)
    if style == "quote":
        fmt.setLeftMargin(48)
        fmt.setRightMargin(48)
        align = "center"
    fmt.setAlignment({"center": Qt.AlignmentFlag.AlignHCenter, "right": Qt.AlignmentFlag.AlignRight,
                      "justify": Qt.AlignmentFlag.AlignJustify}.get(align, Qt.AlignmentFlag.AlignLeft))
    return fmt


def style_of(block) -> str:
    value = block.blockFormat().property(STYLE_PROPERTY)
    if value in LOOK:
        return value
    level = block.blockFormat().headingLevel()
    return f"h{min(level, 3)}" if level else "normal"


def align_of(fmt: QTextBlockFormat) -> str:
    a = fmt.alignment()
    if a & Qt.AlignmentFlag.AlignHCenter:
        return "center"
    if a & Qt.AlignmentFlag.AlignRight:
        return "right"
    if a & Qt.AlignmentFlag.AlignJustify:
        return "justify"
    return "left"


class Converter:
    """docmodel.Document <-> QTextDocument, with the pictures' bytes kept by resource name."""

    def __init__(self):
        self.pictures: dict[str, ooxml.Picture] = {}

    # model -> Qt
    def fill(self, qdoc: QTextDocument, doc: Document) -> None:
        qdoc.clear()
        self.pictures.clear()
        cursor = QTextCursor(qdoc)
        ready = True          # the cursor is in an empty block to fill (the first one, or the one after a table)
        page_break = False
        lists: dict[tuple[str, int, int], object] = {}
        for block in doc.blocks:
            if isinstance(block, PageBreak):
                page_break = True
                continue
            if isinstance(block, Table):
                # Qt puts a table right after the block the cursor is in, and always leaves an empty block after it
                if block.rows:
                    self._table(cursor, block)
                    ready = True
                continue
            if not ready:
                cursor.insertBlock(QTextBlockFormat(), QTextCharFormat())     # fresh: not in the list above
            ready = False
            if isinstance(block, Paragraph):
                self._paragraph(cursor, block, lists, page_break)
            elif isinstance(block, Image):
                self._image(qdoc, cursor, block, page_break)
            page_break = False
        if page_break:
            cursor.insertBlock()
            fmt = block_format("normal")
            fmt.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
            cursor.setBlockFormat(fmt)
        qdoc.setModified(False)

    def _paragraph(self, cursor, p: Paragraph, lists, page_break=False, in_cell=False):
        style = p.style if p.style in LOOK else "normal"
        fmt = block_format(style, p.align)
        if page_break:
            fmt.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
        cursor.setBlockFormat(fmt)
        cursor.setBlockCharFormat(char_format(style))
        if p.list_kind and not in_cell:
            key = (p.list_kind, p.list_id, p.list_level)
            existing = lists.get(key)
            if existing is not None:
                existing.add(cursor.block())
            else:
                lf = QTextListFormat()
                lf.setStyle(QTextListFormat.Style.ListDecimal if p.list_kind == "number" else
                            [QTextListFormat.Style.ListDisc, QTextListFormat.Style.ListCircle,
                             QTextListFormat.Style.ListSquare][p.list_level % 3])
                lf.setIndent(p.list_level + 1)
                lists[key] = cursor.createList(lf)
        for run in p.runs:
            fmt = char_format(style)
            if run.bold:
                fmt.setFontWeight(QFont.Weight.Bold)
            if run.italic:
                fmt.setFontItalic(True)
            if run.underline:
                fmt.setFontUnderline(True)
            if run.link and docx.SAFE_LINK.match(run.link):
                fmt.setAnchor(True)
                fmt.setAnchorHref(run.link)
                fmt.setForeground(QColor("#0563C1"))
                fmt.setFontUnderline(True)
            cursor.insertText(run.text.replace("\n", " "), fmt)

    def _image(self, qdoc, cursor, image: Image, page_break=False):
        name = f"blu-picture-{len(self.pictures) + 1}"
        self.pictures[name] = image.picture
        qdoc.addResource(QTextDocument.ResourceType.ImageResource.value, QUrl(name),
                         QImage.fromData(image.picture.data))
        width = image.width_emu * PX_PER_EMU if image.width_emu else image.picture.width
        height = image.height_emu * PX_PER_EMU if image.height_emu else image.picture.height
        if width > MAX_PICTURE_PX:
            height, width = height * MAX_PICTURE_PX / width, MAX_PICTURE_PX
        fmt = block_format("normal", "center")
        if page_break:
            fmt.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
        cursor.setBlockFormat(fmt)
        picture = QTextImageFormat()
        picture.setName(name)
        picture.setWidth(width)
        picture.setHeight(height)
        picture.setToolTip(image.picture.alt)
        cursor.insertImage(picture)

    def _table(self, cursor, table: Table):
        rows, cols = len(table.rows), max(len(r) for r in table.rows)
        fmt = QTextTableFormat()
        fmt.setBorder(0.5)
        fmt.setBorderBrush(QColor("#BFBFBF"))
        fmt.setCellPadding(4)
        fmt.setCellSpacing(0)
        fmt.setWidth(QTextLength(QTextLength.Type.PercentageLength, 100))
        fmt.setHeaderRowCount(1 if table.header else 0)
        qtable = cursor.insertTable(rows, cols, fmt)
        for r, row in enumerate(table.rows):
            for c in range(cols):
                cell = qtable.cellAt(r, c)
                cell_cursor = cell.firstCursorPosition()
                paragraphs = row[c].paragraphs if c < len(row) else []
                for i, p in enumerate(paragraphs or [Paragraph()]):
                    if i:
                        cell_cursor.insertBlock()
                    if table.header and r == 0:
                        p = Paragraph([Run(run.text, True, run.italic, run.underline, run.link) for run in p.runs])
                    self._paragraph(cell_cursor, p, {}, in_cell=True)
                if table.header and r == 0:
                    cf = cell.format()
                    cf.setBackground(QColor("#DDEBF7"))
                    cell.setFormat(cf)
        cursor.movePosition(QTextCursor.MoveOperation.End)

    # Qt -> model
    def read(self, qdoc: QTextDocument, title: str, language: str) -> Document:
        doc = Document(title=title, language=language)
        seen_tables = set()
        lists: dict[int, int] = {}
        block = qdoc.begin()
        while block.isValid():
            cursor = QTextCursor(block)
            table = cursor.currentTable()
            if table is not None:
                key = table.firstPosition()
                if key not in seen_tables:
                    seen_tables.add(key)
                    doc.blocks.append(self._read_table(table))
                block = block.next()
                continue
            if block.blockFormat().pageBreakPolicy() & QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore:
                doc.blocks.append(PageBreak())
            doc.blocks.extend(self._read_block(block, lists))
            block = block.next()
        while doc.blocks and isinstance(doc.blocks[-1], Paragraph) and not doc.blocks[-1].text.strip() and len(
                doc.blocks) > 1:
            doc.blocks.pop()
        if len(doc.blocks) > 1 and isinstance(doc.blocks[1], Table) and isinstance(doc.blocks[0], Paragraph) \
                and not doc.blocks[0].runs:
            doc.blocks.pop(0)          # the empty block Qt keeps before a table that opens the document
        if not doc.title:
            for b in doc.blocks:
                if isinstance(b, Paragraph) and b.style in ("title", "h1") and b.text.strip():
                    doc.title = b.text.strip()[:200]
                    break
        return doc

    def _runs_and_images(self, block, style):
        out: list = []
        runs: list[Run] = []
        it = block.begin()
        while not it.atEnd():
            fragment = it.fragment()
            it += 1
            if not fragment.isValid():
                continue
            fmt = fragment.charFormat()
            if fmt.isImageFormat():
                image_fmt = fmt.toImageFormat()
                picture = self.pictures.get(image_fmt.name())
                if picture is not None:
                    if runs:
                        out.append(runs)
                        runs = []
                    out.append(Image(picture, int(image_fmt.width() * ooxml.EMU_PER_PX),
                                     int(image_fmt.height() * ooxml.EMU_PER_PX)))
                continue
            text = fragment.text().replace(" ", "\n").replace("￼", "")
            if not text:
                continue
            styled = style in ("title", "subtitle", "h1", "h2", "h3", "quote")
            bold = fmt.fontWeight() >= QFont.Weight.DemiBold.value and not (styled and LOOK[style][1])
            italic = fmt.fontItalic() and not (styled and LOOK[style][2])
            link = fmt.anchorHref() if fmt.isAnchor() and fmt.anchorHref() else None
            run = Run(text, bold, italic, fmt.fontUnderline() and not link, link)
            if runs and (runs[-1].bold, runs[-1].italic, runs[-1].underline, runs[-1].link) == (
                    run.bold, run.italic, run.underline, run.link):
                runs[-1].text += run.text
            else:
                runs.append(run)
        out.append(runs)
        return out

    def _read_block(self, block, lists) -> list:
        style = style_of(block)
        align = align_of(block.blockFormat())
        kind, level, list_id = None, 0, 0
        text_list = block.textList()
        if text_list is not None:
            lf = text_list.format()
            kind = "number" if lf.style() in (QTextListFormat.Style.ListDecimal, QTextListFormat.Style.ListLowerAlpha,
                                             QTextListFormat.Style.ListUpperAlpha,
                                             QTextListFormat.Style.ListLowerRoman,
                                             QTextListFormat.Style.ListUpperRoman) else "bullet"
            level = max(0, min(2, lf.indent() - 1))
            list_id = lists.setdefault(text_list.item(0).position(), len(lists) + 1)
        out = []
        for piece in self._runs_and_images(block, style):
            if isinstance(piece, Image):
                out.append(piece)
            elif piece or not out:
                out.append(Paragraph(piece, style=style, align=align if style != "quote" else "left",
                                     list_kind=kind, list_level=level, list_id=list_id))
        return out

    def _read_table(self, table) -> Table:
        rows = []
        for r in range(table.rows()):
            row = []
            for c in range(table.columns()):
                cell = table.cellAt(r, c)
                paragraphs = []
                cursor = cell.firstCursorPosition()
                block = cursor.block()
                end = cell.lastCursorPosition().block()
                while block.isValid():
                    for piece in self._runs_and_images(block, "normal"):
                        if not isinstance(piece, Image):
                            paragraphs.append(Paragraph(piece))
                    if block == end:
                        break
                    block = block.next()
                row.append(Cell(paragraphs))
            rows.append(row)
        return Table(rows, header=table.format().headerRowCount() > 0)


class DocumentEditor(Editor):
    kind = "document"

    def __init__(self, doc: Document, parent=None):
        super().__init__(parent)
        self.language = doc.language
        self.title_hint = doc.title
        self.converter = Converter()
        self.text = QTextEdit()
        self.text.setAcceptRichText(False)
        self.text.document().setDocumentMargin(36)
        font = QFont()
        font.setPointSize(11)
        self.text.document().setDefaultFont(font)
        self.converter.fill(self.text.document(), doc)
        self.text.document().modificationChanged.connect(lambda m: self.mark(m) if m else None)
        self.text.document().contentsChanged.connect(lambda: self.mark(True) if self.text.document().isModified()
                                                     else None)
        self.text.cursorPositionChanged.connect(self.follow)
        self.text.installEventFilter(self)

        self.toolbar = QToolBar()
        self.style_box = QComboBox()
        self.style_box.activated.connect(lambda i: self.set_style(STYLE_ORDER[i]))
        self.toolbar.addWidget(self.style_box)
        self.bold = QAction(self, checkable=True)
        self.bold.setShortcut(QKeySequence.StandardKey.Bold)
        self.bold.triggered.connect(lambda on: self.merge(weight=on))
        self.italic = QAction(self, checkable=True)
        self.italic.setShortcut(QKeySequence.StandardKey.Italic)
        self.italic.triggered.connect(lambda on: self.merge(italic=on))
        self.underline = QAction(self, checkable=True)
        self.underline.setShortcut(QKeySequence.StandardKey.Underline)
        self.underline.triggered.connect(lambda on: self.merge(underline=on))
        self.bullets = QAction(self)
        self.bullets.triggered.connect(lambda: self.make_list(False))
        self.numbers = QAction(self)
        self.numbers.triggered.connect(lambda: self.make_list(True))
        self.table = QAction(self)
        self.table.triggered.connect(self.insert_table)
        self.picture = QAction(self)
        self.picture.triggered.connect(self.insert_picture)
        self.page_break = QAction(self)
        self.page_break.triggered.connect(self.insert_page_break)
        for act in (self.bold, self.italic, self.underline, self.bullets, self.numbers, self.table, self.picture,
                    self.page_break):
            self.toolbar.addAction(act)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(self.toolbar)
        layout.addWidget(self.text, 1)
        self.pick_picture = None   # set by the window: pick(done(path)) through Blu AOS or a dialog
        self.retranslate()

    def retranslate(self) -> None:
        current = self.style_box.currentIndex()
        self.style_box.clear()
        for style in STYLE_ORDER:
            self.style_box.addItem(tr(f"style.{style}"))
        self.style_box.setCurrentIndex(max(0, current))
        self.style_box.setToolTip(tr("doc.style"))
        for act, key in ((self.bold, "doc.bold"), (self.italic, "doc.italic"), (self.underline, "doc.underline"),
                         (self.bullets, "doc.bullets"), (self.numbers, "doc.numbers"), (self.table, "doc.table"),
                         (self.picture, "doc.picture"), (self.page_break, "doc.page_break")):
            act.setText(tr(key))
        self.text.setToolTip(tr("doc.pages"))

    def eventFilter(self, watched, event):
        """Enter at the end of a title or heading starts a Normal paragraph, as in Word."""
        from PyQt6.QtCore import QEvent
        if watched is self.text and event.type() == QEvent.Type.KeyPress and event.key() in (
                Qt.Key.Key_Return, Qt.Key.Key_Enter) and not event.modifiers() & Qt.KeyboardModifier.ShiftModifier:
            cursor = self.text.textCursor()
            if style_of(cursor.block()) != "normal" and cursor.atBlockEnd() and not cursor.hasSelection():
                cursor.insertBlock(block_format("normal"), char_format("normal"))
                self.text.setTextCursor(cursor)
                return True
        return super().eventFilter(watched, event)

    def follow(self) -> None:
        cursor = self.text.textCursor()
        self.style_box.setCurrentIndex(STYLE_ORDER.index(style_of(cursor.block())))
        fmt = cursor.charFormat()
        self.bold.setChecked(fmt.fontWeight() >= QFont.Weight.DemiBold.value)
        self.italic.setChecked(fmt.fontItalic())
        self.underline.setChecked(fmt.fontUnderline())

    def set_style(self, style: str) -> None:
        cursor = self.text.textCursor()
        cursor.beginEditBlock()
        start, end = sorted((cursor.position(), cursor.anchor()))
        block = self.text.document().findBlock(start)
        while block.isValid() and block.position() <= end:
            c = QTextCursor(block)
            fmt = block_format(style, align_of(block.blockFormat()))
            fmt.setPageBreakPolicy(block.blockFormat().pageBreakPolicy())
            c.setBlockFormat(fmt)
            c.movePosition(QTextCursor.MoveOperation.StartOfBlock)
            c.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
            c.setCharFormat(char_format(style))
            c.setBlockCharFormat(char_format(style))
            if style != "normal" and block.textList() is not None:
                block.textList().remove(block)
            block = block.next()
        cursor.endEditBlock()
        self.text.setFocus()

    def merge(self, weight=None, italic=None, underline=None) -> None:
        fmt = QTextCharFormat()
        if weight is not None:
            fmt.setFontWeight(QFont.Weight.Bold if weight else QFont.Weight.Normal)
        if italic is not None:
            fmt.setFontItalic(italic)
        if underline is not None:
            fmt.setFontUnderline(underline)
        cursor = self.text.textCursor()
        if not cursor.hasSelection():
            cursor.select(QTextCursor.SelectionType.WordUnderCursor)
        cursor.mergeCharFormat(fmt)
        self.text.mergeCurrentCharFormat(fmt)

    def make_list(self, numbered: bool) -> None:
        cursor = self.text.textCursor()
        current = cursor.currentList()
        wanted = QTextListFormat.Style.ListDecimal if numbered else QTextListFormat.Style.ListDisc
        if current is not None and current.format().style() == wanted:
            for i in reversed(range(current.count())):
                block = current.item(i)
                if cursor.selectionStart() <= block.position() + block.length() and \
                        block.position() <= cursor.selectionEnd():
                    current.remove(block)
                    c = QTextCursor(block)
                    fmt = c.blockFormat()
                    fmt.setIndent(0)
                    c.setBlockFormat(fmt)
            return
        fmt = QTextListFormat()
        fmt.setStyle(wanted)
        fmt.setIndent(1)
        cursor.createList(fmt)

    def insert_table(self) -> None:
        text, ok = QInputDialog.getText(self, tr("doc.table"), tr("doc.table.size"), text="3 × 3")
        if not ok:
            return
        numbers = [int(n) for n in "".join(ch if ch.isdigit() else " " for ch in text.translate(
            str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789"))).split()][:2]
        rows, cols = (numbers + [3, 3])[:2]
        rows, cols = max(1, min(rows, 200)), max(1, min(cols, 20))
        table = Table([[Cell([Paragraph()]) for _ in range(cols)] for _ in range(rows)], header=True)
        cursor = self.text.textCursor()
        cursor.insertBlock()
        self.converter._table(cursor, table)

    def insert_picture(self) -> None:
        if self.pick_picture is None:
            return

        def picked(path):
            if path is None:
                return
            try:
                pic = ooxml.picture(path.read_bytes(), path.stem)
            except (OSError, ValueError):
                tell(self, tr("picture.bad"), warning=True)
                return
            cursor = self.text.textCursor()
            cursor.insertBlock()
            self.converter._image(self.text.document(), cursor, Image(pic))
            cursor.insertBlock()
        self.pick_picture(picked)

    def insert_page_break(self) -> None:
        cursor = self.text.textCursor()
        cursor.insertBlock()
        fmt = cursor.blockFormat()
        fmt.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
        cursor.setBlockFormat(fmt)

    def document(self) -> Document:
        return self.converter.read(self.text.document(), self.title_hint, self.language)

    def to_bytes(self) -> bytes:
        doc = self.document()
        self.title_hint = doc.title or self.title_hint
        return docx.to_bytes(doc)

    def plain_text(self) -> str:
        return self.document().text()

    def mark(self, modified: bool = True) -> None:
        if not modified:
            self.text.document().setModified(False)
        super().mark(modified)

    def undo(self) -> None:
        self.text.undo()

    def redo(self) -> None:
        self.text.redo()
