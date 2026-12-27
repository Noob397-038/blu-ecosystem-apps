"""The sheet editor: a grid over an openpyxl workbook, showing each formula's value (bludocs.formula) as it is
typed, with sheets, styles, number formats, frozen header, rows and columns, charts, and undo."""

from __future__ import annotations

import copy
import datetime as _dt
import io
import re

from PyQt6.QtCore import QAbstractTableModel, QModelIndex, Qt, pyqtSignal
from PyQt6.QtGui import QAction, QBrush, QColor, QFont, QKeySequence, QUndoCommand, QUndoStack
from PyQt6.QtWidgets import (QComboBox, QHBoxLayout, QInputDialog, QLabel, QLineEdit, QMenu, QTabBar, QTableView,
                             QToolBar, QToolButton, QVBoxLayout)

from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from .. import formula as fx
from .. import xlsx
from ..i18n import digits, tr
from .common import Editor, confirm, tell

FORMATS = [("fmt.general", "General"), ("fmt.number", "#,##0.00"), ("fmt.integer", "#,##0"),
           ("fmt.money", xlsx.number_format("money")), ("fmt.percent", "0.0%"), ("fmt.date", "d mmm yyyy")]
FILLS = [("", None), ("FFF2CC", None), ("E2EFDA", None), ("DDEBF7", None), ("FCE4D6", None), ("1F4E79", "FFFFFF")]
_BANGLA_DIGITS = str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")


def parse_input(text: str):
    """What the person typed, as a cell value and (if it says so) a number format: numbers (also with commas,
    Bangla digits, ৳ or %), dates, TRUE/FALSE, formulas, or text."""
    if text is None:
        return None, None
    raw = text
    text = text.strip()
    if not text:
        return None, None
    if text.startswith("="):
        return text, None
    if text.startswith("'"):
        return raw[raw.index("'") + 1:], "@"
    plain = text.translate(_BANGLA_DIGITS).replace(",", "")
    if plain.upper() in ("TRUE", "FALSE"):
        return plain.upper() == "TRUE", None
    money = plain.startswith(("৳", "Tk", "tk")) or plain.endswith("৳")
    plain = plain.lstrip("৳").removeprefix("Tk").removeprefix("tk").rstrip("৳").strip()
    percent = plain.endswith("%")
    if percent:
        plain = plain[:-1].strip()
    if re.fullmatch(r"[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?", plain):
        number = float(plain)
        if percent:
            return number / 100, "0.0%"
        value = int(number) if number.is_integer() and "." not in plain and "e" not in plain.lower() else number
        return value, xlsx.number_format("money") if money else None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d %b %Y", "%d %B %Y"):
        try:
            return _dt.datetime.strptime(text, fmt), "d mmm yyyy"
        except ValueError:
            continue
    return raw, None


def shown(value, number_format: str | None) -> str:
    """A value as the grid shows it, through its number format."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, fx.Error):
        return value.code
    if isinstance(value, (_dt.datetime, _dt.date)):
        fmt = number_format if number_format and number_format != "General" else "d mmm yyyy"
        return fx.format_number(fx.date_serial(value), fmt)
    if isinstance(value, (int, float)):
        try:
            return fx.format_number(float(value), number_format or "General")
        except (ValueError, IndexError, OverflowError):
            return str(value)
    return str(value)


def _rgb(color) -> str | None:
    """An openpyxl colour as RRGGBB, or None for theme and indexed colours (shown as the default)."""
    value = getattr(color, "rgb", None) if color is not None else None
    return value[2:] if isinstance(value, str) and re.fullmatch(r"[0-9A-Fa-f]{8}", value) else None


class SheetModel(QAbstractTableModel):
    edited = pyqtSignal()

    def __init__(self, wb, undo: QUndoStack):
        super().__init__()
        self.wb = wb
        self.ws = wb.worksheets[0]
        self.undo = undo
        self.book = xlsx._TextBook(wb)
        self.ev = fx.Evaluator(self.book)

    def use(self, ws) -> None:
        self.beginResetModel()
        self.ws = ws
        self.ev = fx.Evaluator(self.book)
        self.endResetModel()

    def recompute(self) -> None:
        self.ev = fx.Evaluator(self.book)
        self.dataChanged.emit(self.index(0, 0), self.index(self.rowCount() - 1, self.columnCount() - 1))
        self.edited.emit()

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else max(self.ws.max_row + 50, 200)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else max(self.ws.max_column + 8, 26)

    def cell(self, row: int, col: int):
        return self.ws._cells.get((row + 1, col + 1))

    def value(self, row: int, col: int):
        cell = self.cell(row, col)
        if cell is None:
            return None
        if cell.data_type == "f":
            return self.ev.cell(self.ws.title, row + 1, col + 1)
        return cell.value

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        r, c = index.row(), index.column()
        cell = self.cell(r, c)
        if role == Qt.ItemDataRole.DisplayRole:
            return shown(self.value(r, c), cell.number_format if cell is not None else None) if cell else ""
        if role == Qt.ItemDataRole.EditRole:
            if cell is None or cell.value is None:
                return ""
            if isinstance(cell.value, (_dt.datetime, _dt.date)):
                return cell.value.strftime("%Y-%m-%d")
            if cell.data_type == "f":
                return cell.value if isinstance(cell.value, str) else getattr(cell.value, "text", "")
            if isinstance(cell.value, str) and cell.value.startswith("=") and cell.data_type == "s":
                return "'" + cell.value
            if isinstance(cell.value, bool):
                return "TRUE" if cell.value else "FALSE"
            return str(cell.value)
        if cell is None:
            return None
        if role == Qt.ItemDataRole.FontRole:
            f = cell.font
            if f is not None and (f.b or f.i or f.u):
                font = QFont()
                font.setBold(bool(f.b))
                font.setItalic(bool(f.i))
                font.setUnderline(bool(f.u) and f.u != "none")
                return font
        if role == Qt.ItemDataRole.BackgroundRole:
            fill = cell.fill
            if fill is not None and fill.fill_type == "solid":
                color = _rgb(fill.fgColor)
                if color:
                    return QBrush(QColor("#" + color))
        if role == Qt.ItemDataRole.ForegroundRole:
            color = _rgb(cell.font.color) if cell.font is not None else None
            if color:
                return QBrush(QColor("#" + color))
            if isinstance(self.value(r, c), fx.Error):
                return QBrush(QColor("#C00000"))
        if role == Qt.ItemDataRole.TextAlignmentRole:
            horizontal = cell.alignment.horizontal if cell.alignment is not None else None
            value = self.value(r, c)
            if horizontal == "center":
                h = Qt.AlignmentFlag.AlignHCenter
            elif horizontal == "right" or (horizontal in (None, "general") and isinstance(value, (int, float,
                                                                                                    _dt.date))
                                            and not isinstance(value, bool)):
                h = Qt.AlignmentFlag.AlignRight
            else:
                h = Qt.AlignmentFlag.AlignLeft
            return h | Qt.AlignmentFlag.AlignVCenter
        return None

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        return get_column_letter(section + 1) if orientation == Qt.Orientation.Horizontal else str(section + 1)

    def flags(self, index):
        return (Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsEditable)

    def setData(self, index, text, role=Qt.ItemDataRole.EditRole):
        if role != Qt.ItemDataRole.EditRole or not index.isValid():
            return False
        value, number_format = parse_input(text if isinstance(text, str) else str(text))
        self.undo.push(SetCell(self, self.ws.title, index.row() + 1, index.column() + 1, value, number_format))
        return True

    def put(self, sheet: str, row: int, col: int, value, number_format, data_type=None) -> None:
        ws = self.wb[sheet]
        cell = ws.cell(row=row, column=col)
        cell.value = value
        if data_type == "s" or number_format == "@":
            cell.data_type = "s"
            if number_format == "@":
                number_format = None
        if number_format:                    # typing a plain number keeps the cell's own format (money stays money)
            cell.number_format = number_format
        if value is None and cell.has_style is False:
            del ws._cells[(row, col)]
        self.recompute()


class SetCell(QUndoCommand):
    def __init__(self, model: SheetModel, sheet: str, row: int, col: int, value, number_format):
        super().__init__("cell")
        self.model, self.sheet, self.row, self.col = model, sheet, row, col
        cell = model.wb[sheet]._cells.get((row, col))
        self.old = (cell.value, cell.number_format, cell.data_type) if cell is not None else (None, None, None)
        self.new = (value, number_format)

    def redo(self):
        self.model.put(self.sheet, self.row, self.col, self.new[0], self.new[1])

    def undo(self):
        self.model.put(self.sheet, self.row, self.col, self.old[0], self.old[1] or "General", self.old[2])


class Styles(QUndoCommand):
    """A change to the look of some cells; undo puts the old look back."""

    def __init__(self, model: SheetModel, cells: list[tuple[int, int]], change):
        super().__init__("style")
        self.model, self.sheet, self.cells, self.change = model, model.ws.title, cells, change
        ws = model.wb[self.sheet]
        self.old = {}
        for row, col in cells:
            cell = ws._cells.get((row, col))
            self.old[(row, col)] = None if cell is None else (copy.copy(cell.font), copy.copy(cell.fill),
                                                              cell.number_format)

    def redo(self):
        ws = self.model.wb[self.sheet]
        for row, col in self.cells:
            self.change(ws.cell(row=row, column=col))
        self.model.recompute()

    def undo(self):
        ws = self.model.wb[self.sheet]
        for (row, col), old in self.old.items():
            if old is None:
                cell = ws._cells.get((row, col))
                if cell is not None and cell.value is None:
                    del ws._cells[(row, col)]
                elif cell is not None:
                    cell.font, cell.fill, cell.number_format = Font(), PatternFill(), "General"
            else:
                cell = ws.cell(row=row, column=col)
                cell.font, cell.fill, cell.number_format = old
        self.model.recompute()


class Snapshot(QUndoCommand):
    """A change too wide to undo cell by cell (rows, columns, sheets, charts): the whole workbook before and
    after."""

    def __init__(self, editor: "SheetEditor", label: str, change):
        super().__init__(label)
        self.editor, self.change = editor, change
        self.before = editor.workbook_bytes()
        self.after = None

    def redo(self):
        if self.after is None:
            self.change()
            self.after = self.editor.workbook_bytes()
            self.editor.model.recompute()
        else:
            self.editor.restore(self.after)

    def undo(self):
        self.editor.restore(self.before)


class SheetEditor(Editor):
    kind = "sheet"

    def __init__(self, wb, parent=None):
        super().__init__(parent)
        self.undo_stack = QUndoStack(self)
        self.wb = wb
        self.title_hint = wb.properties.title or ""
        self.model = SheetModel(wb, self.undo_stack)
        self.model.edited.connect(lambda: self.mark(True))
        self.undo_stack.cleanChanged.connect(lambda clean: None)

        self.toolbar = QToolBar()
        self.bold = QAction(self, checkable=False)
        self.bold.setShortcut(QKeySequence.StandardKey.Bold)
        self.bold.triggered.connect(lambda: self.toggle_font("b"))
        self.italic = QAction(self)
        self.italic.setShortcut(QKeySequence.StandardKey.Italic)
        self.italic.triggered.connect(lambda: self.toggle_font("i"))
        self.fill_button = QToolButton()
        self.fill_button.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self.fill_menu = QMenu(self)
        for fill, text_color in FILLS:
            act = self.fill_menu.addAction("   " if fill else "∅")
            if fill:
                act.setIcon(self._swatch(fill))
            act.triggered.connect(lambda _=False, f=fill, t=text_color: self.set_fill(f, t))
        self.fill_button.setMenu(self.fill_menu)
        self.format_box = QComboBox()
        self.format_box.activated.connect(self.set_format)
        self.freeze = QAction(self, checkable=True)
        self.freeze.triggered.connect(self.toggle_freeze)
        self.row_add = QAction(self)
        self.row_add.triggered.connect(lambda: self.insert(True))
        self.col_add = QAction(self)
        self.col_add.triggered.connect(lambda: self.insert(False))
        self.chart_button = QToolButton()
        self.chart_button.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self.chart_menu = QMenu(self)
        self.chart_actions = {}
        for kind in xlsx.CHART_KINDS:
            act = self.chart_menu.addAction("")
            act.triggered.connect(lambda _=False, k=kind: self.add_chart(k))
            self.chart_actions[kind] = act
        self.chart_button.setMenu(self.chart_menu)
        for widget in (self.bold, self.italic):
            self.toolbar.addAction(widget)
        self.toolbar.addWidget(self.fill_button)
        self.toolbar.addWidget(self.format_box)
        self.toolbar.addSeparator()
        self.toolbar.addAction(self.freeze)
        self.toolbar.addAction(self.row_add)
        self.toolbar.addAction(self.col_add)
        self.toolbar.addWidget(self.chart_button)

        self.where = QLabel("A1")
        self.where.setMinimumWidth(56)
        self.formula = QLineEdit()
        self.formula.returnPressed.connect(self.commit_formula)
        bar = QHBoxLayout()
        bar.addWidget(self.where)
        bar.addWidget(self.formula, 1)

        self.view = QTableView()
        self.view.setModel(self.model)
        self.view.setAlternatingRowColors(False)
        self.view.horizontalHeader().setDefaultSectionSize(96)
        self.view.verticalHeader().setDefaultSectionSize(24)
        self.view.horizontalHeader().sectionResized.connect(self.column_resized)
        self.view.selectionModel().currentChanged.connect(self.moved)
        self.view.selectionModel().selectionChanged.connect(lambda *_: self.summarise())

        self.tabs = QTabBar()
        self.tabs.setExpanding(False)
        self.tabs.setMovable(False)
        self.tabs.currentChanged.connect(self.switch)
        self.tabs.tabBarDoubleClicked.connect(lambda _i: self.rename_sheet())
        self.sheet_add = QToolButton()
        self.sheet_add.setText("+")
        self.sheet_add.clicked.connect(self.add_sheet)
        self.sheet_menu = QToolButton()
        self.sheet_menu.setText("⋯")
        self.sheet_menu.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        menu = QMenu(self)
        self.rename_action = menu.addAction("", self.rename_sheet)
        self.remove_action = menu.addAction("", self.remove_sheet)
        self.sheet_menu.setMenu(menu)
        self.summary = QLabel()
        bottom = QHBoxLayout()
        bottom.addWidget(self.tabs)
        bottom.addWidget(self.sheet_add)
        bottom.addWidget(self.sheet_menu)
        bottom.addStretch(1)
        bottom.addWidget(self.summary)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(self.toolbar)
        layout.addLayout(bar)
        layout.addWidget(self.view, 1)
        layout.addLayout(bottom)
        self.fill_tabs()
        self.retranslate()
        self.view.setCurrentIndex(self.model.index(0, 0))

    @staticmethod
    def _swatch(color: str):
        from PyQt6.QtGui import QIcon, QPixmap
        pixmap = QPixmap(16, 16)
        pixmap.fill(QColor("#" + color))
        return QIcon(pixmap)

    # --- words ----------------------------------------------------------------------------------------------------

    def retranslate(self) -> None:
        self.bold.setText(tr("sheet.bold"))
        self.italic.setText(tr("sheet.italic"))
        self.fill_button.setText(tr("sheet.fill"))
        current = self.format_box.currentIndex()
        self.format_box.clear()
        for key, _fmt in FORMATS:
            self.format_box.addItem(tr(key))
        self.format_box.setCurrentIndex(max(0, current))
        self.format_box.setToolTip(tr("sheet.format"))
        self.freeze.setText(tr("sheet.freeze"))
        self.row_add.setText(tr("sheet.rows_add"))
        self.col_add.setText(tr("sheet.cols_add"))
        self.chart_button.setText(tr("sheet.chart"))
        for kind, act in self.chart_actions.items():
            act.setText(tr(f"chart.{kind}"))
        self.sheet_add.setToolTip(tr("sheet.add"))
        self.rename_action.setText(tr("sheet.rename"))
        self.remove_action.setText(tr("sheet.remove"))
        self.summarise()

    # --- sheets ---------------------------------------------------------------------------------------------------

    def fill_tabs(self, current: int = 0) -> None:
        self.tabs.blockSignals(True)
        while self.tabs.count():
            self.tabs.removeTab(0)
        for ws in self.wb.worksheets:
            self.tabs.addTab(ws.title)
        self.tabs.setCurrentIndex(min(current, self.tabs.count() - 1))
        self.tabs.blockSignals(False)
        self.switch(self.tabs.currentIndex())

    def switch(self, index: int) -> None:
        if index < 0 or index >= len(self.wb.worksheets):
            return
        self.model.use(self.wb.worksheets[index])
        ws = self.model.ws
        header = self.view.horizontalHeader()
        header.blockSignals(True)
        for col in range(self.model.columnCount()):
            dim = ws.column_dimensions.get(get_column_letter(col + 1))
            header.resizeSection(col, int(dim.width * 7 + 5) if dim is not None and dim.width else 96)
        header.blockSignals(False)
        self.freeze.setChecked(bool(ws.freeze_panes))
        self.view.clearSpans()
        for merged in list(ws.merged_cells.ranges)[:2000]:      # merged cells show as one, as in Excel
            self.view.setSpan(merged.min_row - 1, merged.min_col - 1, merged.max_row - merged.min_row + 1,
                              merged.max_col - merged.min_col + 1)
        self.summarise()

    def column_resized(self, col: int, _old: int, new: int) -> None:
        self.model.ws.column_dimensions[get_column_letter(col + 1)].width = round(max(1, new - 5) / 7, 2)
        self.mark(True)

    def add_sheet(self) -> None:
        def change():
            taken = {ws.title.lower() for ws in self.wb.worksheets}
            name = xlsx.sheet_name(tr("home.sheet") + str(len(self.wb.worksheets) + 1), taken,
                                   len(self.wb.worksheets) + 1)
            self.wb.create_sheet(name)
        self.undo_stack.push(Snapshot(self, "sheet", change))
        self.fill_tabs(len(self.wb.worksheets) - 1)

    def rename_sheet(self) -> None:
        ws = self.model.ws
        name, ok = QInputDialog.getText(self, tr("sheet.rename"), tr("sheet.name"), text=ws.title)
        if not ok or not name.strip() or name.strip() == ws.title:
            return
        old = ws.title
        index = self.tabs.currentIndex()

        def change():
            taken = {w.title.lower() for w in self.wb.worksheets if w is not ws}
            new = xlsx.sheet_name(name, taken, index + 1)
            ws.title = new
            for sheet in self.wb.worksheets:      # formulas follow the sheet to its new name
                for cell in sheet._cells.values():
                    if cell.data_type == "f" and isinstance(cell.value, str):
                        cell.value = rename_in_formula(cell.value, old, new)
        self.undo_stack.push(Snapshot(self, "rename", change))
        self.fill_tabs(index)

    def remove_sheet(self) -> None:
        if len(self.wb.worksheets) < 2 or not confirm(self, tr("sheet.remove.ask", name=self.model.ws.title)):
            return
        index = self.tabs.currentIndex()
        ws = self.model.ws
        self.undo_stack.push(Snapshot(self, "remove", lambda: self.wb.remove(self.wb[ws.title])))
        self.fill_tabs(max(0, index - 1))

    # --- cells ----------------------------------------------------------------------------------------------------

    def selected_cells(self) -> list[tuple[int, int]]:
        cells = sorted({(i.row() + 1, i.column() + 1) for i in self.view.selectionModel().selectedIndexes()})
        if not cells:
            current = self.view.currentIndex()
            cells = [(current.row() + 1, current.column() + 1)]
        return cells[:20000]

    def moved(self, current, _previous=None) -> None:
        if not current.isValid():
            return
        self.where.setText(f"{get_column_letter(current.column() + 1)}{current.row() + 1}")
        self.formula.setText(self.model.data(current, Qt.ItemDataRole.EditRole) or "")
        cell = self.model.cell(current.row(), current.column())
        fmt = cell.number_format if cell is not None else "General"
        for i, (_key, value) in enumerate(FORMATS):
            if value == fmt:
                self.format_box.setCurrentIndex(i)
                break

    def commit_formula(self) -> None:
        index = self.view.currentIndex()
        if index.isValid():
            self.model.setData(index, self.formula.text())
            self.view.setCurrentIndex(self.model.index(index.row() + 1, index.column()))
            self.view.setFocus()

    def toggle_font(self, attribute: str) -> None:
        cells = self.selected_cells()
        ws = self.model.ws
        first = ws._cells.get(cells[0])
        on = not bool(getattr(first.font, attribute)) if first is not None and first.font is not None else True

        def change(cell):
            font = copy.copy(cell.font) if cell.font is not None else Font()
            setattr(font, attribute, on)
            cell.font = font
        self.undo_stack.push(Styles(self.model, cells, change))

    def set_fill(self, fill: str, text_color: str | None) -> None:
        def change(cell):
            cell.fill = PatternFill("solid", fgColor=fill) if fill else PatternFill()
            if text_color or not fill:
                font = copy.copy(cell.font) if cell.font is not None else Font()
                font.color = text_color
                cell.font = font
        self.undo_stack.push(Styles(self.model, self.selected_cells(), change))

    def set_format(self, index: int) -> None:
        fmt = FORMATS[index][1]

        def change(cell):
            cell.number_format = fmt
        self.undo_stack.push(Styles(self.model, self.selected_cells(), change))

    def toggle_freeze(self, on: bool) -> None:
        ws = self.model.ws
        self.undo_stack.push(Snapshot(self, "freeze", lambda: setattr(ws, "freeze_panes", "A2" if on else None)))

    def insert(self, rows: bool) -> None:
        current = self.view.currentIndex()
        at = (current.row() if rows else current.column()) + 1
        ws = self.model.ws
        index = self.tabs.currentIndex()
        self.undo_stack.push(Snapshot(self, "insert", lambda: xlsx.insert(self.wb, ws, max(1, at), 1, rows)))
        self.fill_tabs(index)

    def add_chart(self, kind: str) -> None:
        indexes = self.view.selectionModel().selectedIndexes()
        if len(indexes) < 4:
            tell(self, tr("sheet.chart.need"))
            return
        rows = [i.row() + 1 for i in indexes]
        cols = [i.column() + 1 for i in indexes]
        ws = self.model.ws
        index = self.tabs.currentIndex()

        def change():
            xlsx.chart_from_range(ws, kind, min(rows), min(cols), max(rows), max(cols))
        try:
            self.undo_stack.push(Snapshot(self, "chart", change))
        except xlsx.SpecError:
            tell(self, tr("sheet.chart.need"))
            return
        self.fill_tabs(index)

    def summarise(self) -> None:
        if not hasattr(self, "view"):
            return
        numbers = []
        for i in self.view.selectionModel().selectedIndexes()[:20000]:
            value = self.model.value(i.row(), i.column())
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                numbers.append(float(value))
        charts = len(self.model.ws._charts)
        parts = []
        if len(numbers) > 1:
            total = sum(numbers)
            parts.append(tr("sheet.sum", sum=digits(fx.format_number(total, "#,##0.##")),
                            avg=digits(fx.format_number(total / len(numbers), "#,##0.##")),
                            count=digits(len(numbers))))
        if charts:
            parts.append(tr("sheet.charts", n=digits(charts)))
        self.summary.setText("    ".join(parts))

    # --- whole workbook -------------------------------------------------------------------------------------------

    def workbook_bytes(self) -> bytes:
        out = io.BytesIO()
        self.wb.save(out)
        return out.getvalue()

    def restore(self, data: bytes) -> None:
        import openpyxl
        index = self.tabs.currentIndex()
        self.wb = openpyxl.load_workbook(io.BytesIO(data), rich_text=False)
        self.model.wb = self.wb
        self.model.book = xlsx._TextBook(self.wb)
        self.fill_tabs(index)
        self.model.recompute()

    def to_bytes(self) -> bytes:
        return xlsx.to_bytes(self.wb)

    def plain_text(self) -> str:
        lines = []
        for ws in self.wb.worksheets:
            lines.append(f"# {ws.title}")
            values = xlsx.values(self.wb)
            for row in ws.iter_rows():
                shown_row = []
                for cell in row:
                    value = values.get((ws.title, cell.row, cell.column), cell.value) if cell.data_type == "f" \
                        else cell.value
                    shown_row.append(shown(value, cell.number_format))
                if any(shown_row):
                    lines.append("\t".join(shown_row))
        return "\n".join(lines)

    def undo(self) -> None:
        self.undo_stack.undo()

    def redo(self) -> None:
        self.undo_stack.redo()


def rename_in_formula(formula: str, old: str, new: str) -> str:
    """References to sheet `old` written as `new` (quoted when it needs quotes)."""
    quoted_old = [re.escape(fx.quote_sheet(old)) + "!", re.escape("'" + old.replace("'", "''") + "'") + "!",
                  r"(?<![A-Za-z0-9_.'])" + re.escape(old) + "!"]
    out = formula
    for pattern in quoted_old:
        out = re.sub(pattern, lambda _m: fx.quote_sheet(new) + "!", out, flags=re.IGNORECASE)
    return out
