"""The slides editor: the slides in a list, the chosen one's layout, title, points, picture and chart in a form, and
a 16:9 preview drawn as PowerPoint will show it."""

from __future__ import annotations

import copy
import time

from PyQt6.QtCore import QRectF, Qt
from PyQt6.QtGui import QColor, QFont, QImage, QPainter, QPen
from PyQt6.QtWidgets import (QAbstractItemView, QComboBox, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QListWidget,
                             QPlainTextEdit, QPushButton, QSplitter, QTableWidget, QTableWidgetItem, QToolBar,
                             QVBoxLayout, QWidget)

from .. import ooxml, pptx
from ..i18n import digits, tr
from .common import Editor, tell

PALETTE = ["#1F4E79", "#2E75B6", "#70AD47", "#FFC000", "#5B9BD5", "#F4B183", "#A5A5A5", "#264478"]
LAYOUT_KEYS = ["title", "content", "title-only"]
CHART_KEYS = ["", "column", "bar", "line", "pie"]


def bullets_text(bullets) -> str:
    return "\n".join("    " * level + text.replace("\n", " ") for text, level in bullets)


def parse_bullets(text: str) -> list[tuple[str, int]]:
    out = []
    for line in text.splitlines():
        if not line.strip():
            continue
        spaces = len(line.replace("\t", "    ")) - len(line.replace("\t", "    ").lstrip(" "))
        level = 0 if spaces == 0 else min(2, max(1, (spaces + 2) // 4))      # 2-5 spaces: one in; 6+: two in
        out.append((line.strip().lstrip("•-–* ").strip() or line.strip(), level))
    return out[:pptx.LIMITS["bullets"] * 2]


class Preview(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.slide: pptx.Slide | None = None
        self.number = 1
        self.setMinimumSize(320, 180)
        self._image_cache: tuple[bytes, QImage] | None = None

    def show_slide(self, slide, number: int) -> None:
        self.slide, self.number = slide, number
        self.update()

    def heightForWidth(self, width):
        return width * 9 // 16

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        w = min(self.width(), self.height() * 16 / 9)
        h = w * 9 / 16
        box = QRectF((self.width() - w) / 2, (self.height() - h) / 2, w, h)
        p.fillRect(self.rect(), QColor("#E9EDF2"))
        p.fillRect(box, QColor("#FFFFFF"))
        p.setPen(QPen(QColor("#C8CED6")))
        p.drawRect(box)
        s = self.slide
        if s is None:
            return
        unit = w / 13.333                         # one inch
        p.fillRect(QRectF(box.left(), box.bottom() - unit * 0.25, w, unit * 0.25), QColor(PALETTE[0]))
        p.setPen(QColor("#7F7F7F"))
        small = QFont()
        small.setPixelSize(max(8, int(unit * 0.17)))
        p.setFont(small)
        p.drawText(QRectF(box.right() - unit * 3.9, box.bottom() - unit * 0.75, unit * 3, unit * 0.4),
                   Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, digits(self.number))
        if s.layout == "title":
            title_font = QFont()
            title_font.setPixelSize(max(10, int(unit * 0.75)))
            title_font.setBold(True)
            p.setFont(title_font)
            p.setPen(QColor(PALETTE[0]))
            p.drawText(QRectF(box.left() + unit * 1.6, box.top() + unit * 1.75, w - unit * 3.2, unit * 2.6),
                       Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignBottom | Qt.TextFlag.TextWordWrap,
                       s.title)
            sub = QFont()
            sub.setPixelSize(max(8, int(unit * 0.33)))
            p.setFont(sub)
            p.setPen(QColor("#595959"))
            p.drawText(QRectF(box.left() + unit * 1.6, box.top() + unit * 4.5, w - unit * 3.2, unit * 1.6),
                       Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap,
                       s.subtitle)
            return
        title_font = QFont()
        title_font.setPixelSize(max(10, int(unit * 0.55)))
        title_font.setBold(True)
        p.setFont(title_font)
        p.setPen(QColor(PALETTE[0]))
        p.drawText(QRectF(box.left() + unit * 0.92, box.top() + unit * 0.4, w - unit * 1.84, unit * 1.45),
                   Qt.AlignmentFlag.AlignVCenter | Qt.TextFlag.TextWordWrap, s.title)
        body = QRectF(box.left() + unit * 0.92, box.top() + unit * 2.0, w - unit * 1.84, unit * 4.75)
        visual = s.picture is not None or s.chart is not None
        if s.layout == "content" and s.bullets:
            text_box = QRectF(body.left(), body.top(), body.width() / 2 - unit * 0.17, body.height()) if visual \
                else body
            self._bullets(p, text_box, s.bullets, unit)
            body = QRectF(body.left() + body.width() / 2 + unit * 0.17, body.top(), body.width() / 2 - unit * 0.17,
                          body.height()) if visual else body
        if s.picture is not None:
            picture_box = QRectF(body.left(), body.top(), body.width(), body.height() / 2 - unit * 0.08) \
                if s.chart is not None else body
            self._picture(p, picture_box, s.picture)
            if s.chart is not None:
                body = QRectF(body.left(), body.top() + body.height() / 2 + unit * 0.08, body.width(),
                              body.height() / 2 - unit * 0.08)
        if s.chart is not None:
            self._chart(p, body, s.chart, unit)

    def _bullets(self, p, box, bullets, unit):
        y = box.top()
        for text, level in bullets:
            font = QFont()
            font.setPixelSize(max(7, int(unit * [0.33, 0.28, 0.25][level])))
            p.setFont(font)
            p.setPen(QColor("#000000"))
            indent = unit * (0.25 + 0.5 * level)
            line = QRectF(box.left() + indent, y, box.width() - indent, box.bottom() - y)
            bound = p.boundingRect(line, Qt.TextFlag.TextWordWrap, text)
            p.drawText(QRectF(box.left() + indent - unit * 0.25, y, unit * 0.25, bound.height()), 0,
                       ["•", "–", "•"][level])
            p.drawText(line, Qt.TextFlag.TextWordWrap, text)
            y += bound.height() + unit * 0.08
            if y > box.bottom():
                break

    def _picture(self, p, box, picture):
        if self._image_cache is None or self._image_cache[0] is not picture.data:
            self._image_cache = (picture.data, QImage.fromData(picture.data))
        image = self._image_cache[1]
        if image.isNull():
            return
        scale = min(box.width() / image.width(), box.height() / image.height())
        w, h = image.width() * scale, image.height() * scale
        p.drawImage(QRectF(box.left() + (box.width() - w) / 2, box.top() + (box.height() - h) / 2, w, h), image)

    def _chart(self, p, box, chart, unit):
        font = QFont()
        font.setPixelSize(max(7, int(unit * 0.17)))
        p.setFont(font)
        if chart.title:
            p.setPen(QColor("#404040"))
            bold = QFont(font)
            bold.setBold(True)
            p.setFont(bold)
            p.drawText(QRectF(box.left(), box.top(), box.width(), unit * 0.35), Qt.AlignmentFlag.AlignHCenter,
                       chart.title)
            p.setFont(font)
            box = QRectF(box.left(), box.top() + unit * 0.4, box.width(), box.height() - unit * 0.4)
        values = [v for _n, vs in chart.series for v in vs] or [0]
        if chart.kind == "pie":
            data = chart.series[0][1] if chart.series else []
            total = sum(v for v in data if v > 0) or 1
            side = min(box.width(), box.height()) * 0.9
            circle = QRectF(box.center().x() - side / 2, box.center().y() - side / 2, side, side)
            angle = 90 * 16
            for i, v in enumerate(data):
                span = -int(360 * 16 * max(v, 0) / total)
                p.setBrush(QColor(PALETTE[i % len(PALETTE)]))
                p.setPen(QPen(QColor("#FFFFFF"), 1))
                p.drawPie(circle, angle, span)
                angle += span
            return
        top, bottom = max(max(values), 0), min(min(values), 0)
        span = (top - bottom) or 1
        label_h = unit * 0.3
        area = QRectF(box.left() + unit * 0.5, box.top(), box.width() - unit * 0.55, box.height() - label_h)
        p.setPen(QPen(QColor("#D9D9D9"), 1))
        for k in range(5):
            y = area.bottom() - area.height() * k / 4
            p.drawLine(int(area.left()), int(y), int(area.right()), int(y))
        n = max(1, len(chart.categories))
        horizontal = chart.kind == "bar"
        for j, category in enumerate(chart.categories):
            p.setPen(QColor("#595959"))
            if horizontal:
                y0 = area.top() + area.height() * j / n
                p.drawText(QRectF(box.left(), y0, unit * 0.5, area.height() / n), Qt.AlignmentFlag.AlignVCenter,
                           category)
            else:
                x0 = area.left() + area.width() * j / n
                p.drawText(QRectF(x0, area.bottom(), area.width() / n, label_h), Qt.AlignmentFlag.AlignHCenter,
                           category)
        zero = area.bottom() - area.height() * (0 - bottom) / span
        for i, (_name, data) in enumerate(chart.series):
            color = QColor(PALETTE[i % len(PALETTE)])
            if chart.kind == "line":
                p.setPen(QPen(color, max(1.5, unit * 0.03)))
                points = [(area.left() + area.width() * (j + 0.5) / n, area.bottom() - area.height() * (v - bottom)
                           / span) for j, v in enumerate(data[:n])]
                for a, b in zip(points, points[1:]):
                    p.drawLine(int(a[0]), int(a[1]), int(b[0]), int(b[1]))
                p.setBrush(color)
                for x0, y0 in points:
                    p.drawEllipse(QRectF(x0 - 2.5, y0 - 2.5, 5, 5))
                continue
            k = len(chart.series)
            for j, v in enumerate(data[:n]):
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(color)
                if horizontal:
                    slot = area.height() / n
                    bar = slot * 0.7 / k
                    y0 = area.top() + slot * j + slot * 0.15 + bar * i
                    length = area.width() * abs(v) / span
                    p.drawRect(QRectF(area.left(), y0, length, bar))
                else:
                    slot = area.width() / n
                    bar = slot * 0.7 / k
                    x0 = area.left() + slot * j + slot * 0.15 + bar * i
                    height = area.height() * abs(v) / span
                    p.drawRect(QRectF(x0, zero - height if v >= 0 else zero, bar, height))


class SlidesEditor(Editor):
    kind = "slides"

    def __init__(self, deck: pptx.Deck, parent=None):
        super().__init__(parent)
        self.deck = deck
        self.title_hint = deck.title
        if not deck.slides:
            deck.slides.append(pptx.Slide("title", deck.title))
        self.history: list[list] = []
        self.future: list[list] = []
        self.loading = False

        self.toolbar = QToolBar()
        self.add_action = self.toolbar.addAction("", self.add_slide)
        self.remove_action = self.toolbar.addAction("", self.remove_slide)
        self.up_action = self.toolbar.addAction("", lambda: self.move(-1))
        self.down_action = self.toolbar.addAction("", lambda: self.move(1))

        self.list = QListWidget()
        self.list.setMaximumWidth(240)
        self.list.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.list.currentRowChanged.connect(self.show)

        self.layout_box = QComboBox()
        self.layout_box.activated.connect(lambda _i: self.edited())
        self.title = QLineEdit()
        self.title.textEdited.connect(lambda _t: self.edited())
        self.subtitle = QLineEdit()
        self.subtitle.textEdited.connect(lambda _t: self.edited())
        self.points = QPlainTextEdit()
        self.points.textChanged.connect(self.edited)
        self.picture_button = QPushButton()
        self.picture_button.clicked.connect(self.choose_picture)
        self.no_picture = QPushButton()
        self.no_picture.clicked.connect(self.remove_picture)
        pictures = QHBoxLayout()
        pictures.addWidget(self.picture_button)
        pictures.addWidget(self.no_picture)
        pictures.addStretch(1)
        self.chart_kind = QComboBox()
        self.chart_kind.activated.connect(lambda _i: self.edited())
        self.chart_title = QLineEdit()
        self.chart_title.textEdited.connect(lambda _t: self.edited())
        self.chart_data = QTableWidget(5, 3)
        self.chart_data.setMaximumHeight(170)
        self.chart_data.itemChanged.connect(lambda _i: self.edited())

        self.form = QFormLayout()
        self.labels = []
        for field in (self.layout_box, self.title, self.subtitle, self.points, pictures, self.chart_kind,
                      self.chart_title, self.chart_data):
            label = QLabel()
            label.setWordWrap(True)
            label.setMaximumWidth(280)
            self.labels.append(label)
            self.form.addRow(label, field)
        form_widget = QWidget()
        form_widget.setLayout(self.form)
        self.preview = Preview()

        right = QSplitter(Qt.Orientation.Vertical)
        right.addWidget(self.preview)
        right.addWidget(form_widget)
        right.setSizes([360, 420])
        split = QSplitter()
        split.addWidget(self.list)
        split.addWidget(right)
        split.setSizes([220, 800])
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(self.toolbar)
        layout.addWidget(split, 1)
        self.pick_picture = None
        self.retranslate()
        self.refill(0)

    def retranslate(self) -> None:
        self.add_action.setText(tr("slides.add"))
        self.remove_action.setText(tr("slides.remove"))
        self.up_action.setText(tr("slides.up"))
        self.down_action.setText(tr("slides.down"))
        labels = [tr("slides.layout"), tr("slides.title"), tr("slides.subtitle"), tr("slides.points"),
                  tr("doc.picture"), tr("slides.chart"), tr("slides.chart.title"), tr("slides.chart.data")]
        for widget, label in zip(self.labels, labels):
            widget.setText(label)
        self.loading = True
        index = self.layout_box.currentIndex()
        self.layout_box.clear()
        self.layout_box.addItems([tr(f"layout.{k}") for k in LAYOUT_KEYS])
        self.layout_box.setCurrentIndex(max(0, index))
        index = self.chart_kind.currentIndex()
        self.chart_kind.clear()
        self.chart_kind.addItems([tr("slides.chart.none")] + [tr(f"chart.{k}") for k in CHART_KEYS[1:]])
        self.chart_kind.setCurrentIndex(max(0, index))
        self.loading = False
        self.picture_button.setText(tr("slides.picture"))
        self.no_picture.setText(tr("slides.picture.remove"))
        self.refill(self.list.currentRow())

    # --- slides -----------------------------------------------------------------------------------------------------

    def refill(self, current: int) -> None:
        self.list.blockSignals(True)
        self.list.clear()
        for i, slide in enumerate(self.deck.slides, start=1):
            self.list.addItem(f"{digits(i)}. {slide.title or tr('slides.n', n=digits(i))}")
        self.list.blockSignals(False)
        self.list.setCurrentRow(max(0, min(current, len(self.deck.slides) - 1)))
        self.show(self.list.currentRow())

    def current(self) -> pptx.Slide | None:
        row = self.list.currentRow()
        return self.deck.slides[row] if 0 <= row < len(self.deck.slides) else None

    def show(self, row: int) -> None:
        slide = self.current()
        if slide is None:
            return
        self.loading = True
        self.layout_box.setCurrentIndex(LAYOUT_KEYS.index(slide.layout))
        self.title.setText(slide.title)
        self.subtitle.setText(slide.subtitle)
        self.points.setPlainText(bullets_text(slide.bullets))
        chart = slide.chart
        self.chart_kind.setCurrentIndex(CHART_KEYS.index(chart.kind) if chart else 0)
        self.chart_title.setText(chart.title if chart else "")
        self.chart_data.blockSignals(True)
        self.chart_data.clear()
        rows = max(5, len(chart.categories) + 2) if chart else 5
        cols = max(3, len(chart.series) + 2) if chart else 3
        self.chart_data.setRowCount(rows)
        self.chart_data.setColumnCount(cols)
        if chart:
            for i, (name, values) in enumerate(chart.series):
                self.chart_data.setItem(0, i + 1, QTableWidgetItem(name))
                for j, v in enumerate(values):
                    self.chart_data.setItem(j + 1, i + 1, QTableWidgetItem(pptx._num(v)))
            for j, category in enumerate(chart.categories):
                self.chart_data.setItem(j + 1, 0, QTableWidgetItem(category))
        self.chart_data.blockSignals(False)
        is_title = slide.layout == "title"
        for widget in (self.points, self.picture_button, self.chart_kind, self.chart_title, self.chart_data):
            widget.setEnabled(not is_title)
        self.no_picture.setEnabled(not is_title and slide.picture is not None)
        self.subtitle.setEnabled(is_title)
        self.loading = False
        self.preview.show_slide(slide, row + 1)

    def chart_from_table(self) -> pptx.Chart | None:
        kind = CHART_KEYS[self.chart_kind.currentIndex()]
        if not kind:
            return None
        cell = lambda r, c: (self.chart_data.item(r, c).text().strip() if self.chart_data.item(r, c) else "")
        categories, series = [], []
        rows = [r for r in range(1, self.chart_data.rowCount()) if cell(r, 0)]
        categories = [cell(r, 0) for r in rows]
        for c in range(1, self.chart_data.columnCount()):
            name = cell(0, c)
            values = [pptx._number(cell(r, c)) for r in rows]
            if name or any(v is not None for v in values):
                series.append((name or f"Series {c}", [v or 0.0 for v in values]))
        if not series:
            series = [(tr("slides.chart"), [0.0] * len(categories))] if categories else [("", [])]
        return pptx.Chart(kind, self.chart_title.text().strip(), categories, series[:1] if kind == "pie" else series)

    def edited(self) -> None:
        if self.loading:
            return
        slide = self.current()
        if slide is None:
            return
        self.remember(typing=True)
        old_layout = slide.layout
        slide.layout = LAYOUT_KEYS[self.layout_box.currentIndex()]
        slide.title = self.title.text()
        slide.subtitle = self.subtitle.text()
        slide.bullets = parse_bullets(self.points.toPlainText())
        slide.chart = self.chart_from_table()
        row = self.list.currentRow()
        item = self.list.item(row)
        if item is not None:
            item.setText(f"{digits(row + 1)}. {slide.title or tr('slides.n', n=digits(row + 1))}")
        if slide.chart and self.chart_data.rowCount() <= len(slide.chart.categories) + 1:
            self.chart_data.setRowCount(self.chart_data.rowCount() + 1)   # always a free row to type into
        self.preview.show_slide(slide, row + 1)
        if slide.layout != old_layout:
            self.show(row)                       # the fields that layout has, enabled
        self.mark(True)

    def add_slide(self) -> None:
        self.remember()
        row = self.list.currentRow() + 1
        self.deck.slides.insert(row, pptx.Slide("content", ""))
        self.mark(True)
        self.refill(row)
        self.title.setFocus()

    def remove_slide(self) -> None:
        if len(self.deck.slides) < 2:
            return
        self.remember()
        row = self.list.currentRow()
        del self.deck.slides[row]
        self.mark(True)
        self.refill(row - 1 if row else 0)

    def move(self, step: int) -> None:
        row = self.list.currentRow()
        target = row + step
        if not 0 <= target < len(self.deck.slides):
            return
        self.remember()
        slides = self.deck.slides
        slides[row], slides[target] = slides[target], slides[row]
        self.mark(True)
        self.refill(target)

    def choose_picture(self) -> None:
        if self.pick_picture is None:
            return

        def picked(path):
            if path is None:
                return
            try:
                picture = ooxml.picture(path.read_bytes(), path.stem)
            except (OSError, ValueError):
                tell(self, tr("picture.bad"), warning=True)
                return
            slide = self.current()
            self.remember()
            slide.picture = picture
            if slide.layout != "content":
                slide.layout = "content"
            self.mark(True)
            self.show(self.list.currentRow())
        self.pick_picture(picked)

    def remove_picture(self) -> None:
        slide = self.current()
        if slide is not None and slide.picture is not None:
            self.remember()
            slide.picture = None
            self.mark(True)
            self.show(self.list.currentRow())

    # --- undo: whole-deck snapshots (decks are small) -------------------------------------------------------------

    def remember(self, typing: bool = False) -> None:
        """A snapshot to undo to. Typing in one burst (under 1.5 s between keys) is one step, not one per key."""
        now = time.monotonic()
        if typing and self.history and now - getattr(self, "_typed", 0) < 1.5:
            self._typed = now
            return
        self._typed = now if typing else 0
        self.history.append((copy.deepcopy(self.deck.slides), self.list.currentRow()))
        self.history = self.history[-100:]
        self.future.clear()

    def undo(self) -> None:
        if self.history:
            self.future.append((copy.deepcopy(self.deck.slides), self.list.currentRow()))
            slides, row = self.history.pop()
            self.deck.slides = slides
            self.mark(True)
            self.refill(row)

    def redo(self) -> None:
        if self.future:
            self.history.append((copy.deepcopy(self.deck.slides), self.list.currentRow()))
            slides, row = self.future.pop()
            self.deck.slides = slides
            self.mark(True)
            self.refill(row)

    def to_bytes(self) -> bytes:
        self.deck.title = self.deck.title or next((s.title for s in self.deck.slides if s.title), "")
        return pptx.to_bytes(self.deck)

    def plain_text(self) -> str:
        lines = []
        for slide in self.deck.slides:
            lines.append(slide.title)
            if slide.subtitle:
                lines.append(slide.subtitle)
            lines.extend("  " * level + "- " + text for text, level in slide.bullets)
            if slide.chart:
                lines.append(f"[{slide.chart.kind} chart {slide.chart.title}: " + "; ".join(
                    f"{name}: " + ", ".join(f"{c}={pptx._num(v)}" for c, v in zip(slide.chart.categories, values))
                    for name, values in slide.chart.series) + "]")
            lines.append("")
        return "\n".join(lines)
