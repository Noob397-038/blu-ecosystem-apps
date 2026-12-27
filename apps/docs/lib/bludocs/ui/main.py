"""Blu Docs' window: the home page, the open files in tabs, the menus, Blu's help, About, and quitting cleanly
(APP-SDK `quit`: what is not saved goes to $HOME/recovery and comes back next time; nothing is written over the
person's own files without them pressing Save)."""

from __future__ import annotations

import csv
import io
import json
import os
import time
from pathlib import Path

from PyQt6.QtCore import QSize, Qt, QTimer
from PyQt6.QtGui import QAction, QFont, QIcon, QKeySequence
from PyQt6.QtWidgets import (QApplication, QButtonGroup, QComboBox, QDialog, QDialogButtonBox, QFormLayout,
                             QGridLayout, QHBoxLayout, QLabel, QLineEdit, QMainWindow, QMessageBox, QPlainTextEdit,
                             QProgressBar, QPushButton, QRadioButton, QTabWidget, QTextBrowser, QToolButton,
                             QVBoxLayout, QWidget)

from .. import VERSION, blu, docmodel, docx, i18n, pptx, xlsx
from ..i18n import tr
from .common import Editor, Files, tell
from .document import DocumentEditor
from .sheet import SheetEditor
from .slides import SlidesEditor

APP_ROOT = Path(__file__).resolve().parents[3]       # /app inside Blu AOS; apps/docs in the repository
ICON = APP_ROOT / "lib" / "bludocs" / "icon.png"
NOTICE = APP_ROOT / "NOTICE"
RECOVERY = Path(os.environ.get("HOME", str(Path.home()))) / "recovery"
BLU_SOURCES = ["txt", "md", "csv", "xlsx", "docx", "pptx", "pdf", "json"]


def open_path(path: Path) -> Editor:
    """An editor for a file, by its ending."""
    ext = path.suffix.lower().lstrip(".")
    if ext == "xlsx":
        wb = xlsx.load(path)
        editor = SheetEditor(wb)
        editor.dropped = list(wb.blu_dropped)
    elif ext == "csv":
        text = path.read_bytes()[: 50 << 20].decode("utf-8-sig", errors="replace")
        rows = list(csv.reader(io.StringIO(text)))
        editor = SheetEditor(xlsx.from_rows(rows, path.stem))
        editor.title_hint = path.stem
        return editor                                  # a new .xlsx: Save asks for a name
    elif ext == "docx":
        editor = DocumentEditor(docx.load(path))
    elif ext == "pptx":
        editor = SlidesEditor(pptx.load(path))
    else:
        raise ValueError(tr("open.kind"))
    editor.path = path
    editor.title_hint = path.stem
    return editor


def kind_icon(kind: str, size: int = 64) -> QIcon:
    """The three kinds' icons, drawn here (Blu AOS gives apps no icon theme): a green sheet, a blue page, an
    orange slide."""
    from PyQt6.QtCore import QRectF
    from PyQt6.QtGui import QColor, QPainter, QPen, QPixmap
    pixmap = QPixmap(size, size)
    pixmap.fill(Qt.GlobalColor.transparent)
    p = QPainter(pixmap)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    color = {"sheet": "#217346", "document": "#2B579A", "slides": "#C55A11"}[kind]
    u = size / 64
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor(color))
    p.drawRoundedRect(QRectF(6 * u, 6 * u, 52 * u, 52 * u), 9 * u, 9 * u)
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.setPen(QPen(QColor("#FFFFFF"), 3 * u))
    if kind == "sheet":
        p.drawRect(QRectF(16 * u, 18 * u, 32 * u, 28 * u))
        for y in (27, 36):
            p.drawLine(int(16 * u), int(y * u), int(48 * u), int(y * u))
        p.drawLine(int(28 * u), int(18 * u), int(28 * u), int(46 * u))
    elif kind == "document":
        for y, x2 in ((20, 46), (28, 46), (36, 46), (44, 36)):
            p.drawLine(int(18 * u), int(y * u), int(x2 * u), int(y * u))
    else:
        p.drawRect(QRectF(15 * u, 19 * u, 34 * u, 22 * u))
        p.drawLine(int(32 * u), int(41 * u), int(32 * u), int(48 * u))
    p.end()
    return QIcon(pixmap)


class Home(QWidget):
    def __init__(self, window: "Window"):
        super().__init__()
        self.window = window
        self.heading = QLabel()
        font = QFont()
        font.setPointSize(20)
        font.setBold(True)
        self.heading.setFont(font)
        self.cards = {}
        grid = QGridLayout()
        for col, kind in enumerate(("sheet", "document", "slides")):
            button = QToolButton()
            button.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
            button.setIcon(kind_icon(kind))
            button.setIconSize(QSize(48, 48))
            button.setMinimumSize(200, 130)
            button.clicked.connect(lambda _=False, k=kind: window.new(k))
            grid.addWidget(button, 0, col)
            self.cards[kind] = button
        grid.setColumnStretch(3, 1)
        self.open_button = QPushButton()
        self.open_button.clicked.connect(window.open_file)
        self.blu_button = QPushButton()
        self.blu_button.setIcon(QIcon(str(ICON)) if ICON.exists() else QIcon())
        self.blu_button.setMinimumHeight(40)
        self.blu_button.setStyleSheet("QPushButton { background: #1F4E79; color: white; border-radius: 6px; "
                                      "padding: 6px 16px; font-weight: bold; }"
                                      "QPushButton:hover { background: #2E75B6; }")
        self.blu_button.clicked.connect(window.make_with_blu)
        self.blu_sub = QLabel()
        self.blu_sub.setWordWrap(True)
        self.recovered = QLabel()
        self.recovered.setWordWrap(True)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(48, 40, 48, 40)
        layout.addWidget(self.heading)
        layout.addSpacing(16)
        layout.addLayout(grid)
        layout.addSpacing(16)
        row = QHBoxLayout()
        self.open_button.setMinimumHeight(40)
        row.addWidget(self.blu_button)
        row.addWidget(self.open_button)
        row.addStretch(1)
        layout.addLayout(row)
        layout.addWidget(self.blu_sub)
        layout.addWidget(self.recovered)
        layout.addStretch(1)
        self.retranslate()

    def retranslate(self):
        self.heading.setText(tr("home.title"))
        for kind, button in self.cards.items():
            button.setText(f"{tr('home.' + kind)}\n{tr('home.' + kind + '.sub')}")
        self.open_button.setText(tr("home.open"))
        self.blu_button.setText(tr("home.blu"))
        self.blu_sub.setText(tr("home.blu.sub"))


class BluDialog(QDialog):
    """Make a sheet, document or slides with Blu, from text, a file, or the open file."""

    def __init__(self, window: "Window", kind: str = "sheet"):
        super().__init__(window)
        self.window = window
        self.work_id = None
        self.picked = None
        self.setWindowTitle(tr("blu.title"))
        self.kind = QComboBox()
        self.kinds = ["sheet", "document", "slides"]
        self.kind.addItems([tr("home." + k) for k in self.kinds])
        self.kind.setCurrentIndex(self.kinds.index(kind))
        self.from_text = QRadioButton(tr("blu.from.text"))
        self.from_file = QRadioButton(tr("blu.from.file"))
        self.from_open = QRadioButton(tr("blu.from.open"))
        group = QButtonGroup(self)
        for b in (self.from_text, self.from_file, self.from_open):
            group.addButton(b)
        self.from_text.setChecked(True)
        self.from_open.setEnabled(window.current_editor() is not None)
        self.from_file.toggled.connect(lambda on: on and self.pick())
        self.text = QPlainTextEdit()
        self.text.setPlaceholderText(tr("blu.text.hint"))
        self.file_label = QLabel()
        self.instructions = QLineEdit()
        self.instructions.setPlaceholderText(tr("blu.instructions.hint"))
        self.language = QComboBox()
        self.language.addItems([tr("lang.en"), tr("lang.bn")])
        self.language.setCurrentIndex(1 if i18n.language() == "bn" else 0)
        self.progress = QProgressBar()
        self.progress.setVisible(False)
        self.state = QLabel()
        self.state.setWordWrap(True)
        self.buttons = QDialogButtonBox()
        self.go = self.buttons.addButton(tr("blu.go"), QDialogButtonBox.ButtonRole.AcceptRole)
        self.stop = self.buttons.addButton(tr("blu.cancel"), QDialogButtonBox.ButtonRole.DestructiveRole)
        self.stop.setVisible(False)
        self.close_button = self.buttons.addButton(tr("cancel"), QDialogButtonBox.ButtonRole.RejectRole)
        self.go.clicked.connect(self.start)
        self.stop.clicked.connect(self.cancel)
        self.close_button.clicked.connect(self.reject)
        sources = QHBoxLayout()
        for b in (self.from_text, self.from_file, self.from_open):
            sources.addWidget(b)
        sources.addStretch(1)
        form = QFormLayout()
        form.addRow(tr("blu.what"), self.kind)
        form.addRow(tr("blu.from"), sources)
        form.addRow("", self.text)
        form.addRow("", self.file_label)
        form.addRow(tr("blu.instructions"), self.instructions)
        form.addRow(tr("blu.language"), self.language)
        layout = QVBoxLayout(self)
        layout.addLayout(form)
        layout.addWidget(self.progress)
        layout.addWidget(self.state)
        layout.addWidget(self.buttons)
        self.resize(620, 480)

    def pick(self):
        def done(path, _write):
            self.picked = path
            self.file_label.setText(path.name if path else "")
            if path is None:
                self.from_text.setChecked(True)
        self.window.files.pick(tr("blu.from.file"), BLU_SOURCES, False, done)

    def start(self):
        sdk = self.window.sdk
        if sdk is None or not sdk.ready:
            self.state.setText(tr("blu.outside"))
            return
        if not sdk.blu:
            self.state.setText(tr("blu.not_running"))
            return
        text, file = None, None
        if self.from_text.isChecked():
            text = self.text.toPlainText().strip()
            if not text and not self.instructions.text().strip():
                self.state.setText(tr("blu.empty"))
                return
            text = text or self.instructions.text().strip()
        elif self.from_file.isChecked():
            if self.picked is None:
                self.state.setText(tr("blu.empty"))
                return
            file = str(self.picked)
        else:
            editor = self.window.current_editor()
            text = editor.plain_text() if editor is not None else ""
        kind = self.kinds[self.kind.currentIndex()]
        language = "bn" if self.language.currentIndex() == 1 else "en"
        work_input = blu.work_input(kind, self.instructions.text(), text=text, file=file)

        def allowed(message):
            if message.get("type") != "permission" or not message.get("granted"):
                self.state.setText(tr("blu.denied"))
                return
            self.busy(True)
            self.work_id = sdk.work("extract", work_input, language, self.on_progress,
                                    lambda m: self.on_result(m, kind, language))
        sdk.permission("blu.work", tr("blu.why"), allowed)

    def busy(self, on: bool):
        self.progress.setVisible(on)
        self.progress.setRange(0, 0 if on else 100)
        self.stop.setVisible(on)
        self.go.setEnabled(not on)
        if on:
            self.state.setText(tr("blu.waiting"))

    def on_progress(self, message):
        percent = message.get("percent")
        if isinstance(percent, (int, float)):
            self.progress.setRange(0, 100)
            self.progress.setValue(int(percent))
        status = message.get("status")
        if isinstance(status, str) and status.strip():
            self.state.setText(status.strip()[:200])

    def on_result(self, message, kind, language):
        self.busy(False)
        self.work_id = None
        code = message.get("code")
        if message.get("type") == "error" or not message.get("ok"):
            why = {"blu-not-running": tr("blu.not_running"), "not-granted": tr("blu.denied"),
                   "busy": tr("blu.busy"), "cancelled": tr("blu.cancelled")}.get(code)
            if why is None:
                detail = message.get("text") if isinstance(message.get("text"), str) else ""
                why = tr("blu.failed", why=(detail or code or "?")[:300])
            self.state.setText(why)
            return
        try:
            made, problems = blu.result_to(kind, message.get("data"), language)
        except (ValueError, TypeError, KeyError) as error:
            self.state.setText(tr("blu.failed", why=str(error)[:300]))
            return
        self.window.add_made(kind, made, problems)
        self.accept()

    def cancel(self):
        if self.work_id is not None and self.window.sdk is not None:
            self.window.sdk.cancel(self.work_id)

    def reject(self):
        self.cancel()
        super().reject()


def about_text() -> str:
    notice = NOTICE.read_text(encoding="utf-8") if NOTICE.exists() else ""
    return notice


class About(QDialog):
    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle(tr("about.title"))
        heading = QLabel(f"<h2>{tr('app')}</h2><p>{tr('about.version', version=i18n.digits(VERSION))}</p>"
                         f"<p>{tr('about.what')}</p><p><b>{tr('about.made')}</b></p>")
        heading.setWordWrap(True)
        notice = QTextBrowser()
        notice.setPlainText(about_text())
        notice.setOpenLinks(False)
        buttons = QDialogButtonBox()
        buttons.addButton(tr("ok"), QDialogButtonBox.ButtonRole.AcceptRole)
        buttons.accepted.connect(self.accept)
        layout = QVBoxLayout(self)
        if ICON.exists():
            icon = QLabel()
            icon.setPixmap(QIcon(str(ICON)).pixmap(72, 72))
            layout.addWidget(icon)
        layout.addWidget(heading)
        layout.addWidget(notice, 1)
        layout.addWidget(buttons)
        self.resize(560, 520)


class Window(QMainWindow):
    def __init__(self, sdk=None):
        super().__init__()
        self.sdk = sdk
        self.files = Files(self, sdk)
        self.setWindowIcon(QIcon(str(ICON)) if ICON.exists() else QIcon())
        self.commands: dict[str, QAction] = {}
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(True)
        self.tabs.setTabsClosable(True)
        self.tabs.tabCloseRequested.connect(self.close_tab)
        self.home = Home(self)
        self.tabs.addTab(self.home, "")
        self.tabs.tabBar().setTabButton(0, self.tabs.tabBar().ButtonPosition.RightSide, None)
        self.setCentralWidget(self.tabs)
        self._menus()
        self.tabs.currentChanged.connect(lambda _i: self.refresh())
        self.quitting = False
        if sdk is not None:
            sdk.language_changed.connect(self.set_language)
            sdk.quit_requested.connect(self.quit_now)
            sdk.welcomed.connect(lambda m: self.set_language(m.get("language", "en")))
            sdk.lost.connect(lambda: None if self.quitting else QTimer.singleShot(0, self.quit_now))
            if sdk.ready:                                   # the welcome came before this window
                i18n.set_language(sdk.language)
        self.retranslate()
        self.resize(1200, 800)
        waiting = sorted(RECOVERY.iterdir()) if RECOVERY.is_dir() else []   # only what an earlier run left
        QTimer.singleShot(0, lambda: self.recover(waiting))

    # --- menus ------------------------------------------------------------------------------------------------------

    def _menus(self):
        def act(key, slot, shortcut=None):
            action = QAction(self)
            action.triggered.connect(slot)
            if shortcut:
                action.setShortcut(shortcut)
            self.commands[key] = action
            return action
        self.file_menu = self.menuBar().addMenu("")
        for key, slot, shortcut in (("menu.new_sheet", lambda: self.new("sheet"), None),
                                    ("menu.new_document", lambda: self.new("document"), QKeySequence.StandardKey.New),
                                    ("menu.new_slides", lambda: self.new("slides"), None),
                                    ("menu.open", self.open_file, QKeySequence.StandardKey.Open),
                                    ("menu.save", self.save, QKeySequence.StandardKey.Save),
                                    ("menu.save_as", lambda: self.save(save_as=True), QKeySequence.StandardKey.SaveAs),
                                    ("menu.close", lambda: self.close_tab(self.tabs.currentIndex()),
                                     QKeySequence.StandardKey.Close)):
            self.file_menu.addAction(act(key, slot, shortcut))
        self.edit_menu = self.menuBar().addMenu("")
        self.edit_menu.addAction(act("menu.undo", lambda: self._on_editor("undo"), QKeySequence.StandardKey.Undo))
        self.edit_menu.addAction(act("menu.redo", lambda: self._on_editor("redo"), QKeySequence.StandardKey.Redo))
        self.blu_menu = self.menuBar().addMenu("")
        self.blu_menu.addAction(act("menu.blu", self.make_with_blu))
        self.help_menu = self.menuBar().addMenu("")
        self.help_menu.addAction(act("menu.about", lambda: About(self).exec()))

    def _on_editor(self, name):
        editor = self.current_editor()
        if editor is not None:
            getattr(editor, name)()

    def retranslate(self):
        self.file_menu.setTitle({"en": "File", "bn": "ফাইল"}[i18n.language()])
        self.edit_menu.setTitle({"en": "Edit", "bn": "সম্পাদনা"}[i18n.language()])
        self.blu_menu.setTitle("Blu")
        self.help_menu.setTitle({"en": "Help", "bn": "সাহায্য"}[i18n.language()])
        for key, action in self.commands.items():
            action.setText(tr(key))
        self.tabs.setTabText(0, tr("menu.home"))
        self.home.retranslate()
        for i in range(1, self.tabs.count()):
            self.tabs.widget(i).retranslate()
        self.refresh()

    def set_language(self, language: str):
        if language in ("en", "bn") and language != i18n.language():
            i18n.set_language(language)
            self.retranslate()

    def refresh(self):
        editor = self.current_editor()
        for i in range(1, self.tabs.count()):
            e = self.tabs.widget(i)
            self.tabs.setTabText(i, ("● " if e.modified else "") + e.name())
        for key in ("menu.save", "menu.save_as", "menu.close", "menu.undo", "menu.redo"):
            self.commands[key].setEnabled(editor is not None)
        self.setWindowTitle(f"{editor.name()} — {tr('app')}" if editor else tr("app"))

    # --- editors ----------------------------------------------------------------------------------------------------

    def current_editor(self) -> Editor | None:
        widget = self.tabs.currentWidget()
        return widget if isinstance(widget, Editor) else None

    def add_editor(self, editor: Editor, message: str = "") -> Editor:
        editor.changed.connect(self.refresh)
        editor.status.connect(lambda text: self.statusBar().showMessage(text, 8000))
        if hasattr(editor, "pick_picture"):
            editor.pick_picture = lambda done: self.files.pick(tr("picture.pick"), ["png", "jpg", "jpeg", "gif"],
                                                               False, lambda path, _w: done(path))
        index = self.tabs.addTab(editor, editor.name())
        self.tabs.setCurrentIndex(index)
        if message:
            self.statusBar().showMessage(message, 15000)
        self.refresh()
        return editor

    def new(self, kind: str):
        language = i18n.language()
        if kind == "sheet":
            editor = SheetEditor(xlsx.blank(language))
        elif kind == "document":
            editor = DocumentEditor(docmodel.Document(language=language, blocks=[docmodel.Paragraph(style="title")]))
        else:
            editor = SlidesEditor(pptx.Deck(language=language, slides=[pptx.Slide("title")]))
        self.add_editor(editor)

    def open_file(self):
        def picked(path, write):
            if path is None:
                return
            try:
                editor = open_path(path)
            except Exception as error:      # a damaged or foreign file: say so, never crash
                tell(self, tr("open.failed", name=path.name, why=str(error)[:300]), warning=True)
                return
            editor.writable = bool(write) and editor.path is not None
            self.add_editor(editor, "" if editor.writable or editor.path is None else
                            tr("open.readonly", name=path.name))
        self.files.pick(tr("open.title"), ["xlsx", "docx", "pptx", "csv"], True, picked)

    def add_made(self, kind: str, made, problems: list[str]):
        if kind == "sheet":
            editor = SheetEditor(made)
            editor.title_hint = made.properties.title or ""
        elif kind == "document":
            editor = DocumentEditor(made)
        else:
            editor = SlidesEditor(made)
        editor.mark(True)
        note = tr("blu.done.notes", notes="; ".join(problems[:5])) if problems else tr("blu.done")
        self.add_editor(editor, note)

    def make_with_blu(self):
        editor = self.current_editor()
        BluDialog(self, editor.kind if editor else "sheet").exec()

    def save(self, save_as: bool = False, done=None):
        editor = self.current_editor()
        if editor is None:
            return
        self.files.save(editor, lambda ok: (self.refresh(), done(ok) if done else None), save_as=save_as)

    def close_tab(self, index: int, done=None) -> None:
        editor = self.tabs.widget(index)
        if not isinstance(editor, Editor):
            return
        if editor.modified:
            box = QMessageBox(QMessageBox.Icon.Question, tr("app"), tr("unsaved", name=editor.name()), parent=self)
            save = box.addButton(tr("save_it"), QMessageBox.ButtonRole.AcceptRole)
            drop = box.addButton(tr("discard"), QMessageBox.ButtonRole.DestructiveRole)
            box.addButton(tr("cancel"), QMessageBox.ButtonRole.RejectRole)
            box.exec()
            if box.clickedButton() is save:
                self.tabs.setCurrentIndex(index)
                self.files.save(editor, lambda ok: ok and self._remove(editor))
                return
            if box.clickedButton() is not drop:
                return
        self._remove(editor)

    def _remove(self, editor):
        index = self.tabs.indexOf(editor)
        if index > 0:
            self.tabs.removeTab(index)
            editor.deleteLater()
        self.refresh()

    # --- quitting and recovery --------------------------------------------------------------------------------------

    def keep_for_recovery(self) -> list[str]:
        """Every file with unsaved changes, written to $HOME/recovery (the app's own data folder)."""
        kept = []
        for i in range(1, self.tabs.count()):
            editor = self.tabs.widget(i)
            if not editor.modified:
                continue
            RECOVERY.mkdir(parents=True, exist_ok=True)
            stamp = time.strftime("%Y%m%d-%H%M%S")
            target = RECOVERY / f"{stamp}-{i}-{editor.name()}"
            try:
                target.write_bytes(editor.to_bytes())
                (target.with_name(target.name + ".json")).write_text(json.dumps(
                    {"original": str(editor.path) if editor.path else None, "name": editor.name()}))
                kept.append(editor.name())
            except (OSError, ValueError):
                continue
        return kept

    def quit_now(self, reason: str = "person"):
        self.quitting = True
        self.keep_for_recovery()
        if self.sdk is not None:
            self.sdk.bye()
        QApplication.quit()

    def recover(self, waiting: list[Path]):
        if self.quitting:
            return
        names = []
        for path in waiting:
            if path.suffix.lower() not in (".xlsx", ".docx", ".pptx"):
                continue
            meta = path.with_name(path.name + ".json")
            if not path.exists():
                continue
            try:
                info = json.loads(meta.read_text()) if meta.exists() else {}
                editor = open_path(path)
            except Exception:
                continue
            editor.path, editor.writable = None, False
            original = info.get("original")
            if original and Path(original).exists() and os.access(original, os.W_OK):
                editor.path, editor.writable = Path(original), True
            editor.title_hint = Path(info.get("name") or path.name).stem
            editor.mark(True)
            self.add_editor(editor)
            names.append(info.get("name") or path.name)
            path.unlink(missing_ok=True)
            meta.unlink(missing_ok=True)
        if names:
            self.home.recovered.setText(tr("home.recovered", names=", ".join(names)))

    def closeEvent(self, event):
        if self.quitting:
            event.accept()
            return
        for i in range(self.tabs.count() - 1, 0, -1):
            editor = self.tabs.widget(i)
            if editor.modified:
                self.tabs.setCurrentIndex(i)
                self.close_tab(i)
                if self.tabs.indexOf(editor) >= 0:
                    event.ignore()
                    return
            else:
                self._remove(editor)
        if self.sdk is not None:
            self.sdk.bye()
        event.accept()
