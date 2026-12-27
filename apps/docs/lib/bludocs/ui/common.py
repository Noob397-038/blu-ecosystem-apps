"""What the three editors share: where files come from and go to, and the editor's base."""

from __future__ import annotations

import os
import re
from pathlib import Path
from typing import Callable

from PyQt6.QtCore import pyqtSignal
from PyQt6.QtWidgets import QFileDialog, QInputDialog, QLineEdit, QMessageBox, QWidget

from ..i18n import tr

KINDS = {"sheet": "xlsx", "document": "docx", "slides": "pptx"}
OPEN_KINDS = ["xlsx", "docx", "pptx", "csv"]
NAME_MOST = 120


def documents_folder(in_bluaos: bool) -> Path:
    """Where Save puts a new file: /files/Documents inside Blu AOS (files.write:Documents), else ~/Documents."""
    override = os.environ.get("BLUDOCS_DOCUMENTS")
    if override:
        return Path(override)
    return Path("/files/Documents") if in_bluaos else Path.home() / "Documents"


def safe_name(name: str, extension: str) -> str:
    """A file name the person typed, made safe: no folders, no hidden files, no control characters, the right
    ending."""
    name = re.sub(r"[\x00-\x1f/\\:*?\"<>|]", " ", name or "").strip().strip(".")
    name = re.sub(r"\s+", " ", name)[:NAME_MOST].strip() or tr(f"untitled.{_kind_of(extension)}")
    if not name.lower().endswith("." + extension):
        name += "." + extension
    return name


def _kind_of(extension: str) -> str:
    return {v: k for k, v in KINDS.items()}.get(extension, "document")


class Editor(QWidget):
    """An open sheet, document or slides. Subclasses hold the content and say how to save it."""
    changed = pyqtSignal()
    status = pyqtSignal(str)
    kind = "document"

    def __init__(self, parent=None):
        super().__init__(parent)
        self.path: Path | None = None       # where Save writes, if anywhere yet
        self.writable = False               # whether Save may write to self.path
        self.modified = False
        self.title_hint = ""
        self.dropped: list[str] = []        # parts of an opened file this editor cannot keep

    @property
    def extension(self) -> str:
        return KINDS[self.kind]

    def name(self) -> str:
        if self.path is not None:
            return self.path.name
        return safe_name(self.title_hint, self.extension) if self.title_hint else tr(f"untitled.{self.kind}")

    def mark(self, modified: bool = True) -> None:
        if self.modified != modified:
            self.modified = modified
        self.changed.emit()

    def to_bytes(self) -> bytes:              # the file's bytes
        raise NotImplementedError

    def plain_text(self) -> str:              # what Blu gets when asked to work from "the open file"
        raise NotImplementedError

    def retranslate(self) -> None:
        pass

    def undo(self) -> None:
        pass

    def redo(self) -> None:
        pass


def write_file(path: Path, data: bytes) -> None:
    """PATH.part first, then renamed over PATH: a crash never leaves half a file where the person's file was."""
    part = path.with_name(path.name + ".part")
    part.write_bytes(data)
    os.replace(part, path)


def ask_name(parent, default: str) -> str | None:
    name, ok = QInputDialog.getText(parent, tr("menu.save_as"), tr("save.name"), QLineEdit.EchoMode.Normal, default)
    return name if ok and name.strip() else None


def confirm(parent, text: str) -> bool:
    box = QMessageBox(QMessageBox.Icon.Question, tr("app"), text, parent=parent)
    yes = box.addButton(tr("yes"), QMessageBox.ButtonRole.AcceptRole)
    box.addButton(tr("no"), QMessageBox.ButtonRole.RejectRole)
    box.exec()
    return box.clickedButton() is yes


def tell(parent, text: str, warning: bool = False) -> None:
    box = QMessageBox(QMessageBox.Icon.Warning if warning else QMessageBox.Icon.Information, tr("app"), text,
                      parent=parent)
    box.addButton(tr("ok"), QMessageBox.ButtonRole.AcceptRole)
    box.exec()


class Files:
    """Opening and saving: through Blu AOS's picker and the Documents folder inside Blu AOS, through Qt's own
    dialogs when Blu Docs runs on its own (for development)."""

    def __init__(self, window, sdk):
        self.window = window
        self.sdk = sdk

    @property
    def in_bluaos(self) -> bool:
        return self.sdk is not None and self.sdk.ready

    def pick(self, title: str, kinds: list[str], write: bool, done: Callable[[Path | None, bool], None]) -> None:
        if self.in_bluaos:
            def picked(message):
                if message.get("type") == "picked" and message.get("path"):
                    done(Path(message["path"]), bool(message.get("write")))
                else:
                    done(None, False)
            self.sdk.pick(title, kinds, write, picked)
            return
        pattern = " ".join(f"*.{k}" for k in kinds)
        path, _ = QFileDialog.getOpenFileName(self.window, title, str(Path.home()), f"{title} ({pattern})")
        done(Path(path) if path else None, True)

    def save(self, editor: Editor, done: Callable[[bool], None], save_as: bool = False) -> None:
        if editor.dropped and not confirm(self.window, tr("save.dropped", parts=", ".join(editor.dropped))):
            done(False)
            return
        if editor.path is not None and editor.writable and not save_as:
            self._write(editor, editor.path, done)
            return
        if not self.in_bluaos:
            start = str(documents_folder(False) / editor.name())
            path, _ = QFileDialog.getSaveFileName(self.window, tr("menu.save_as"), start, f"*.{editor.extension}")
            if not path:
                done(False)
                return
            path = Path(path)
            if path.suffix.lower() != "." + editor.extension:
                path = path.with_name(path.name + "." + editor.extension)
            self._write(editor, path, done)
            return
        name = ask_name(self.window, editor.name())
        if name is None:
            done(False)
            return
        target = documents_folder(True) / safe_name(name, editor.extension)

        def allowed(message):
            if message.get("type") != "permission" or not message.get("granted"):
                tell(self.window, tr("save.denied"), warning=True)
                done(False)
                return
            if target.exists() and not confirm(self.window, tr("save.exists", name=target.name)):
                done(False)
                return
            self._write(editor, target, done, announce=True)
        self.sdk.permission("files.write:Documents", tr("save.why"), allowed)

    def _write(self, editor: Editor, path: Path, done, announce: bool = False) -> None:
        try:
            data = editor.to_bytes()
            write_file(path, data)
        except (OSError, ValueError) as error:
            tell(self.window, tr("save.failed", name=path.name, why=str(error)), warning=True)
            done(False)
            return
        editor.path, editor.writable, editor.dropped = path, True, []
        editor.mark(False)
        editor.status.emit(tr("save.done", name=path.name))
        if announce and self.in_bluaos:               # `notices` is never asked; a refusal is just not shown
            self.sdk.notice(tr("save.done", name=path.name), tr("save.done.body", name=path.name))
        done(True)
