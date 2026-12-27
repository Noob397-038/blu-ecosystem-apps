"""Blu Docs' side of the SDK socket (contract 1.0, APP-SDK.md): one JSON object per line over $BLUAOS_SDK.

The contract fixes the messages, not the Python API of Blu AOS's `bluaos_app` module, so Blu Docs speaks the messages
itself, through Qt's own socket (no thread, no blocking: answers come back as callbacks on Qt's event loop).

    sdk = Sdk("1.0.0")
    sdk.welcomed.connect(...)              # the welcome: language, granted access, Blu running
    sdk.start()                            # False outside Blu AOS ($BLUAOS_SDK not set): the app runs on its own
    sdk.notice("Saved", "report.docx is in Documents")
    sdk.permission("files.write:Documents", "To save your file in Documents", on_answer)
    sdk.pick("Open a file", ["xlsx", "docx"], True, on_picked)
    work_id = sdk.work("extract", {...}, "bn", on_progress, on_result)
    sdk.cancel(work_id)

Every request gets an id the app chooses; every answer carries it back as `re`. An `error` answer reaches the same
callback as {"type": "error", "code": ...}. A message over 1 MiB is never sent.
"""

from __future__ import annotations

import itertools
import json
import os
from typing import Callable

from PyQt6.QtCore import QObject, pyqtSignal
from PyQt6.QtNetwork import QLocalSocket

SDK_VERSION = 1
MOST = 1 << 20


class Sdk(QObject):
    welcomed = pyqtSignal(dict)
    language_changed = pyqtSignal(str)
    blu_changed = pyqtSignal(bool)
    quit_requested = pyqtSignal(str)
    lost = pyqtSignal()

    def __init__(self, app_version: str, path: str | None = None, parent=None):
        super().__init__(parent)
        self.app_version = app_version
        self.path = path if path is not None else os.environ.get("BLUAOS_SDK", "")
        self.socket = QLocalSocket(self)
        self.socket.readyRead.connect(self._read)
        self.socket.disconnected.connect(self.lost.emit)
        self.buffer = b""
        self.ids = itertools.count(1)
        self.waiting: dict[str, Callable[[dict], None]] = {}
        self.ready = False
        self.welcome: dict = {}
        self.granted: set[str] = set()
        self.blu = False
        self.language = os.environ.get("BLUAOS_LANGUAGE", "en")
        self._queue: list[dict] = []

    @property
    def available(self) -> bool:
        return bool(self.path)

    def start(self, timeout_ms: int = 3000) -> bool:
        if not self.path:
            return False
        self.socket.connectToServer(self.path)
        if not self.socket.waitForConnected(timeout_ms):
            return False
        self._send({"type": "hello", "id": self._id(), "sdk": SDK_VERSION, "version": self.app_version},
                   self._on_welcome, before_welcome=True)
        return True

    # --- requests ---------------------------------------------------------------------------------------------------

    def notice(self, title: str, body: str, level: str = "info", done: Callable | None = None) -> None:
        self.request({"type": "notice", "title": title[:200], "body": body[:2000],
                      "level": level if level in ("info", "warning") else "info"}, done)

    def permission(self, access: str, why: str, done: Callable[[dict], None]) -> None:
        """Asks for `access` (one in the manifest). done(answer): answer["granted"] is True or False."""
        if access in self.granted:
            done({"type": "permission", "access": access, "granted": True, "remember": "always"})
            return

        def answered(message):
            if message.get("type") == "permission" and message.get("granted"):
                if message.get("remember") == "always":
                    self.granted.add(access)
            done(message)
        self.request({"type": "permission", "access": access, "why": why[:200]}, answered)

    def pick(self, title: str, kinds: list[str], write: bool, done: Callable[[dict], None]) -> None:
        self.request({"type": "pick", "title": title[:200], "kinds": kinds, "write": bool(write)}, done)

    def work(self, task: str, input_: dict, language: str, progress: Callable[[dict], None],
             result: Callable[[dict], None]) -> str:
        def answered(message):
            kind = message.get("type")
            if kind == "work-progress":
                progress(message)
                return False                       # keep waiting: the result is still to come
            result(message)
            return True
        return self.request({"type": "work", "task": task, "input": input_,
                             "language": language if language in ("en", "bn") else "en"}, answered)

    def cancel(self, work_id: str, done: Callable | None = None) -> None:
        self.request({"type": "work-cancel", "work": work_id}, done)

    def bye(self) -> None:
        if self.socket.state() == QLocalSocket.LocalSocketState.ConnectedState:
            self._write({"type": "bye"})
            self.socket.flush()
            self.socket.disconnectFromServer()

    def request(self, message: dict, done: Callable | None = None) -> str:
        message = dict(message)
        message["id"] = self._id()
        self._send(message, done)
        return message["id"]

    # --- the wire -------------------------------------------------------------------------------------------------

    def _id(self) -> str:
        return f"d{next(self.ids)}"

    def _send(self, message: dict, done, before_welcome: bool = False) -> None:
        if done is not None:
            self.waiting[message["id"]] = done
        if not self.ready and not before_welcome:
            self._queue.append(message)                # Blu AOS answers nothing before the welcome
            return
        self._write(message)

    def _write(self, message: dict) -> None:
        data = (json.dumps(message, ensure_ascii=False, separators=(",", ":")) + "\n").encode("utf-8")
        if len(data) > MOST:
            callback = self.waiting.pop(message.get("id"), None)
            if callback:
                callback({"type": "error", "re": message.get("id"), "code": "too-big"})
            return
        self.socket.write(data)

    def _read(self) -> None:
        self.buffer += bytes(self.socket.readAll())
        if len(self.buffer) > MOST and b"\n" not in self.buffer:
            self.buffer = b""                          # a line over the limit: dropped, not believed
            return
        while b"\n" in self.buffer:
            line, self.buffer = self.buffer.split(b"\n", 1)
            if not line.strip():
                continue
            try:
                message = json.loads(line)
            except ValueError:
                continue
            if isinstance(message, dict):
                self._handle(message)

    def _handle(self, message: dict) -> None:
        kind = message.get("type")
        re_ = message.get("re")
        if re_ is not None and re_ in self.waiting:
            callback = self.waiting[re_]
            finished = callback(message)
            if finished is not False:
                self.waiting.pop(re_, None)
            return
        if kind == "language" and message.get("language") in ("en", "bn"):
            self.language = message["language"]
            self.language_changed.emit(self.language)
        elif kind == "blu":
            self.blu = bool(message.get("running"))
            self.blu_changed.emit(self.blu)
        elif kind == "quit":
            self.quit_requested.emit(str(message.get("reason") or "person"))

    def _on_welcome(self, message: dict) -> None:
        if message.get("type") != "welcome":
            self.lost.emit()
            return
        self.ready = True
        self.welcome = message
        self.granted = {a for a in message.get("granted") or [] if isinstance(a, str)}
        self.blu = bool(message.get("blu"))
        if message.get("language") in ("en", "bn"):
            self.language = message["language"]
        for queued in self._queue:
            self._write(queued)
        self._queue.clear()
        self.welcomed.emit(message)
