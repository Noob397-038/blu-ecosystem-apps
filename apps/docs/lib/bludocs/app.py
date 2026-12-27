"""Starting Blu Docs: in Blu AOS (with $BLUAOS_SDK) or on its own (for development)."""

from __future__ import annotations

import os
import signal
import sys


def main(argv: list[str] | None = None) -> int:
    from PyQt6.QtCore import QTimer
    from PyQt6.QtWidgets import QApplication

    from . import APP_ID, VERSION, i18n
    from .sdk import Sdk
    from .ui.main import Window

    app = QApplication(list(argv if argv is not None else sys.argv))
    app.setApplicationName("Blu Docs")
    app.setApplicationVersion(VERSION)
    app.setDesktopFileName(APP_ID)
    i18n.set_language(os.environ.get("BLUAOS_LANGUAGE", "en"))
    sdk = None
    if os.environ.get("BLUAOS_SDK"):
        sdk = Sdk(os.environ.get("BLUAOS_APP_VERSION", VERSION))
        if not sdk.start():
            print("blu-docs: the SDK socket did not answer; running without Blu AOS", file=sys.stderr)
            sdk = None
    window = Window(sdk)
    # Blu AOS stops an app 10 s after `quit`; a plain SIGTERM is treated the same way: keep unsaved work, then end.
    signal.signal(signal.SIGTERM, lambda *_: QTimer.singleShot(0, lambda: window.quit_now("shutdown")))
    ticker = QTimer()
    ticker.start(500)                 # lets Python see signals while Qt's loop runs
    ticker.timeout.connect(lambda: None)
    window.show()
    return app.exec()
