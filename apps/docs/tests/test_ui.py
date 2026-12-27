"""Blu Docs' window and editors, driven offscreen, talking to a stand-in Blu AOS over a real socket (tools/standin.py,
APP-SDK.md's messages)."""

import json
import os
import subprocess
import sys
import threading
import time
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtCore import Qt  # noqa: E402
from PyQt6.QtWidgets import QApplication  # noqa: E402

import ooxml_check  # noqa: E402
import test_files  # noqa: E402
from bludocs import docx, pptx, xlsx  # noqa: E402
from bludocs.sdk import Sdk  # noqa: E402
from bludocs.ui import common, main  # noqa: E402
from bludocs.ui.document import DocumentEditor  # noqa: E402
from bludocs.ui.sheet import SheetEditor  # noqa: E402
from bludocs.ui.slides import SlidesEditor  # noqa: E402

APP = Path(__file__).resolve().parent.parent
STANDIN = APP.parent.parent / "tools" / "standin.py"


@pytest.fixture(scope="session")
def qapp():
    return QApplication.instance() or QApplication([])


def wait(condition, seconds=10.0):
    end = time.monotonic() + seconds
    while time.monotonic() < end:
        QApplication.processEvents()
        if condition():
            return True
        time.sleep(0.01)
    return False


WINDOWS = []


@pytest.fixture(autouse=True)
def windows_closed():
    """Each test's windows end with it (else a window outliving its stand-in would quit into the next test)."""
    yield
    for window in WINDOWS:
        window.quitting = True
        if window.sdk is not None:
            window.sdk.lost.disconnect()
            window.sdk.socket.abort()
        window.deleteLater()
    WINDOWS.clear()
    QApplication.processEvents()


@pytest.fixture(autouse=True)
def quiet(monkeypatch, tmp_path):
    """No modal boxes in tests: what would be shown is recorded instead."""
    told = []
    for module in (common, main):
        monkeypatch.setattr(module, "tell", lambda _p, text, warning=False: told.append(text), raising=False)
    monkeypatch.setattr(common, "confirm", lambda _p, _t: True)
    monkeypatch.setattr(main, "RECOVERY", tmp_path / "recovery")
    monkeypatch.setenv("BLUDOCS_DOCUMENTS", str(tmp_path / "Documents"))
    (tmp_path / "Documents").mkdir()
    return told


class Standin:
    def __init__(self, tmp_path, *args):
        self.socket = str(tmp_path / "app.sock")
        data = tmp_path / "work.json"
        data.write_text(json.dumps({"blu-docs-sheet": test_files.SALES, "blu-docs-slides": test_files.DECK,
                                    "blu-docs-document": {"title": "Notes", "blocks": [
                                        {"kind": "heading", "level": 1, "text": "Points"},
                                        {"kind": "bullets", "items": ["one", "two"]}]}}))
        self.process = subprocess.Popen(
            [sys.executable, str(STANDIN), "--socket", self.socket, "--manifest", str(APP / "app.json"),
             "--work-data", str(data), "--picked-root", str(tmp_path / "picked"), *args],
            stdout=subprocess.PIPE, text=True)
        self.seen: list[dict] = []
        assert self.process.stdout.readline().strip() == "ready"
        threading.Thread(target=self._read, daemon=True).start()

    def _read(self):
        for line in self.process.stdout:
            if line.startswith("seen "):
                self.seen.append(json.loads(line[5:]))

    def types(self):
        return [m.get("type") for m in self.seen]

    def stop(self):
        self.process.terminate()
        self.process.wait(5)


@pytest.fixture()
def standin(tmp_path):
    made = []

    def start(*args):
        one = Standin(tmp_path, *args)
        made.append(one)
        return one
    yield start
    for one in made:
        one.stop()


def connected_window(stand):
    sdk = Sdk("1.0.0", stand.socket)
    assert sdk.start()
    assert wait(lambda: sdk.ready)
    window = main.Window(sdk)
    WINDOWS.append(window)
    return window, sdk


# --- editors on their own ------------------------------------------------------------------------------------------------

def test_sheet_editing(qapp, tmp_path):
    editor = SheetEditor(xlsx.blank())
    m = editor.model
    for row, text in enumerate(["Qty", "10", "৫", "=SUM(A2:A3)", "৳1,200", "12.5%", "2026-11-04", "'=not a formula"]):
        m.setData(m.index(row, 0), text)
    shown = [m.data(m.index(r, 0)) for r in range(8)]
    assert shown == ["Qty", "10", "5", "15", "৳1,200.00", "12.5%", "4 Nov 2026", "=not a formula"]
    assert editor.modified
    editor.undo()                                   # the text cell
    assert m.data(m.index(7, 0)) == ""
    editor.redo()
    m.setData(m.index(2, 0), "7")
    assert m.data(m.index(3, 0)) == "17"
    editor.view.setCurrentIndex(m.index(2, 0))
    editor.insert(rows=True)                        # a row before row 3: the SUM follows
    assert editor.wb.active["A5"].value == "=SUM(A2:A4)"
    assert editor.model.data(editor.model.index(4, 0)) == "17"
    editor.undo()
    assert editor.wb.active["A4"].value == "=SUM(A2:A3)"
    editor.view.setCurrentIndex(editor.model.index(0, 0))
    editor.toggle_font("b")
    assert editor.wb.active["A1"].font.b
    data = editor.to_bytes()
    path = tmp_path / "s.xlsx"
    path.write_bytes(data)
    assert ooxml_check.check(path) == []
    import openpyxl
    assert openpyxl.load_workbook(path, data_only=True).active["A4"].value == 17


def test_sheet_chart_and_sheets(qapp):
    wb, _ = xlsx.build(test_files.SALES)
    editor = SheetEditor(wb)
    assert editor.title_hint == "October sales" and editor.name() == "October sales.xlsx"
    from PyQt6.QtCore import QItemSelection, QItemSelectionModel
    m = editor.model
    selection = QItemSelection(m.index(1, 0), m.index(4, 3))
    editor.view.selectionModel().select(selection, QItemSelectionModel.SelectionFlag.ClearAndSelect)
    editor.add_chart("line")
    assert len(editor.wb["Sales"]._charts) == 3
    editor.add_sheet()
    assert len(editor.wb.worksheets) == 3


def test_rename_sheet_moves_formulas(qapp, monkeypatch):
    wb, _ = xlsx.build(test_files.SALES)
    editor = SheetEditor(wb)
    from bludocs.ui import sheet
    monkeypatch.setattr(sheet.QInputDialog, "getText", lambda *a, **k: ("Sales 2026", True))
    editor.rename_sheet()
    assert editor.wb["Summary"]["B2"].value == "=SUM('Sales 2026'!D3:D5)"
    assert xlsx.values(editor.wb)[("Summary", 2, 2)] == 1765


def test_document_editor_round_trip(qapp, png, tmp_path):
    doc = test_files._doc(png)
    editor = DocumentEditor(doc)
    data = editor.to_bytes()
    path = tmp_path / "d.docx"
    path.write_bytes(data)
    assert ooxml_check.check(path) == []
    back = docx.read(data)

    def shape(d):
        out = []
        for b in d.blocks:
            name = type(b).__name__
            if name == "Paragraph":
                out.append((b.style, b.list_kind, b.list_level, b.text))
            elif name == "Table":
                out.append(("table", [[c.text for c in r] for r in b.rows]))
            else:
                out.append(name)
        return out
    assert shape(back) == shape(doc)
    assert [r.text for b in back.blocks if type(b).__name__ == "Paragraph" for r in b.runs if r.bold] == ["12%"]
    links = [r.link for b in back.blocks if type(b).__name__ == "Paragraph" for r in b.runs if r.link]
    assert links == ["https://example.com"]


def test_document_editor_styles(qapp):
    from bludocs import docmodel
    editor = DocumentEditor(docmodel.Document(blocks=[docmodel.Paragraph([docmodel.Run("Plan")])]))
    editor.set_style("h1")
    editor.text.moveCursor(editor.text.textCursor().MoveOperation.End)
    from PyQt6.QtTest import QTest
    QTest.keyClick(editor.text, Qt.Key.Key_Return)
    QTest.keyClicks(editor.text, "first")
    editor.make_list(numbered=True)
    doc = editor.document()
    assert [(b.style, b.list_kind, b.text) for b in doc.blocks] == [("h1", None, "Plan"), ("normal", "number",
                                                                                          "first")]
    assert editor.modified


def test_slides_editor(qapp, tmp_path):
    editor = SlidesEditor(pptx.from_spec(test_files.DECK))
    editor.list.setCurrentRow(1)
    editor.title.setText("What changed")
    editor.title.textEdited.emit("What changed")
    editor.points.setPlainText("One\n    One a\nTwo")
    assert editor.deck.slides[1].bullets == [("One", 0), ("One a", 1), ("Two", 0)]
    editor.add_slide()
    assert len(editor.deck.slides) == 8
    editor.chart_kind.setCurrentIndex(4)            # pie
    editor.chart_kind.activated.emit(4)
    editor.chart_data.setItem(0, 1, __import__("PyQt6.QtWidgets", fromlist=["QTableWidgetItem"]).QTableWidgetItem("Share"))
    from PyQt6.QtWidgets import QTableWidgetItem
    for r, (c, v) in enumerate((("A", "3"), ("B", "১")), start=1):
        editor.chart_data.setItem(r, 0, QTableWidgetItem(c))
        editor.chart_data.setItem(r, 1, QTableWidgetItem(v))
    chart = editor.deck.slides[2].chart
    assert chart.kind == "pie" and chart.categories == ["A", "B"] and chart.series == [("Share", [3.0, 1.0])]
    editor.undo()
    path = tmp_path / "x.pptx"
    path.write_bytes(editor.to_bytes())
    assert ooxml_check.check(path) == []


# --- with Blu AOS (the stand-in) ---------------------------------------------------------------------------------------

def test_hello_and_language(qapp, standin):
    stand = standin("--language", "bn")
    window, sdk = connected_window(stand)
    assert stand.seen[0]["type"] == "hello" and stand.seen[0]["sdk"] == 1 and stand.seen[0]["version"] == "1.0.0"
    assert wait(lambda: window.commands["menu.save"].text() == "সংরক্ষণ")
    from bludocs import i18n
    i18n.set_language("en")


def test_blu_makes_a_sheet(qapp, standin):
    stand = standin()
    window, sdk = connected_window(stand)
    dialog = main.BluDialog(window, "sheet")
    dialog.text.setPlainText("Rice 10 at 62.50, chaal 5 at 120, oil 3 at 180")
    dialog.instructions.setText("A sales sheet with totals and a chart")
    dialog.start()
    assert wait(lambda: window.tabs.count() == 2)
    editor = window.tabs.widget(1)
    assert isinstance(editor, SheetEditor) and editor.modified and editor.path is None
    assert editor.model.data(editor.model.index(5, 3)) == "৳1,765.00"
    assert "Summary!B5" in window.statusBar().currentMessage()     # what was left out is said
    work = next(m for m in stand.seen if m["type"] == "work")
    assert work["task"] == "extract" and work["language"] == "en"
    assert work["input"]["schema"]["title"] == "blu-docs-sheet"
    assert "A sales sheet with totals" in work["input"]["schema"]["description"]
    assert work["input"]["text"].startswith("Rice 10")
    assert stand.types()[:3] == ["hello", "permission", "work"]
    assert next(m for m in stand.seen if m["type"] == "permission")["access"] == "blu.work"


@pytest.mark.parametrize("kind, cls", [("document", DocumentEditor), ("slides", SlidesEditor)])
def test_blu_makes_document_and_slides(qapp, standin, kind, cls):
    stand = standin("--grant", "blu.work")
    window, sdk = connected_window(stand)
    dialog = main.BluDialog(window, kind)
    dialog.text.setPlainText("notes")
    dialog.start()
    assert wait(lambda: window.tabs.count() == 2)
    assert isinstance(window.tabs.widget(1), cls)
    assert "permission" not in stand.types()          # granted at welcome: not asked again


def test_blu_from_the_open_file(qapp, standin):
    stand = standin("--grant", "blu.work")
    window, sdk = connected_window(stand)
    wb, _ = xlsx.build(test_files.SALES)
    window.add_editor(SheetEditor(wb))
    dialog = main.BluDialog(window, "slides")
    dialog.from_open.setChecked(True)
    dialog.start()
    assert wait(lambda: window.tabs.count() == 3)
    work = next(m for m in stand.seen if m["type"] == "work")
    assert "Rice\t10" in work["input"]["text"] and "1,765" in work["input"]["text"]


def test_blu_not_running_and_cancel(qapp, standin):
    stand = standin("--no-blu")
    window, sdk = connected_window(stand)
    dialog = main.BluDialog(window, "sheet")
    dialog.text.setPlainText("x")
    dialog.start()
    assert dialog.state.text() == main.tr("blu.not_running")
    slow = standin("--grant", "blu.work", "--work-delay", "5")
    window2, _ = connected_window(slow)
    dialog = main.BluDialog(window2, "sheet")
    dialog.text.setPlainText("x")
    dialog.start()
    assert wait(lambda: dialog.work_id is not None)
    assert wait(lambda: dialog.progress.value() == 70)
    dialog.cancel()
    assert wait(lambda: dialog.state.text() == main.tr("blu.cancelled"))
    assert window2.tabs.count() == 1
    assert "work-cancel" in slow.types()


def test_blu_denied(qapp, standin):
    stand = standin("--deny", "blu.work")
    window, _ = connected_window(stand)
    dialog = main.BluDialog(window, "sheet")
    dialog.text.setPlainText("x")
    dialog.start()
    assert wait(lambda: dialog.state.text() == main.tr("blu.denied"))
    assert "work" not in stand.types()


def test_save_into_documents(qapp, standin, monkeypatch, tmp_path):
    stand = standin()
    window, sdk = connected_window(stand)
    monkeypatch.setattr(common, "ask_name", lambda _p, default: "Sales: October/2026")
    editor = window.add_editor(SheetEditor(xlsx.build(test_files.SALES)[0]))
    editor.mark(True)
    saved = []
    window.files.save(editor, saved.append)
    assert wait(lambda: saved == [True])
    target = tmp_path / "Documents" / "Sales October 2026.xlsx"
    assert target.exists() and not editor.modified and editor.path == target and editor.writable
    assert ooxml_check.check(target) == []
    assert wait(lambda: "notice" in stand.types())
    permission = next(m for m in stand.seen if m["type"] == "permission")
    assert permission["access"] == "files.write:Documents" and permission["why"]
    saved.clear()
    window.files.save(editor, saved.append)           # Save again: same file, no new question
    assert wait(lambda: saved == [True])
    assert stand.types().count("permission") == 1


def test_save_refused(qapp, standin, monkeypatch, tmp_path, quiet):
    stand = standin("--deny", "files.write:Documents")
    window, _ = connected_window(stand)
    monkeypatch.setattr(common, "ask_name", lambda _p, default: "x")
    editor = window.add_editor(SheetEditor(xlsx.blank()))
    saved = []
    window.files.save(editor, saved.append)
    assert wait(lambda: saved == [False])
    assert quiet == [main.tr("save.denied")]
    assert list((tmp_path / "Documents").iterdir()) == []


def test_open_a_picked_file_and_save_back(qapp, standin, tmp_path):
    source = tmp_path / "report.docx"
    docx.save(test_files.docmodel.from_spec({"title": "R", "blocks": [{"kind": "paragraph", "text": "hi"}]}),
              source)
    stand = standin("--pick", str(source))
    window, _ = connected_window(stand)
    window.open_file()
    assert wait(lambda: window.tabs.count() == 2)
    editor = window.tabs.widget(1)
    assert isinstance(editor, DocumentEditor) and editor.writable
    assert editor.path == tmp_path / "picked" / "1" / "report.docx"
    pick = next(m for m in stand.seen if m["type"] == "pick")
    assert pick["write"] is True and set(pick["kinds"]) == {"xlsx", "docx", "pptx", "csv"}
    editor.text.insertPlainText("more ")
    saved = []
    window.files.save(editor, saved.append)
    assert wait(lambda: saved == [True])
    assert "more" in docx.load(editor.path).text()


def test_quit_keeps_unsaved_work(qapp, standin, tmp_path, monkeypatch):
    stand = standin()
    window, sdk = connected_window(stand)
    editor = window.add_editor(SheetEditor(xlsx.build(test_files.SALES)[0]))
    editor.mark(True)
    monkeypatch.setattr(main.QApplication, "quit", lambda: None)
    sdk.quit_requested.emit("update")
    assert wait(lambda: "bye" in stand.types())
    kept = list((tmp_path / "recovery").glob("*.xlsx"))
    assert len(kept) == 1
    again = main.Window(None)
    WINDOWS.append(again)
    assert wait(lambda: again.tabs.count() == 2)
    assert isinstance(again.tabs.widget(1), SheetEditor) and again.tabs.widget(1).modified
    assert list((tmp_path / "recovery").iterdir()) == []


def test_open_damaged_file(qapp, tmp_path, quiet, monkeypatch):
    bad = tmp_path / "bad.xlsx"
    bad.write_bytes(b"not a zip")
    window = main.Window(None)
    WINDOWS.append(window)
    monkeypatch.setattr(window.files, "pick", lambda _t, _k, _w, done: done(bad, True))
    window.open_file()
    assert window.tabs.count() == 1 and quiet and "bad.xlsx" in quiet[0]


def test_csv_opens_as_a_new_sheet(qapp, tmp_path):
    path = tmp_path / "list.csv"
    path.write_text("Item,Qty\nRice,10\n=cmd|' /C calc'!A0,1\n", encoding="utf-8")
    editor = main.open_path(path)
    assert isinstance(editor, SheetEditor) and editor.path is None
    cell = editor.wb.active["A3"]
    assert cell.value == "=cmd|' /C calc'!A0" and cell.data_type == "s"     # a CSV never brings a formula in
    assert editor.wb.active["B2"].value == 10


def test_about_has_the_credits(qapp):
    text = main.about_text()
    assert "OceanBlu Technologies & Ventures Ltd." in text
    for author in ("Hasibul Alam Siam", "Sikhon", "Rafid Sharker", "Shahriar", "All Mokite Khandaker Nayeem"):
        assert author in text
    main.About(None)
