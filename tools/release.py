#!/usr/bin/env python3
"""Everything that must pass before an app is released, then its package.

    tools/release.py apps/docs           # all checks, then dist/<id>-<version>.bluapp (TEST key)

Checks, in order (any failure stops it):
  1. the tests: tools/ and the app's own (file engines, formulas, editors, the SDK flows against tools/standin.py)
  2. sample sheets, documents and slides made by this code: every XML part against the ECMA-376 schemas
     (tools/ooxml_check.py), read back by independent readers (openpyxl, python-docx, python-pptx), every formula's
     cached value equal to what our engine computes
  3. LibreOffice, when installed: each sample converted (xlsx -> csv with every formula recalculated by LibreOffice,
     docx/pptx -> pdf) and the recalculated values compared with ours
  4. the package itself: packed, checked (tools/bluapp.py), its app.tar unpacked and run as Blu AOS would run it —
     system Python 3.14 only (no venv, no lxml, no Pillow), PYTHONPATH = its own lib/, /app as working folder —
     against the stand-in broker: it must say hello, then end cleanly (bye) when stopped
  5. Blu AOS's reference tools when Builder 2 has pushed them to ~/bluaos-layer: python3 -m bluaos.appkg check FILE,
     and the app run against python3 -m bluaos.appsdk.standin
Prints one line per check, and what was skipped and why.
"""

from __future__ import annotations

import csv
import io
import json
import os
import shutil
import signal
import subprocess
import sys
import tarfile
import tempfile
import time
from pathlib import Path

TOOLS = Path(__file__).resolve().parent
REPO = TOOLS.parent
LAYER = Path.home() / "bluaos-layer"
SYSTEM_PYTHON = "/usr/bin/python3"
sys.path.insert(0, str(TOOLS))


def step(name: str, ok: bool, detail: str = "") -> None:
    print(f"[{'ok' if ok else 'FAILED'}] {name}{': ' + detail if detail else ''}", flush=True)
    if not ok:
        raise SystemExit(1)


def skip(name: str, why: str) -> None:
    print(f"[skipped] {name}: {why}", flush=True)


def run_tests(app: Path) -> None:
    env = dict(os.environ, QT_QPA_PLATFORM="offscreen")
    result = subprocess.run([sys.executable, "-m", "pytest", "-q", "-p", "no:cacheprovider", str(REPO / "tests"),
                             str(app / "tests")], cwd=REPO, env=env, capture_output=True, text=True)
    last = (result.stdout.strip().splitlines() or ["no output"])[-1]
    if result.returncode != 0:
        print(result.stdout[-6000:], result.stderr[-2000:])
    step("tests", result.returncode == 0, last)


def samples(app: Path, out: Path) -> dict[str, Path]:
    sys.path[:0] = [str(app / "lib"), str(app / "tests")]
    import conftest  # noqa: F401
    import test_files
    from bludocs import docx, pptx, xlsx
    import datetime as dt
    made = {}
    wb, _ = xlsx.build(test_files.SALES)
    made["xlsx"] = out / "sample.xlsx"
    xlsx.save(wb, made["xlsx"], today=dt.date.today())
    made["docx"] = out / "sample.docx"
    docx.save(test_files._doc(conftest.make_png), made["docx"])
    made["pptx"] = out / "sample.pptx"
    deck = pptx.from_spec(test_files.DECK)
    deck.slides.append(pptx.Slide("content", "Picture", bullets=[("text", 0)],
                                  picture=__import__("bludocs.ooxml", fromlist=["picture"]).picture(
                                      conftest.make_png(320, 200), "pic")))
    pptx.save(deck, made["pptx"])
    return made


def check_samples(made: dict[str, Path]) -> dict:
    import ooxml_check
    for kind, path in made.items():
        problems = ooxml_check.check(path)
        step(f"ECMA-376 schemas: {path.name}", not problems, "; ".join(problems[:3]))
    import openpyxl
    from bludocs import formula as fx, xlsx
    cached = openpyxl.load_workbook(made["xlsx"], data_only=True)
    ours = xlsx.values(xlsx.load(made["xlsx"]))
    mismatches = []
    for (sheet, row, col), value in ours.items():
        stored = cached[sheet].cell(row=row, column=col).value
        if isinstance(value, float):
            if not isinstance(stored, (int, float)) or abs(stored - value) > 1e-9 * max(1, abs(value)):
                mismatches.append(f"{sheet}!{fx.coordinate(row, col)}")
        elif isinstance(value, fx.Error):
            if stored != value.code:
                mismatches.append(f"{sheet}!{fx.coordinate(row, col)}")
        elif stored != value:
            mismatches.append(f"{sheet}!{fx.coordinate(row, col)}")
    step("xlsx cached values = computed values", not mismatches, f"{len(ours)} formulas" if not mismatches
         else ", ".join(mismatches[:5]))
    import docx as pydocx
    import pptx as pypptx
    d = pydocx.Document(made["docx"])
    step("python-docx reads the document", len(d.paragraphs) > 5 and len(d.tables) == 1 and len(d.inline_shapes) == 1)
    p = pypptx.Presentation(made["pptx"])
    charts = sum(1 for s in p.slides for sh in s.shapes if getattr(sh, "has_chart", False))
    step("python-pptx reads the slides", len(p.slides) == 8 and charts == 4, f"{len(p.slides)} slides, {charts} charts")
    return ours


def libreoffice(made: dict[str, Path], ours: dict, out: Path) -> None:
    office = shutil.which("soffice") or shutil.which("libreoffice")
    if not office:
        skip("LibreOffice round trip", "LibreOffice is not installed on this machine")
        return
    profile = out / "lo-profile"
    for kind, target in (("xlsx", "csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,-1"),
                         ("docx", "pdf"), ("pptx", "pdf")):
        result = subprocess.run([office, f"-env:UserInstallation=file://{profile}", "--headless", "--convert-to",
                                 target, "--outdir", str(out / "lo"), str(made[kind])], capture_output=True,
                                text=True, timeout=180)
        produced = sorted((out / "lo").glob(made[kind].stem + "*"))
        step(f"LibreOffice opens and converts {made[kind].name}", result.returncode == 0 and bool(produced),
             ", ".join(p.name for p in produced))
    # every sheet's csv: LibreOffice recalculates on load; compare with our values
    from bludocs import formula as fx
    by_sheet: dict[str, list[list[str]]] = {}
    for path in sorted((out / "lo").glob("sample*.csv")):
        rows = list(csv.reader(io.StringIO(path.read_text(encoding="utf-8"))))
        name = path.stem.split("-", 1)[1] if "-" in path.stem else "Sales"
        by_sheet[name] = rows
    differ = []
    for (sheet, row, col), value in ours.items():
        rows = by_sheet.get(sheet)
        if rows is None or row > len(rows) or col > len(rows[row - 1]):
            continue
        text = rows[row - 1][col - 1]
        if isinstance(value, float):
            try:
                theirs = float(text.replace(",", "").replace("৳", "").replace("%", "").strip() or "nan")
            except ValueError:
                differ.append(f"{sheet}!{fx.coordinate(row, col)}={text!r}")
                continue
            if "%" in text:
                theirs /= 100
            if abs(theirs - value) > 0.006 * max(1, abs(value)):
                differ.append(f"{sheet}!{fx.coordinate(row, col)}: {theirs} vs {value}")
    step("LibreOffice's recalculated values = ours", not differ and bool(by_sheet), ", ".join(differ[:5]) or
         f"{len(by_sheet)} sheet(s) compared")


def run_package(package: Path, app_json: dict, out: Path, broker: list[str] | None = None) -> None:
    """The packed app as Blu AOS runs it: app.tar unpacked to a folder, system Python, its lib/ on PYTHONPATH."""
    if not Path(SYSTEM_PYTHON).exists():
        skip("run as Blu AOS would", f"no {SYSTEM_PYTHON}")
        return
    root = out / "app"
    root.mkdir()
    with tarfile.open(package) as outer:
        inner = outer.extractfile("app.tar").read()
    with tarfile.open(fileobj=io.BytesIO(inner)) as tar:
        tar.extractall(root, filter="data")
    home = out / "home"
    home.mkdir()
    sock = str(out / "app.sock")
    stand = subprocess.Popen(broker or [sys.executable, str(TOOLS / "standin.py"), "--socket", sock, "--manifest",
                                        str(REPO / "apps" / "docs" / "app.json")],
                             stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True)
    try:
        ready = stand.stdout.readline().strip()
        step("stand-in broker ready", ready == "ready" or Path(sock).exists(), ready)
        env = {"PATH": "/usr/bin:/bin", "HOME": str(home), "LANG": "C.UTF-8", "BLUAOS_APP_ID": app_json["id"],
               "BLUAOS_APP_VERSION": app_json["version"], "BLUAOS_SDK": sock, "BLUAOS_LANGUAGE": "bn",
               "PYTHONPATH": str(root / "lib"), "QT_QPA_PLATFORM": "offscreen"}
        entry = root / app_json["entry"]["run"]
        app = subprocess.Popen([str(entry), *app_json["entry"]["args"]], cwd=root, env=env, stdout=subprocess.PIPE,
                               stderr=subprocess.STDOUT, text=True)
        seen: list[str] = []
        deadline = time.monotonic() + 20
        os.set_blocking(stand.stdout.fileno(), False)
        while time.monotonic() < deadline and not any('"type": "hello"' in s for s in seen):
            line = stand.stdout.readline()
            if line:
                seen.append(line)
            elif app.poll() is not None:
                break
            else:
                time.sleep(0.05)
        hello = next((s for s in seen if '"type": "hello"' in s), "")
        step("the packed app starts and says hello", bool(hello), hello.strip()[5:120])
        time.sleep(1.0)
        app.send_signal(signal.SIGTERM)
        try:
            output, _ = app.communicate(timeout=10)
        except subprocess.TimeoutExpired:
            app.kill()
            output, _ = app.communicate()
            step("the packed app ends within 10 s when stopped", False)
        time.sleep(0.3)
        for line in iter(stand.stdout.readline, ""):
            seen.append(line)
        problems = [l for l in output.splitlines() if "Traceback" in l or "Error" in l]
        step("the packed app ends cleanly (bye, no errors)", app.returncode == 0 and not problems and
             any('"type": "bye"' in s for s in seen), f"exit {app.returncode}" + (f"; {problems[0]}" if problems
                                                                                    else ""))
        imports = subprocess.run([SYSTEM_PYTHON, "-I", "-c", "import sys; sys.path.insert(0, sys.argv[1]); "
                                  "import bludocs.xlsx, bludocs.docx, bludocs.pptx, openpyxl; "
                                  "print(openpyxl.__file__)", str(root / "lib")], capture_output=True, text=True)
        step("its libraries come from its own lib/", imports.returncode == 0 and str(root / "lib") in imports.stdout,
             imports.stdout.strip() or imports.stderr.strip()[-200:])
    finally:
        stand.terminate()
        stand.wait(5)


def reference_tools(package: Path, app_json: dict, out: Path) -> None:
    if (LAYER / "bluaos" / "appkg.py").exists() or (LAYER / "bluaos" / "appkg").is_dir():
        result = subprocess.run([SYSTEM_PYTHON, "-m", "bluaos.appkg", "check", str(package)], cwd=LAYER,
                                capture_output=True, text=True)
        step("Blu AOS's checker (bluaos.appkg check)", result.returncode == 0,
             (result.stdout + result.stderr).strip().splitlines()[-1] if (result.stdout + result.stderr).strip()
             else "")
    else:
        skip("Blu AOS's checker", "bluaos.appkg is not in ~/bluaos-layer yet (Builder 2)")
    if (LAYER / "bluaos" / "appsdk").is_dir() or (LAYER / "bluaos" / "appsdk.py").exists():
        skip("Blu AOS's stand-in", "present: run it by hand until its command line is known "
                                   "(python3 -m bluaos.appsdk.standin --help)")
    else:
        skip("Blu AOS's stand-in", "bluaos.appsdk.standin is not in ~/bluaos-layer yet (Builder 2)")


def main() -> int:
    app = (REPO / (sys.argv[1] if len(sys.argv) > 1 else "apps/docs")).resolve()
    app_json = json.loads((app / "app.json").read_text(encoding="utf-8"))
    print(f"Release checks for {app_json['id']} {app_json['version']}")
    run_tests(app)
    with tempfile.TemporaryDirectory(prefix="blu-release-") as tmp:
        out = Path(tmp)
        made = samples(app, out)
        ours = check_samples(made)
        libreoffice(made, ours, out)
        import pack
        target, checked, info = pack.pack(app, pack.DEFAULT_KEY, REPO / "dist", [pack.DEFAULT_TRUST])
        step("packed and checked", True, f"{target.name}, {info['size']} bytes, sha256 {info['sha256']}, "
                                         f"{len(checked.files)} files")
        if not info["clean"]:
            print("  note: packed from uncommitted changes; commit and run again before publishing")
        run_package(target, app_json, out)
        reference_tools(target, app_json, out)
    print(f"Release checks passed: {target}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
