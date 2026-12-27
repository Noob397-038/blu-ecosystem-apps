# Blu Docs (`com.oceanblu.docs`)

Sheets (.xlsx), documents (.docx) and slides (.pptx) that Microsoft Office opens cleanly, in English and Bangla,
with Blu making a first version from the person's text or file. Contract 1.0 (APP-PACKAGE.md, APP-SDK.md).

| | |
|---|---|
| Access | `blu.work` (Blu's help), `files.pick` (open a file the person picks), `files.write:Documents` (Save puts new files in Documents), `notices` (says where a file was saved). Nothing else: no network. |
| Runs on | Python 3.14 and PyQt6 from Blu AOS; openpyxl and et_xmlfile (pure Python, MIT) in its own `lib/`. No lxml, no Pillow. |
| Needs | Blu AOS generation 1, build 29+, with Blu build 6+ |

## Code (`lib/bludocs/`)

| Module | What |
|---|---|
| `formula.py` | Excel formulas: parsed, checked against a whitelist of classic functions, computed (the grid's values, the files' cached values) |
| `xlsx.py` | workbooks from a sheet spec: typed columns and number formats (Taka, %, dates), formulas, totals, frozen headers, filters, charts; saved with cached values and `fullCalcOnLoad` |
| `docmodel.py`, `docx.py` | documents: Word styles, real numbering, tables, pictures, page numbers ("Page 3 of 7" / "পৃষ্ঠা ৩ / ৭"); written and read with the standard library |
| `pptx.py` | 16:9 decks: theme, master, three layouts, points in levels, pictures, native charts with their data embedded |
| `ooxml.py` | the zip package, content types, relationships, properties, picture sizes |
| `sdk.py` | the SDK socket's messages (APP-SDK.md) over Qt's local socket |
| `blu.py` | "make a sheet / document / slides from this": `work` task `extract` with a JSON Schema per kind; Blu's answer is untrusted data, built only through the checked builders |
| `ui/` | the window, the three editors, Make with Blu, About (NOTICE) |

Saving: a file the person opened through the picker (with write) is saved in place; a new file goes to Documents
(asked once: `files.write:Documents`), written to `NAME.part` and renamed. On `quit` (update, remove, shutdown) or
SIGTERM, unsaved work goes to `$HOME/recovery` and comes back next time; nothing is written over the person's own
files without them pressing Save.

## Tests

`tests/`: the formula engine against Excel's results (157 cases), the three file kinds against the ECMA-376 schemas
and independent readers, the editors, and every SDK flow against `tools/standin.py` over a real socket (hello,
language, permission asked and refused, pick, save into Documents with a notice, Blu's work with progress, result,
cancel, Blu not running, quit with recovery).
