"""Sheets: real .xlsx files, through openpyxl (pure Python, in the app's lib/) and our formula engine.

  build(spec)        a styled workbook from a sheet spec (what Blu's work gives, and the "new sheet" templates):
                     several sheets, typed columns with number formats, formulas, totals, frozen headers, filters,
                     charts
  save(wb, path)     the .xlsx, with every formula's computed value cached in it (so viewers that do not calculate
                     still show numbers) and Excel asked to calculate everything again on open
  load(path)         a workbook to edit (formulas kept as formulas)
  values(wb)         every formula's value, through bludocs.formula

A sheet spec (JSON; every field but `sheets` optional):
  {"title": "October sales", "currency": "BDT",
   "sheets": [{"name": "Sales",
               "columns": [{"header": "Item", "type": "text"},
                           {"header": "Qty", "type": "integer"},
                           {"header": "Price", "type": "money"},
                           {"header": "Total", "type": "money", "formula": "=[Qty]*[Price]"}],
               "rows": [["Rice", 10, 62.5, null], ...],
               "totals": {"label": "Total", "Qty": "sum", "Total": "sum", "Price": "average"},
               "charts": [{"kind": "column", "title": "Sales by item", "category": "Item", "values": ["Total"]}]}]}
Column types: text, number, integer, money, percent, date. A column formula names other columns as [Header] and
its own row as {row}; it is checked (bludocs.formula.check) before anything is written. A cell text that starts
with "=" becomes a formula only when it passes the same check; otherwise it is kept as text.
"""

from __future__ import annotations

import datetime as _dt
import io
import re
import warnings
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from . import formula as fx

import openpyxl
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

# --- look ----------------------------------------------------------------------------------------------------------------

BLUE = "1F4E79"
LIGHT = "DDEBF7"
LINE = "BFBFBF"
FONT = "Calibri"
HEADER_FONT = Font(name=FONT, size=11, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor=BLUE)
BAND_FILL = PatternFill("solid", fgColor="F2F7FC")
TOTAL_FONT = Font(name=FONT, size=11, bold=True)
TOTAL_FILL = PatternFill("solid", fgColor=LIGHT)
TITLE_FONT = Font(name=FONT, size=14, bold=True, color=BLUE)
THIN = Side(style="thin", color=LINE)
CELL_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TOTAL_BORDER = Border(left=THIN, right=THIN, top=Side(style="medium", color=BLUE), bottom=Side(style="double",
                                                                                                color=BLUE))

CURRENCY = {"BDT": "৳", "USD": "$", "EUR": "€", "GBP": "£", "INR": "₹", "JPY": "¥", "": ""}
TYPES = ("text", "number", "integer", "money", "percent", "date")
AGGREGATES = {"sum": "SUM", "average": "AVERAGE", "min": "MIN", "max": "MAX", "count": "COUNT"}
CHART_KINDS = ("column", "bar", "line", "pie")

LIMITS = {"sheets": 20, "rows": 5000, "columns": 50, "text": 32767, "charts": 4}
BAD_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")


def number_format(kind: str, currency: str = "BDT") -> str:
    symbol = CURRENCY.get(currency, currency)
    return {
        "text": "General",
        "number": "#,##0.00",
        "integer": "#,##0",
        "money": f'"{symbol}"#,##0.00;-"{symbol}"#,##0.00' if symbol else "#,##0.00",
        "percent": "0.0%",
        "date": "d mmm yyyy",
    }[kind]


# --- the formula engine over an openpyxl workbook --------------------------------------------------------------------

class OpenpyxlBook:
    """bludocs.formula.Book over an openpyxl Workbook (read without creating cells)."""

    def __init__(self, wb):
        self.wb = wb

    def sheet_names(self):
        return [ws.title for ws in self.wb.worksheets]

    def raw(self, sheet, row, col):
        ws = self.wb[sheet]
        cell = ws._cells.get((row, col))
        if cell is None:
            return None
        value = cell.value
        if cell.data_type == "f" and not isinstance(value, str):
            text = getattr(value, "text", None)
            return text if isinstance(text, str) else None
        if cell.data_type == "s" and isinstance(value, str) and value.startswith("="):
            return value  # stored as text on purpose: not a formula
        return value

    def extent(self, sheet):
        ws = self.wb[sheet]
        return ws.max_row, ws.max_column


class _TextBook(OpenpyxlBook):
    def raw(self, sheet, row, col):
        ws = self.wb[sheet]
        cell = ws._cells.get((row, col))
        if cell is not None and cell.data_type == "s" and isinstance(cell.value, str):
            return cell.value if not cell.value.startswith("=") else "'" + cell.value  # text, never computed
        return super().raw(sheet, row, col)


def values(wb, today: _dt.date | None = None) -> dict[tuple[str, int, int], object]:
    """(sheet, row, col) -> value, for every formula cell of the workbook."""
    book = _TextBook(wb)
    ev = fx.Evaluator(book, today=today)
    out = {}
    for ws in wb.worksheets:
        for (row, col), cell in ws._cells.items():
            if cell.data_type == "f":
                out[(ws.title, row, col)] = ev.cell(ws.title, row, col)
    return out


# --- building a workbook from a spec -----------------------------------------------------------------------------------

class SpecError(ValueError):
    """A sheet spec this module will not build (said in words for the person)."""


def _text(value, most=LIMITS["text"]) -> str:
    text = "" if value is None else str(value)
    return text[:most]


def sheet_name(name, taken: set[str], index: int) -> str:
    text = BAD_SHEET_CHARS.sub(" ", _text(name).strip()).strip("'")[:31].strip() or f"Sheet{index}"
    base, n = text, 2
    while text.lower() in taken:
        suffix = f" ({n})"
        text = base[:31 - len(suffix)] + suffix
        n += 1
    taken.add(text.lower())
    return text


def _coerce(value, kind: str):
    """A cell value from Blu's JSON for a column of this type (text stays text if it is not a number)."""
    if value is None or isinstance(value, bool):
        return value
    if kind in ("number", "integer", "money", "percent"):
        if isinstance(value, (int, float)):
            return value
        text = str(value).strip().replace(",", "").replace("৳", "").replace("$", "").strip()
        text = text.translate(str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789"))
        pct = text.endswith("%")
        try:
            number = float(text.rstrip("%"))
        except ValueError:
            return _text(value)
        number = number / 100 if pct or (kind == "percent" and abs(number) > 1) else number
        return int(number) if kind == "integer" and number == int(number) else number
    if kind == "date":
        if isinstance(value, (int, float)):
            return value
        text = str(value).strip()
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d %b %Y", "%d %B %Y", "%Y-%m-%dT%H:%M:%S"):
            try:
                return _dt.datetime.strptime(text, fmt).date()
            except ValueError:
                continue
        return _text(value)
    return _text(value)


def column_formula(template: str, headers: dict[str, int], row: int) -> str:
    """=[Qty]*[Price] in row 5 -> =B5*C5; {row} -> 5. Unknown headers refuse the formula."""
    def header(m):
        name = m.group(1).strip().lower()
        if name not in headers:
            raise fx.FormulaError(f"no column called {m.group(1)}")
        return f"{get_column_letter(headers[name])}{row}"
    text = re.sub(r"\[([^\[\]]+)\]", header, template)
    text = text.replace("{row}", str(row))
    return text if text.startswith("=") else "=" + text


def _set_cell(ws, row, col, value, sheets, problems: list[str]):
    cell = ws.cell(row=row, column=col)
    if isinstance(value, str) and value.startswith("=") and len(value) > 1:
        try:
            fx.check(value, sheets)
            cell.value = value
            return cell
        except fx.FormulaError as error:
            problems.append(f"{ws.title}!{cell.coordinate}: {error}")
            cell.value = value
            cell.data_type = "s"  # kept as text, never a formula
            return cell
    cell.value = value
    return cell


def _width(values_in_column) -> float:
    longest = 0
    for value in values_in_column:
        if value is None:
            continue
        if isinstance(value, float):
            text = f"{value:,.2f}"
        elif isinstance(value, (_dt.date, _dt.datetime)):
            text = "28 Oct 2026"
        else:
            text = str(value)
        # Bangla letters with their signs take about as much room as Latin ones at this size
        longest = max(longest, max((len(line) for line in text.splitlines()), default=0))
    return max(8.0, min(60.0, longest * 1.15 + 2))


def build(spec: dict, language: str = "en") -> tuple[openpyxl.Workbook, list[str]]:
    """The workbook, and what was changed or left out on the way (for the person to see)."""
    if not isinstance(spec, dict) or not isinstance(spec.get("sheets"), list) or not spec["sheets"]:
        raise SpecError("no sheets")
    problems: list[str] = []
    currency = spec.get("currency") if isinstance(spec.get("currency"), str) else "BDT"
    sheets_in = spec["sheets"][:LIMITS["sheets"]]
    if len(spec["sheets"]) > LIMITS["sheets"]:
        problems.append(f"only the first {LIMITS['sheets']} sheets were kept")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    taken: set[str] = set()
    names = [sheet_name(s.get("name") if isinstance(s, dict) else None, taken, i + 1)
             for i, s in enumerate(sheets_in)]
    for ws_name in names:
        wb.create_sheet(ws_name)
    title = _text(spec.get("title"), 200).strip()
    wb.properties.title = title or None
    wb.properties.creator = "Blu Docs"
    for index, (sheet, name) in enumerate(zip(sheets_in, names)):
        if not isinstance(sheet, dict):
            problems.append(f"sheet {index + 1} was not a table and was left empty")
            continue
        _build_sheet(wb[name], sheet, names, currency, problems)
    return wb, problems


def _build_sheet(ws, sheet: dict, names: list[str], currency: str, problems: list[str]) -> None:
    columns = [c if isinstance(c, dict) else {"header": c} for c in (sheet.get("columns") or [])][:LIMITS["columns"]]
    rows = [r for r in (sheet.get("rows") or []) if isinstance(r, list)][:LIMITS["rows"]]
    if len(sheet.get("rows") or []) > LIMITS["rows"]:
        problems.append(f"{ws.title}: only the first {LIMITS['rows']} rows were kept")
    width = max([len(columns)] + [len(r) for r in rows]) if (columns or rows) else 0
    width = min(width, LIMITS["columns"])
    while len(columns) < width:
        columns.append({"header": f"Column {len(columns) + 1}"})
    kinds = [c.get("type") if c.get("type") in TYPES else "text" for c in columns]
    headers = {}
    first = 1
    note = _text(sheet.get("note"), 500).strip()
    if note:                                     # a line above the table, e.g. what it is and when
        ws.cell(row=1, column=1, value=note).font = Font(name=FONT, size=10, italic=True, color="595959")
        first = 2
    for col, column in enumerate(columns, start=1):
        header = _text(column.get("header"), 255).strip() or f"Column {col}"
        cell = ws.cell(row=first, column=col, value=header)
        cell.font, cell.fill, cell.border = HEADER_FONT, HEADER_FILL, CELL_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        headers.setdefault(header.lower(), col)
    top = first + 1
    last = top + len(rows) - 1
    formats = [number_format(k, currency) for k in kinds]
    for i, row_values in enumerate(rows):
        row = top + i
        for col in range(1, width + 1):
            column = columns[col - 1]
            template = column.get("formula")
            value = row_values[col - 1] if col - 1 < len(row_values) else None
            if isinstance(template, str) and template.strip() and value in (None, ""):
                try:
                    value = column_formula(template.strip(), headers, row)
                except fx.FormulaError as error:
                    problems.append(f"{ws.title} column {column.get('header')}: {error}")
                    value = None
            elif not (isinstance(value, str) and value.startswith("=")):
                value = _coerce(value, kinds[col - 1])
            cell = _set_cell(ws, row, col, value, names, problems)
            cell.number_format = formats[col - 1] if kinds[col - 1] != "text" else "General"
            cell.border = CELL_BORDER
            cell.font = Font(name=FONT, size=11)
            if i % 2 == 1:
                cell.fill = BAND_FILL
            if kinds[col - 1] == "text":
                cell.alignment = Alignment(vertical="top", wrap_text=isinstance(value, str) and len(value) > 60)
    totals = sheet.get("totals") if isinstance(sheet.get("totals"), dict) else None
    total_row = None
    if totals and rows:
        total_row = last + 1
        label = _text(totals.get("label") or "Total", 255)
        for col in range(1, width + 1):
            cell = ws.cell(row=total_row, column=col)
            cell.font, cell.fill, cell.border = TOTAL_FONT, TOTAL_FILL, TOTAL_BORDER
            how = None
            for key, aggregate in totals.items():
                if key != "label" and isinstance(key, str) and key.strip().lower() == _text(
                        columns[col - 1].get("header")).strip().lower():
                    how = AGGREGATES.get(str(aggregate).lower())
            if how:
                letter = get_column_letter(col)
                cell.value = f"={how}({letter}{top}:{letter}{last})"
                cell.number_format = formats[col - 1] if how != "COUNT" else "#,##0"
        if ws.cell(row=total_row, column=1).value is None:
            ws.cell(row=total_row, column=1, value=label)
    for col in range(1, width + 1):
        letter = get_column_letter(col)
        sample = [ws.cell(row=r, column=col).value for r in range(first, min(last, first + 200) + 1)]
        sample = [v if not (isinstance(v, str) and v.startswith("=")) else 1234567.89 for v in sample]
        wanted = columns[col - 1].get("width")
        ws.column_dimensions[letter].width = float(wanted) if isinstance(wanted, (int, float)) and 4 <= wanted <= 100 \
            else _width(sample)
    ws.row_dimensions[first].height = 22
    if width:
        ws.freeze_panes = ws.cell(row=top, column=2 if sheet.get("freeze_first_column") else 1)
        if rows:
            ws.auto_filter.ref = f"A{first}:{get_column_letter(width)}{last}"
        ws.print_title_rows = f"{first}:{first}"
        ws.page_setup.orientation = "landscape" if width > 6 else "portrait"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    if note and width > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width)
    for chart_spec in [c for c in (sheet.get("charts") or []) if isinstance(c, dict)][:LIMITS["charts"]]:
        try:
            add_chart(ws, chart_spec, headers, first, top, last, width, len(ws._charts))
        except SpecError as error:
            problems.append(f"{ws.title}: chart left out: {error}")


def add_chart(ws, spec: dict, headers: dict[str, int], header_row: int, top: int, last: int, width: int,
              index: int = 0):
    """A chart of whole columns: `category` names the labels column, `values` the series columns."""
    kind = spec.get("kind") if spec.get("kind") in CHART_KINDS else "column"
    if last < top:
        raise SpecError("no rows to chart")
    category = headers.get(_text(spec.get("category")).strip().lower(), 1)
    series = [headers[v.strip().lower()] for v in spec.get("values") or [] if isinstance(v, str) and
              v.strip().lower() in headers]
    if not series:
        raise SpecError("no columns of numbers named for it")
    if kind == "pie":
        chart = PieChart()
        series = series[:1]
        chart.dataLabels = DataLabelList()
        chart.dataLabels.showPercent = True
    elif kind == "line":
        chart = LineChart()
    else:
        chart = BarChart()
        chart.type = "bar" if kind == "bar" else "col"
        chart.grouping = "clustered"
    for col in series:
        data = Reference(ws, min_col=col, min_row=header_row, max_row=last)
        chart.add_data(data, titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=category, min_row=top, max_row=last))
    chart.title = _text(spec.get("title"), 255) or None
    if kind != "pie":
        chart.y_axis.title = _text(spec.get("y_title"), 255) or None
        chart.x_axis.title = _text(spec.get("x_title"), 255) or None
        chart.y_axis.majorGridlines = chart.y_axis.majorGridlines  # keep the default gridlines
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.legend.position = "b" if len(series) > 1 else chart.legend.position
        if len(series) == 1:
            chart.legend = None
    chart.width, chart.height = 16, 8.5
    chart.style = 10
    anchor_col = get_column_letter(width + 2)
    ws.add_chart(chart, f"{anchor_col}{header_row + index * 18}")
    return chart


# --- saving with cached values ---------------------------------------------------------------------------------------

_FORMULA_CELL = re.compile(r'<c r="([A-Z]{1,3}[0-9]{1,7})"([^>]*)><f>([^<]*)</f>(?:<v\s*/>|<v></v>)</c>')


def _value_xml(value) -> tuple[str, str]:
    """(t attribute, <v> text) for a cached value."""
    if isinstance(value, fx.Error):
        return ' t="e"', value.code
    if isinstance(value, bool):
        return ' t="b"', "1" if value else "0"
    if isinstance(value, float):
        if value == int(value) and abs(value) < 1e15:
            return "", str(int(value))
        return "", repr(value)
    if value is None:
        return "", "0"
    return ' t="str"', escape(str(value))


def _sheet_parts(archive: zipfile.ZipFile) -> dict[str, str]:
    """sheet title -> its part name, read from workbook.xml and its relationships."""
    import xml.etree.ElementTree as ET
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          "p": "http://schemas.openxmlformats.org/package/2006/relationships"}
    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
    rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    targets = {r.get("Id"): r.get("Target") for r in rels.findall("p:Relationship", ns)}
    out = {}
    for sheet in workbook.findall("m:sheets/m:sheet", ns):
        target = targets.get(sheet.get(f"{{{ns['r']}}}id"), "")
        target = target.lstrip("/")
        out[sheet.get("name")] = target if target.startswith("xl/") else "xl/" + target
    return out


def to_bytes(wb, today: _dt.date | None = None) -> bytes:
    """The .xlsx bytes: openpyxl's file, then each formula cell given its value (<v>) as Excel caches it."""
    computed = values(wb, today=today)
    buffer = io.BytesIO()
    wb.calculation.fullCalcOnLoad = True
    wb.save(buffer)
    source = zipfile.ZipFile(io.BytesIO(buffer.getvalue()))
    parts = _sheet_parts(source)
    by_part = {parts[title]: title for title in parts}
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            data = source.read(info.filename)
            title = by_part.get(info.filename)
            if title is not None:
                def fill(m, title=title):
                    col_letters = re.match(r"[A-Z]+", m.group(1)).group(0)
                    row = int(m.group(1)[len(col_letters):])
                    value = computed.get((title, row, fx.col_number(col_letters)))
                    if (title, row, fx.col_number(col_letters)) not in computed:
                        return m.group(0)
                    t, v = _value_xml(value)
                    attrs = re.sub(r'\s+t="[^"]*"', "", m.group(2))
                    return f'<c r="{m.group(1)}"{attrs}{t}><f>{m.group(3)}</f><v>{v}</v></c>'
                data = _FORMULA_CELL.sub(fill, data.decode("utf-8")).encode("utf-8")
            clone = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            clone.compress_type = zipfile.ZIP_DEFLATED
            clone.external_attr = info.external_attr
            target.writestr(clone, data)
    return out.getvalue()


def save(wb, path: Path, today: _dt.date | None = None) -> None:
    """Writes PATH.part, then renames it over PATH: a crash never leaves half a file where the person's file was."""
    path = Path(path)
    data = to_bytes(wb, today=today)
    part = path.with_name(path.name + ".part")
    part.write_bytes(data)
    part.replace(path)


# --- loading -------------------------------------------------------------------------------------------------------------

def load(path: Path):
    """A workbook to edit, formulas kept as formulas. What openpyxl cannot carry is listed in `wb.blu_dropped`
    (for the person to be told before saving over the file): pictures (Blu AOS has no Pillow, and openpyxl drops
    them without it), shapes, pivot tables, macros."""
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        wb = openpyxl.load_workbook(path, rich_text=False)
    dropped = set()
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
    try:
        import PIL  # noqa: F401  (only on build machines)
        has_pillow = True
    except ImportError:
        has_pillow = False
    if any(n.startswith("xl/media/") for n in names) and not has_pillow:
        dropped.add("pictures")
    if any(n.startswith("xl/pivotTables/") for n in names):
        dropped.add("pivot tables")
    if any(n.endswith("vbaProject.bin") for n in names):
        dropped.add("macros")
    for w in caught:
        if "Shapes" in str(w.message) or "DrawingML" in str(w.message):
            dropped.add("shapes")
    wb.blu_dropped = sorted(dropped)
    return wb


def from_rows(rows: list[list], name: str = "Sheet1") -> openpyxl.Workbook:
    """A plain workbook from rows of values (CSV and the like)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name(name, set(), 1)
    for row in rows[:LIMITS["rows"] * 20]:
        ws.append([_coerce_csv(v) for v in row[:LIMITS["columns"] * 20]])
    for cells in ws.iter_rows():
        for cell in cells:
            if cell.data_type == "f":                   # openpyxl makes "=..." a formula: a CSV's stays text
                cell.data_type = "s"
    return wb


def _coerce_csv(value):
    if not isinstance(value, str):
        return value
    text = value.strip()
    if re.fullmatch(r"-?\d+", text) and len(text) < 16 and not (len(text) > 1 and text.startswith("0")):
        return int(text)
    if re.fullmatch(r"-?\d*\.\d+", text):
        return float(text)
    return value  # text, even "=...": a CSV never brings formulas in


def blank(language: str = "en") -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet1" if language == "en" else "শিট১"
    for cell in wb.active[1]:
        cell.font = Font(name=FONT, size=11)
    return wb


def chart_from_range(ws, kind: str, min_row: int, min_col: int, max_row: int, max_col: int, title: str = ""):
    """A chart of a selected table: its first row holds headers, its first column labels, the other columns
    numbers. Placed to the right of the table."""
    if max_row <= min_row or max_col <= min_col:
        raise SpecError("a table needs a header row, a labels column and at least one column of numbers")
    headers = {}
    for col in range(min_col, max_col + 1):
        header = ws.cell(row=min_row, column=col).value
        headers.setdefault(str(header if header is not None else get_column_letter(col)).strip().lower(), col)
    names = [str(ws.cell(row=min_row, column=c).value if ws.cell(row=min_row, column=c).value is not None
                 else get_column_letter(c)).strip() for c in range(min_col + 1, max_col + 1)]
    spec = {"kind": kind, "title": title,
            "category": str(ws.cell(row=min_row, column=min_col).value or get_column_letter(min_col)).strip(),
            "values": names}
    return add_chart(ws, spec, headers, min_row, min_row + 1, max_row, max_col, len(ws._charts))


def insert(wb, ws, at: int, count: int = 1, rows: bool = True) -> None:
    """Rows (or columns) put in before `at`, with every formula, chart range, filter and frozen pane of the
    workbook moved as Excel moves them (openpyxl alone moves only the cells)."""
    if rows:
        ws.insert_rows(at, count)
    else:
        ws.insert_cols(at, count)
    for sheet in wb.worksheets:
        for cell in list(sheet._cells.values()):
            if cell.data_type == "f" and isinstance(cell.value, str):
                cell.value = fx.adjust_insert(cell.value, sheet.title, ws.title, at, count, rows)
        for chart in sheet._charts:
            for series in chart.series:
                for ref in (series.tx.strRef if series.tx else None, series.cat.numRef if series.cat else None,
                            series.cat.strRef if series.cat else None, series.val.numRef if series.val else None):
                    if ref is not None and ref.f:
                        ref.f = fx.adjust_insert("=" + ref.f, sheet.title, ws.title, at, count, rows)[1:]
    if ws.auto_filter.ref:
        ws.auto_filter.ref = fx.adjust_insert("=" + ws.auto_filter.ref, ws.title, ws.title, at, count, rows)[1:]
    if rows:
        heights = {r: d.height for r, d in ws.row_dimensions.items() if d.height}
        for r in sorted(heights, reverse=True):
            if r >= at:
                ws.row_dimensions[r + count].height = heights[r]
                ws.row_dimensions[r].height = None
    else:
        widths = {fx.col_number(k): d.width for k, d in ws.column_dimensions.items() if d.width}
        for c in sorted(widths, reverse=True):
            if c >= at:
                ws.column_dimensions[get_column_letter(c + count)].width = widths[c]
                ws.column_dimensions[get_column_letter(c)].width = 13
