"""The three file kinds: schema-valid (ECMA-376, as Office reads them), readable by independent readers
(openpyxl, python-docx, python-pptx), and back through our own readers unchanged in what matters."""

import datetime as dt
import zipfile

import pytest

import ooxml_check
from bludocs import docmodel, docx, ooxml, pptx, xlsx

SALES = {"title": "October sales", "currency": "BDT", "sheets": [
    {"name": "Sales", "note": "Sales for October 2026",
     "columns": [{"header": "Item"}, {"header": "Qty", "type": "integer"}, {"header": "Price", "type": "money"},
                 {"header": "Total", "type": "money", "formula": "=[Qty]*[Price]"}, {"header": "Date", "type": "date"},
                 {"header": "Share", "type": "percent", "formula": "=D{row}/SUM($D$3:$D$5)"}],
     "rows": [["Rice", 10, 62.5, None, "2026-10-01"], ["চাল", 5, "৳১২০", None, "02/10/2026"],
              ["Oil", 3, 180, None, "2026-10-03"]],
     "totals": {"label": "Total", "Qty": "sum", "Total": "sum", "Price": "average"},
     "charts": [{"kind": "column", "title": "Sales by item", "category": "Item", "values": ["Total"]},
                {"kind": "pie", "title": "Share", "category": "Item", "values": ["Total"]}]},
    {"name": "Summary", "columns": [{"header": "Measure"}, {"header": "Value", "type": "number"}],
     "rows": [["Total sales", "=SUM(Sales!D3:D5)"], ["Biggest", "=MAX(Sales!D3:D5)"],
              ["Rice row", "=VLOOKUP(\"Rice\",Sales!A3:D5,4,FALSE)"], ["Unsafe", "=WEBSERVICE(\"http://x\")"]],
     "charts": [{"kind": "line", "category": "Measure", "values": ["Value"]}]}]}


def test_xlsx(tmp_path):
    wb, problems = xlsx.build(SALES)
    assert problems == ["Summary!B5: the function WEBSERVICE is not one Blu Docs writes"]
    path = tmp_path / "sales.xlsx"
    xlsx.save(wb, path, today=dt.date(2026, 11, 4))
    assert ooxml_check.check(path) == []
    import openpyxl
    cached = openpyxl.load_workbook(path, data_only=True)
    sales, summary = cached["Sales"], cached["Summary"]
    assert [c.value for c in sales[3]][:4] == ["Rice", 10, 62.5, 625]
    assert sales["B4"].value == 5 and sales["C4"].value == 120 and sales["D4"].value == 600
    assert sales["D6"].value == 1765 and sales["C6"].value == pytest.approx(120.8333333)
    assert sales["F3"].value == pytest.approx(625 / 1765)
    assert summary["B2"].value == 1765 and summary["B3"].value == 625 and summary["B4"].value == 625
    assert summary["B5"].value == '=WEBSERVICE("http://x")'      # kept as text, never a formula
    formulas = openpyxl.load_workbook(path)
    assert formulas["Sales"]["D3"].value == "=B3*C3"
    assert formulas["Sales"]["D6"].value == "=SUM(D3:D5)"
    assert formulas["Summary"]["B5"].data_type == "s"
    assert sales.freeze_panes == "A3" and sales.auto_filter.ref == "A2:F5"
    assert formulas["Sales"]["C3"].number_format == '"৳"#,##0.00;-"৳"#,##0.00'
    assert formulas["Sales"]["E3"].number_format == "d mmm yyyy" and formulas["Sales"]["F3"].number_format == "0.0%"
    assert formulas["Sales"]["A2"].font.b and formulas["Sales"]["A2"].fill.fgColor.rgb.endswith("1F4E79")
    assert len(formulas["Sales"]._charts) == 2 and len(formulas["Summary"]._charts) == 1
    with zipfile.ZipFile(path) as z:
        workbook = z.read("xl/workbook.xml").decode()
    assert 'fullCalcOnLoad="1"' in workbook


def test_xlsx_edit_and_resave(tmp_path):
    wb, _ = xlsx.build(SALES)
    path = tmp_path / "a.xlsx"
    xlsx.save(wb, path)
    again = xlsx.load(path)
    assert again.blu_dropped == []
    again["Sales"]["B3"] = 20
    xlsx.save(again, path)
    import openpyxl
    cached = openpyxl.load_workbook(path, data_only=True)
    assert cached["Sales"]["D3"].value == 1250 and cached["Summary"]["B2"].value == 2390
    assert ooxml_check.check(path) == []


def test_xlsx_spec_limits():
    with pytest.raises(xlsx.SpecError):
        xlsx.build({"sheets": []})
    wb, problems = xlsx.build({"sheets": [{"name": "a/b:c", "rows": [[1]]}, {"name": "A B C", "rows": [[2]]},
                                          {"name": "x" * 40, "columns": [{"header": "n", "formula": "=[nope]+1"}],
                                           "rows": [[None]]}]})
    assert wb.sheetnames == ["a b c", "A B C (2)", "x" * 31]
    assert any("no column called nope" in p for p in problems)


def _doc(png):
    doc = docmodel.from_spec({"title": "Monthly report", "subtitle": "October 2026", "blocks": [
        {"kind": "heading", "level": 1, "text": "Summary"},
        {"kind": "paragraph", "text": "Sales rose **12%**, *mostly* rice. বিক্রি বেড়েছে।"},
        {"kind": "bullets", "items": ["Rice up", {"text": "sub point", "level": 1}]},
        {"kind": "numbered", "items": ["One", "Two"]},
        {"kind": "table", "header": ["Item", "Qty"], "rows": [["Rice", "10"], ["Oil", "3"]]},
        {"kind": "numbered", "items": ["Again one"]},
        {"kind": "quote", "text": "Good work."}, {"kind": "page-break"},
        {"kind": "heading", "level": 2, "text": "Appendix"}]})
    doc.blocks.insert(4, docmodel.Image(ooxml.picture(png(400, 200), "A chart")))
    doc.blocks.append(docmodel.Paragraph([docmodel.Run("site", link="https://example.com"), docmodel.Run(" "),
                                          docmodel.Run("bad", link="javascript:alert(1)")]))
    return doc


def test_docx(tmp_path, png):
    path = tmp_path / "r.docx"
    docx.save(_doc(png), path)
    assert ooxml_check.check(path) == []
    import docx as pydocx
    d = pydocx.Document(path)
    styles = [(p.style.name, p.text) for p in d.paragraphs if p.text]
    assert styles[:3] == [("Title", "Monthly report"), ("Subtitle", "October 2026"), ("Heading 1", "Summary")]
    assert ("Heading 2", "Appendix") in styles and ("Quote", "Good work.") in styles
    assert [[c.text for c in r.cells] for r in d.tables[0].rows] == [["Item", "Qty"], ["Rice", "10"], ["Oil", "3"]]
    assert len(d.inline_shapes) == 1
    assert d.sections[0].footer.paragraphs[0].text == "Page 1 of 1"
    assert d.sections[0].page_width == 11906 * 635            # A4
    rels = [r.target_ref for r in d.part.rels.values() if r.is_external]
    assert rels == ["https://example.com"]
    back = docx.load(path)
    kinds = [(type(b).__name__, getattr(b, "style", None), getattr(b, "list_kind", None)) for b in back.blocks]
    assert ("Image", None, None) in kinds and ("PageBreak", None, None) in kinds and ("Table", None, None) in kinds
    numbered = [b for b in back.blocks if getattr(b, "list_kind", None) == "number"]
    assert len({b.list_id for b in numbered}) == 2               # two lists, each counting from 1
    bold = [r for b in back.blocks if isinstance(b, docmodel.Paragraph) for r in b.runs if r.bold]
    assert [r.text for r in bold] == ["12%"]
    again = tmp_path / "again.docx"
    docx.save(back, again)
    assert ooxml_check.check(again) == []
    assert docx.load(again).text() == back.text()


def test_docx_bangla_footer(tmp_path):
    path = tmp_path / "bn.docx"
    docx.save(docmodel.from_spec({"title": "প্রতিবেদন", "blocks": [{"kind": "paragraph", "text": "লেখা"}]}, "bn"),
              path)
    import docx as pydocx
    assert pydocx.Document(path).sections[0].footer.paragraphs[0].text == "পৃষ্ঠা 1 / 1"
    assert docx.load(path).language == "bn"


DECK = {"title": "October review", "subtitle": "OceanBlu", "slides": [
    {"title": "What happened", "bullets": ["Sales up 12%", {"text": "Rice led", "level": 1}]},
    {"title": "By month", "bullets": ["Steady"], "chart": {"kind": "column", "title": "Sales",
     "categories": ["Aug", "Sep", "Oct"], "series": [{"name": "2026", "values": [10, 12, "১৪"]},
                                                       {"name": "2025", "values": [9, 10, 11]}]}},
    {"title": "Share", "chart": {"kind": "pie", "categories": ["Rice", "Oil"], "series": [{"values": [60, 40]}]}},
    {"title": "Trend", "chart": {"kind": "line", "categories": ["W1", "W2"], "series": [{"name": "v", "values": [1, 2]}]}},
    {"title": "Bars", "chart": {"kind": "bar", "categories": ["A"], "series": [{"name": "x", "values": [1]}]}},
    {"title": "Next"}]}


def test_pptx(tmp_path, png):
    deck = pptx.from_spec(DECK)
    deck.slides.append(pptx.Slide("content", "Picture", bullets=[("text", 0)], picture=
                                  ooxml.picture(png(320, 200), "pic")))
    path = tmp_path / "d.pptx"
    pptx.save(deck, path)
    assert ooxml_check.check(path) == []
    from pptx import Presentation
    from pptx.enum.chart import XL_CHART_TYPE
    pr = Presentation(path)
    layouts = [s.slide_layout.name for s in pr.slides]
    assert layouts == ["Title Slide"] + ["Title and Content"] * 5 + ["Title Only", "Title and Content"]
    assert pr.slides[0].shapes.title.text == "October review"
    charts = [sh.chart for s in pr.slides for sh in s.shapes if getattr(sh, "has_chart", False)]
    assert [c.chart_type for c in charts] == [XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.PIE,
                                               XL_CHART_TYPE.LINE_MARKERS, XL_CHART_TYPE.BAR_CLUSTERED]
    assert list(charts[0].plots[0].series[0].values) == [10, 12, 14]
    assert charts[0].part.chart_workbook.xlsx_part is not None        # "Edit Data" has its workbook
    back = pptx.load(path)
    assert [s.title for s in back.slides] == [s.title for s in deck.slides]
    assert back.slides[1].bullets == [("Sales up 12%", 0), ("Rice led", 1)]
    assert back.slides[0].subtitle == "OceanBlu"
    assert back.slides[2].chart.series == [("2026", [10, 12, 14]), ("2025", [9, 10, 11])]
    assert back.slides[-1].picture is not None
    again = tmp_path / "again.pptx"
    pptx.save(back, again)
    assert ooxml_check.check(again) == []


def test_same_input_same_bytes(png):
    when = dt.datetime(2026, 11, 4, 12, 0, tzinfo=dt.timezone.utc)
    assert docx.to_bytes(_doc(png), when) == docx.to_bytes(_doc(png), when)
    assert pptx.to_bytes(pptx.from_spec(DECK), when) == pptx.to_bytes(pptx.from_spec(DECK), when)


def test_version_and_manifest_agree():
    import json
    from pathlib import Path
    import bludocs
    app = json.loads((Path(__file__).resolve().parent.parent / "app.json").read_text(encoding="utf-8"))
    assert bludocs.VERSION == app["version"] and bludocs.APP_ID == app["id"]
    assert app["access"] == ["blu.work", "files.pick", "files.write:Documents", "notices"]
    assert all(app["changes"][lang].strip() for lang in ("en", "bn"))
    notice = (Path(__file__).resolve().parent.parent / "NOTICE").read_text(encoding="utf-8")
    assert f"Version {app['version']}" in notice
