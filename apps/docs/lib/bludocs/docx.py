"""Documents: .docx files written and read with the standard library (Blu AOS has no lxml, so python-docx cannot
run in the sandbox).

  to_bytes(doc)  the .docx: A4 pages, headings (Title, Heading 1-3, true Word styles so the navigation pane and a
                 table of contents see them), bulleted and numbered lists (real Word numbering), tables with a
                 header row that repeats on each page, pictures, page numbers in the footer ("Page 3 of 7"),
                 bold / italic / underline, links
  read(data)     a Document from a .docx (ours or anyone's): paragraphs with their styles, lists, tables, pictures,
                 runs; what it cannot hold (text boxes, comments, tracked deletions) is left out

Every part follows the ECMA-376 schema's element order (tools/ooxml_check.py checks the output).
"""

from __future__ import annotations

import datetime as _dt
import posixpath
import re
import zipfile
import io
import xml.etree.ElementTree as ET

from . import ooxml
from .docmodel import Cell, Document, Image, PageBreak, Paragraph, Run, Table
from .ooxml import attr, x

W = ooxml.NS["w"]
DOC_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
PAGE_W, PAGE_H, MARGIN = 11906, 16838, 1440            # A4, 1 inch margins, in twentieths of a point
TEXT_W = PAGE_W - 2 * MARGIN
TWIP_EMU = 635
BLUE = "1F4E79"
LATIN_FONT = "Calibri"
BANGLA_FONT = "Nirmala UI"     # Windows' Bangla font; Blu AOS and other systems fall back to Noto Sans Bengali
SAFE_LINK = re.compile(r"^(https?://|mailto:)[^\s\"<>]+$", re.IGNORECASE)

STYLE_IDS = {"title": "Title", "subtitle": "Subtitle", "h1": "Heading1", "h2": "Heading2", "h3": "Heading3",
             "quote": "Quote", "normal": None}
WORDS = {
    "en": {"page": "Page ", "of": " of "},
    "bn": {"page": "পৃষ্ঠা ", "of": " / "},
}

_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
_DOC_NS = (f'xmlns:w="{W}" xmlns:r="{ooxml.NS["r"]}" xmlns:wp="{ooxml.NS["wp"]}" '
           f'xmlns:a="{ooxml.NS["a"]}" xmlns:pic="{ooxml.NS["pic"]}"')


# --- writing ---------------------------------------------------------------------------------------------------------

def _rpr(run: Run | None = None, extra: str = "", color: str | None = None, link: bool = False) -> str:
    """w:rPr in schema order: rStyle, rFonts, b, bCs, i, iCs, ..., color, ..., sz, szCs, u, ..."""
    parts = []
    if link:
        parts.append('<w:rStyle w:val="Hyperlink"/>')
    if run is not None and run.bold:
        parts.append("<w:b/><w:bCs/>")
    if run is not None and run.italic:
        parts.append("<w:i/><w:iCs/>")
    if color:
        parts.append(f'<w:color w:val="{color}"/>')
    parts.append(extra)
    if run is not None and run.underline:
        parts.append('<w:u w:val="single"/>')
    body = "".join(parts)
    return f"<w:rPr>{body}</w:rPr>" if body else ""


def _text_runs(text: str, rpr: str) -> str:
    out = []
    for i, line in enumerate(ooxml.clean(text).split("\n")):
        if i:
            out.append(f"<w:r>{rpr}<w:br/></w:r>")
        for j, piece in enumerate(line.split("\t")):
            if j:
                out.append(f"<w:r>{rpr}<w:tab/></w:r>")
            if piece:
                space = ' xml:space="preserve"' if piece != piece.strip() else ""
                out.append(f"<w:r>{rpr}<w:t{space}>{x(piece)}</w:t></w:r>")
    return "".join(out)


class _Writer:
    def __init__(self, doc: Document):
        self.doc = doc
        self.package = ooxml.Package()
        self.images = 0
        self.drawing_ids = 0
        self.numbers: dict[int, int] = {}      # list_id -> numId for numbered lists
        self.links: dict[str, str] = {}

    def run_xml(self, run: Run, color: str | None = None, extra: str = "") -> str:
        if run.link and SAFE_LINK.match(run.link):
            rid = self.links.get(run.link)
            if rid is None:
                rid = self.package.relate("word/document.xml", "hyperlink", run.link, external=True)
                self.links[run.link] = rid
            return (f'<w:hyperlink r:id="{rid}" w:history="1">'
                    f"{_text_runs(run.text, _rpr(run, extra, color, link=True))}</w:hyperlink>")
        return _text_runs(run.text, _rpr(run, extra, color))

    def paragraph_xml(self, p: Paragraph, in_header_cell: bool = False) -> str:
        ppr = []
        style = STYLE_IDS.get(p.style)
        if p.list_kind and not style:
            style = "ListParagraph"
        if style:
            ppr.append(f'<w:pStyle w:val="{style}"/>')
        if p.list_kind:
            if p.list_kind == "number":
                num = self.numbers.setdefault(p.list_id, len(self.numbers) + 2)
            else:
                num = 1
            ppr.append(f'<w:numPr><w:ilvl w:val="{max(0, min(2, p.list_level))}"/><w:numId w:val="{num}"/>'
                       "</w:numPr>")
        if in_header_cell:
            ppr.append('<w:spacing w:before="40" w:after="40"/>')
        if p.align in ("center", "right", "both", "justify"):
            ppr.append(f'<w:jc w:val="{"both" if p.align == "justify" else p.align}"/>')
        body = "".join(self.run_xml(r, color="FFFFFF" if in_header_cell else None) for r in p.runs)
        if in_header_cell and not any(r.bold for r in p.runs):
            body = "".join(self.run_xml(Run(r.text, True, r.italic, r.underline, r.link), color="FFFFFF")
                           for r in p.runs)
        return f"<w:p>{'<w:pPr>' + ''.join(ppr) + '</w:pPr>' if ppr else ''}{body}</w:p>"

    def table_xml(self, table: Table) -> str:
        if not table.rows:
            return ""
        width = max(len(r) for r in table.rows)
        col_w = TEXT_W // max(1, width)
        out = ['<w:tbl><w:tblPr><w:tblStyle w:val="BluTable"/><w:tblW w:w="5000" w:type="pct"/>'
               '<w:tblLayout w:type="autofit"/>'
               '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" '
               'w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>']
        out.extend(f'<w:gridCol w:w="{col_w}"/>' for _ in range(width))
        out.append("</w:tblGrid>")
        for index, row in enumerate(table.rows):
            header = table.header and index == 0
            out.append("<w:tr>")
            if header:
                out.append("<w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>")
            for i in range(width):
                cell = row[i] if i < len(row) else Cell()
                tcpr = f'<w:tcW w:w="{col_w}" w:type="dxa"/>'
                if header:
                    tcpr += f'<w:shd w:val="clear" w:color="auto" w:fill="{BLUE}"/>'
                elif index % 2 == 0:
                    tcpr += '<w:shd w:val="clear" w:color="auto" w:fill="F2F7FC"/>'
                paragraphs = cell.paragraphs or [Paragraph()]
                inner = "".join(self.paragraph_xml(p, in_header_cell=header) for p in paragraphs)
                out.append(f"<w:tc><w:tcPr>{tcpr}</w:tcPr>{inner}</w:tc>")
            out.append("</w:tr>")
        out.append("</w:tbl>")
        # Word wants a paragraph between two tables and after a table at the end of a cell or body
        return "".join(out)

    def image_xml(self, image: Image) -> str:
        pic = image.picture
        self.images += 1
        self.drawing_ids += 1
        name = f"image{self.images}.{'jpeg' if pic.ext == 'jpeg' else pic.ext}"
        self.package.add(f"word/media/{name}", pic.data)
        self.package.default("jpeg" if pic.ext == "jpeg" else pic.ext, pic.content_type)
        rid = self.package.relate("word/document.xml", "image", f"media/{name}")
        cx, cy = image.width_emu, image.height_emu
        if not cx or not cy:
            cx, cy = ooxml.fit(pic.width, pic.height, TEXT_W * TWIP_EMU, 8 * ooxml.EMU_PER_INCH)
        n = self.drawing_ids
        return ('<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing>'
                f'<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
                '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
                f'<wp:docPr id="{n}" name="Picture {n}" descr={attr(pic.alt)}/>'
                '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
                '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{n}" name={attr(name)}/><pic:cNvPicPr/></pic:nvPicPr>'
                f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
                f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
                "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>")

    def body_xml(self) -> str:
        out = []
        previous_table = False
        for block in self.doc.blocks:
            if isinstance(block, Paragraph):
                out.append(self.paragraph_xml(block))
            elif isinstance(block, Table):
                if previous_table:
                    out.append("<w:p/>")
                out.append(self.table_xml(block))
            elif isinstance(block, Image):
                out.append(self.image_xml(block))
            elif isinstance(block, PageBreak):
                out.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
            previous_table = isinstance(block, Table)
        if not out or previous_table:
            out.append("<w:p/>")
        return "".join(out)

    def write(self, modified=None) -> bytes:
        pkg = self.package
        body = self.body_xml()
        footer_rid = pkg.relate("word/document.xml", "footer", "footer1.xml")
        sect = (f'<w:sectPr><w:footerReference w:type="default" r:id="{footer_rid}"/>'
                f'<w:pgSz w:w="{PAGE_W}" w:h="{PAGE_H}"/>'
                f'<w:pgMar w:top="{MARGIN}" w:right="{MARGIN}" w:bottom="{MARGIN}" w:left="{MARGIN}" '
                'w:header="708" w:footer="708" w:gutter="0"/><w:cols w:space="708"/>'
                '<w:docGrid w:linePitch="360"/></w:sectPr>')
        pkg.add("word/document.xml", f"{_HEAD}<w:document {_DOC_NS}><w:body>{body}{sect}</w:body></w:document>",
                DOC_TYPE)
        pkg.add("word/styles.xml", styles_xml(self.doc.language),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml")
        pkg.add("word/numbering.xml", numbering_xml(sorted(self.numbers.values())),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml")
        pkg.add("word/settings.xml", settings_xml(self.doc.language),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml")
        pkg.add("word/fontTable.xml", font_table_xml(),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml")
        pkg.add("word/footer1.xml", footer_xml(self.doc.language),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml")
        pkg.relate("word/document.xml", "styles", "styles.xml")
        pkg.relate("word/document.xml", "numbering", "numbering.xml")
        pkg.relate("word/document.xml", "settings", "settings.xml")
        pkg.relate("word/document.xml", "fontTable", "fontTable.xml")
        pkg.relate("", "officeDocument", "word/document.xml")
        ooxml.add_properties(pkg, self.doc.title, self.doc.language, modified)
        return pkg.to_bytes()


def to_bytes(doc: Document, modified: _dt.datetime | None = None) -> bytes:
    return _Writer(doc).write(modified)


def save(doc: Document, path, modified=None) -> None:
    from pathlib import Path
    path = Path(path)
    part = path.with_name(path.name + ".part")
    part.write_bytes(to_bytes(doc, modified))
    part.replace(path)


def _style(style_id, name, based="Normal", ppr="", rpr="", next_style="Normal", priority=None, kind="paragraph",
           extra="", default=False) -> str:
    """w:style children in schema order: name, basedOn, next, uiPriority, qFormat, pPr, rPr, tblPr..."""
    out = [f'<w:style w:type="{kind}"{" w:default=\"1\"" if default else ""} w:styleId="{style_id}">'
           f'<w:name w:val="{name}"/>']
    if based:
        out.append(f'<w:basedOn w:val="{based}"/>')
    if next_style:
        out.append(f'<w:next w:val="{next_style}"/>')
    if priority is not None:
        out.append(f'<w:uiPriority w:val="{priority}"/>')
    out.append("<w:qFormat/>")
    if ppr:
        out.append(f"<w:pPr>{ppr}</w:pPr>")
    if rpr:
        out.append(f"<w:rPr>{rpr}</w:rPr>")
    out.append(extra)
    out.append("</w:style>")
    return "".join(out)


def styles_xml(language: str) -> str:
    lang = 'w:val="bn-BD" w:eastAsia="en-US" w:bidi="bn-BD"' if language == "bn" else \
        'w:val="en-US" w:eastAsia="en-US" w:bidi="bn-BD"'
    fonts = (f'<w:rFonts w:ascii="{LATIN_FONT}" w:hAnsi="{LATIN_FONT}" w:eastAsia="{LATIN_FONT}" '
             f'w:cs="{BANGLA_FONT}"/>')
    heading_fonts = (f'<w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light" w:eastAsia="Calibri Light" '
                     f'w:cs="{BANGLA_FONT}"/>')

    def heading(n, size, before, color):
        return _style(f"Heading{n}", f"heading {n}",
                      ppr=f'<w:keepNext/><w:keepLines/><w:spacing w:before="{before}" w:after="80"/>'
                          f'<w:outlineLvl w:val="{n - 1}"/>',
                      rpr=f'{heading_fonts}<w:b/><w:bCs/><w:color w:val="{color}"/>'
                          f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>', priority=9)

    table = ('<w:style w:type="table" w:styleId="BluTable"><w:name w:val="Blu Table"/><w:basedOn w:val="TableNormal"/>'
             '<w:uiPriority w:val="59"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
             '<w:tblPr><w:tblBorders>'
             '<w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
             '<w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
             '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
             '<w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
             '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
             '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
             '</w:tblBorders><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>'
             '<w:bottom w:w="40" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>'
             '</w:style>')
    table_normal = ('<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/>'
                    '<w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr>'
                    '<w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/>'
                    '<w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/>'
                    '<w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>')
    numbering_none = ('<w:style w:type="numbering" w:default="1" w:styleId="NoList"><w:name w:val="No List"/>'
                      '<w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/></w:style>')
    character_default = ('<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont">'
                         '<w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/>'
                         '<w:unhideWhenUsed/></w:style>')
    hyperlink = ('<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/>'
                 '<w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/>'
                 '<w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>')
    return (_HEAD + f'<w:styles xmlns:w="{W}">'
            f'<w:docDefaults><w:rPrDefault><w:rPr>{fonts}<w:sz w:val="22"/><w:szCs w:val="24"/>'
            f'<w:lang {lang}/></w:rPr></w:rPrDefault>'
            '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
            '</w:docDefaults>'
            + _style("Normal", "Normal", based=None, next_style=None, default=True)
            + character_default + table_normal + numbering_none
            + _style("Title", "Title", ppr='<w:spacing w:after="120" w:line="240" w:lineRule="auto"/>'
                                          '<w:contextualSpacing/>',
                     rpr=f'{heading_fonts}<w:color w:val="{BLUE}"/><w:kern w:val="28"/>'
                         '<w:sz w:val="56"/><w:szCs w:val="56"/>', priority=10)
            + _style("Subtitle", "Subtitle", ppr='<w:spacing w:after="240"/>',
                     rpr='<w:color w:val="595959"/><w:sz w:val="28"/><w:szCs w:val="28"/>', priority=11)
            + heading(1, 32, 360, "2F5496") + heading(2, 26, 240, "2F5496") + heading(3, 24, 200, "1F3763")
            + _style("Quote", "Quote", ppr='<w:spacing w:before="200" w:after="160"/>'
                                          '<w:ind w:left="864" w:right="864"/><w:jc w:val="center"/>',
                     rpr='<w:i/><w:iCs/><w:color w:val="404040"/>', priority=29)
            + _style("ListParagraph", "List Paragraph", next_style=None,
                     ppr='<w:spacing w:after="60"/><w:ind w:left="720"/><w:contextualSpacing/>', priority=34)
            + _style("Footer", "footer", next_style=None,
                     ppr='<w:tabs><w:tab w:val="center" w:pos="4513"/><w:tab w:val="right" w:pos="9026"/></w:tabs>'
                         '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>',
                     rpr='<w:color w:val="7F7F7F"/><w:sz w:val="18"/><w:szCs w:val="18"/>', priority=99)
            + hyperlink + table + "</w:styles>")


def numbering_xml(numbered_ids: list[int]) -> str:
    bullets = ["•", "◦", "▪"]
    bullet_levels = "".join(
        f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="{b}"/>'
        f'<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{720 * (i + 1)}" w:hanging="360"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/></w:rPr></w:lvl>'
        for i, b in enumerate(bullets))
    formats = [("decimal", "%1."), ("lowerLetter", "%2."), ("lowerRoman", "%3.")]
    number_levels = "".join(
        f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{text}"/>'
        f'<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>'
        for i, (fmt, text) in enumerate(formats))
    nums = ['<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>']
    for num_id in numbered_ids:
        nums.append(f'<w:num w:numId="{num_id}"><w:abstractNumId w:val="1"/>'
                    '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>')
    return (_HEAD + f'<w:numbering xmlns:w="{W}">'
            f'<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>{bullet_levels}'
            '</w:abstractNum>'
            f'<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>{number_levels}'
            '</w:abstractNum>' + "".join(nums) + "</w:numbering>")


def settings_xml(language: str) -> str:
    return (_HEAD + f'<w:settings xmlns:w="{W}"><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>'
            '<w:characterSpacingControl w:val="doNotCompress"/>'
            '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" '
            'w:val="15"/></w:compat>'
            f'<w:themeFontLang w:val="{"bn-BD" if language == "bn" else "en-US"}" w:bidi="bn-BD"/>'
            "</w:settings>")


def font_table_xml() -> str:
    def font(name, family, panose=None):
        return (f'<w:font w:name={attr(name)}>' + (f'<w:panose1 w:val="{panose}"/>' if panose else "")
                + f'<w:charset w:val="00"/><w:family w:val="{family}"/><w:pitch w:val="variable"/></w:font>')
    return (_HEAD + f'<w:fonts xmlns:w="{W}">' + font("Calibri", "swiss", "020F0502020204030204")
            + font("Calibri Light", "swiss", "020F0302020204030204") + font(BANGLA_FONT, "swiss")
            + "</w:fonts>")


def footer_xml(language: str) -> str:
    words = WORDS.get(language, WORDS["en"])

    def field(code, shown):
        return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                f'<w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                f'<w:r><w:t>{shown}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')
    return (_HEAD + f'<w:ftr xmlns:w="{W}" xmlns:r="{ooxml.NS["r"]}"><w:p><w:pPr><w:pStyle w:val="Footer"/>'
            '<w:jc w:val="center"/></w:pPr>'
            f'<w:r><w:t xml:space="preserve">{x(words["page"])}</w:t></w:r>{field("PAGE", "1")}'
            f'<w:r><w:t xml:space="preserve">{x(words["of"])}</w:t></w:r>{field("NUMPAGES", "1")}'
            "</w:p></w:ftr>")


# --- reading ---------------------------------------------------------------------------------------------------------

def _q(tag: str) -> str:
    prefix, _, name = tag.partition(":")
    return f"{{{ooxml.NS[prefix]}}}{name}"


_STYLE_NAMES = {"title": "title", "subtitle": "subtitle", "heading 1": "h1", "heading 2": "h2", "heading 3": "h3",
                "heading 4": "h3", "heading 5": "h3", "heading 6": "h3", "quote": "quote", "intense quote": "quote"}


def _on(element, tag: str) -> bool:
    found = element.find(_q(tag)) if element is not None else None
    if found is None:
        return False
    value = found.get(_q("w:val"))
    return value not in ("0", "false", "none", "off")


class _Reader:
    def __init__(self, data: bytes):
        self.archive = zipfile.ZipFile(io.BytesIO(data))
        self.names = set(self.archive.namelist())
        self.main = self._main_part()
        self.rels = self._rels(self.main)
        self.styles = self._styles()
        self.numbering = self._numbering()

    def _main_part(self) -> str:
        rels = ET.fromstring(self.archive.read("_rels/.rels"))
        for rel in rels:
            if rel.get("Type", "").endswith("/officeDocument"):
                return rel.get("Target").lstrip("/")
        raise ValueError("not a Word document")

    def _rels(self, part: str) -> dict[str, tuple[str, str, str | None]]:
        folder, _, name = part.rpartition("/")
        path = f"{folder}/_rels/{name}.rels"
        out = {}
        if path in self.names:
            for rel in ET.fromstring(self.archive.read(path)):
                target = rel.get("Target")
                mode = rel.get("TargetMode")
                if mode != "External":
                    target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(
                        posixpath.join(folder, target))
                out[rel.get("Id")] = (rel.get("Type", "").rsplit("/", 1)[-1], target, mode)
        return out

    def _related(self, kind: str) -> str | None:
        for _rid, (k, target, _mode) in self.rels.items():
            if k == kind and target in self.names:
                return target
        return None

    def _styles(self) -> dict[str, str]:
        out = {}
        part = self._related("styles")
        if part:
            for style in ET.fromstring(self.archive.read(part)).iter(_q("w:style")):
                name = style.find(_q("w:name"))
                if name is not None:
                    out[style.get(_q("w:styleId"))] = (name.get(_q("w:val")) or "").lower()
        return out

    def _numbering(self) -> dict[tuple[str, int], str]:
        out: dict[tuple[str, int], str] = {}
        part = self._related("numbering")
        if not part:
            return out
        root = ET.fromstring(self.archive.read(part))
        abstract = {}
        for a in root.iter(_q("w:abstractNum")):
            levels = {}
            for lvl in a.iter(_q("w:lvl")):
                fmt = lvl.find(_q("w:numFmt"))
                levels[int(lvl.get(_q("w:ilvl"), "0"))] = fmt.get(_q("w:val")) if fmt is not None else "decimal"
            abstract[a.get(_q("w:abstractNumId"))] = levels
        for num in root.iter(_q("w:num")):
            ref = num.find(_q("w:abstractNumId"))
            levels = abstract.get(ref.get(_q("w:val")) if ref is not None else None, {})
            for level, fmt in levels.items():
                out[(num.get(_q("w:numId")), level)] = fmt
        return out

    def runs(self, element) -> list[Run]:
        out: list[Run] = []
        for child in element:
            tag = child.tag
            if tag == _q("w:r"):
                out.extend(self.run(child))
            elif tag == _q("w:hyperlink"):
                target = self.rels.get(child.get(_q("r:id")), (None, None, None))
                link = target[1] if target[2] == "External" else None
                for run in self.runs(child):
                    run.link = link if link and SAFE_LINK.match(link) else None
                    out.append(run)
            elif tag in (_q("w:ins"), _q("w:smartTag"), _q("w:fldSimple"), _q("w:customXml")):
                out.extend(self.runs(child))
            elif tag == _q("w:sdt"):
                content = child.find(_q("w:sdtContent"))
                if content is not None:
                    out.extend(self.runs(content))
        merged: list[Run] = []
        for run in out:
            if merged and (merged[-1].bold, merged[-1].italic, merged[-1].underline, merged[-1].link) == (
                    run.bold, run.italic, run.underline, run.link):
                merged[-1].text += run.text
            else:
                merged.append(run)
        return merged

    def run(self, r) -> list[Run]:
        rpr = r.find(_q("w:rPr"))
        bold, italic = _on(rpr, "w:b"), _on(rpr, "w:i")
        u = rpr.find(_q("w:u")) if rpr is not None else None
        underline = u is not None and u.get(_q("w:val")) != "none"
        text = []
        in_field_code = False
        for child in r:
            if child.tag == _q("w:t"):
                text.append(child.text or "")
            elif child.tag == _q("w:tab"):
                text.append("\t")
            elif child.tag in (_q("w:br"), _q("w:cr")):
                if child.get(_q("w:type")) != "page":
                    text.append("\n")
            elif child.tag == _q("w:noBreakHyphen"):
                text.append("‑")
            elif child.tag == _q("w:sym"):
                text.append("")
            elif child.tag == _q("w:instrText"):
                in_field_code = True
        if in_field_code or not text:
            return []
        return [Run("".join(text), bold, italic, underline)]

    def pictures(self, element) -> list[Image]:
        out = []
        for drawing in element.iter(_q("w:drawing")):
            blip = next(drawing.iter(_q("a:blip")), None)
            extent = next(drawing.iter(_q("wp:extent")), None)
            doc_pr = next(drawing.iter(_q("wp:docPr")), None)
            if blip is None:
                continue
            target = self.rels.get(blip.get(_q("r:embed")))
            if not target or target[1] not in self.names:
                continue
            try:
                pic = ooxml.picture(self.archive.read(target[1]), (doc_pr.get("descr") or "") if doc_pr is not None
                                    else "")
            except ValueError:
                continue
            cx = int(extent.get("cx", 0)) if extent is not None else 0
            cy = int(extent.get("cy", 0)) if extent is not None else 0
            out.append(Image(pic, cx, cy))
        return out

    def paragraph(self, p) -> Paragraph:
        ppr = p.find(_q("w:pPr"))
        style, align, kind, level, list_id = "normal", "left", None, 0, 0
        if ppr is not None:
            ps = ppr.find(_q("w:pStyle"))
            if ps is not None:
                style_id = ps.get(_q("w:val"))
                style = _STYLE_NAMES.get(self.styles.get(style_id, "").lower(), None) or _STYLE_NAMES.get(
                    (style_id or "").lower().replace("heading", "heading "), "normal")
            jc = ppr.find(_q("w:jc"))
            if jc is not None:
                value = jc.get(_q("w:val"))
                align = {"center": "center", "right": "right", "end": "right", "both": "justify",
                         "distribute": "justify"}.get(value, "left")
            num = ppr.find(_q("w:numPr"))
            if num is not None:
                num_id = num.find(_q("w:numId"))
                ilvl = num.find(_q("w:ilvl"))
                nid = num_id.get(_q("w:val")) if num_id is not None else None
                level = int(ilvl.get(_q("w:val"), "0")) if ilvl is not None else 0
                if nid and nid != "0":
                    fmt = self.numbering.get((nid, level), self.numbering.get((nid, 0), "decimal"))
                    kind = "bullet" if fmt in ("bullet", "none") else "number"
                    list_id = int(nid) if nid.isdigit() else 0
        return Paragraph(self.runs(p), style=style, align=align, list_kind=kind, list_level=min(level, 2),
                         list_id=list_id)

    def cell(self, tc) -> Cell:
        paragraphs = []
        for child in tc:
            if child.tag == _q("w:p"):
                paragraphs.append(self.paragraph(child))
            elif child.tag == _q("w:tbl"):
                for row in child.iter(_q("w:tr")):
                    paragraphs.append(Paragraph([Run("\t".join(
                        "".join(t.text or "" for t in c.iter(_q("w:t"))) for c in row.findall(_q("w:tc"))))]))
        return Cell(paragraphs)

    def table(self, tbl) -> Table:
        rows = []
        header = False
        for i, tr in enumerate(tbl.findall(_q("w:tr"))):
            trpr = tr.find(_q("w:trPr"))
            if i == 0 and trpr is not None and trpr.find(_q("w:tblHeader")) is not None:
                header = True
            rows.append([self.cell(tc) for tc in tr.findall(_q("w:tc"))])
        if not header and rows and all(all(r.bold for p in c.paragraphs for r in p.runs) and c.text.strip()
                                       for c in rows[0]):
            header = True
        return Table(rows, header)

    def blocks(self, body) -> list:
        out = []
        for child in body:
            if child.tag == _q("w:p"):
                for image in self.pictures(child):
                    out.append(image)
                if any(br.get(_q("w:type")) == "page" for br in child.iter(_q("w:br"))):
                    paragraph = self.paragraph(child)
                    if paragraph.text.strip():
                        out.append(paragraph)
                    out.append(PageBreak())
                    continue
                paragraph = self.paragraph(child)
                if paragraph.runs or child.find(f".//{_q('w:drawing')}") is None:  # a picture's own empty line goes
                    out.append(paragraph)
            elif child.tag == _q("w:tbl"):
                out.append(self.table(child))
            elif child.tag == _q("w:sdt"):
                content = child.find(_q("w:sdtContent"))
                if content is not None:
                    out.extend(self.blocks(content))
        return out

    def document(self) -> Document:
        root = ET.fromstring(self.archive.read(self.main))
        body = root.find(_q("w:body"))
        blocks = self.blocks(body) if body is not None else []
        title = ""
        if "docProps/core.xml" in self.names:
            core = ET.fromstring(self.archive.read("docProps/core.xml"))
            found = core.find(_q("dc:title"))
            title = (found.text or "").strip() if found is not None else ""
        if not title:
            for block in blocks:
                if isinstance(block, Paragraph) and block.style in ("title", "h1") and block.text.strip():
                    title = block.text.strip()[:200]
                    break
        text = " ".join(b.text for b in blocks if isinstance(b, Paragraph))
        language = "bn" if sum(1 for ch in text if "ঀ" <= ch <= "৿") > len(text) * 0.3 else "en"
        return Document(title=title, language=language, blocks=blocks)


def read(data: bytes) -> Document:
    return _Reader(data).document()


def load(path) -> Document:
    from pathlib import Path
    return read(Path(path).read_bytes())
