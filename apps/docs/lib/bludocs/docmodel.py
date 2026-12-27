"""A document, as Blu Docs holds it between the editor, the .docx file and Blu's work.

  Document(title, language, blocks)
  blocks: Paragraph | Table | Image | PageBreak
  Paragraph(style, runs, align, list_kind, list_level, list_id)   style: normal, title, subtitle, h1, h2, h3, quote
  Run(text, bold, italic, underline, link)
  Table(rows: list[list[Cell]], header)       Cell(paragraphs: list[Paragraph])
  Image(picture: ooxml.Picture, width_emu, height_emu)

A document spec (what Blu's work gives, JSON):
  {"title": "...", "blocks": [
     {"kind": "heading", "level": 1, "text": "..."},
     {"kind": "paragraph", "text": "...", "bold": false},
     {"kind": "bullets", "items": ["...", "..."]},    {"kind": "numbered", "items": [...]},
     {"kind": "table", "header": ["A", "B"], "rows": [["1", "2"]]},
     {"kind": "quote", "text": "..."}, {"kind": "page-break"}]}
Inline **bold** and *italic* in a text are kept as bold and italic runs.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from .ooxml import Picture

STYLES = ("normal", "title", "subtitle", "h1", "h2", "h3", "quote")
LIMITS = {"blocks": 2000, "text": 20000, "items": 500, "rows": 500, "columns": 20}


@dataclass
class Run:
    text: str
    bold: bool = False
    italic: bool = False
    underline: bool = False
    link: str | None = None


@dataclass
class Paragraph:
    runs: list[Run] = field(default_factory=list)
    style: str = "normal"
    align: str = "left"          # left, center, right, justify
    list_kind: str | None = None  # "bullet", "number"
    list_level: int = 0
    list_id: int = 0             # numbered paragraphs with the same id count on together

    @property
    def text(self) -> str:
        return "".join(r.text for r in self.runs)


@dataclass
class Cell:
    paragraphs: list[Paragraph] = field(default_factory=list)

    @property
    def text(self) -> str:
        return "\n".join(p.text for p in self.paragraphs)


@dataclass
class Table:
    rows: list[list[Cell]] = field(default_factory=list)
    header: bool = True


@dataclass
class Image:
    picture: Picture
    width_emu: int = 0
    height_emu: int = 0


@dataclass
class PageBreak:
    pass


@dataclass
class Document:
    title: str = ""
    language: str = "en"
    blocks: list = field(default_factory=list)

    def text(self) -> str:
        out = []
        for block in self.blocks:
            if isinstance(block, Paragraph):
                out.append(block.text)
            elif isinstance(block, Table):
                out.extend("\t".join(c.text for c in row) for row in block.rows)
        return "\n".join(out)


_INLINE = re.compile(r"(\*\*[^*\n]+\*\*|\*[^*\n]+\*)")


def runs(text: str, bold: bool = False, italic: bool = False) -> list[Run]:
    """Runs of a text, with **bold** and *italic* marks turned into bold and italic runs."""
    out = []
    for piece in _INLINE.split(text or ""):
        if not piece:
            continue
        if piece.startswith("**") and piece.endswith("**") and len(piece) > 4:
            out.append(Run(piece[2:-2], bold=True, italic=italic))
        elif piece.startswith("*") and piece.endswith("*") and len(piece) > 2:
            out.append(Run(piece[1:-1], bold=bold, italic=True))
        else:
            out.append(Run(piece, bold=bold, italic=italic))
    return out


def _s(value, most=LIMITS["text"]) -> str:
    return ("" if value is None else str(value))[:most]


def from_spec(spec: dict, language: str = "en") -> Document:
    """A Document from a document spec. Unknown kinds become paragraphs of their text; nothing is run or fetched."""
    if not isinstance(spec, dict):
        raise ValueError("not a document")
    doc = Document(title=_s(spec.get("title"), 300).strip(), language=language)
    if doc.title:
        doc.blocks.append(Paragraph(runs(doc.title), style="title"))
    if isinstance(spec.get("subtitle"), str) and spec["subtitle"].strip():
        doc.blocks.append(Paragraph(runs(_s(spec["subtitle"], 500)), style="subtitle"))
    list_id = 0
    for block in (spec.get("blocks") or [])[:LIMITS["blocks"]]:
        if not isinstance(block, dict):
            if isinstance(block, str):
                doc.blocks.append(Paragraph(runs(_s(block))))
            continue
        kind = str(block.get("kind") or "paragraph").lower()
        text = _s(block.get("text"))
        if kind == "heading":
            level = block.get("level") if block.get("level") in (1, 2, 3) else 1
            doc.blocks.append(Paragraph(runs(text), style=f"h{level}"))
        elif kind in ("bullets", "numbered", "list"):
            list_id += 1
            items = block.get("items") if isinstance(block.get("items"), list) else []
            for item in items[:LIMITS["items"]]:
                level = 0
                if isinstance(item, dict):
                    level = item.get("level") if item.get("level") in (0, 1, 2) else 0
                    item = item.get("text")
                doc.blocks.append(Paragraph(runs(_s(item)), list_kind="number" if kind == "numbered" else "bullet",
                                            list_level=level, list_id=list_id))
        elif kind == "table":
            header = block.get("header") if isinstance(block.get("header"), list) else None
            rows = [r for r in (block.get("rows") or []) if isinstance(r, list)][:LIMITS["rows"]]
            all_rows = ([header] if header else []) + rows
            if not all_rows:
                continue
            width = min(LIMITS["columns"], max(len(r) for r in all_rows))
            table = Table(header=bool(header))
            for row in all_rows:
                cells = [Cell([Paragraph(runs(_s(row[i] if i < len(row) else "", 2000)))]) for i in range(width)]
                table.rows.append(cells)
            doc.blocks.append(table)
        elif kind == "quote":
            doc.blocks.append(Paragraph(runs(text), style="quote"))
        elif kind in ("page-break", "pagebreak"):
            doc.blocks.append(PageBreak())
        else:
            align = block.get("align") if block.get("align") in ("left", "center", "right", "justify") else "left"
            doc.blocks.append(Paragraph(runs(text, bold=block.get("bold") is True), align=align))
    return doc
