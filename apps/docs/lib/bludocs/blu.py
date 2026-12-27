"""Blu's help: "make a sheet / document / slides from this".

Blu Docs asks Blu for work (APP-SDK.md `work`, task `extract`): the input is the person's text or file, and the
schema below says what to give back: the sheet, document or slides spec that bludocs.xlsx / docmodel / pptx build
real files from. What the person asked for goes in the schema's description and in `instructions`.

Blu's answer is treated as untrusted data, as Blu treats what an app hands it: it is only ever read as a spec, every
text is cut to its limit, a formula is written only when bludocs.formula.check passes (else it stays text), links
are kept only for http(s) and mail, nothing in it is run or fetched. The result opens in the editor, not saved, for
the person to look at, change, and save.
"""

from __future__ import annotations

import copy

from . import docmodel, pptx, xlsx

TEXT_MOST = 200_000

_TEXT = {"type": "string", "maxLength": 2000}
_CELL = {"type": ["string", "number", "boolean", "null"]}

SHEET_SCHEMA = {
    "$schema": "https://json-schema.org/draft/2020-12/schema",
    "title": "blu-docs-sheet",
    "description": ("A spreadsheet made from the input. Use several sheets when the data has parts. Give numbers as "
                    "numbers, dates as YYYY-MM-DD. For a column that is computed from others, give `formula` using "
                    "the other columns' headers in square brackets, e.g. \"=[Qty]*[Price]\", and leave its cells "
                    "null. Only plain Excel functions (SUM, AVERAGE, IF, ROUND, VLOOKUP, SUMIF, COUNTIF, ...). "
                    "Use `totals` to add a total row. Add a chart when it helps."),
    "type": "object",
    "required": ["title", "sheets"],
    "properties": {
        "title": {"type": "string", "maxLength": 200},
        "currency": {"type": "string", "enum": ["BDT", "USD", "EUR", "GBP", "INR", ""]},
        "sheets": {"type": "array", "minItems": 1, "maxItems": 20, "items": {
            "type": "object", "required": ["name", "columns", "rows"],
            "properties": {
                "name": {"type": "string", "maxLength": 31},
                "note": {"type": "string", "maxLength": 500},
                "columns": {"type": "array", "maxItems": 50, "items": {
                    "type": "object", "required": ["header"],
                    "properties": {"header": {"type": "string", "maxLength": 255},
                                   "type": {"enum": list(xlsx.TYPES)},
                                   "formula": {"type": "string", "maxLength": 500}}}},
                "rows": {"type": "array", "maxItems": 5000, "items": {"type": "array", "items": _CELL}},
                "totals": {"type": "object", "description": "label, and per column header: sum, average, min, "
                                                            "max or count",
                           "additionalProperties": {"type": "string"}},
                "charts": {"type": "array", "maxItems": 4, "items": {
                    "type": "object", "required": ["kind", "category", "values"],
                    "properties": {"kind": {"enum": list(xlsx.CHART_KINDS)}, "title": {"type": "string"},
                                   "category": {"type": "string", "description": "the header of the labels column"},
                                   "values": {"type": "array", "items": {"type": "string"},
                                              "description": "headers of the number columns"}}}},
            }}},
    },
}

DOCUMENT_SCHEMA = {
    "$schema": "https://json-schema.org/draft/2020-12/schema",
    "title": "blu-docs-document",
    "description": ("A document made from the input: a title, then blocks in reading order. Headings level 1-3, "
                    "paragraphs (with **bold** and *italic* if needed), bulleted and numbered lists, tables with a "
                    "header row, quotes, page breaks."),
    "type": "object",
    "required": ["title", "blocks"],
    "properties": {
        "title": {"type": "string", "maxLength": 300},
        "subtitle": {"type": "string", "maxLength": 500},
        "blocks": {"type": "array", "maxItems": 2000, "items": {
            "type": "object", "required": ["kind"],
            "properties": {
                "kind": {"enum": ["heading", "paragraph", "bullets", "numbered", "table", "quote", "page-break"]},
                "level": {"enum": [1, 2, 3]},
                "text": {"type": "string", "maxLength": 20000},
                "items": {"type": "array", "maxItems": 500, "items": {"anyOf": [
                    {"type": "string"}, {"type": "object", "properties": {"text": {"type": "string"},
                                                                          "level": {"enum": [0, 1, 2]}}}]}},
                "header": {"type": "array", "maxItems": 20, "items": {"type": "string"}},
                "rows": {"type": "array", "maxItems": 500, "items": {"type": "array", "items": {"type": "string"}}},
            }}},
    },
}

SLIDES_SCHEMA = {
    "$schema": "https://json-schema.org/draft/2020-12/schema",
    "title": "blu-docs-slides",
    "description": ("Slides made from the input: a title slide (title, subtitle), then slides of a title and a few "
                    "short points (level 0-2), with a chart where numbers matter. 5 to 12 slides unless asked "
                    "otherwise; at most 6 points a slide."),
    "type": "object",
    "required": ["title", "slides"],
    "properties": {
        "title": {"type": "string", "maxLength": 200},
        "subtitle": {"type": "string", "maxLength": 300},
        "slides": {"type": "array", "maxItems": 100, "items": {
            "type": "object", "required": ["title"],
            "properties": {
                "title": {"type": "string", "maxLength": 200},
                "bullets": {"type": "array", "maxItems": 12, "items": {"anyOf": [
                    {"type": "string", "maxLength": 2000},
                    {"type": "object", "properties": {"text": _TEXT, "level": {"enum": [0, 1, 2]}}}]}},
                "chart": {"type": "object", "required": ["kind", "categories", "series"], "properties": {
                    "kind": {"enum": list(pptx.CHART_KINDS)}, "title": {"type": "string"},
                    "categories": {"type": "array", "maxItems": 50, "items": {"type": "string"}},
                    "series": {"type": "array", "maxItems": 8, "items": {
                        "type": "object", "required": ["name", "values"],
                        "properties": {"name": {"type": "string"},
                                       "values": {"type": "array", "items": {"type": "number"}}}}}}},
                "notes": {"type": "string", "maxLength": 5000},
            }}},
    },
}

SCHEMAS = {"sheet": SHEET_SCHEMA, "document": DOCUMENT_SCHEMA, "slides": SLIDES_SCHEMA}


def work_input(kind: str, instructions: str, text: str | None = None, file: str | None = None) -> dict:
    """The `input` of a `work` message (task "extract") for making `kind` from the text or file."""
    if kind not in SCHEMAS:
        raise ValueError(kind)
    if (text is None) == (file is None):
        raise ValueError("give text or a file")
    schema = copy.deepcopy(SCHEMAS[kind])
    instructions = (instructions or "").strip()[:2000]
    if instructions:
        schema["description"] += " What the person asked for: " + instructions
    return {"text": text[:TEXT_MOST] if text is not None else None, "file": file, "schema": schema,
            "instructions": instructions or None}


def result_to(kind: str, data, language: str):
    """What Blu gave, built into the thing to edit: (object, problems). Raises ValueError when it is not one."""
    if not isinstance(data, dict):
        raise ValueError("Blu gave no result to build from")
    if kind == "sheet":
        wb, problems = xlsx.build(data, language)
        return wb, problems
    if kind == "document":
        doc = docmodel.from_spec(data, language)
        if not doc.blocks:
            raise ValueError("the document came back empty")
        return doc, []
    if kind == "slides":
        deck = pptx.from_spec(data, language)
        if not deck.slides:
            raise ValueError("the slides came back empty")
        return deck, []
    raise ValueError(kind)
