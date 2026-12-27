#!/usr/bin/env python3
"""Check Office files (.xlsx, .docx, .pptx) against the published Office Open XML standard, the way Microsoft
Office reads them: every XML part against the ECMA-376 (5th edition, Transitional) schemas, and the package's
structure (content types, relationships, every target present, the main part where it belongs).

    tools/ooxml_check.py FILE...          prints "ok" or each problem; exits 1 on any problem

The schemas are ECMA's own archive, fetched once into ~/.cache/blu-apps/ecma376/ and checked by its SHA-256.
For the build machines only (it needs lxml); never part of an app.
"""

from __future__ import annotations

import hashlib
import posixpath
import sys
import urllib.request
import zipfile
from pathlib import Path

from lxml import etree

ARCHIVE_URL = "https://ecma-international.org/wp-content/uploads/ECMA-376-4_5th_edition_december_2016.zip"
ARCHIVE_SHA256 = "bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd"
CACHE = Path.home() / ".cache" / "blu-apps" / "ecma376"

XML_XSD = """<?xml version="1.0"?>
<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="http://www.w3.org/XML/1998/namespace"
           xml:lang="en">
  <xs:attribute name="lang" type="xs:language"/>
  <xs:attribute name="space"><xs:simpleType><xs:restriction base="xs:NCName">
    <xs:enumeration value="default"/><xs:enumeration value="preserve"/></xs:restriction></xs:simpleType>
  </xs:attribute>
</xs:schema>
"""

# root namespace -> schema file
SCHEMAS = {
    "http://schemas.openxmlformats.org/spreadsheetml/2006/main": "sml.xsd",
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main": "wml.xsd",
    "http://schemas.openxmlformats.org/presentationml/2006/main": "pml.xsd",
    "http://schemas.openxmlformats.org/drawingml/2006/main": "dml-main.xsd",
    "http://schemas.openxmlformats.org/drawingml/2006/chart": "dml-chart.xsd",
    "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing": "dml-spreadsheetDrawing.xsd",
    "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties":
        "shared-documentPropertiesExtended.xsd",
    "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties": "shared-documentPropertiesCustom.xsd",
}
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CORE_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
OFFICE_DOCUMENT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
MAIN_TYPES = {
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
}


def schema_dir() -> Path:
    folder = CACHE / "xsd"
    if (folder / "sml.xsd").exists():
        return folder
    CACHE.mkdir(parents=True, exist_ok=True)
    archive = CACHE / "ECMA-376-4.zip"
    if not archive.exists() or hashlib.sha256(archive.read_bytes()).hexdigest() != ARCHIVE_SHA256:
        with urllib.request.urlopen(ARCHIVE_URL, timeout=120) as answer:
            data = answer.read()
        if hashlib.sha256(data).hexdigest() != ARCHIVE_SHA256:
            raise SystemExit("the ECMA-376 archive is not the one pinned here")
        archive.write_bytes(data)
    with zipfile.ZipFile(archive) as outer:
        inner = outer.read("OfficeOpenXML-XMLSchema-Transitional.zip")
    folder.mkdir(exist_ok=True)
    import io
    with zipfile.ZipFile(io.BytesIO(inner)) as schemas:
        for name in schemas.namelist():
            if name.endswith(".xsd") and "/" not in name.strip("/"):
                (folder / name).write_bytes(schemas.read(name))
    (folder / "xml.xsd").write_text(XML_XSD)
    return folder


class _Resolver(etree.Resolver):
    def __init__(self, folder: Path):
        super().__init__()
        self.folder = folder

    def resolve(self, url, pubid, context):
        name = posixpath.basename(url or "")
        if url and "XML/1998" in url or name == "xml.xsd":
            return self.resolve_filename(str(self.folder / "xml.xsd"), context)
        if (self.folder / name).exists():
            return self.resolve_filename(str(self.folder / name), context)
        return None


_compiled: dict[str, etree.XMLSchema] = {}


def schema(name: str) -> etree.XMLSchema:
    if name not in _compiled:
        folder = schema_dir()
        parser = etree.XMLParser()
        parser.resolvers.add(_Resolver(folder))
        text = (folder / name).read_bytes()
        # wml.xsd and shared-math.xsd import the xml namespace without saying where: point them at ours.
        text = text.replace(b'<xsd:import namespace="http://www.w3.org/XML/1998/namespace"/>',
                            b'<xsd:import namespace="http://www.w3.org/XML/1998/namespace" '
                            b'schemaLocation="xml.xsd"/>')
        doc = etree.fromstring(text, parser, base_url=str(folder / name))
        _compiled[name] = etree.XMLSchema(doc)
    return _compiled[name]


def check(path: Path) -> list[str]:
    problems: list[str] = []
    path = Path(path)
    try:
        archive = zipfile.ZipFile(path)
    except zipfile.BadZipFile as error:
        return [f"not a zip: {error}"]
    names = set(archive.namelist())
    if archive.testzip() is not None:
        problems.append("a damaged zip member")
    if "[Content_Types].xml" not in names:
        return problems + ["no [Content_Types].xml"]
    types = etree.fromstring(archive.read("[Content_Types].xml"))
    if types.tag != f"{{{CT_NS}}}Types":
        problems.append("[Content_Types].xml is not a Types element")
    defaults = {d.get("Extension").lower(): d.get("ContentType") for d in types.findall(f"{{{CT_NS}}}Default")}
    overrides = {o.get("PartName"): o.get("ContentType") for o in types.findall(f"{{{CT_NS}}}Override")}
    for part in overrides:
        if part.lstrip("/") not in names:
            problems.append(f"content type for a part that is not there: {part}")
    for name in sorted(names):
        if name.endswith("/") or name == "[Content_Types].xml":
            continue
        ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
        if "/" + name not in overrides and ext not in defaults:
            problems.append(f"no content type for {name}")
    # relationships: every internal target exists
    main = None
    for name in sorted(n for n in names if n.endswith(".rels")):
        rels = etree.fromstring(archive.read(name))
        if rels.tag != f"{{{REL_NS}}}Relationships":
            problems.append(f"{name}: not a Relationships element")
            continue
        source_dir = posixpath.dirname(posixpath.dirname(name))
        ids = set()
        for rel in rels.findall(f"{{{REL_NS}}}Relationship"):
            rid, target, mode = rel.get("Id"), rel.get("Target"), rel.get("TargetMode")
            if rid in ids:
                problems.append(f"{name}: relationship id {rid} twice")
            ids.add(rid)
            if mode == "External":
                continue
            resolved = target.lstrip("/") if target.startswith("/") else posixpath.normpath(
                posixpath.join(source_dir, target))
            if resolved not in names:
                problems.append(f"{name}: {rid} points at {resolved}, which is not there")
            if name == "_rels/.rels" and rel.get("Type") == OFFICE_DOCUMENT:
                main = resolved
    if main is None:
        problems.append("no officeDocument relationship in _rels/.rels")
    elif path.suffix.lower() in MAIN_TYPES and overrides.get("/" + main) != MAIN_TYPES[path.suffix.lower()]:
        problems.append(f"the main part {main} has content type {overrides.get('/' + main)}")
    # every XML part against its schema
    for name in sorted(names):
        if not (name.endswith(".xml") or name.endswith(".rels")) or name == "[Content_Types].xml":
            continue
        try:
            doc = etree.fromstring(archive.read(name))
        except etree.XMLSyntaxError as error:
            problems.append(f"{name}: not well-formed XML: {error}")
            continue
        ns = etree.QName(doc).namespace
        if name.endswith(".rels"):
            continue
        if ns == CORE_NS:
            continue  # Dublin Core: checked by the readers in the tests
        xsd = SCHEMAS.get(ns)
        if xsd is None:
            problems.append(f"{name}: no schema known for {ns}")
            continue
        s = schema(xsd)
        if not s.validate(doc):
            for error in list(s.error_log)[:8]:
                problems.append(f"{name}:{error.line}: {error.message}")
    return problems


def main() -> int:
    bad = 0
    for arg in sys.argv[1:]:
        problems = check(Path(arg))
        if problems:
            bad += 1
            print(f"{arg}: {len(problems)} problem(s)")
            for p in problems:
                print("   ", p)
        else:
            print(f"{arg}: ok")
    return 1 if bad else 0


if __name__ == "__main__":
    raise SystemExit(main())
