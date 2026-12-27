"""What .docx and .pptx share: the zip package, content types, relationships, document properties, pictures.

Standard library only (Blu AOS has no lxml and no Pillow): XML is written as text, with every value escaped, and
read with xml.etree. Every part is written in the order and form the ECMA-376 schemas give, so Microsoft Office opens
the file without asking to repair it (tools/ooxml_check.py checks this on every release).
"""

from __future__ import annotations

import datetime as _dt
import io
import re
import struct
import zipfile
from dataclasses import dataclass
from xml.sax.saxutils import escape, quoteattr

NS = {
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "xsi": "http://www.w3.org/2001/XMLSchema-instance",
    "ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
}
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_TYPES = {
    "officeDocument": f"{REL}/officeDocument",
    "core": "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
    "app": f"{REL}/extended-properties",
    "styles": f"{REL}/styles",
    "numbering": f"{REL}/numbering",
    "settings": f"{REL}/settings",
    "fontTable": f"{REL}/fontTable",
    "footer": f"{REL}/footer",
    "header": f"{REL}/header",
    "image": f"{REL}/image",
    "hyperlink": f"{REL}/hyperlink",
    "theme": f"{REL}/theme",
    "chart": f"{REL}/chart",
    "package": f"{REL}/package",
    "slide": f"{REL}/slide",
    "slideLayout": f"{REL}/slideLayout",
    "slideMaster": f"{REL}/slideMaster",
    "presProps": f"{REL}/presProps",
    "viewProps": f"{REL}/viewProps",
    "tableStyles": f"{REL}/tableStyles",
    "notesSlide": f"{REL}/notesSlide",
}
EMU_PER_INCH = 914400
EMU_PER_PX = 9525          # at 96 dpi
EMU_PER_CM = 360000


def x(text) -> str:
    """Text for an XML element: escaped, and without the control characters XML 1.0 does not allow."""
    return escape(clean(text))


def attr(text) -> str:
    """A quoted attribute value."""
    return quoteattr(clean(text))


_BAD_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")


def clean(text) -> str:
    return _BAD_XML.sub("", "" if text is None else str(text))


class Package:
    """Parts of an Office file, written as a zip in a fixed order with a fixed time (same input, same bytes)."""

    def __init__(self):
        self.parts: dict[str, bytes] = {}
        self.overrides: dict[str, str] = {}
        self.defaults = {"rels": "application/vnd.openxmlformats-package.relationships+xml",
                         "xml": "application/xml"}
        self.rels: dict[str, list[tuple[str, str, str, str | None]]] = {}

    def add(self, name: str, data: bytes | str, content_type: str | None = None) -> None:
        self.parts[name] = data.encode("utf-8") if isinstance(data, str) else data
        if content_type:
            self.overrides["/" + name] = content_type

    def default(self, extension: str, content_type: str) -> None:
        self.defaults[extension.lower()] = content_type

    def relate(self, source: str, kind: str, target: str, external: bool = False) -> str:
        """A relationship from part `source` ("" for the package) to `target` (relative to the source's folder,
        or a URL when external). Returns its id."""
        rels = self.rels.setdefault(source, [])
        rid = f"rId{len(rels) + 1}"
        rels.append((rid, REL_TYPES.get(kind, kind), target, "External" if external else None))
        return rid

    def _rels_name(self, source: str) -> str:
        if not source:
            return "_rels/.rels"
        folder, _, name = source.rpartition("/")
        return f"{folder}/_rels/{name}.rels" if folder else f"_rels/{name}.rels"

    def to_bytes(self) -> bytes:
        files: dict[str, bytes] = {}
        types = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                 f'<Types xmlns="{NS["ct"]}">']
        for ext, ctype in sorted(self.defaults.items()):
            types.append(f'<Default Extension={attr(ext)} ContentType={attr(ctype)}/>')
        for part, ctype in sorted(self.overrides.items()):
            types.append(f'<Override PartName={attr(part)} ContentType={attr(ctype)}/>')
        types.append("</Types>")
        files["[Content_Types].xml"] = "".join(types).encode("utf-8")
        for source, rels in self.rels.items():
            out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                   f'<Relationships xmlns="{NS["rel"]}">']
            for rid, kind, target, mode in rels:
                extra = f' TargetMode="{mode}"' if mode else ""
                out.append(f'<Relationship Id="{rid}" Type={attr(kind)} Target={attr(target)}{extra}/>')
            out.append("</Relationships>")
            files[self._rels_name(source)] = "".join(out).encode("utf-8")
        files.update(self.parts)
        order = ["[Content_Types].xml", "_rels/.rels"] + sorted(n for n in files if n not in (
            "[Content_Types].xml", "_rels/.rels"))
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
            for name in order:
                info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
                info.compress_type = zipfile.ZIP_STORED if name.startswith(("word/media/", "ppt/media/")) and \
                    name.lower().endswith((".png", ".jpg", ".jpeg", ".gif")) else zipfile.ZIP_DEFLATED
                info.external_attr = 0o644 << 16
                archive.writestr(info, files[name])
        return buffer.getvalue()


def core_xml(title: str, creator: str, modified: _dt.datetime | None = None, language: str = "en") -> str:
    when = (modified or _dt.datetime.now(_dt.timezone.utc)).astimezone(_dt.timezone.utc).strftime(
        "%Y-%m-%dT%H:%M:%SZ")
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<cp:coreProperties xmlns:cp="{NS["cp"]}" xmlns:dc="{NS["dc"]}" xmlns:dcterms="{NS["dcterms"]}" '
            f'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="{NS["xsi"]}">'
            f"<dc:title>{x(title)}</dc:title><dc:creator>{x(creator)}</dc:creator>"
            f"<cp:lastModifiedBy>{x(creator)}</cp:lastModifiedBy>"
            f"<dc:language>{'bn-BD' if language == 'bn' else 'en-US'}</dc:language>"
            f'<dcterms:created xsi:type="dcterms:W3CDTF">{when}</dcterms:created>'
            f'<dcterms:modified xsi:type="dcterms:W3CDTF">{when}</dcterms:modified>'
            "</cp:coreProperties>")


def app_xml(application: str = "Blu Docs", extra: str = "") -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<Properties xmlns="{NS["ep"]}" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            f"{extra}<Application>{x(application)}</Application><AppVersion>1.0000</AppVersion></Properties>")


def add_properties(package: Package, title: str, language: str, modified=None) -> None:
    package.add("docProps/core.xml", core_xml(title, "Blu Docs", modified, language),
                "application/vnd.openxmlformats-package.core-properties+xml")
    package.add("docProps/app.xml", app_xml(),
                "application/vnd.openxmlformats-officedocument.extended-properties+xml")
    package.relate("", "core", "docProps/core.xml")
    package.relate("", "app", "docProps/app.xml")


# --- pictures ------------------------------------------------------------------------------------------------------------

@dataclass
class Picture:
    data: bytes
    ext: str           # "png", "jpeg", "gif"
    width: int         # pixels
    height: int
    alt: str = ""

    @property
    def content_type(self) -> str:
        return {"png": "image/png", "jpeg": "image/jpeg", "gif": "image/gif"}[self.ext]


def picture(data: bytes, alt: str = "") -> Picture:
    """A picture's kind and size in pixels from its own header (PNG, JPEG, GIF); ValueError for anything else."""
    if data[:8] == b"\x89PNG\r\n\x1a\n" and data[12:16] == b"IHDR":
        width, height = struct.unpack(">II", data[16:24])
        return Picture(data, "png", width, height, alt)
    if data[:6] in (b"GIF87a", b"GIF89a"):
        width, height = struct.unpack("<HH", data[6:10])
        return Picture(data, "gif", width, height, alt)
    if data[:2] == b"\xff\xd8":
        pos = 2
        while pos + 4 <= len(data):
            if data[pos] != 0xFF:
                pos += 1
                continue
            marker = data[pos + 1]
            if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
                pos += 2
                continue
            length = struct.unpack(">H", data[pos + 2:pos + 4])[0]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                height, width = struct.unpack(">HH", data[pos + 5:pos + 9])
                return Picture(data, "jpeg", width, height, alt)
            pos += 2 + length
        raise ValueError("a JPEG without its size")
    raise ValueError("not a PNG, JPEG or GIF picture")


def fit(width_px: int, height_px: int, most_w_emu: int, most_h_emu: int) -> tuple[int, int]:
    """The picture's size in EMU at 96 dpi, made smaller (never larger) to fit, keeping its shape."""
    w, h = max(1, width_px) * EMU_PER_PX, max(1, height_px) * EMU_PER_PX
    scale = min(1.0, most_w_emu / w, most_h_emu / h)
    return int(w * scale), int(h * scale)


def has_bangla(text: str) -> bool:
    return any("ঀ" <= ch <= "৿" for ch in text or "")
