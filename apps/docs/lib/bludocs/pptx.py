"""Slides: .pptx files written and read with the standard library (python-pptx needs lxml and Pillow, which Blu AOS
does not have).

  Deck(title, language, slides)   Slide(layout, title, subtitle, bullets, picture, chart, notes)
  Chart(kind, title, categories, series)  kind: column, bar, line, pie; series: [(name, [numbers])]

  to_bytes(deck)   a 16:9 .pptx with its own theme, slide master and three layouts (Title Slide, Title and
                   Content, Title Only); title slides, title-and-content slides with bulleted points in levels,
                   pictures, and real charts (PowerPoint's own: the data is in an embedded workbook, so "Edit Data"
                   works)
  read(data)       a Deck from a .pptx (ours or anyone's): titles, subtitles, points with their levels, the first
                   picture, the first chart (from its cached values)

A slides spec (what Blu's work gives, JSON):
  {"title": "...", "subtitle": "...", "slides": [
     {"title": "...", "bullets": ["...", {"text": "...", "level": 1}],
      "chart": {"kind": "column", "title": "...", "categories": ["Q1", "Q2"],
                "series": [{"name": "Sales", "values": [10, 12]}]},
      "notes": "..."}]}
"""

from __future__ import annotations

import datetime as _dt
import io
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field

from . import ooxml
from .ooxml import Picture, attr, x

P, A, R, C = ooxml.NS["p"], ooxml.NS["a"], ooxml.NS["r"], ooxml.NS["c"]
SLIDE_W, SLIDE_H = 12192000, 6858000      # 16:9, 13.333 x 7.5 inches
MAIN_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
_NS = f'xmlns:a="{A}" xmlns:r="{R}" xmlns:p="{P}"'
LATIN, BANGLA = "Calibri", "Nirmala UI"
COLORS = {"dk1": "000000", "lt1": "FFFFFF", "dk2": "1F3864", "lt2": "E7E6E6", "accent1": "1F4E79",
          "accent2": "2E75B6", "accent3": "F4B183", "accent4": "70AD47", "accent5": "FFC000", "accent6": "5B9BD5",
          "hlink": "0563C1", "folHlink": "954F72"}
CHART_KINDS = ("column", "bar", "line", "pie")
LIMITS = {"slides": 100, "bullets": 12, "text": 2000, "categories": 50, "series": 8}


@dataclass
class Chart:
    kind: str = "column"
    title: str = ""
    categories: list[str] = field(default_factory=list)
    series: list[tuple[str, list[float]]] = field(default_factory=list)


@dataclass
class Slide:
    layout: str = "content"            # "title", "content", "title-only"
    title: str = ""
    subtitle: str = ""
    bullets: list[tuple[str, int]] = field(default_factory=list)
    picture: Picture | None = None
    chart: Chart | None = None
    notes: str = ""


@dataclass
class Deck:
    title: str = ""
    language: str = "en"
    slides: list[Slide] = field(default_factory=list)


# --- from a spec -----------------------------------------------------------------------------------------------------

def _s(value, most=LIMITS["text"]) -> str:
    return ("" if value is None else str(value)).strip()[:most]


def _number(value) -> float | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).translate(str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")).replace(",", "").replace("৳", "")
    try:
        return float(text.strip().rstrip("%"))
    except ValueError:
        return None


def chart_from_spec(spec) -> Chart | None:
    if not isinstance(spec, dict):
        return None
    categories = [_s(c, 100) for c in (spec.get("categories") or [])][:LIMITS["categories"]]
    series = []
    for one in (spec.get("series") or [])[:LIMITS["series"]]:
        if not isinstance(one, dict):
            continue
        values = [(_number(v) or 0.0) for v in (one.get("values") or [])][:len(categories) or LIMITS["categories"]]
        if values:
            series.append((_s(one.get("name"), 100) or f"Series {len(series) + 1}", values))
    if not series:
        return None
    if not categories:
        categories = [str(i + 1) for i in range(len(series[0][1]))]
    kind = spec.get("kind") if spec.get("kind") in CHART_KINDS else "column"
    if kind == "pie":
        series = series[:1]
    return Chart(kind, _s(spec.get("title"), 200), categories, series)


def from_spec(spec: dict, language: str = "en") -> Deck:
    if not isinstance(spec, dict):
        raise ValueError("not slides")
    deck = Deck(_s(spec.get("title"), 200), language)
    if deck.title:
        deck.slides.append(Slide("title", deck.title, _s(spec.get("subtitle"), 300)))
    for one in (spec.get("slides") or [])[:LIMITS["slides"]]:
        if not isinstance(one, dict):
            continue
        bullets = []
        for b in (one.get("bullets") or [])[:LIMITS["bullets"]]:
            if isinstance(b, dict):
                level = b.get("level") if b.get("level") in (0, 1, 2) else 0
                text = _s(b.get("text"))
            else:
                level, text = 0, _s(b)
            if text:
                bullets.append((text, level))
        chart = chart_from_spec(one.get("chart"))
        layout = "title" if one.get("layout") == "title" else ("content" if bullets or chart else "title-only")
        deck.slides.append(Slide(layout, _s(one.get("title"), 200), _s(one.get("subtitle"), 300), bullets,
                                 None, chart, _s(one.get("notes"), 5000)))
    return deck


# --- writing: the fixed parts ----------------------------------------------------------------------------------------

def _font_tags() -> str:
    return f'<a:latin typeface="{LATIN}"/><a:ea typeface=""/><a:cs typeface="{BANGLA}"/>'


def theme_xml() -> str:
    colors = "".join(
        f'<a:{name}>' + (f'<a:sysClr val="{"windowText" if name == "dk1" else "window"}" lastClr="{value}"/>'
                         if name in ("dk1", "lt1") else f'<a:srgbClr val="{value}"/>') + f"</a:{name}>"
        for name, value in COLORS.items())

    def solid(mods=""):
        return f'<a:solidFill><a:schemeClr val="phClr">{mods}</a:schemeClr></a:solidFill>'

    def line(width):
        return (f'<a:ln w="{width}" cap="flat" cmpd="sng" algn="ctr">{solid()}<a:prstDash val="solid"/>'
                '<a:miter lim="800000"/></a:ln>')
    effect = "<a:effectStyle><a:effectLst/></a:effectStyle>"
    return (_HEAD + f'<a:theme xmlns:a="{A}" name="Blu"><a:themeElements>'
            f'<a:clrScheme name="Blu">{colors}</a:clrScheme>'
            '<a:fontScheme name="Blu">'
            f'<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface="{BANGLA}"/>'
            '</a:majorFont>'
            f'<a:minorFont>{_font_tags()}</a:minorFont></a:fontScheme>'
            '<a:fmtScheme name="Blu">'
            f'<a:fillStyleLst>{solid()}{solid("<a:tint val=\"50000\"/>")}{solid("<a:shade val=\"80000\"/>")}'
            '</a:fillStyleLst>'
            f'<a:lnStyleLst>{line(6350)}{line(12700)}{line(19050)}</a:lnStyleLst>'
            f'<a:effectStyleLst>{effect}{effect}{effect}</a:effectStyleLst>'
            f'<a:bgFillStyleLst>{solid()}{solid("<a:tint val=\"95000\"/>")}{solid("<a:shade val=\"90000\"/>")}'
            '</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/>'
            "</a:theme>")


def _level_styles(sizes: list[int], bullet: bool, color: str = "tx1") -> str:
    out = []
    for i, size in enumerate(sizes):
        indent = 228600 + 457200 * i
        char = ["•", "–", "•"][i % 3] if bullet else None
        bullet_xml = (f'<a:buFont typeface="Arial"/><a:buChar char="{char}"/>' if char else "<a:buNone/>")
        mar = f' marL="{indent}" indent="-228600"' if bullet else ' marL="0" indent="0"'
        out.append(f'<a:lvl{i + 1}pPr{mar} algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" '
                   'hangingPunct="1"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc>'
                   '<a:spcBef><a:spcPts val="600"/></a:spcBef>'
                   f'{bullet_xml}<a:defRPr sz="{size}" kern="1200"><a:solidFill><a:schemeClr val="{color}"/>'
                   '</a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/>'
                   "</a:defRPr></a:lvl" + f"{i + 1}pPr>")
    return "".join(out)


def _sp(id_: int, name: str, ph: str, x0: int, y0: int, w: int, h: int, idx: int | None = None,
        body: str = "", anchor: str = "", lst: str = "<a:lstStyle/>") -> str:
    ph_attrs = (f' type="{ph}"' if ph and ph != "obj" else "") + (f' idx="{idx}"' if idx is not None else "")
    body_pr = f'<a:bodyPr{anchor}/>' if anchor else "<a:bodyPr/>"
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{id_}" name={attr(name)}/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            f'<p:nvPr><p:ph{ph_attrs}/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x0}" y="{y0}"/>'
            f'<a:ext cx="{w}" cy="{h}"/></a:xfrm></p:spPr>'
            f'<p:txBody>{body_pr}{lst}{body or "<a:p><a:endParaRPr lang=\"en-US\"/></a:p>"}</p:txBody></p:sp>')


_GROUP = ('<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>'
          '<a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm>'
          "</p:grpSpPr>")
MARGIN_X, TITLE_Y, TITLE_H = 838200, 365125, 1325563
BODY_Y = 1825625
BODY_W, BODY_H = SLIDE_W - 2 * MARGIN_X, 4351338
BAR_H = 228600


def master_xml() -> str:
    accent_bar = ('<p:sp><p:nvSpPr><p:cNvPr id="7" name="Blu bar"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>'
                  f'<p:spPr><a:xfrm><a:off x="0" y="{SLIDE_H - BAR_H}"/><a:ext cx="{SLIDE_W}" cy="{BAR_H}"/></a:xfrm>'
                  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/>'
                  '</a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>')
    slide_number = (f'<p:sp><p:nvSpPr><p:cNvPr id="6" name="Slide Number"/><p:cNvSpPr><a:spLocks noGrp="1"/>'
                    '</p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="4"/></p:nvPr></p:nvSpPr>'
                    f'<p:spPr><a:xfrm><a:off x="{SLIDE_W - MARGIN_X - 2743200}" y="{SLIDE_H - BAR_H - 457200}"/>'
                    '<a:ext cx="2743200" cy="365125"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                    '</p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" '
                    'rtlCol="0" anchor="ctr"/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"><a:solidFill>'
                    '<a:schemeClr val="tx1"><a:tint val="75000"/></a:schemeClr></a:solidFill></a:defRPr></a:lvl1pPr>'
                    '</a:lstStyle><a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">'
                    '<a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>')
    tree = (_GROUP
            + _sp(2, "Title Placeholder 1", "title", MARGIN_X, TITLE_Y, BODY_W, TITLE_H, anchor=' anchor="ctr"')
            + _sp(3, "Text Placeholder 2", "body", MARGIN_X, BODY_Y, BODY_W, BODY_H, idx=1)
            + slide_number + accent_bar)
    title_style = ('<a:lvl1pPr algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
                   '<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/>'
                   '<a:defRPr sz="4000" b="1" kern="1200"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'
                   '<a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr>'
                   "</a:lvl1pPr>")
    return (_HEAD + f'<p:sldMaster {_NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef>'
            f"</p:bg><p:spTree>{tree}</p:spTree></p:cSld>"
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
            'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" '
            'folHlink="folHlink"/>'
            '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/>'
            '<p:sldLayoutId id="2147483651" r:id="rId3"/></p:sldLayoutIdLst>'
            f'<p:txStyles><p:titleStyle>{title_style}</p:titleStyle>'
            f'<p:bodyStyle>{_level_styles([2400, 2000, 1800], True)}</p:bodyStyle>'
            f'<p:otherStyle>{_level_styles([1800, 1600, 1400], False)}</p:otherStyle></p:txStyles></p:sldMaster>')


LAYOUTS = {   # file number, type, name
    "title": (1, "title", "Title Slide"),
    "content": (2, "obj", "Title and Content"),
    "title-only": (3, "titleOnly", "Title Only"),
}


def layout_xml(key: str) -> str:
    _n, kind, name = LAYOUTS[key]
    if key == "title":
        subtitle_style = ('<a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/><a:defRPr sz="2400">'
                          '<a:solidFill><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/>'
                          '</a:schemeClr></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>')
        shapes = (_sp(2, "Title 1", "ctrTitle", 1524000, 1600200, 9144000, 2387600, anchor=' anchor="b"',
                      lst='<a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="5400"/></a:lvl1pPr></a:lstStyle>')
                  + _sp(3, "Subtitle 2", "subTitle", 1524000, 4079875, 9144000, 1655762, idx=1, lst=subtitle_style))
    elif key == "content":
        shapes = (_sp(2, "Title 1", "title", MARGIN_X, TITLE_Y, BODY_W, TITLE_H)
                  + _sp(3, "Content Placeholder 2", "obj", MARGIN_X, BODY_Y, BODY_W, BODY_H, idx=1))
    else:
        shapes = _sp(2, "Title 1", "title", MARGIN_X, TITLE_Y, BODY_W, TITLE_H)
    return (_HEAD + f'<p:sldLayout {_NS} type="{kind}" preserve="1"><p:cSld name={attr(name)}><p:spTree>'
            f"{_GROUP}{shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>")


def presentation_xml(slide_rids: list[str]) -> str:
    ids = "".join(f'<p:sldId id="{256 + i}" r:id="{rid}"/>' for i, rid in enumerate(slide_rids))
    return (_HEAD + f'<p:presentation {_NS} saveSubsetFonts="1">'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            + (f"<p:sldIdLst>{ids}</p:sldIdLst>" if ids else "")
            + f'<p:sldSz cx="{SLIDE_W}" cy="{SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/>'
            f'<p:defaultTextStyle>{_level_styles([1800] * 3, False)}</p:defaultTextStyle></p:presentation>')


# --- writing: slides -------------------------------------------------------------------------------------------------

def _runs_xml(text: str, size: int | None = None, bold: bool = False, language: str = "en") -> str:
    lang = "bn-BD" if ooxml.has_bangla(text) else ("bn-BD" if language == "bn" else "en-US")
    size_attr = f' sz="{size}"' if size else ""
    bold_attr = ' b="1"' if bold else ""
    pieces = []
    for i, line in enumerate(ooxml.clean(text).split("\n")):
        if i:
            pieces.append(f'<a:br><a:rPr lang="{lang}"{size_attr}/></a:br>')
        if line:
            pieces.append(f'<a:r><a:rPr lang="{lang}"{size_attr}{bold_attr} dirty="0"/><a:t>{x(line)}</a:t></a:r>')
    return "".join(pieces)


def _text_body(paragraphs: list[tuple[str, int]], language: str, anchor: str = "", fit: bool = False) -> str:
    body_pr = "<a:bodyPr" + anchor + (">" + "<a:normAutofit/></a:bodyPr>" if fit else "/>")
    if not paragraphs:
        return f'<p:txBody>{body_pr}<a:lstStyle/><a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p></p:txBody>'
    out = []
    for text, level in paragraphs:
        ppr = f'<a:pPr lvl="{level}"/>' if level else ""
        out.append(f"<a:p>{ppr}{_runs_xml(text, language=language)}</a:p>")
    return f"<p:txBody>{body_pr}<a:lstStyle/>{''.join(out)}</p:txBody>"


def _placeholder(id_: int, name: str, ph: str, paragraphs, language, idx=None, xfrm: tuple | None = None,
                 fit=False) -> str:
    ph_attrs = (f' type="{ph}"' if ph != "obj" else "") + (f' idx="{idx}"' if idx is not None else "")
    sppr = (f'<p:spPr><a:xfrm><a:off x="{xfrm[0]}" y="{xfrm[1]}"/><a:ext cx="{xfrm[2]}" cy="{xfrm[3]}"/></a:xfrm>'
            "</p:spPr>") if xfrm else "<p:spPr/>"
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{id_}" name={attr(name)}/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            f"<p:nvPr><p:ph{ph_attrs}/></p:nvPr></p:nvSpPr>{sppr}{_text_body(paragraphs, language, fit=fit)}</p:sp>")


def _picture_xml(id_: int, rid: str, pic: Picture, box: tuple[int, int, int, int]) -> str:
    bx, by, bw, bh = box
    cx, cy = ooxml.fit(pic.width, pic.height, bw, bh)
    if cx < bw and cy < bh:   # small pictures are shown larger, up to the box, keeping their shape
        scale = min(bw / cx, bh / cy)
        cx, cy = int(cx * scale), int(cy * scale)
    ox, oy = bx + (bw - cx) // 2, by + (bh - cy) // 2
    return (f'<p:pic><p:nvPicPr><p:cNvPr id="{id_}" name="Picture {id_}" descr={attr(pic.alt)}/>'
            '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr><a:xfrm><a:off x="{ox}" y="{oy}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


def _chart_frame_xml(id_: int, rid: str, box: tuple[int, int, int, int]) -> str:
    bx, by, bw, bh = box
    return (f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{id_}" name="Chart {id_}"/><p:cNvGraphicFramePr>'
            '<a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{bx}" y="{by}"/><a:ext cx="{bw}" cy="{bh}"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            f'<c:chart xmlns:c="{C}" r:id="{rid}"/></a:graphicData></a:graphic></p:graphicFrame>')


def _col(n: int) -> str:
    out = ""
    while n:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def _num(value: float) -> str:
    return str(int(value)) if float(value).is_integer() and abs(value) < 1e15 else repr(float(value))


def chart_xml(chart: Chart, language: str) -> str:
    n = len(chart.categories)
    lang = "bn-BD" if language == "bn" else "en-US"
    palette = ["1F4E79", "2E75B6", "70AD47", "FFC000", "5B9BD5", "F4B183", "A5A5A5", "264478"]
    series_xml = []
    for i, (name, values) in enumerate(chart.series):
        col = _col(i + 2)
        cats = "".join(f'<c:pt idx="{j}"><c:v>{x(c)}</c:v></c:pt>' for j, c in enumerate(chart.categories))
        vals = "".join(f'<c:pt idx="{j}"><c:v>{_num(v)}</c:v></c:pt>' for j, v in enumerate(values[:n]))
        if chart.kind == "pie":
            points = "".join(f'<c:dPt><c:idx val="{j}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr '
                             f'val="{palette[j % len(palette)]}"/></a:solidFill><a:ln w="19050"><a:solidFill>'
                             '<a:schemeClr val="lt1"/></a:solidFill></a:ln></c:spPr></c:dPt>' for j in range(n))
            look = points
        elif chart.kind == "line":
            look = (f'<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="{palette[i % 8]}"/>'
                    '</a:solidFill><a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/>'
                    "</c:marker>")
        else:
            look = (f'<c:spPr><a:solidFill><a:srgbClr val="{palette[i % 8]}"/></a:solidFill></c:spPr>'
                    '<c:invertIfNegative val="0"/>')
        # order in CT_*Ser: idx, order, tx, spPr, (invertIfNegative | marker | dPt), cat, val, (smooth)
        series_xml.append(
            f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx><c:strRef><c:f>Sheet1!${col}$1</c:f><c:strCache>'
            f'<c:ptCount val="1"/><c:pt idx="0"><c:v>{x(name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
            f"{look}"
            f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${n + 1}</c:f><c:strCache><c:ptCount val="{n}"/>{cats}'
            '</c:strCache></c:strRef></c:cat>'
            f'<c:val><c:numRef><c:f>Sheet1!${col}$2:${col}${n + 1}</c:f><c:numCache><c:formatCode>General'
            f'</c:formatCode><c:ptCount val="{n}"/>{vals}</c:numCache></c:numRef></c:val>'
            + ('<c:smooth val="0"/>' if chart.kind == "line" else "") + "</c:ser>")
    series = "".join(series_xml)
    axes_ids = '<c:axId val="500000001"/><c:axId val="500000002"/>'
    text_props = ('<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200"><a:solidFill><a:srgbClr '
                  'val="404040"/></a:solidFill><a:latin typeface="Calibri"/><a:cs typeface="Nirmala UI"/></a:defRPr>'
                  '</a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>')
    if chart.kind == "pie":
        plot = (f'<c:pieChart><c:varyColors val="1"/>{series}<c:dLbls><c:numFmt formatCode="0%" '
                'sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:showLegendKey val="0"/>'
                '<c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/>'
                '<c:showBubbleSize val="0"/><c:showLeaderLines val="1"/></c:dLbls><c:firstSliceAng val="0"/>'
                "</c:pieChart>")
        axes = ""
    else:
        if chart.kind == "line":
            plot = (f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{series}'
                    f'<c:marker val="1"/>{axes_ids}</c:lineChart>')
        else:
            direction = "bar" if chart.kind == "bar" else "col"
            plot = (f'<c:barChart><c:barDir val="{direction}"/><c:grouping val="clustered"/><c:varyColors val="0"/>'
                    f'{series}<c:gapWidth val="80"/><c:overlap val="-10"/>{axes_ids}</c:barChart>')
        cat_pos, val_pos = ("l", "b") if chart.kind == "bar" else ("b", "l")
        gridlines = '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill>' \
                    "</a:ln></c:spPr></c:majorGridlines>"
        axes = (f'<c:catAx><c:axId val="500000001"/><c:scaling><c:orientation val="'
                f'{"maxMin" if chart.kind == "bar" else "minMax"}"/></c:scaling><c:delete val="0"/>'
                f'<c:axPos val="{cat_pos}"/><c:numFmt formatCode="General" sourceLinked="1"/>'
                '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
                '<c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/>'
                '<c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
                f'<c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
                f'<c:delete val="0"/><c:axPos val="{val_pos}"/>{gridlines}'
                '<c:numFmt formatCode="#,##0" sourceLinked="0"/><c:majorTickMark val="none"/>'
                '<c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000001"/>'
                '<c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>')
    title = ""
    if chart.title:
        title = (f'<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1600" b="1"/></a:pPr>'
                 f'{_runs_xml(chart.title, size=1600, bold=True, language=language)}</a:p></c:rich></c:tx>'
                 '<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>')
    else:
        title = '<c:autoTitleDeleted val="1"/>'
    legend = ('<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'
              if chart.kind == "pie" or len(chart.series) > 1 else "")
    return (_HEAD + f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}" xmlns:r="{R}"><c:date1904 val="0"/>'
            f'<c:lang val="{lang}"/><c:roundedCorners val="0"/>'
            f"<c:chart>{title}<c:plotArea><c:layout/>{plot}{axes}</c:plotArea>{legend}"
            '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
            f'{text_props}<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>')


def chart_workbook(chart: Chart) -> bytes:
    """The chart's data as the small workbook PowerPoint opens for "Edit Data"."""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append([""] + [name for name, _ in chart.series])
    for j, category in enumerate(chart.categories):
        ws.append([category] + [values[j] if j < len(values) else None for _, values in chart.series])
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


class _Writer:
    def __init__(self, deck: Deck):
        self.deck = deck
        self.pkg = ooxml.Package()
        self.media = 0
        self.charts = 0

    def slide_xml(self, number: int, slide: Slide) -> str:
        part = f"ppt/slides/slide{number}.xml"
        layout_n = LAYOUTS[slide.layout][0]
        self.pkg.relate(part, "slideLayout", f"../slideLayouts/slideLayout{layout_n}.xml")
        lang = self.deck.language
        shapes = []
        if slide.layout == "title":
            shapes.append(_placeholder(2, "Title 1", "ctrTitle", [(slide.title, 0)] if slide.title else [], lang))
            shapes.append(_placeholder(3, "Subtitle 2", "subTitle", [(slide.subtitle, 0)] if slide.subtitle else [],
                                       lang, idx=1))
        else:
            shapes.append(_placeholder(2, "Title 1", "title", [(slide.title, 0)] if slide.title else [], lang))
            visual = slide.picture is not None or slide.chart is not None
            if slide.layout == "content":
                box = None
                if visual and slide.bullets:
                    half = (BODY_W - 304800) // 2
                    box = (MARGIN_X, BODY_Y, half, BODY_H)
                    visual_box = (MARGIN_X + half + 304800, BODY_Y, half, BODY_H)
                else:
                    visual_box = (MARGIN_X, BODY_Y, BODY_W, BODY_H)
                if slide.bullets or not visual:
                    shapes.append(_placeholder(3, "Content Placeholder 2", "obj", slide.bullets, lang, idx=1,
                                               xfrm=box, fit=True))
            else:
                visual_box = (MARGIN_X, BODY_Y, BODY_W, BODY_H)
            next_id = 4
            if slide.picture is not None:
                self.media += 1
                ext = slide.picture.ext
                name = f"image{self.media}.{ext}"
                self.pkg.add(f"ppt/media/{name}", slide.picture.data)
                self.pkg.default(ext, slide.picture.content_type)
                rid = self.pkg.relate(part, "image", f"../media/{name}")
                pic_box = visual_box
                if slide.chart is not None:
                    pic_box = (visual_box[0], visual_box[1], visual_box[2], visual_box[3] // 2 - 76200)
                shapes.append(_picture_xml(next_id, rid, slide.picture, pic_box))
                next_id += 1
                if slide.chart is not None:
                    visual_box = (visual_box[0], visual_box[1] + visual_box[3] // 2 + 76200, visual_box[2],
                                  visual_box[3] // 2 - 76200)
            if slide.chart is not None:
                self.charts += 1
                chart_part = f"ppt/charts/chart{self.charts}.xml"
                self.pkg.add(chart_part, chart_xml(slide.chart, lang),
                             "application/vnd.openxmlformats-officedocument.drawingml.chart+xml")
                book = f"ppt/embeddings/Microsoft_Excel_Worksheet{self.charts}.xlsx"
                self.pkg.add(book, chart_workbook(slide.chart))
                self.pkg.default("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.pkg.relate(chart_part, "package", f"../embeddings/Microsoft_Excel_Worksheet{self.charts}.xlsx")
                rid = self.pkg.relate(part, "chart", f"../charts/chart{self.charts}.xml")
                shapes.append(_chart_frame_xml(next_id, rid, visual_box))
        return (_HEAD + f'<p:sld {_NS}><p:cSld><p:spTree>{_GROUP}{"".join(shapes)}</p:spTree></p:cSld>'
                "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>")

    def write(self, modified=None) -> bytes:
        pkg = self.pkg
        pkg.relate("", "officeDocument", "ppt/presentation.xml")
        ooxml.add_properties(pkg, self.deck.title, self.deck.language, modified)
        pres = "ppt/presentation.xml"
        pkg.relate(pres, "slideMaster", "slideMasters/slideMaster1.xml")
        slide_rids = []
        slides = self.deck.slides or [Slide("title", self.deck.title)]
        for i, slide in enumerate(slides, start=1):
            pkg.add(f"ppt/slides/slide{i}.xml", self.slide_xml(i, slide),
                    "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")
            slide_rids.append(pkg.relate(pres, "slide", f"slides/slide{i}.xml"))
        pkg.relate(pres, "presProps", "presProps.xml")
        pkg.relate(pres, "viewProps", "viewProps.xml")
        pkg.relate(pres, "theme", "theme/theme1.xml")
        pkg.relate(pres, "tableStyles", "tableStyles.xml")
        pkg.add(pres, presentation_xml(slide_rids), MAIN_TYPE)
        pkg.add("ppt/presProps.xml", _HEAD + f"<p:presentationPr {_NS}/>",
                "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml")
        pkg.add("ppt/viewProps.xml", _HEAD + f'<p:viewPr {_NS}><p:normalViewPr><p:restoredLeft sz="15620"/>'
                '<p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>',
                "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml")
        pkg.add("ppt/tableStyles.xml", _HEAD + f'<a:tblStyleLst xmlns:a="{A}" '
                'def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>',
                "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml")
        pkg.add("ppt/theme/theme1.xml", theme_xml(), "application/vnd.openxmlformats-officedocument.theme+xml")
        master = "ppt/slideMasters/slideMaster1.xml"
        for key, (n, _kind, _name) in LAYOUTS.items():
            layout = f"ppt/slideLayouts/slideLayout{n}.xml"
            pkg.relate(master, "slideLayout", f"../slideLayouts/slideLayout{n}.xml")
            pkg.add(layout, layout_xml(key),
                    "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml")
            pkg.relate(layout, "slideMaster", "../slideMasters/slideMaster1.xml")
        pkg.relate(master, "theme", "../theme/theme1.xml")
        pkg.add(master, master_xml(),
                "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml")
        return pkg.to_bytes()


def to_bytes(deck: Deck, modified: _dt.datetime | None = None) -> bytes:
    return _Writer(deck).write(modified)


def save(deck: Deck, path, modified=None) -> None:
    from pathlib import Path
    path = Path(path)
    part = path.with_name(path.name + ".part")
    part.write_bytes(to_bytes(deck, modified))
    part.replace(path)


# --- reading ---------------------------------------------------------------------------------------------------------

def _q(tag: str) -> str:
    prefix, _, name = tag.partition(":")
    return f"{{{ooxml.NS[prefix]}}}{name}"


class _Reader:
    def __init__(self, data: bytes):
        self.archive = zipfile.ZipFile(io.BytesIO(data))
        self.names = set(self.archive.namelist())

    def rels(self, part: str) -> dict[str, tuple[str, str]]:
        folder, _, name = part.rpartition("/")
        path = f"{folder}/_rels/{name}.rels"
        out = {}
        if path in self.names:
            for rel in ET.fromstring(self.archive.read(path)):
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target")
                target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(
                    posixpath.join(folder, target))
                out[rel.get("Id")] = (rel.get("Type", "").rsplit("/", 1)[-1], target)
        return out

    @staticmethod
    def paragraphs(tx_body) -> list[tuple[str, int]]:
        out = []
        for p in tx_body.findall(_q("a:p")):
            ppr = p.find(_q("a:pPr"))
            level = int(ppr.get("lvl", "0")) if ppr is not None else 0
            text = []
            for child in p:
                if child.tag in (_q("a:r"), _q("a:fld")):
                    t = child.find(_q("a:t"))
                    text.append(t.text or "" if t is not None else "")
                elif child.tag == _q("a:br"):
                    text.append("\n")
            joined = "".join(text)
            if joined.strip():
                out.append((joined, min(level, 2)))
        return out

    def chart(self, part: str) -> Chart | None:
        if part not in self.names:
            return None
        root = ET.fromstring(self.archive.read(part))
        plot = root.find(f"{_q('c:chart')}/{_q('c:plotArea')}")
        if plot is None:
            return None
        kind, group = None, None
        for tag, name in (("c:barChart", "column"), ("c:bar3DChart", "column"), ("c:lineChart", "line"),
                          ("c:line3DChart", "line"), ("c:pieChart", "pie"), ("c:pie3DChart", "pie"),
                          ("c:doughnutChart", "pie"), ("c:areaChart", "line")):
            group = plot.find(_q(tag))
            if group is not None:
                kind = name
                break
        if group is None:
            return None
        direction = group.find(_q("c:barDir"))
        if direction is not None and direction.get("val") == "bar":
            kind = "bar"
        categories: list[str] = []
        series = []
        for ser in group.findall(_q("c:ser")):
            tx = ser.find(_q("c:tx"))
            name = "".join(v.text or "" for v in tx.iter(_q("c:v"))) if tx is not None else ""
            cat = ser.find(_q("c:cat"))
            if cat is not None and not categories:
                points = sorted(((int(pt.get("idx", "0")), (pt.findtext(_q("c:v")) or "")) for pt in cat.iter(
                    _q("c:pt"))))
                categories = [v for _i, v in points]
            val = ser.find(_q("c:val"))
            values = []
            if val is not None:
                points = sorted(((int(pt.get("idx", "0")), pt.findtext(_q("c:v")) or "0") for pt in val.iter(
                    _q("c:pt"))))
                for _i, v in points:
                    try:
                        values.append(float(v))
                    except ValueError:
                        values.append(0.0)
            series.append((name or f"Series {len(series) + 1}", values))
        title_el = root.find(f"{_q('c:chart')}/{_q('c:title')}")
        title = "".join(t.text or "" for t in title_el.iter(_q("a:t"))) if title_el is not None else ""
        if not categories and series:
            categories = [str(i + 1) for i in range(len(series[0][1]))]
        return Chart(kind, title, categories, series) if series else None

    def slide(self, part: str) -> Slide:
        root = ET.fromstring(self.archive.read(part))
        rels = self.rels(part)
        slide = Slide()
        layout_type = None
        for _rid, (kind, target) in rels.items():
            if kind == "slideLayout" and target in self.names:
                layout_type = ET.fromstring(self.archive.read(target)).get("type")
        tree = root.find(f"{_q('p:cSld')}/{_q('p:spTree')}")
        others: list[tuple[str, int]] = []
        for shape in (tree.iter() if tree is not None else []):
            if shape.tag == _q("p:sp"):
                ph = shape.find(f"{_q('p:nvSpPr')}/{_q('p:nvPr')}/{_q('p:ph')}")
                body = shape.find(_q("p:txBody"))
                if body is None:
                    continue
                paragraphs = self.paragraphs(body)
                kind = ph.get("type", "obj") if ph is not None else None
                if kind in ("title", "ctrTitle"):
                    slide.title = "\n".join(t for t, _ in paragraphs)
                    if kind == "ctrTitle":
                        slide.layout = "title"
                elif kind == "subTitle":
                    slide.subtitle = "\n".join(t for t, _ in paragraphs)
                    slide.layout = "title"
                elif kind in ("obj", "body") or kind is None:
                    if kind is None:
                        others.extend(paragraphs)
                    else:
                        slide.bullets.extend(paragraphs)
            elif shape.tag == _q("p:pic") and slide.picture is None:
                blip = shape.find(f".//{_q('a:blip')}")
                target = rels.get(blip.get(_q("r:embed"))) if blip is not None else None
                if target and target[1] in self.names:
                    try:
                        descr = shape.find(f".//{_q('p:cNvPr')}")
                        slide.picture = ooxml.picture(self.archive.read(target[1]),
                                                      descr.get("descr", "") if descr is not None else "")
                    except ValueError:
                        pass
            elif shape.tag == _q("p:graphicFrame") and slide.chart is None:
                ref = shape.find(f".//{_q('c:chart')}")
                if ref is not None:
                    target = rels.get(ref.get(_q("r:id")))
                    if target:
                        slide.chart = self.chart(target[1])
        if not slide.bullets and others:
            slide.bullets = others[:LIMITS["bullets"] * 2]
        if slide.layout != "title":
            slide.layout = "title" if layout_type == "title" else (
                "content" if slide.bullets or slide.picture or slide.chart else "title-only")
        return slide

    def deck(self) -> Deck:
        root_rels = ET.fromstring(self.archive.read("_rels/.rels"))
        main = next((r.get("Target").lstrip("/") for r in root_rels if r.get("Type", "").endswith(
            "/officeDocument")), None)
        if main is None or main not in self.names:
            raise ValueError("not a presentation")
        pres = ET.fromstring(self.archive.read(main))
        rels = self.rels(main)
        deck = Deck()
        id_list = pres.find(_q("p:sldIdLst"))
        for sld in (id_list if id_list is not None else []):
            target = rels.get(sld.get(_q("r:id")))
            if target and target[1] in self.names:
                deck.slides.append(self.slide(target[1]))
        if "docProps/core.xml" in self.names:
            core = ET.fromstring(self.archive.read("docProps/core.xml"))
            deck.title = (core.findtext(_q("dc:title")) or "").strip()
        if not deck.title and deck.slides:
            deck.title = deck.slides[0].title.strip()[:200]
        text = " ".join(s.title + " " + " ".join(t for t, _ in s.bullets) for s in deck.slides)
        deck.language = "bn" if sum(1 for ch in text if "ঀ" <= ch <= "৿") > len(text) * 0.3 else "en"
        return deck


def read(data: bytes) -> Deck:
    return _Reader(data).deck()


def load(path) -> Deck:
    from pathlib import Path
    return read(Path(path).read_bytes())
