"""Stage F4: Word charts as Hancom OOXML charts (`Chart/chartN.xml`), both modes.

DISPLAY CAVEAT: a Hancom-saved chart is
`hp:switch/hp:case(ooxmlchart)/hp:chart` with an `hp:default/hp:ole` fallback
whose OLE payload this code cannot produce. The parts written here have the
case branch only (`with_switch=True`) or a bare `hp:chart`. Whether Hancom opens
either one and shows the chart is NOT verified by this code; a person should
check added charts in Hancom.

* `resolve_scheme_colors(chart_root, theme_root, clr_map)` replaces every
  `a:schemeClr` with an `a:srgbClr`, applying `lumMod`/`lumOff`/`tint`/`shade`,
  so the chart no longer needs Word's `style1.xml`/`colors1.xml` or theme.
* `prepare_chart_xml(...)` also drops `c:externalData` (the embedded workbook;
  Hancom's charts hold only the cached values) and other relationship
  references, then applies the forward `normalize_chart` element order.
* `chart_switch(...)` builds the section XML; `register_chart(...)` is the
  Mode A step (`hwpx_writer`); `build_chart(...)` the Mode B entry.
* `verify_chart_references(zipfile, trees)` is the package check for
  `verify_hwpx` (F-I registers it); `chart_gate(...)` compares series with the
  forward `series_signature`.

The chart part is not registered in `content.hpf`, as in Hancom's own files.
Pure Python and lxml (the forward `hwpx_charts` is imported lazily).
"""
from __future__ import annotations

import colorsys
import posixpath
import re
from xml.etree import ElementTree as StdET

from lxml import etree as LET

if __package__:
    from .hwpx_package import qn
else:
    from hwpx_package import qn

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
HP = "http://www.hancom.co.kr/hwpml/2011/paragraph"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
OOXML_CHART_NS = "http://www.hancom.co.kr/hwpml/2016/ooxmlchart"
EMU = 127
_MAX_XML = 64 * 1024 * 1024
_SCHEME = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
           "hlink", "folHlink")
# Word settings use long names (w:clrSchemeMapping), DrawingML short ones.
_LONG = {"dark1": "dk1", "light1": "lt1", "dark2": "dk2", "light2": "lt2", "hyperlink": "hlink",
         "followedHyperlink": "folHlink"}
_DEFAULT_MAP = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
_MAP_KEYS = {"bg1": ("bg1", "background1"), "tx1": ("tx1", "t1", "text1"), "bg2": ("bg2", "background2"),
             "tx2": ("tx2", "t2", "text2")}


class ChartRefused(ValueError):
    def __init__(self, reason, detail=""):
        super().__init__("%s: %s" % (reason, detail) if detail else reason)
        self.reason = reason
        self.detail = detail


def _parse(data):
    if len(data) > _MAX_XML:
        raise ValueError("XML part exceeds the 64 MiB limit")
    root = LET.fromstring(data, LET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False))
    if root.getroottree().docinfo.doctype:
        raise ValueError("XML must not contain a DTD")
    return root


def _a(name):
    return "{%s}%s" % (A, name)


# --------------------------------------------------------------------------- colours

def theme_colors(theme_root):
    """{'dk1': 'RRGGBB', ...} of a DrawingML theme (sysClr uses lastClr)."""
    result = {}
    scheme = theme_root.find(".//" + _a("clrScheme")) if theme_root is not None else None
    if scheme is None:
        return result
    for entry in scheme:
        if not isinstance(entry.tag, str):
            continue
        name = LET.QName(entry).localname
        color = next((c for c in entry if isinstance(c.tag, str)), None)
        if color is None:
            continue
        value = color.get("lastClr") if color.tag == _a("sysClr") else color.get("val") if color.tag == _a("srgbClr") else None
        if value and re.fullmatch(r"[0-9A-Fa-f]{6}", value):
            result[name] = value.upper()
    return result


def _color_map(clr_map, chart_root):
    mapping = dict(_DEFAULT_MAP)
    for source in (clr_map or {},):
        for key, aliases in _MAP_KEYS.items():
            for alias in aliases:
                if source.get(alias):
                    mapping[key] = _LONG.get(source[alias], source[alias])
    override = chart_root.find("{%s}clrMapOvr" % C) if chart_root is not None else None
    if override is not None:
        for key in _MAP_KEYS:
            if override.get(key):
                mapping[key] = _LONG.get(override.get(key), override.get(key))
    return mapping


def _to_linear(c):
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def _to_srgb(c):
    c = min(1.0, max(0.0, c))
    return c * 12.92 if c <= 0.0031308 else 1.055 * c ** (1 / 2.4) - 0.055


def apply_modifiers(rgb, modifiers):
    """Apply DrawingML colour transforms in document order.

    lumMod/lumOff act on HSL luminance; tint and shade act in linear RGB
    (ECMA-376 20.1.2.3.34 / .31): tint moves towards white, shade towards black.
    Other transforms (alpha, satMod, ...) are not applied.
    """
    r, g, b = (int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    for name, value in modifiers:
        factor = value / 100000
        if name in ("lumMod", "lumOff"):
            hue, lum, sat = colorsys.rgb_to_hls(r, g, b)
            lum = lum * factor if name == "lumMod" else lum + factor
            r, g, b = colorsys.hls_to_rgb(hue, min(1.0, max(0.0, lum)), sat)
        elif name in ("tint", "shade"):
            channels = [_to_linear(x) for x in (r, g, b)]
            if name == "tint":
                channels = [1 - (1 - x) * factor for x in channels]
            else:
                channels = [x * factor for x in channels]
            r, g, b = (_to_srgb(x) for x in channels)
    return "".join("%02X" % int(round(min(1.0, max(0.0, x)) * 255)) for x in (r, g, b))


def resolve_scheme_colors(chart_root, theme_root, clr_map=None):
    """Replace each `a:schemeClr` in `chart_root` (lxml, in place) by `a:srgbClr`.

    `clr_map` is Word's colour mapping (`w:clrSchemeMapping` attributes, long
    or short names); the chart's own `c:clrMapOvr` wins. Applied modifiers are
    removed; others (alpha, ...) stay under the new `a:srgbClr`. A scheme
    colour the theme does not define, or `phClr`, raises ValueError.
    """
    colors = theme_colors(theme_root)
    mapping = _color_map(clr_map, chart_root)
    for node in list(chart_root.iter(_a("schemeClr"))):
        name = node.get("val", "")
        key = mapping.get(name, name)
        if key not in colors:
            raise ValueError("Chart scheme colour %s has no theme value" % name)
        modifiers, kept = [], []
        for child in node:
            if not isinstance(child.tag, str):
                continue
            local = LET.QName(child).localname
            if child.tag == _a(local) and local in ("lumMod", "lumOff", "tint", "shade"):
                try:
                    modifiers.append((local, int(child.get("val", "100000"))))
                except ValueError as exc:
                    raise ValueError("Invalid %s value in chart colour" % local) from exc
            else:
                kept.append(child)
        replacement = LET.Element(_a("srgbClr"), val=apply_modifiers(colors[key], modifiers))
        for child in kept:
            replacement.append(child)
        replacement.tail = node.tail
        node.getparent().replace(node, replacement)
    return chart_root


# --------------------------------------------------------------------------- chart part

def prepare_chart_xml(word_chart_bytes, theme_bytes, clr_map=None, *, keep_workbook=False):
    """Chart XML for an HWPX `Chart/chartN.xml`: colours resolved, no relationships.

    `keep_workbook=True` keeps `c:externalData` (its relationship must then be
    copied by the caller); by default every `r:` reference is removed, as
    Hancom's own charts carry only the cached series values.
    """
    root = _parse(word_chart_bytes)
    if root.tag != "{%s}chartSpace" % C:
        raise ChartRefused("CHART_NOT_APPLIED", "not a c:chartSpace part")
    theme = _parse(theme_bytes) if theme_bytes else None
    try:
        resolve_scheme_colors(root, theme, clr_map)
    except ValueError as exc:
        raise ChartRefused("CHART_NOT_APPLIED", str(exc)) from exc
    if not keep_workbook:
        for name in ("externalData", "userShapes"):
            for node in root.findall("{%s}%s" % (C, name)):
                root.remove(node)
        for node in root.iter():
            if isinstance(node.tag, str):
                for key in [k for k in node.attrib if k.startswith("{%s}" % R)]:
                    raise ChartRefused("CHART_NOT_APPLIED", "chart element %s refers to a relationship"
                                       % LET.QName(node).localname)
    data = LET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
    if __package__:
        from .hwpx_charts import normalize_chart
    else:
        from hwpx_charts import normalize_chart
    return normalize_chart(data)


def chart_switch(width, height, chart_path, object_id, layout=None, pos=None, margins=None, *, with_switch=True):
    """`hp:switch/hp:case/hp:chart` (or a bare `hp:chart`) as ElementTree; sizes in HWPUNIT."""
    layout = layout or dict(zOrder=0, textWrap="TOP_AND_BOTTOM", textFlow="BOTH_SIDES", lock=0)
    pos = pos or dict(treatAsChar=1, affectLSpacing=0, flowWithText=1, allowOverlap=1, holdAnchorAndSO=0,
                      vertRelTo="PARA", horzRelTo="COLUMN", vertAlign="TOP", horzAlign="LEFT",
                      vertOffset=0, horzOffset=0)
    margins = margins or dict(left=0, right=0, top=0, bottom=0)
    chart = StdET.Element(qn("hp", "chart"), {k: str(v) for k, v in dict(
        id=object_id, zOrder=layout["zOrder"], numberingType="PICTURE", textWrap=layout["textWrap"],
        textFlow=layout["textFlow"], lock=layout["lock"], dropcapstyle="None", chartIDRef=chart_path).items()})
    StdET.SubElement(chart, qn("hp", "sz"), {k: str(v) for k, v in dict(
        width=width, widthRelTo="ABSOLUTE", height=height, heightRelTo="ABSOLUTE", protect=0).items()})
    StdET.SubElement(chart, qn("hp", "pos"), {k: str(v) for k, v in pos.items()})
    StdET.SubElement(chart, qn("hp", "outMargin"), {k: str(v) for k, v in margins.items()})
    if not with_switch:
        return chart
    switch = StdET.Element(qn("hp", "switch"))
    case = StdET.SubElement(switch, qn("hp", "case"), {"{%s}required-namespace" % HP: OOXML_CHART_NS})
    case.append(chart)
    return switch


def _layout(item, in_table):
    if __package__:
        from .hwpx_rt_shapes import textbox_layout
    else:
        from hwpx_rt_shapes import textbox_layout
    return textbox_layout(item.get("anchor_element") if item.get("anchored") else None, in_table)


def register_chart(writer, run, item, *, with_switch=True, keep_workbook=False):
    """Mode A: write a `docx_source` chart item into `run` and the writer's package.

    Uses the document's `charts`, `theme` and `color_mapping` (rich_objects).
    Raises ChartRefused when the chart cannot be represented.
    """
    data = writer.doc.get("charts", {}).get(item.get("part"))
    if data is None:
        raise ChartRefused("CHART_NOT_APPLIED", "chart part %s was not read" % item.get("part"))
    xml = prepare_chart_xml(data, writer.doc.get("theme"), writer.doc.get("color_mapping"),
                            keep_workbook=keep_workbook)
    width = round(int(item.get("width", 0)) / EMU)
    height = round(int(item.get("height", 0)) / EMU)
    if width <= 0 or height <= 0:
        raise ChartRefused("CHART_NOT_APPLIED", "chart has no positive size")
    try:
        layout, pos, margins = _layout(item, getattr(writer, "table_depth", 0) > 0)
    except (ValueError, TypeError) as exc:
        writer.warnings.append({"kind": "degraded_word_feature", "feature": "floating_chart_layout",
                                "detail": str(exc), "fallback": "inline"})
        layout, pos, margins = None, None, None
    used = {n.casefold() for n in writer.package.part_names()}
    n = 1
    while ("Chart/chart%d.xml" % n).casefold() in used:
        n += 1
    name = writer.package.register_part("Chart/chart%d.xml" % n, xml)
    writer.picture_id += 1
    run.append(chart_switch(width, height, name, writer.picture_id, layout, pos, margins, with_switch=with_switch))
    return name


def build_chart(resources, word_chart_bytes, theme_bytes, *, char_pr_id, holder=None, cx=None, cy=None,
                clr_map=None, keep_workbook=False, in_table=False, with_switch=True):
    """Mode B: (`hp:run` lxml, {part: bytes}) for a chart inserted in Word.

    `holder` is the chart's `wp:inline`/`wp:anchor` (size from `wp:extent`
    unless `cx`/`cy` EMU are given). The chart XML is added to `resources` as
    an unregistered `Chart/chartN.xml` part. Raises InsertionRefused
    (`CHART_NOT_APPLIED`). See the module note: Hancom display is unverified.
    """
    if __package__:
        from .hwpx_rt_objects import InsertionRefused, _require, _to_lxml, _to_std
    else:
        from hwpx_rt_objects import InsertionRefused, _require, _to_lxml, _to_std
    if keep_workbook:
        raise InsertionRefused("CHART_NOT_APPLIED", "embedded workbooks are not copied")
    with resources.transaction():
        _require(resources, "charPr", char_pr_id)
        node = _to_std(holder) if holder is not None else None
        if (cx is None or cy is None) and node is not None:
            extent = node.find("{%s}extent" % WP)
            cx = extent.get("cx") if extent is not None and cx is None else cx
            cy = extent.get("cy") if extent is not None and cy is None else cy
        try:
            width, height = round(int(cx) / EMU), round(int(cy) / EMU)
        except (TypeError, ValueError) as exc:
            raise InsertionRefused("CHART_NOT_APPLIED", "no chart extent") from exc
        if width <= 0 or height <= 0:
            raise InsertionRefused("CHART_NOT_APPLIED", "chart extent must be positive")
        try:
            xml = prepare_chart_xml(word_chart_bytes, theme_bytes, clr_map)
        except (ChartRefused, ValueError, LET.XMLSyntaxError) as exc:
            raise InsertionRefused("CHART_NOT_APPLIED", str(exc)) from exc
        item = {"anchored": node is not None and node.tag == "{%s}anchor" % WP, "anchor_element": node}
        try:
            layout, pos, margins = _layout(item, in_table)
        except (ValueError, TypeError) as exc:
            resources.diagnostics.append({"kind": "degraded_word_feature", "feature": "floating_chart_layout",
                                          "detail": str(exc), "fallback": "inline"})
            layout, pos, margins = None, None, None
        name = resources.add_part(resources.free_part_name("Chart/chart%d.xml"), xml)
        ident = resources.next_object_id()
        run = StdET.Element(qn("hp", "run"), charPrIDRef=str(char_pr_id))
        run.append(chart_switch(width, height, name, ident, layout, pos, margins, with_switch=with_switch))
        return _to_lxml(run), {name: xml}


# --------------------------------------------------------------------------- checks

def verify_chart_references(zipfile, trees=None):
    """Package check: every `hp:chart chartIDRef` names a chart part that stands alone.

    The part must be a ZIP entry with a `c:chartSpace` root; if it has a
    relationship part, every relationship is internal and resolves, and every
    `r:` reference in the chart is defined. `trees` maps section names to
    parsed roots (parsed from the ZIP when omitted). Returns issue strings.
    """
    issues = []
    names = set(zipfile.namelist())
    folded = {n.casefold(): n for n in names}
    if trees is None:
        trees = {}
        for name in sorted(names):
            if re.fullmatch(r"Contents/section\d+\.xml", name, re.I):
                trees[name] = _parse(zipfile.read(name))
    for section, root in sorted(trees.items()):
        if not re.fullmatch(r"Contents/section\d+\.xml", section, re.I):
            continue
        for chart in root.iter("{%s}chart" % HP):
            ref = chart.get("chartIDRef") or ""
            path = folded.get(posixpath.normpath(ref.lstrip("/")).casefold()) if ref else None
            if path is None:
                issues.append("%s: chartIDRef %r is not a ZIP entry" % (section, ref))
                continue
            try:
                part = _parse(zipfile.read(path))
            except (ValueError, LET.XMLSyntaxError) as exc:
                issues.append("%s: chart part is not well-formed: %s" % (path, exc))
                continue
            if part.tag != "{%s}chartSpace" % C:
                issues.append("%s: chart root is not c:chartSpace" % path)
                continue
            rels_path = posixpath.join(posixpath.dirname(path), "_rels", posixpath.basename(path) + ".rels")
            defined = set()
            if rels_path in names:
                for rel in _parse(zipfile.read(rels_path)).findall("{%s}Relationship" % PKG):
                    defined.add(rel.get("Id"))
                    if (rel.get("TargetMode") or "").lower() == "external":
                        issues.append("%s: external relationship %s" % (path, rel.get("Id")))
                        continue
                    target = posixpath.normpath(posixpath.join(posixpath.dirname(path), rel.get("Target", "")))
                    if target.startswith("../") or target.casefold() not in folded:
                        issues.append("%s: relationship %s does not resolve" % (path, rel.get("Id")))
            used = {v for node in part.iter() if isinstance(node.tag, str)
                    for k, v in node.attrib.items() if k.startswith("{%s}" % R)}
            for rid in sorted(used - defined):
                issues.append("%s: relationship id %s is undefined" % (path, rid))
    return issues


def chart_gate(word_chart_bytes, output_chart_bytes):
    """[] when the output chart has the Word chart's series (forward `series_signature`)."""
    if __package__:
        from .hwpx_charts import series_signature
    else:
        from hwpx_charts import series_signature
    if series_signature(word_chart_bytes) != series_signature(output_chart_bytes):
        return [{"reason": "CHART_NOT_CONSERVED", "detail": "series, categories or values differ"}]
    return []
