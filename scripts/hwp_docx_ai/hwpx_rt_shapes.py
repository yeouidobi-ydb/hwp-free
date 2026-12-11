"""Stage F4: Word text boxes as Hancom `hp:rect` + `hp:drawText` (both modes).

The forward converter writes `hp:rect` with `hp:drawText` as a DrawingML
`wps:wsp txBox="1"` (`hwpx_drawings.graphic`). This module is the reverse:

* `textbox_layout(holder, in_table)` reads the Word anchor like the picture
  writer (`hwpx_writer._anchor_layout`), but allows the non-zero
  `effectExtent` a shape outline adds (for example `r=19050 b=12700`) and drops the
  Word 2010 `wp14:` size hints the picture rules do not know.
* `textbox_rect(writer, item, object_id)` builds the `hp:rect` (stdlib
  ElementTree, like `hwpx_writer`). The text box paragraphs are written by the
  writer's own `write_blocks`, so Mode A and Mode B share every paragraph rule.
* `build_textbox_run(resources, holder, txbx_blocks, in_table, ...)` is the
  Mode B entry: it returns a detached lxml `hp:run` for a template section and
  appends the header entries the text needs.

The XML follows a Hancom-saved text box rectangle (element order, `drawText`
with `subList` and `textMargin`, four `hc:pt` corners). Whether Hancom shows a
generated one identically is not verified here.

Pure Python and lxml.
"""
from __future__ import annotations

import copy
from xml.etree import ElementTree as StdET

if __package__:
    from . import hwpx_writer as _hw
    from .hwpx_package import qn
else:
    import hwpx_writer as _hw
    from hwpx_package import qn

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WP14 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
EMU = 127                       # EMU per HWPUNIT (914400 / 7200)
_DEFAULT_INSETS = (91440, 45720, 91440, 45720)   # Word bodyPr l, t, r, b
_PRESET = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000", "blue": "0000FF",
           "yellow": "FFFF00", "gray": "808080", "grey": "808080"}


def _child(parent, prefix, name, **attrs):
    return StdET.SubElement(parent, qn(prefix, name), {k: str(v) for k, v in attrs.items()})


def _std(element):
    """An ElementTree copy of an lxml or ElementTree element (None stays None)."""
    if element is None:
        return None
    if hasattr(element, "getroottree"):
        from lxml import etree as LET
        return StdET.fromstring(LET.tostring(element, encoding="utf-8"))
    return copy.deepcopy(element)


def _inline_layout():
    layout = dict(zOrder=0, textWrap="TOP_AND_BOTTOM", textFlow="BOTH_SIDES", lock=0)
    pos = dict(treatAsChar=1, affectLSpacing=0, flowWithText=1, allowOverlap=0, holdAnchorAndSO=0,
               vertRelTo="PARA", horzRelTo="PARA", vertAlign="TOP", horzAlign="LEFT", vertOffset=0, horzOffset=0)
    return layout, pos, dict(left=0, right=0, top=0, bottom=0)


def textbox_layout(holder, in_table=False):
    """(layout, pos, outMargin) of a text box holder; `wp:inline` or None is inline.

    Raises ValueError (from `_anchor_layout`) for an anchor HWPX cannot place.
    """
    holder = _std(holder)
    if holder is None or holder.tag == "{%s}inline" % WP:
        return _inline_layout()
    trimmed = copy.deepcopy(holder)
    for node in list(trimmed):
        if node.tag.startswith("{%s}" % WP14):
            trimmed.remove(node)
    effects = trimmed.find("{%s}effectExtent" % WP)
    if effects is not None:
        # The outline width Word adds around a shape; HWPX draws it inside sz.
        for side in ("l", "t", "r", "b"):
            int(effects.get(side, "0"))
            effects.set(side, "0")
    return _hw._anchor_layout(trimmed, in_table)


def _emu(value, default=0):
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _color(node):
    """#RRGGBB of an `a:solidFill`-like node's srgbClr/prstClr, or None."""
    if node is None:
        return None
    rgb = node.find("{%s}srgbClr" % A)
    if rgb is not None and len(rgb.get("val", "")) == 6:
        return "#" + rgb.get("val").upper()
    preset = node.find("{%s}prstClr" % A)
    if preset is not None and preset.get("val") in _PRESET:
        return "#" + _PRESET[preset.get("val")]
    return None


def shape_style(shape):
    """Outline, fill and text insets of a `wps:wsp` (None gives Word's defaults)."""
    shape = _std(shape)
    style = {"line_color": "#000000", "line_width": 0, "line_style": "NONE", "fill": None,
             "insets": _DEFAULT_INSETS, "vert_align": "TOP"}
    if shape is None:
        return style
    props = shape.find("{%s}spPr" % WPS)
    line = props.find("{%s}ln" % A) if props is not None else None
    if line is not None and line.find("{%s}noFill" % A) is None:
        style["line_style"] = "SOLID"
        style["line_width"] = max(0, round(_emu(line.get("w"), 9525) / EMU))
        style["line_color"] = _color(line.find("{%s}solidFill" % A)) or "#000000"
    if props is not None:
        style["fill"] = _color(props.find("{%s}solidFill" % A))
    body = shape.find("{%s}bodyPr" % WPS)
    if body is not None:
        style["insets"] = tuple(_emu(body.get(k), d) for k, d in zip(("lIns", "tIns", "rIns", "bIns"), _DEFAULT_INSETS))
        style["vert_align"] = {"ctr": "CENTER", "b": "BOTTOM"}.get(body.get("anchor"), "TOP")
    return style


def textbox_rect(writer, item, object_id):
    """The `hp:rect` (ElementTree) of a text box item written with `writer`.

    `item` is a `docx_source` textbox item: `width`/`height` (EMU), `anchored`,
    `anchor_element`, `blocks` and `shape` (`wps:wsp`). Raises ValueError for a
    zero size; an anchor HWPX cannot place falls back inline with a diagnostic.
    """
    width = _hw._round_div(item.get("width", 0), EMU)
    height = _hw._round_div(item.get("height", 0), EMU)
    if width <= 0 or height <= 0:
        raise ValueError("Text box has no positive size")
    in_table = getattr(writer, "table_depth", 0) > 0
    try:
        layout, pos, margins = textbox_layout(item.get("anchor_element") if item.get("anchored") else None, in_table)
    except (ValueError, TypeError) as exc:
        writer.warnings.append({"kind": "degraded_word_feature", "feature": "floating_textbox_layout",
                                "detail": str(exc), "fallback": "inline"})
        layout, pos, margins = _inline_layout()
    style = shape_style(item.get("shape"))
    rect = StdET.Element(qn("hp", "rect"), {k: str(v) for k, v in dict(
        id=object_id, numberingType="PICTURE", **layout, dropcapstyle="None", href="", groupLevel=0,
        instid=object_id, ratio=0).items()})
    _child(rect, "hp", "offset", x=0, y=0)
    _child(rect, "hp", "orgSz", width=width, height=height)
    _child(rect, "hp", "curSz", width=width, height=height)
    _child(rect, "hp", "flip", horizontal=0, vertical=0)
    _child(rect, "hp", "rotationInfo", angle=0, centerX=width // 2, centerY=height // 2, rotateimage=1)
    rendering = _child(rect, "hp", "renderingInfo")
    for name in ("transMatrix", "scaMatrix", "rotMatrix"):
        _child(rendering, "hc", name, e1=1, e2=0, e3=0, e4=0, e5=1, e6=0)
    _child(rect, "hp", "lineShape", color=style["line_color"], width=style["line_width"], style=style["line_style"],
           endCap="FLAT", headStyle="NORMAL", tailStyle="NORMAL", headfill=1, tailfill=1,
           headSz="MEDIUM_MEDIUM", tailSz="MEDIUM_MEDIUM", outlineStyle="NORMAL", alpha=0)
    if style["fill"]:
        brush = _child(rect, "hc", "fillBrush")
        _child(brush, "hc", "winBrush", faceColor=style["fill"], hatchColor="#000000", alpha=0)
    _child(rect, "hp", "shadow", type="NONE", color="#B2B2B2", offsetX=0, offsetY=0, alpha=0)
    text = StdET.SubElement(rect, qn("hp", "drawText"), {"lastWidth": str(width), "name": "", "editable": "0"})
    sub = _child(text, "hp", "subList", id="", textDirection="HORIZONTAL", lineWrap="BREAK",
                 vertAlign=style["vert_align"], linkListIDRef=0, linkListNextIDRef=0, textWidth=0,
                 textHeight=0, hasTextRef=0, hasNumRef=0)
    writer.write_blocks(sub, item.get("blocks") or [])
    if not len(sub):
        writer.write_blocks(sub, [{"kind": "p", "pPr": None, "runs": []}])
    left, top, right, bottom = (max(0, _hw._round_div(v, EMU)) for v in style["insets"])
    _child(text, "hp", "textMargin", left=left, right=right, top=top, bottom=bottom)
    for index, (x, y) in enumerate(((0, 0), (width, 0), (width, height), (0, height))):
        _child(rect, "hc", "pt%d" % index, x=x, y=y)
    _child(rect, "hp", "sz", width=width, widthRelTo="ABSOLUTE", height=height, heightRelTo="ABSOLUTE", protect=0)
    _child(rect, "hp", "pos", **pos)
    _child(rect, "hp", "outMargin", **margins)
    return rect


def textbox_text_items(blocks):
    """Plain run items of text box blocks (the pre-F4 flattening, used as a fallback)."""
    items = []
    for index, block in enumerate(b for b in blocks or [] if b.get("kind") == "p"):
        if index:
            items.append({"kind": "br", "value": "textWrapping"})
        for run in block.get("runs", []):
            items.extend(x for x in run.get("items", []) if x.get("kind") in ("text", "tab", "br")
                         and x.get("value", "textWrapping") in ("textWrapping", None))
    return items


def build_textbox_run(resources, holder, txbx_blocks=None, in_table=False, *, char_pr_id,
                      docx_parts=None, owner="word/document.xml"):
    """Mode B: an `hp:run` holding one `hp:rect` text box for a box inserted in Word.

    `holder` is the box's `wp:inline` or `wp:anchor` (lxml or ElementTree; it
    holds the `wps:wsp`). `txbx_blocks` are `docx_source` blocks of the box text;
    when None they are read from the holder's `w:txbxContent` with the styles
    of `docx_parts`. `char_pr_id` must be a template charPr. Header entries the
    text needs are appended to `resources`; the returned lxml run is detached.
    Raises InsertionRefused(`TEXTBOX_NOT_APPLIED`) for a holder without one
    text box shape or with no positive size.
    """
    if __package__:
        from .hwpx_rt_objects import InsertionRefused, _InsertWriter, _document, _reader, _require, _to_std
    else:
        from hwpx_rt_objects import InsertionRefused, _InsertWriter, _document, _reader, _require, _to_std
    with resources.transaction():
        _require(resources, "charPr", char_pr_id)
        node = _to_std(holder) if holder is not None else None
        if node is None or node.tag not in ("{%s}inline" % WP, "{%s}anchor" % WP):
            raise InsertionRefused("TEXTBOX_NOT_APPLIED", "holder must be wp:inline or wp:anchor")
        shapes = node.findall("{%s}graphic/{%s}graphicData/{%s}wsp" % (A, A, WPS))
        box = shapes[0].find("{%s}txbx/{%s}txbxContent" % (WPS, W)) if len(shapes) == 1 else None
        if box is None:
            raise InsertionRefused("TEXTBOX_NOT_APPLIED", "the drawing is not one text box shape")
        extent = node.find("{%s}extent" % WP)
        reader = _reader(docx_parts, owner)
        if txbx_blocks is None:
            try:
                txbx_blocks = reader.blocks(box, owner)
            except (ValueError, KeyError) as exc:
                raise InsertionRefused("TEXTBOX_NOT_APPLIED", str(exc)) from exc
        item = {"kind": "textbox", "width": _emu(extent.get("cx") if extent is not None else None),
                "height": _emu(extent.get("cy") if extent is not None else None),
                "anchored": node.tag == "{%s}anchor" % WP, "anchor_element": node,
                "blocks": txbx_blocks, "shape": shapes[0]}
        diagnostics = resources.diagnostics
        writer = _InsertWriter(_document(reader.media, reader.numbering, diagnostics), resources,
                               resources.default_style_id(), in_table)
        diagnostics.extend(d for d in reader.diagnostics if d not in diagnostics)
        run = StdET.Element(qn("hp", "run"), charPrIDRef=str(char_pr_id))
        try:
            run.append(textbox_rect(writer, item, 0))
        except (ValueError, KeyError) as exc:
            raise InsertionRefused("TEXTBOX_NOT_APPLIED", str(exc)) from exc
        return writer.finish(run)
