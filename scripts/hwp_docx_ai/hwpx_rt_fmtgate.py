"""Stage F1 formatting gate: applied formatting must survive the forward re-conversion.

The content gate (hwpx_align.gate_compare) compares text and structure only.
``format_gate`` checks the formatting itself: the output HWPX is converted back
to DOCX with the forward converter, both documents are resolved through their
own styles (hwpx_rt_formatting._Sheet/_effective), and for every paragraph and
every kind the planner says it applied, the effective values must agree,
character by character for run kinds.

Values are compared in the space HWPX can represent, so that a faithful
application is not refused for a loss the format itself imposes: thick
underlines become single, dstrike becomes strike, highlight names become the
shading colour, border sizes snap to the HWPX widths, run spacing/position are
rounded through their percentage of the font size, and automatic line spacing
(calibrated by font in the forward converter) is not compared.

Integration (F-I): call next to ``_picture_gate`` in ``hwpx_align._run_aligned``
with the edited DOCX parts, ``reconvert_parts(output_hwpx)`` and
{anchor name: applied kinds}; any returned item refuses the publication.
Pure Python + lxml.
"""
from __future__ import annotations

from difflib import SequenceMatcher
import io
from zipfile import ZipFile

from lxml import etree

if __package__:
    from .hwpx_rt_formatting import (ALIGNMENTS, HIGHLIGHTS, TAB_LEADERS, TAB_TYPES, UNDERLINE_SHAPES, W,
                                     _Sheet, _effective, _own_runs, border_line_type, border_width, shading_color,
                                     word_font_identity)
    from .font_metrics import resolve_face
else:
    from hwpx_rt_formatting import (ALIGNMENTS, HIGHLIGHTS, TAB_LEADERS, TAB_TYPES, UNDERLINE_SHAPES, W,
                                    _Sheet, _effective, _own_runs, border_line_type, border_width, shading_color,
                                    word_font_identity)
    from font_metrics import resolve_face

MAIN = "word/document.xml"
STYLES = "word/styles.xml"
REASON = "FORMAT_NOT_CONSERVED"
GUIDANCE = ("Formatting applied to the form did not read back as it was set in Word. "
            "Apply this formatting in Hancom Office, or remove it in Word and save again.")

# Forward converter tables (hwpx_styles), HWPX value -> Word value.
_FWD_UNDERLINE = {"DASH": "dash", "DOT": "dotted", "DOUBLE": "double", "DOUBLE_SLIM": "double", "WAVE": "wave",
                  "DASH_DOT": "dotDash", "DASH_DOT_DOT": "dotDotDash"}
_FWD_BORDER = {"NONE": "nil", "SOLID": "single", "CONTINUOUS": "single", "DASH": "dashed", "DOT": "dotted",
               "DASH_DOT": "dotDash", "DASH_DOT_DOT": "dotDotDash", "DOUBLE_SLIM": "double",
               "SLIM_THICK": "thinThickSmallGap", "THICK_SLIM": "thickThinSmallGap", "WAVE": "wave",
               "DOUBLE_WAVE": "doubleWave"}
_FWD_ALIGN = {"JUSTIFY": "both", "DISTRIBUTE": "distribute", "DISTRIBUTE_SPACE": "distribute",
              "CENTER": "center", "RIGHT": "right"}
_FWD_TAB = {"RIGHT": "right", "CENTER": "center", "DECIMAL": "decimal"}
_FWD_LEADER = {"DOT": "dot", "DASH": "hyphen", "SOLID": "underscore"}
RUN_KIND_SET = frozenset(("bold", "italic", "underline", "strike", "color", "colour", "size", "font", "highlight",
                          "style", "vert_align", "char_scale", "char_spacing", "char_offset", "char_border"))
PARA_KIND_SET = frozenset(("alignment", "spacing", "style", "list", "para_border", "tabs", "keep_next",
                           "keep_lines", "page_break_before", "widow_control"))


def _w(name): return "{%s}%s" % (W, name)


def _parse(data):
    if data is None or isinstance(data, etree._Element):
        return data
    parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, huge_tree=True)
    return etree.fromstring(bytes(data) if not isinstance(data, str) else data.encode("utf-8"), parser)


def _parts(source):
    """{name: root} for word/document.xml and word/styles.xml of DOCX bytes or a part mapping."""
    if isinstance(source, (bytes, bytearray)):
        with ZipFile(io.BytesIO(bytes(source))) as archive:
            names = set(archive.namelist())
            source = {n: archive.read(n) for n in (MAIN, STYLES) if n in names}
    return {n: _parse(source.get(n)) for n in (MAIN, STYLES) if source.get(n) is not None}


def reconvert_parts(hwpx_bytes):
    """Forward-convert output HWPX bytes; return {'word/document.xml': bytes, 'word/styles.xml': bytes}."""
    if __package__:
        from .converter_hwpx import Engine
        from .hwpx_xml import Source
        from .resource_guard import guarded_conversion
    else:
        from converter_hwpx import Engine
        from hwpx_xml import Source
        from resource_guard import guarded_conversion
    import xml.etree.ElementTree as ET

    @guarded_conversion
    def run():
        with ZipFile(io.BytesIO(bytes(hwpx_bytes))) as archive:
            engine = Engine(Source(archive), True, True)
            engine.convert()
            pkg = engine.pkg
            out = {}
            for name in (MAIN, STYLES):
                if name in pkg.trees:
                    tree = pkg.trees[name]
                    out[name] = (etree.tostring(tree) if isinstance(tree, etree._Element) else
                                 ET.tostring(tree, encoding="UTF-8", xml_declaration=True))
                elif name in pkg.parts:
                    out[name] = pkg.parts[name]
            return out
    return run()


# ---------------------------------------------------------------------------- locating paragraphs
def _anchored(root, name):
    found = []
    for mark in root.iter(_w("bookmarkStart")):
        if mark.get(_w("name")) == name:
            p = next((x for x in mark.iterancestors() if x.tag == _w("p")), None)
            if p is not None and p not in found:
                found.append(p)
    return found[0] if len(found) == 1 else None


def _text(p):
    return "".join("".join(t.text or "" for t in r.findall(_w("t"))) for r in _own_runs(p))


def _paragraphs(root):
    body = root.find(_w("body"))
    return list((body if body is not None else root).iter(_w("p")))


def _counterpart(cur_root, out_root, cur_p, name):
    """The output paragraph for ``cur_p``: same anchor bookmark, else the aligned paragraph sequence."""
    found = _anchored(out_root, name)
    if found is not None:
        return found
    cur, out = _paragraphs(cur_root), _paragraphs(out_root)
    try:
        index = cur.index(cur_p)
    except ValueError:
        return None
    matcher = SequenceMatcher(None, [_text(p) for p in cur], [_text(p) for p in out], autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if i1 <= index < i2 and (tag == "equal" or (tag == "replace" and i2 - i1 == j2 - j1)):
            return out[j1 + index - i1]
    return None


# ---------------------------------------------------------------------------- representable values
def _hex_or(value, default="000000"):
    text = str(value or "").lstrip("#").upper()
    return text if len(text) == 6 and all(c in "0123456789ABCDEF" for c in text) else default


def _side(side):
    """A Word border side as the forward converter reads back what Mode B/Mode A write."""
    if side is None:
        return None
    style, size, colour = side
    kind = border_line_type(style)
    if kind == "NONE":
        return None
    return (_FWD_BORDER.get(kind, "single"), border_width(size), _hex_or(colour))


def _run_value(kind, values):
    value = values.get(kind)
    size = values.get("size") or 20
    if kind in ("bold", "italic", "strike"):
        return bool(value)
    if kind == "underline":
        if value in (None, "none", "0", False):
            return "none"
        return _FWD_UNDERLINE.get(UNDERLINE_SHAPES.get(value, "SOLID"), "single")
    if kind in ("color", "colour"):
        return _hex_or(values.get("color"), "000000")
    if kind == "size":
        return value or 20
    if kind == "font":
        return tuple(sorted((value or {}).items()))
    if kind == "highlight":
        if value in (None, "", "none"):
            return None
        return HIGHLIGHTS.get(value, "#" + _hex_or(value, "000000"))
    if kind == "vert_align":
        return value or "baseline"
    if kind == "char_scale":
        return value if value is not None else 100
    if kind == "char_spacing":
        pct = round((value or 0) * 10 / size)
        return round(size * pct / 10)
    if kind == "char_offset":
        pct = round((value or 0) * 100 / size)
        return round(size * pct / 100)
    if kind == "char_border":
        side = _side(value)
        return None if side is None else (side[0], max(2, round(side[1] * 22.68)), side[2])
    return value


def _font_value(values, ch):
    """Face drawn for ``ch``: the forward converter writes one face per run, by script."""
    fonts = values.get("font") or {}
    east = ("ᄀ" <= ch <= "ᇿ" or "　" <= ch <= "鿿" or "가" <= ch <= "힯"
            or "豈" <= ch <= "﫿")
    face = word_font_identity(fonts.get("eastAsia" if east else "ascii") or fonts.get("hAnsi"))
    try:
        return word_font_identity(resolve_face(face)) if face else face
    except Exception:   # unknown registry state: compare names as written
        return face


def _para_value(kind, para):
    if kind == "alignment":
        raw = str(para.get("alignment") or "left")
        return _FWD_ALIGN.get(ALIGNMENTS.get(raw, ALIGNMENTS.get(raw.lower(), "LEFT")), "left")
    if kind == "spacing":
        spacing = dict(para.get("spacing") or {})
        out = {k: spacing.get(k, 0) for k in ("before", "after", "ind_left", "ind_right", "ind_firstLine")}
        if para.get("list"):
            out = {k: v for k, v in out.items() if not k.startswith("ind_")}
        rule = spacing.get("lineRule") or "auto"
        if rule in ("exact", "atLeast"):
            out["line"] = (rule, spacing.get("line"))
        return tuple(sorted(out.items()))
    if kind == "list":
        item = para.get("list")
        return item.get("ilvl", 0) if item and str(item.get("numId", "0")) not in ("0", "") else None
    if kind == "para_border":
        border = para.get("para_border")
        if not border:
            return None
        sides, shading = border
        sides = tuple(sorted((k, _side(v)) for k, v in sides if _side(v) is not None))
        fill = shading_color(*shading)[0] if shading else None
        return (sides, fill) if sides or fill else None
    if kind == "tabs":
        return tuple((pos, _FWD_TAB.get(TAB_TYPES.get(t, "LEFT"), "left"),
                      _FWD_LEADER.get(TAB_LEADERS.get(l, "NONE"), "none")) for pos, t, l in para.get("tabs") or ())
    if kind in ("keep_next", "keep_lines", "page_break_before", "widow_control"):
        return bool(para.get(kind))
    return para.get(kind)


# ---------------------------------------------------------------------------- the gate
def _item(name, kind, excerpt, detail):
    return {"reason": REASON, "kind": "formatting", "format_kind": kind, "where": "paragraph %s" % name,
            "locator": ["anchor", name], "excerpt": excerpt[:40], "detail": detail, "guidance": GUIDANCE}


def format_gate(current_docx_parts, output_docx, applied, located=None):
    """Return FORMAT_NOT_CONSERVED items for applied formatting that the output does not carry.

    ``current_docx_parts``: the edited DOCX parts {name: bytes | root} (document and styles).
    ``output_docx``: the forward re-conversion of the output HWPX, as DOCX bytes or
    parts (see reconvert_parts). ``applied``: {anchor bookmark name: [kinds]}, kinds
    as detect_formatting_deltas names them ('colour' is accepted for 'color').
    An anchored paragraph that cannot be found on either side is reported too.
    ``located`` ({key: edited w:p}) gives the edited paragraph of keys whose
    bookmark Word dropped or that name a paragraph added in Word; the output
    paragraph is then the one with the key's bookmark, else the aligned one.
    """
    cur, out = _parts(current_docx_parts), _parts(output_docx)
    if MAIN not in cur or MAIN not in out:
        raise ValueError("format_gate needs word/document.xml on both sides")
    csheet, osheet = _Sheet(cur.get(STYLES)), _Sheet(out.get(STYLES))
    items = []
    for name in sorted(applied or {}):
        kinds = [("color" if k == "colour" else k) for k in applied[name]]
        if located and located.get(name) is not None:
            cp = located[name]
            op = _counterpart(cp.getroottree().getroot(), out[MAIN], cp, name)
        else:
            cp = _anchored(cur[MAIN], name)
            op = _counterpart(cur[MAIN], out[MAIN], cp, name) if cp is not None else None
        if cp is None or op is None:
            items.append(_item(name, ",".join(sorted(set(kinds))), _text(cp) if cp is not None else "",
                               "paragraph not found in the %s document" % ("edited" if cp is None else "output")))
            continue
        cpara, cchars = _effective(cp, csheet)
        opara, ochars = _effective(op, osheet)
        ctext = "".join(c for c, _ in cchars)
        for kind in sorted(set(kinds)):
            if kind == "style":
                continue   # style names are not applied (hwpx_rt_apply reports them as not applied)
            if kind in PARA_KIND_SET:
                before, after = _para_value(kind, cpara), _para_value(kind, opara)
                if kind == "tabs" and (cpara.get("list") or opara.get("list")):
                    # (b) The forward converter adds the list suffix stop (left, no leader)
                    # to list paragraphs: the edited stops must all be there, extras only so.
                    extra = set(after) - set(before)
                    if set(before) <= set(after) and all(s[1:] == ("left", "none") for s in extra):
                        continue
                if before != after:
                    items.append(_item(name, kind, ctext, "%s: expected %r, got %r" % (kind, before, after)))
                continue
            if kind not in RUN_KIND_SET:
                items.append(_item(name, kind, ctext, "%s: no gate rule" % kind))
                continue
            otext = "".join(c for c, _ in ochars)
            if ctext != otext:
                items.append(_item(name, kind, ctext, "%s: paragraph text differs in the output" % kind))
                continue
            for index, ((ch, a), (_, b)) in enumerate(zip(cchars, ochars)):
                if kind in ("char_spacing", "char_scale") and (a.get("_fit") or b.get("_fit")):
                    continue   # Word recomputes fit-to-width spacing and scale
                if kind == "font":
                    expected, actual = _font_value(a, ch), _font_value(b, ch)
                else:
                    expected, actual = _run_value(kind, a), _run_value(kind, b)
                if expected != actual:
                    items.append(_item(name, kind, ctext, "%s at character %d: expected %r, got %r" % (
                        kind, index, expected, actual)))
                    break
    return items


# ---------------------------------------------------------------------------- verify_hwpx check (F-I registers it)
HH = "http://www.hancom.co.kr/hwpml/2011/head"
HP = "http://www.hancom.co.kr/hwpml/2011/paragraph"


def verify_tab_references(zipfile, trees):
    """Header checks for the entries Stage F1 appends; returns issue strings (empty when sound).

    ``trees`` maps part names to parsed roots, as verify_hwpx holds them. Checks:
    tabProperties itemCnt and unique ids; every ``tabPrIDRef`` resolves (the
    reference verify_hwpx's id mapping does not cover yet); a switch tabPr has
    a case and a default branch with the same stops, the default at twice the
    HwpUnitChar position; no charPr carries both supscript and subscript.
    ``zipfile`` is accepted for the common verify_* signature and not read.
    """
    del zipfile
    header = trees.get("Contents/header.xml")
    if header is None:
        return []
    issues = []
    hh = lambda n: "{%s}%s" % (HH, n)
    hp = lambda n: "{%s}%s" % (HP, n)
    ids = set()
    for pool in header.iter(hh("tabProperties")):
        members = pool.findall(hh("tabPr"))
        if pool.get("itemCnt") != str(len(members)):
            issues.append("Wrong or missing itemCnt in tabProperties")
        for tab in members:
            ident = tab.get("id")
            if ident is None or not ident.isdecimal() or ident in ids:
                issues.append("Missing, invalid or duplicate tabPr ID: %s" % ident)
            else:
                ids.add(ident)
            for switch in tab.findall(hp("switch")):
                case, default = switch.find(hp("case")), switch.find(hp("default"))
                if case is None or default is None:
                    issues.append("tabPr %s: switch without case and default" % ident)
                    continue
                a = [(int(t.get("pos", "0")) * 2, t.get("type"), t.get("leader")) for t in case.findall(hh("tabItem"))]
                b = [(int(t.get("pos", "0")), t.get("type"), t.get("leader")) for t in default.findall(hh("tabItem"))]
                if a != b:
                    issues.append("tabPr %s: case and default stops differ" % ident)
    for para in header.iter(hh("paraPr")):
        ref = para.get("tabPrIDRef")
        if ref is not None and ref not in ids:
            issues.append("Contents/header.xml: unresolved tabPrIDRef=%s" % ref)
    for char in header.iter(hh("charPr")):
        if char.find(hh("supscript")) is not None and char.find(hh("subscript")) is not None:
            issues.append("charPr %s: both supscript and subscript" % char.get("id"))
    return issues
