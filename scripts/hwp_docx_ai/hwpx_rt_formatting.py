"""Append-only HWPX header formatting, list and hyperlink helpers for Mode B (Stage E).

Nothing here changes an entry that a template header already holds. New
``hh:charPr``, ``hh:paraPr``, ``hh:bullet``, ``hh:numbering`` and ``hh:font``
entries are appended after the template's own entries with fresh IDs, and the
pool counters are updated. ``build_hyperlink_runs`` writes the same 2011 OWPML
field structure Hancom writes, which the forward converter reads back as a
``w:hyperlink``. ``detect_formatting_deltas`` compares a baseline and an edited
DOCX paragraph and returns the old and new values the appender needs.

Units used in override dictionaries:
    height_pt                      points (HWPX height = pt * 100)
    prev, next, left, right,
    intent, line_spacing (non-%)   HWPUNIT, the value of the HwpUnitChar branch
                                   (1 twip = 5 HWPUNIT). The legacy ``hp:default``
                                   branch receives twice the value, as Hancom writes it.
    line_spacing (PERCENT)         percent, identical in both branches
"""
from __future__ import annotations

from copy import deepcopy
from difflib import SequenceMatcher
import re

from lxml import etree

if __package__:
    from .hyperlinks import external_uri
else:
    from hyperlinks import external_uri

HH = "http://www.hancom.co.kr/hwpml/2011/head"
HP = "http://www.hancom.co.kr/hwpml/2011/paragraph"
HC = "http://www.hancom.co.kr/hwpml/2011/core"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

FONT_LANGS = ("HANGUL", "LATIN", "HANJA", "JAPANESE", "OTHER", "SYMBOL", "USER")
# hh:refList children in OWPML schema order (for example: numberings, bullets, paraProperties).
POOL_ORDER = ("fontfaces", "borderFills", "charProperties", "tabProperties", "numberings", "bullets",
              "paraProperties", "styles", "memoProperties", "trackChanges", "trackChangeAuthors")
CHAR_ORDER = ("fontRef", "ratio", "spacing", "relSz", "offset", "italic", "bold", "underline",
              "strikeout", "outline", "shadow", "emboss", "engrave", "supscript", "subscript")
PARA_ORDER = ("align", "heading", "breakSetting", "autoSpacing", "margin", "lineSpacing", "switch", "border")
MARGIN_FIELDS = ("intent", "left", "right", "prev", "next")
INHERITED_CHAR = "4294967295"   # paraHead character shape inherited from the paragraph
# fieldid is a field-type code, not an instance id: every Hancom HYPERLINK field in
# the fixtures (78 of 78) carries 0x25686C6B ("%hlk") on fieldBegin and fieldEnd.
HYPERLINK_FIELD_ID = "627600491"
# Word rFonts slot -> HWPX fontRef language groups.
WORD_FONT_GROUPS = {"ascii": ("latin",), "hAnsi": ("latin",), "eastAsia": ("hangul", "hanja", "japanese"),
                    "cs": ("other",)}

CHAR_KEYS = frozenset(("bold", "italic", "underline", "strike", "text_color", "height_pt",
                       "highlight_color", "shade_color", "font_name",
                       # Stage F1
                       "vert_align", "ratio", "offset", "spacing", "char_border"))
PARA_KEYS = frozenset(("alignment", "prev", "next", "left", "right", "intent", "line_spacing",
                       "line_spacing_type", "line_spacing_scale", "heading",
                       # Stage F1
                       "border_fill", "tab_pr", "keep_next", "keep_lines", "page_break_before", "widow_orphan"))
# Stage F1: Word vertAlign value -> the single hh:charPr flag element that draws it.
VERT_ALIGNS = {"superscript": "supscript", "subscript": "subscript", "baseline": None}
# Percent ranges Hancom accepts for the seven-slot charPr values.
CHAR_PERCENT_RANGES = {"ratio": (50, 200), "spacing": (-50, 50), "offset": (-100, 100)}
CHAR_PERCENT_DEFAULTS = {"ratio": "100", "spacing": "0", "offset": "0"}
# ensure_para_pr break flags -> hh:breakSetting attributes (forward: hwpx_styles.Styles.para).
BREAK_FLAGS = {"keep_next": "keepWithNext", "keep_lines": "keepLines", "page_break_before": "pageBreakBefore",
               "widow_orphan": "widowOrphan"}
HWPUNIT_CHAR_NS = "http://www.hancom.co.kr/hwpml/2016/HwpUnitChar"
# Word tab type/leader -> hh:tabItem (inverse of hwpx_styles.Styles.para). heavy and middleDot
# have no HWPX leader: they are approximated and read back as underscore and dot.
TAB_TYPES = {"left": "LEFT", "start": "LEFT", "right": "RIGHT", "end": "RIGHT", "center": "CENTER",
             "decimal": "DECIMAL"}
TAB_LEADERS = {"none": "NONE", "dot": "DOT", "hyphen": "DASH", "underscore": "SOLID", "heavy": "SOLID",
               "middleDot": "DOT"}
MAX_TAB_TWIPS = 31680          # forward drops tab stops beyond 22 inches
# Word border style -> HWPX line type (same table as hwpx_write_styles.StylePool.border_id).
BORDER_TYPES = {"single": "SOLID", "dashed": "DASH", "dotted": "DOT", "double": "DOUBLE_SLIM",
                "dotDash": "DASH_DOT", "dotDotDash": "DASH_DOT_DOT", "wave": "WAVE",
                "thinThickSmallGap": "SLIM_THICK", "thickThinSmallGap": "THICK_SLIM",
                "thinThickThinSmallGap": "SLIM_THICK_SLIM", "doubleWave": "DOUBLE_WAVE"}
BORDER_APPROXIMATIONS = {"thinThickMediumGap": "SLIM_THICK", "thinThickLargeGap": "SLIM_THICK",
                         "thickThinMediumGap": "THICK_SLIM", "thickThinLargeGap": "THICK_SLIM",
                         "thinThickThinMediumGap": "SLIM_THICK_SLIM", "thinThickThinLargeGap": "SLIM_THICK_SLIM",
                         "triple": "SLIM_THICK_SLIM"}
BORDER_WIDTHS = (0.1, 0.12, 0.15, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6, 0.7, 1.0, 1.5, 2.0, 3.0, 4.0, 5.0)
BORDER_SIDES = ("top", "left", "bottom", "right")

ALIGNMENTS = {"left": "LEFT", "start": "LEFT", "center": "CENTER", "right": "RIGHT", "end": "RIGHT",
              "both": "JUSTIFY", "justify": "JUSTIFY", "distribute": "DISTRIBUTE",
              "distribute_space": "DISTRIBUTE_SPACE"}
LINE_TYPES = ("PERCENT", "FIXED", "BETWEEN_LINES", "AT_LEAST")
UNDERLINE_SHAPES = {"single": "SOLID", "words": "SOLID", "thick": "SOLID", "double": "DOUBLE",
                    "dotted": "DOT", "dottedHeavy": "DOT", "dash": "DASH", "dashedHeavy": "DASH",
                    "dashLong": "LONG_DASH", "dashLongHeavy": "LONG_DASH", "dotDash": "DASH_DOT",
                    "dashDotHeavy": "DASH_DOT", "dotDotDash": "DASH_DOT_DOT",
                    "dashDotDotHeavy": "DASH_DOT_DOT", "wave": "WAVE", "wavyHeavy": "WAVE",
                    "wavyDouble": "DOUBLE_WAVE"}
# ST_HighlightColor (ECMA-376 17.18.40) as RGB.
HIGHLIGHTS = {"black": "#000000", "blue": "#0000FF", "cyan": "#00FFFF", "green": "#00FF00",
              "magenta": "#FF00FF", "red": "#FF0000", "yellow": "#FFFF00", "white": "#FFFFFF",
              "darkBlue": "#000080", "darkCyan": "#008080", "darkGreen": "#008000",
              "darkMagenta": "#800080", "darkRed": "#800000", "darkYellow": "#808000",
              "darkGray": "#808080", "lightGray": "#C0C0C0"}
WORD_NUMBER_FORMATS = {
    "decimal": "DIGIT", "upperLetter": "LATIN_CAPITAL", "lowerLetter": "LATIN_SMALL",
    "upperRoman": "ROMAN_CAPITAL", "lowerRoman": "ROMAN_SMALL", "decimalEnclosedCircle": "CIRCLED_DIGIT",
    "ganada": "HANGUL_SYLLABLE", "chosung": "HANGUL_JAMO", "koreanCounting": "HANGUL_PHONETIC",
    "ideographTraditional": "HANJA_DIGIT"}
HWPX_NUMBER_FORMATS = frozenset(WORD_NUMBER_FORMATS.values()) | {
    "CIRCLED_LATIN_SMALL", "CIRCLED_LATIN_CAPITAL", "CIRCLED_HANGUL_SYLLABLE", "CIRCLED_HANGUL_JAMO",
    "IDEOGRAPH", "CIRCLED_IDEOGRAPH", "DECAGON_CIRCLE", "DECAGON_CIRCLE_HANJA"}


def _hh(name): return "{%s}%s" % (HH, name)
def _hp(name): return "{%s}%s" % (HP, name)
def _hc(name): return "{%s}%s" % (HC, name)
def _w(name): return "{%s}%s" % (W, name)
def _local(tag): return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def _numeric(value):
    return int(value) if value is not None and str(value).isascii() and str(value).isdecimal() else None


def _canon(el, skip_id=True):
    """Semantic identity of an entry, without its own id."""
    attrs = tuple(sorted((k, v) for k, v in el.attrib.items() if not (skip_id and k == "id")))
    return (el.tag, attrs, (el.text or "").strip(), tuple(_canon(c, False) for c in el if isinstance(c.tag, str)))


def _color(value, *, allow_none=False):
    """'#RRGGBB', 'RRGGBB', 'auto' or (shade only) 'none' to the HWPX form."""
    text = str(value).strip()
    if allow_none and text.lower() in ("none", "nil", "auto", ""):
        return "none"
    if text.lower() == "auto":
        return "#000000"
    if text in HIGHLIGHTS and allow_none:
        return HIGHLIGHTS[text]
    match = re.fullmatch(r"#?([0-9a-fA-F]{6})", text)
    if not match:
        raise ValueError("unsupported colour: %r" % (value,))
    return "#" + match.group(1).upper()


def _hex6(value):
    """'RRGGBB' upper case, or None for auto/empty/invalid."""
    text = str(value or "").strip().lstrip("#")
    return text.upper() if re.fullmatch(r"[0-9a-fA-F]{6}", text) else None


def border_line_type(style):
    """Word border style -> HWPX line type ('NONE' for nil/none; unknown styles draw SOLID)."""
    style = str(style or "none")
    if style in ("nil", "none"):
        return "NONE"
    return BORDER_TYPES.get(style, BORDER_APPROXIMATIONS.get(style, "SOLID"))


def border_width(size_eighths):
    """Word border size in eighths of a point -> the nearest HWPX width in mm."""
    mm = int(size_eighths) * 25.4 / 576
    return min(BORDER_WIDTHS, key=lambda x: abs(x - mm))


def shading_color(pattern, fill, foreground):
    """Flat colour a Word ``w:shd`` paints (as hwpx_write_styles.StylePool.border_id), '#RRGGBB' or None.

    Returns (colour, coverage percent or None, approximated). Stripe patterns are
    approximated by their area, as the Mode A writer does.
    """
    pattern = str(pattern or "clear")
    fill_hex, fg_hex = _hex6(fill), _hex6(foreground)
    if pattern in ("clear", "nil"):
        return ("#" + fill_hex if fill_hex else None), None, False
    background, front = "#" + (fill_hex or "FFFFFF"), "#" + (fg_hex or "000000")
    if pattern == "solid":
        coverage = 100.0
    elif re.fullmatch(r"pct(?:[0-9]|[1-9][0-9]|100)", pattern):
        n = int(pattern[3:])
        coverage = n + 0.5 if n in (12, 37, 62, 87) else float(n)
    else:
        coverage = 12.5 if pattern.startswith("thin") else 25.0
        if "Cross" in pattern:
            coverage = 100 - (100 - coverage) ** 2 / 100
    channels = [int(int(background[i:i + 2], 16) * (100 - coverage) / 100 +
                    int(front[i:i + 2], 16) * coverage / 100 + 0.5) for i in (1, 3, 5)]
    return "#" + "".join("%02X" % c for c in channels), coverage, pattern != "solid"


def word_border_side(el):
    """A Word border element (w:top, w:bdr, ...) as plain data (style, size, colour), or None when off."""
    if el is None:
        return None
    style = el.get(_w("val"), "none")
    if style in ("nil", "none"):
        return None
    size = _numeric(el.get(_w("sz")))
    return (style, 4 if size is None else size, _hex6(el.get(_w("color"))) or "auto")


def word_shading(el):
    """A Word ``w:shd`` as plain data (pattern, fill, colour), or None when it paints nothing."""
    if el is None:
        return None
    pattern = el.get(_w("val"), "clear")
    fill, colour = _hex6(el.get(_w("fill"))) or "auto", _hex6(el.get(_w("color"))) or "auto"
    if pattern in ("clear", "nil") and fill == "auto":
        return None
    return (pattern, fill, colour)


def _border_data(borders):
    """{side: (style, size, colour)} from a Word border container, a dict or None."""
    if borders is None:
        return {}
    if isinstance(borders, dict):
        return {k: v for k, v in borders.items() if v is not None}
    out = {}
    for child in borders:
        if isinstance(child.tag, str) and child.tag.startswith("{%s}" % W):
            side = word_border_side(child)
            if side is not None:
                out[{"start": "left", "end": "right"}.get(_local(child.tag), _local(child.tag))] = side
    return out


def _width_mm(text):
    try:
        return round(float(str(text or "0.1").split()[0]), 3)
    except ValueError:
        return None


def _border_fill_signature(node):
    """What a borderFill draws, for reuse: four sides, diagonals and a flat fill."""
    def side(name):
        item = node.find(_hh(name))
        kind = item.get("type", "NONE") if item is not None else "NONE"
        if kind == "NONE":
            return ("NONE",)
        return (kind, _width_mm(item.get("width")), (item.get("color") or "#000000").upper())
    sides = tuple(side(n) for n in ("leftBorder", "rightBorder", "topBorder", "bottomBorder"))
    diagonals = tuple((node.find(_hh(n)).get("type", "NONE") if node.find(_hh(n)) is not None else "NONE")
                      for n in ("slash", "backSlash"))
    brush = node.find(_hc("fillBrush"))
    if brush is None:
        fill = None
    else:
        win = brush.find(_hc("winBrush"))
        simple = (win is not None and len([c for c in brush if isinstance(c.tag, str)]) == 1
                  and win.get("hatchStyle") in (None, "", "NONE"))
        face = (win.get("faceColor") or "").upper() if win is not None else ""
        if simple:
            fill = None if face in ("", "NONE") else ("win", face, win.get("alpha", "0"))
        else:
            fill = ("complex", etree.tostring(brush))
    return (node.get("threeD", "0"), node.get("shadow", "0"), sides, diagonals, fill)


def _tab_stops_of(tab_pr):
    """(twips, type, leader) stops a ``hh:tabPr`` sets, read as hwpx_styles.tab_stops does."""
    def walk(parent):
        for item in parent:
            if not isinstance(item.tag, str):
                continue
            name = _local(item.tag)
            if name == "switch":
                cases = item.findall(_hp("case"))
                branch = next((c for c in cases
                               if any(str(v).endswith("/HwpUnitChar") for v in c.attrib.values())
                               and c.find(_hh("tabItem")) is not None
                               and all(t.get("unit") == "HWPUNIT" for t in c.findall(_hh("tabItem")))), None)
                if branch is None:
                    branch = item.find(_hp("default"))
                if branch is not None:
                    yield from walk(branch)
            elif name == "tabItem":
                pos = round(float(item.get("pos", "0")))
                yield (round(pos / 5) if item.get("unit") == "HWPUNIT" else round(pos / 10),
                       item.get("type", "LEFT"), item.get("leader", "NONE"))
    return tuple(sorted(walk(tab_pr)))


def word_tab_stops(tabs):
    """Word ``w:tabs`` (or (pos, val, leader) items) as sorted (twips, val, leader); 'clear' and list
    ('num') stops are left out."""
    if tabs is None:
        return ()
    if not hasattr(tabs, "tag"):
        return tuple(sorted((int(p), str(v), str(l or "none")) for p, v, l in tabs
                            if str(v) not in ("clear", "num")))
    out = []
    for tab in tabs:
        if tab.tag != _w("tab"):
            continue
        kind = tab.get(_w("val"), "left")
        pos = _numeric(str(tab.get(_w("pos"), "")).lstrip("-"))
        if kind in ("clear", "num") or pos is None:
            continue
        pos = -pos if str(tab.get(_w("pos"), "")).startswith("-") else pos
        out.append((pos, kind, tab.get(_w("leader"), "none")))
    return tuple(sorted(out))


def tab_representable(stops):
    """True when every Word stop has an HWPX tabItem (bar tabs, negative or far positions do not)."""
    return all(kind in TAB_TYPES and leader in TAB_LEADERS and 0 <= pos <= MAX_TAB_TWIPS
               for pos, kind, leader in stops)


def _insert_ordered(parent, element, order):
    name = _local(element.tag)
    rank = order.index(name) if name in order else len(order)
    for index, child in enumerate(parent):
        other = _local(child.tag)
        if other in order and order.index(other) > rank:
            parent.insert(index, element)
            return element
    parent.append(element)
    return element


def _parse_header(data):
    parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, huge_tree=True)
    root = etree.fromstring(data.encode("utf-8") if isinstance(data, str) else bytes(data), parser)
    if root.getroottree().docinfo.doctype:
        raise ValueError("DTD declarations are not supported in header.xml")
    return root


class TemplateHeaderAppender:
    """Append formatting entries to a template ``Contents/header.xml`` without touching its own.

    ``header`` is the header's bytes/str or its lxml root element. An element is
    edited in place; ``to_bytes()`` serializes the result in either case.
    Deduplication covers the entries appended by this instance.
    """

    def __init__(self, header):
        if isinstance(header, (bytes, bytearray, str)):
            self.root = _parse_header(header)
        elif isinstance(header, etree._Element):
            self.root = header
        else:
            raise TypeError("header must be bytes, str or an lxml element")
        if self.root.tag != _hh("head"):
            raise ValueError("header root must be hh:head")
        refs = self.root.findall(_hh("refList"))
        if len(refs) != 1:
            raise ValueError("header must have exactly one hh:refList")
        self.refs = refs[0]
        self._snapshot = self._entries()
        self._appended = {"charPr": {}, "paraPr": {}, "bullet": {}, "numbering": {}, "borderFill": {}, "tabPr": {}}
        self.appended = {"charPr": [], "paraPr": [], "bullet": [], "numbering": [], "font": [],
                         "borderFill": [], "tabPr": []}

    # ------------------------------------------------------------------ pools
    def _entries(self):
        """Serialized form of every entry currently in the header, by pool."""
        out = {}
        for pool in self.refs:
            if not isinstance(pool.tag, str):
                continue
            name = _local(pool.tag)
            if name == "fontfaces":
                for face in pool.findall(_hh("fontface")):
                    out["fontface:" + face.get("lang", "")] = [etree.tostring(f) for f in face.findall(_hh("font"))]
            else:
                out[name] = [etree.tostring(item) for item in pool if isinstance(item.tag, str)]
        return out

    def template_entries_unchanged(self):
        """True when every entry the template held is still present, byte-identical and in place."""
        now = self._entries()
        return all(now.get(key, [])[:len(items)] == items for key, items in self._snapshot.items())

    def _pool(self, name, create=False):
        pool = self.refs.find(_hh(name))
        if pool is None and create:
            pool = etree.Element(_hh(name), itemCnt="0")
            _insert_ordered(self.refs, pool, POOL_ORDER)
        return pool

    @staticmethod
    def _next_id(pool, kind, one_based):
        ids = [_numeric(item.get("id")) for item in pool.findall(_hh(kind))] if pool is not None else []
        ids = [i for i in ids if i is not None]
        if ids:
            return max(ids) + 1
        return 1 if one_based else 0

    @staticmethod
    def _count(pool, kind):
        pool.set("itemCnt", str(len(pool.findall(_hh(kind)))))

    def _find(self, pool_name, kind, ident):
        pool = self._pool(pool_name)
        wanted = _numeric(str(ident))
        if pool is not None and wanted is not None:
            for item in pool.findall(_hh(kind)):
                if _numeric(item.get("id")) == wanted:
                    return item
        raise KeyError("%s id %s is not in the header" % (kind, ident))

    def _append(self, pool_name, kind, node, base, one_based=False):
        key = _canon(node)
        if base is not None and key == _canon(base):
            return base.get("id")
        if key in self._appended[kind]:
            return self._appended[kind][key]
        pool = self._pool(pool_name, create=True)
        ident = str(self._next_id(pool, kind, one_based))
        node.set("id", ident)
        pool.append(node)
        self._count(pool, kind)
        self._appended[kind][key] = ident
        self.appended[kind].append(ident)
        return ident

    # ------------------------------------------------------------------ fonts
    def ensure_font(self, face, langs=None):
        """Register ``face`` in the given language groups (default: all seven); return {lang (lower case): font id}."""
        face = str(face or "").strip()
        if not face:
            raise ValueError("font name must not be empty")
        wanted = FONT_LANGS if langs is None else tuple(str(x).upper() for x in langs)
        if not wanted or any(lang not in FONT_LANGS for lang in wanted):
            raise ValueError("unknown font language group in %r" % (langs,))
        pool = self._pool("fontfaces")
        groups = {g.get("lang", "").upper(): g for g in pool.findall(_hh("fontface"))} if pool is not None else {}
        missing = [lang for lang in FONT_LANGS if lang not in groups]
        if missing:
            raise ValueError("header lacks font language groups: " + ", ".join(missing))
        out = {}
        for lang in wanted:
            group = groups[lang]
            found = next((f.get("id") for f in group.findall(_hh("font")) if f.get("face") == face), None)
            if found is None:
                found = str(self._next_id(group, "font", False))
                font = etree.SubElement(group, _hh("font"), id=found, face=face, type="TTF", isEmbedded="0")
                etree.SubElement(font, _hh("typeInfo"), familyType="FCAT_GOTHIC", weight="6", proportion="0",
                                 contrast="0", strokeVariation="1", armStyle="1", letterform="1", midline="1",
                                 xHeight="1")
                group.set("fontCnt", str(len(group.findall(_hh("font")))))
                self.appended["font"].append((lang, found))
            out[lang.lower()] = found
        return out

    # ------------------------------------------------------------------ charPr
    def ensure_char_pr(self, base_char_pr_id, overrides=None):
        """Clone charPr ``base_char_pr_id``, apply ``overrides`` and return the charPrIDRef to use.

        Keys: bold, italic, strike (bool); underline (bool or a Word ``w:u`` value);
        text_color ('#RRGGBB' | 'RRGGBB' | 'auto'); height_pt (points);
        highlight_color / shade_color (Word highlight name, '#RRGGBB' or 'none');
        font_name (a face for all seven font groups, or {lang: face} such as
        {'latin': 'Arial'} for the groups named; lang is a lower-case HWPX group).
        Stage F1: vert_align ('superscript' | 'subscript' | 'baseline'; one of
        hh:supscript/hh:subscript is kept); ratio (50..200), spacing (-50..50) and
        offset (-100..100) in percent, written to all seven language slots;
        char_border (a borderFill id, or one Word side (style, eighths, colour) drawn
        on all four sides, or None for no border; the old fill brush is kept).
        Returns the base id when nothing changes.
        """
        overrides = dict(overrides or {})
        unknown = set(overrides) - CHAR_KEYS
        if unknown:
            raise ValueError("unsupported charPr overrides: " + ", ".join(sorted(unknown)))
        base = self._find("charProperties", "charPr", base_char_pr_id)
        node = deepcopy(base)
        if "text_color" in overrides:
            node.set("textColor", _color(overrides["text_color"]))
        if "height_pt" in overrides:
            height = round(float(overrides["height_pt"]) * 100)
            if not 100 <= height <= 409600:
                raise ValueError("height_pt out of range: %r" % (overrides["height_pt"],))
            node.set("height", str(height))
        for key in ("highlight_color", "shade_color"):
            if key in overrides:
                node.set("shadeColor", _color(overrides[key], allow_none=True))
        for key in ("italic", "bold"):
            if key in overrides:
                for old in node.findall(_hh(key)):
                    node.remove(old)
                if overrides[key]:
                    _insert_ordered(node, etree.Element(_hh(key)), CHAR_ORDER)
        if "underline" in overrides:
            value = overrides["underline"]
            on = bool(value) and str(value) not in ("none", "0", "false", "False")
            line = node.find(_hh("underline"))
            if line is None:
                line = _insert_ordered(node, etree.Element(_hh("underline"), type="NONE", shape="SOLID",
                                                           color="#000000"), CHAR_ORDER)
            was_on = line.get("type", "NONE") != "NONE"
            line.set("type", "BOTTOM" if on else "NONE")
            if on:
                line.set("shape", UNDERLINE_SHAPES.get(value, "SOLID") if isinstance(value, str) else
                         (line.get("shape") or "SOLID"))
                if not was_on:
                    line.set("color", node.get("textColor", "#000000"))
        if "strike" in overrides:
            strike = node.find(_hh("strikeout"))
            if strike is None:
                strike = _insert_ordered(node, etree.Element(_hh("strikeout"), shape="NONE", color="#000000"),
                                         CHAR_ORDER)
            if overrides["strike"]:
                if strike.get("shape", "NONE") in ("NONE", "3D"):
                    strike.set("shape", "CONTINUOUS")
                    strike.set("color", node.get("textColor", "#000000"))
            else:
                strike.set("shape", "NONE")
        if "font_name" in overrides:
            faces = overrides["font_name"]
            faces = faces if isinstance(faces, dict) else {lang.lower(): faces for lang in FONT_LANGS}
            refs = node.find(_hh("fontRef"))
            if refs is None:
                refs = _insert_ordered(node, etree.Element(_hh("fontRef")), CHAR_ORDER)
            for lang, face in faces.items():
                for group, ident in self.ensure_font(face, [lang]).items():
                    refs.set(group, ident)
        if "vert_align" in overrides:
            value = str(overrides["vert_align"] or "baseline")
            if value not in VERT_ALIGNS:
                raise ValueError("unsupported vert_align: %r" % (value,))
            for name in ("supscript", "subscript"):
                for old in node.findall(_hh(name)):
                    node.remove(old)
            if VERT_ALIGNS[value]:
                _insert_ordered(node, etree.Element(_hh(VERT_ALIGNS[value])), CHAR_ORDER)
        for key in ("ratio", "spacing", "offset"):
            if key in overrides:
                value = int(overrides[key])
                low, high = CHAR_PERCENT_RANGES[key]
                if not low <= value <= high:
                    raise ValueError("%s out of range: %r" % (key, overrides[key]))
                element = node.find(_hh(key))
                if element is None:
                    element = _insert_ordered(node, etree.Element(_hh(key), {
                        lang.lower(): CHAR_PERCENT_DEFAULTS[key] for lang in FONT_LANGS}), CHAR_ORDER)
                for lang in FONT_LANGS:
                    element.set(lang.lower(), str(value))
        if "char_border" in overrides:
            value = overrides["char_border"]
            if isinstance(value, (str, int)) and not isinstance(value, bool):
                self._find("borderFills", "borderFill", value)
                ident = str(value)
            else:
                old = node.get("borderFillIDRef")
                try:
                    keep = self._find("borderFills", "borderFill", old) if old is not None else None
                except KeyError:
                    keep = None
                sides = {} if value is None else {side: tuple(value) for side in BORDER_SIDES}
                ident = self.ensure_border_fill(sides, None, fill_from=keep)
            node.set("borderFillIDRef", ident)
        return self._append("charProperties", "charPr", node, base)

    # ------------------------------------------------------------------ borderFill / tabPr
    def ensure_border_fill(self, borders=None, shading=None, *, fill_from=None):
        """Return a ``hh:borderFill`` id drawing ``borders`` and ``shading``; reuse an equivalent entry.

        ``borders``: a Word border container (``w:pBdr``, ``w:tcBorders``), or
        {side: (style, eighths of a point, 'RRGGBB'|'auto')} with sides top/left/bottom/right.
        ``shading``: a ``w:shd`` element, (pattern, fill, colour) or None. ``fill_from``:
        an existing borderFill whose fill brush is kept when ``shading`` is None.
        Mapping follows hwpx_write_styles.StylePool.border_id (Mode A). A template
        entry that draws the same thing is reused; otherwise a new 1-based entry is appended.
        """
        sides = _border_data(borders)
        extra = set(sides) - set(BORDER_SIDES)
        if extra:
            raise ValueError("unsupported border sides: " + ", ".join(sorted(extra)))
        if shading is not None and hasattr(shading, "tag"):
            shading = word_shading(shading)
        node = etree.Element(_hh("borderFill"), id="0", threeD="0", shadow="0", centerLine="NONE",
                             breakCellSeparateLine="0")
        etree.SubElement(node, _hh("slash"), type="NONE", Crooked="0", isCounter="0")
        etree.SubElement(node, _hh("backSlash"), type="NONE", Crooked="0", isCounter="0")
        for side, name in (("left", "leftBorder"), ("right", "rightBorder"), ("top", "topBorder"),
                           ("bottom", "bottomBorder")):
            item = sides.get(side)
            if item is None:
                etree.SubElement(node, _hh(name), type="NONE", width="0.1 mm", color="#000000")
            else:
                style, size, colour = item
                etree.SubElement(node, _hh(name), type=border_line_type(style),
                                 width="%s mm" % border_width(size),
                                 color="#" + (_hex6(colour) or "000000"))
        etree.SubElement(node, _hh("diagonal"), type="NONE", width="0.1 mm", color="#000000")
        face = shading_color(*shading)[0] if shading is not None else None
        if face:
            brush = etree.SubElement(node, _hc("fillBrush"), nsmap={"hc": HC})
            etree.SubElement(brush, _hc("winBrush"), faceColor=face, hatchColor="#000000", alpha="0")
        elif shading is None and fill_from is not None and fill_from.find(_hc("fillBrush")) is not None:
            node.append(deepcopy(fill_from.find(_hc("fillBrush"))))
        return self._reuse_or_append("borderFills", "borderFill", node, _border_fill_signature, one_based=True)

    def ensure_tab_pr(self, tabs, *, base_tab_pr_id=None):
        """Return a ``hh:tabPr`` id holding Word tab stops ``tabs``; reuse an equivalent entry.

        ``tabs``: a ``w:tabs`` element or (twips, val, leader) items. Positions are
        written as Hancom does: ``hp:case`` (HwpUnitChar) in HWPUNIT = twips x 5 with
        ``unit="HWPUNIT"``, ``hp:default`` at twice that value without a unit.
        autoTabLeft/autoTabRight come from ``base_tab_pr_id`` when given.
        """
        stops = word_tab_stops(tabs)
        if not tab_representable(stops):
            raise ValueError("tab stops without an HWPX equivalent: %r" % (stops,))
        flags = {"autoTabLeft": "0", "autoTabRight": "0"}
        if base_tab_pr_id is not None:
            try:
                base = self._find("tabProperties", "tabPr", base_tab_pr_id)
                flags = {k: base.get(k, v) for k, v in flags.items()}
            except KeyError:
                pass
        node = etree.Element(_hh("tabPr"), id="0", **flags)
        if stops:
            switch = etree.SubElement(node, _hp("switch"), nsmap={"hp": HP})
            case = etree.SubElement(switch, _hp("case"), {_hp("required-namespace"): HWPUNIT_CHAR_NS})
            default = etree.SubElement(switch, _hp("default"))
            for pos, kind, leader in stops:
                attrs = {"type": TAB_TYPES[kind], "leader": TAB_LEADERS[leader]}
                etree.SubElement(case, _hh("tabItem"), pos=str(pos * 5), unit="HWPUNIT", **attrs)
                etree.SubElement(default, _hh("tabItem"), pos=str(pos * 10), **attrs)
        return self._reuse_or_append("tabProperties", "tabPr", node,
                                     lambda n: (n.get("autoTabLeft", "0"), n.get("autoTabRight", "0"),
                                                _tab_stops_of(n)), one_based=False)

    def _reuse_or_append(self, pool_name, kind, node, signature, one_based):
        pool = self._pool(pool_name)
        wanted = signature(node)
        if pool is not None:
            for item in pool.findall(_hh(kind)):
                if _numeric(item.get("id")) is not None and signature(item) == wanted:
                    return item.get("id")
        return self._append(pool_name, kind, node, None, one_based=one_based)

    # ------------------------------------------------------------------ paraPr
    def ensure_para_pr(self, base_para_pr_id, overrides=None):
        """Clone paraPr ``base_para_pr_id``, apply ``overrides`` and return the paraPrIDRef to use.

        Keys: alignment (LEFT | CENTER | RIGHT | JUSTIFY | DISTRIBUTE | DISTRIBUTE_SPACE,
        or the Word ``w:jc`` value); prev, next, left, right, intent (HWPUNIT);
        line_spacing (+ optional line_spacing_type PERCENT | FIXED | AT_LEAST | BETWEEN_LINES);
        line_spacing_scale (factor applied to existing PERCENT spacing);
        heading ({'type': 'BULLET' | 'NUMBER' | 'NONE', 'id_ref': id, 'level': 0-based}).
        Stage F1: keep_next, keep_lines, page_break_before, widow_orphan (bool, to
        hh:breakSetting); tab_pr (a tabPr id, or Word tab stops for ensure_tab_pr,
        keeping the base tabPr's auto-tab flags); border_fill (a borderFill id, or
        {'borders': w:pBdr | {side: ...}, 'shading': w:shd | (pattern, fill, colour)}).
        Every margin/lineSpacing copy is written: direct children, ``hp:case`` and
        ``hp:default`` (HWPUNIT values doubled in ``hp:default``).
        """
        overrides = dict(overrides or {})
        unknown = set(overrides) - PARA_KEYS
        if unknown:
            raise ValueError("unsupported paraPr overrides: " + ", ".join(sorted(unknown)))
        if "line_spacing_type" in overrides and "line_spacing" not in overrides:
            raise ValueError("line_spacing_type needs line_spacing")
        if "line_spacing_scale" in overrides and "line_spacing" in overrides:
            raise ValueError("line_spacing and line_spacing_scale are exclusive")
        base = self._find("paraProperties", "paraPr", base_para_pr_id)
        node = deepcopy(base)
        if "alignment" in overrides:
            raw = str(overrides["alignment"])
            value = ALIGNMENTS.get(raw, ALIGNMENTS.get(raw.lower(), raw.upper() if raw.isupper() else None))
            if value not in ALIGNMENTS.values():
                raise ValueError("unsupported alignment: %r" % raw)
            align = node.find(_hh("align"))
            if align is None:
                align = _insert_ordered(node, etree.Element(_hh("align"), vertical="BASELINE"), PARA_ORDER)
            align.set("horizontal", value)
        if "heading" in overrides:
            self._apply_heading(node, overrides["heading"])
        margins = {k: int(overrides[k]) for k in MARGIN_FIELDS if k in overrides}
        if margins:
            containers = list(node.iter(_hh("margin")))
            if not containers:
                containers = [_insert_ordered(node, etree.Element(_hh("margin")), PARA_ORDER)]
            for margin in containers:
                factor = 2 if self._legacy_branch(margin, node) else 1
                for name, value in margins.items():
                    item = margin.find(_hc(name))
                    if item is None:
                        item = etree.SubElement(margin, _hc(name), value="0", unit="HWPUNIT")
                    item.set("value", str(value * factor))
        if "line_spacing" in overrides or "line_spacing_scale" in overrides:
            spacings = list(node.iter(_hh("lineSpacing")))
            if not spacings:
                spacings = [_insert_ordered(node, etree.Element(_hh("lineSpacing"), type="PERCENT", value="160",
                                                                unit="HWPUNIT"), PARA_ORDER)]
            for spacing in spacings:
                factor = 2 if self._legacy_branch(spacing, node) else 1
                if "line_spacing_scale" in overrides:
                    scale = float(overrides["line_spacing_scale"])
                    if scale <= 0:
                        raise ValueError("line_spacing_scale must be positive")
                    if spacing.get("type", "PERCENT") == "PERCENT":
                        spacing.set("value", str(max(1, round(int(spacing.get("value", "100")) * scale))))
                    continue
                kind = str(overrides.get("line_spacing_type", spacing.get("type", "PERCENT"))).upper()
                if kind not in LINE_TYPES:
                    raise ValueError("unsupported line_spacing_type: %r" % kind)
                value = int(overrides["line_spacing"])
                if value <= 0:
                    raise ValueError("line_spacing must be positive")
                spacing.set("type", kind)
                spacing.set("value", str(value if kind == "PERCENT" else value * factor))
                spacing.set("unit", "HWPUNIT")
        flags = {BREAK_FLAGS[k]: ("1" if overrides[k] else "0") for k in BREAK_FLAGS if k in overrides}
        if flags:
            setting = node.find(_hh("breakSetting"))
            if setting is None:
                setting = _insert_ordered(node, etree.Element(
                    _hh("breakSetting"), breakLatinWord="KEEP_WORD", breakNonLatinWord="KEEP_WORD", widowOrphan="0",
                    keepWithNext="0", keepLines="0", pageBreakBefore="0", lineWrap="BREAK"), PARA_ORDER)
            for name, value in flags.items():
                setting.set(name, value)
        if "tab_pr" in overrides:
            value = overrides["tab_pr"]
            if isinstance(value, (str, int)) and not isinstance(value, bool):
                self._find("tabProperties", "tabPr", value)
                node.set("tabPrIDRef", str(value))
            else:
                node.set("tabPrIDRef", self.ensure_tab_pr(value or (), base_tab_pr_id=node.get("tabPrIDRef")))
        if "border_fill" in overrides:
            value = overrides["border_fill"]
            if isinstance(value, (str, int)) and not isinstance(value, bool):
                self._find("borderFills", "borderFill", value)
                ident = str(value)
            else:
                value = dict(value or {})
                ident = self.ensure_border_fill(value.get("borders"), value.get("shading"))
            border = node.find(_hh("border"))
            if border is None:
                border = _insert_ordered(node, etree.Element(
                    _hh("border"), borderFillIDRef=ident, offsetLeft="0", offsetRight="0", offsetTop="0",
                    offsetBottom="0", connect="0", ignoreMargin="0"), PARA_ORDER)
            border.set("borderFillIDRef", ident)
        return self._append("paraProperties", "paraPr", node, base)

    @staticmethod
    def _legacy_branch(element, stop):
        for ancestor in element.iterancestors():
            if ancestor is stop:
                return False
            if ancestor.tag == _hp("default"):
                return True
        return False

    def _apply_heading(self, node, heading):
        heading = dict(heading or {})
        kind = str(heading.get("type", "NONE")).upper()
        level = int(heading.get("level", 0))
        ident = str(heading.get("id_ref", heading.get("idRef", "0")))
        if kind == "NONE":
            ident, level = "0", 0
        elif kind == "BULLET":
            self._find("bullets", "bullet", ident)
        elif kind == "NUMBER":
            definition = self._find("numberings", "numbering", ident)
            if definition.find("%s[@level='%d']" % (_hh("paraHead"), level + 1)) is None:
                raise ValueError("numbering %s has no level %d" % (ident, level))
        else:
            raise ValueError("unsupported heading type: %r" % kind)
        if not 0 <= level <= 9:
            raise ValueError("heading level out of range: %r" % level)
        element = node.find(_hh("heading"))
        if element is None:
            element = _insert_ordered(node, etree.Element(_hh("heading")), PARA_ORDER)
        element.set("type", kind)
        element.set("idRef", ident)
        element.set("level", str(level))

    # ------------------------------------------------------------------ lists
    def ensure_bullet(self, symbol):
        """Append a 1-based ``hh:bullet`` drawing ``symbol``; return its id."""
        symbol = str(symbol or "")
        if len(symbol) != 1 or ord(symbol) < 32:
            raise ValueError("bullet symbol must be one printable character")
        node = etree.Element(_hh("bullet"), id="0", char=symbol, useImage="0")
        etree.SubElement(node, _hh("paraHead"), level="0", align="LEFT", useInstWidth="0", autoIndent="1",
                         widthAdjust="0", textOffsetType="PERCENT", textOffset="50", numFormat="DIGIT",
                         charPrIDRef=INHERITED_CHAR, checkable="0")
        return self._append("bullets", "bullet", node, None, one_based=True)

    def ensure_numbering(self, num_fmt="DIGIT", lvl_text="^1.", *, start=1):
        """Append a 1-based single-level ``hh:numbering``; return its id.

        ``num_fmt`` is an HWPX numFormat or a Word ``w:numFmt`` value; ``lvl_text``
        accepts Word ``%1`` or HWPX ``^1`` placeholders. Use heading level 0.
        """
        return self.ensure_numbering_levels({0: (num_fmt, lvl_text, start)})

    def ensure_numbering_levels(self, levels):
        """Append a 1-based multi-level ``hh:numbering``; return its id.

        ``levels`` maps a 0-based Word level to (numFmt, lvlText, start), as
        ensure_numbering takes them. Levels below the highest one that are not
        given are filled with DIGIT '^n.' starting at 1, so that heading level n
        always finds its ``paraHead level=n+1``. A single level 0 gives exactly
        the entry ensure_numbering appends.
        """
        levels = {int(k): v for k, v in dict(levels or {}).items()}
        if not levels or min(levels) < 0 or max(levels) > 9:
            raise ValueError("numbering levels must be within 0..9")
        node = etree.Element(_hh("numbering"), id="0", start="0")
        for level in range(max(levels) + 1):
            num_fmt, lvl_text, start = levels.get(level, ("DIGIT", "^%d." % (level + 1), 1))
            fmt = WORD_NUMBER_FORMATS.get(num_fmt, num_fmt)
            if fmt not in HWPX_NUMBER_FORMATS:
                raise ValueError("unsupported numbering format: %r" % (num_fmt,))
            start = int(start)
            if start < 0:
                raise ValueError("numbering start must not be negative")
            head = etree.SubElement(node, _hh("paraHead"), start=str(start), level=str(level + 1), align="LEFT",
                                    useInstWidth="1", autoIndent="1", widthAdjust="0", textOffsetType="PERCENT",
                                    textOffset="50", numFormat=fmt, charPrIDRef=INHERITED_CHAR, checkable="0")
            head.text = re.sub(r"%(\d+)", r"^\1", str(lvl_text))
        return self._append("numberings", "numbering", node, None, one_based=True)

    # ------------------------------------------------------------------ output
    def to_bytes(self):
        return etree.tostring(self.root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ====================================================================== Word lists (Stage F1)
# Symbol-font bullet codes Word stores in lvlText -> the glyph drawn (as hwpx_rt_apply._BULLET_GLYPHS).
BULLET_GLYPHS = {"": "•", "": "▪", "": "➢", "": "❖",
                 "": "✓", "": "■", "": "□", "o": "○",
                 "": "●", "": "◆"}


def word_list_levels(numbering_root, num_id):
    """{ilvl: (numFmt, lvlText, start)} of Word list ``num_id`` (lvlOverride/startOverride applied)."""
    if numbering_root is None:
        return {}
    num = next((n for n in numbering_root.findall(_w("num")) if n.get(_w("numId")) == str(num_id)), None)
    if num is None:
        return {}
    ref = _wval(num.find(_w("abstractNumId")))
    abstract = next((a for a in numbering_root.findall(_w("abstractNum"))
                     if ref is not None and a.get(_w("abstractNumId")) == ref), None)
    out = {}

    def read(lvl, into):
        level = _numeric(lvl.get(_w("ilvl")))
        if level is None:
            return
        fmt, text, start = lvl.find(_w("numFmt")), lvl.find(_w("lvlText")), lvl.find(_w("start"))
        into[level] = (_wval(fmt, default="decimal") if fmt is not None else "decimal",
                       _wval(text, default="") if text is not None else "",
                       _int(_wval(start), 1) if start is not None else 1)
    if abstract is not None:
        for lvl in abstract.findall(_w("lvl")):
            read(lvl, out)
    for override in num.findall(_w("lvlOverride")):
        level = _numeric(override.get(_w("ilvl")))
        if level is None:
            continue
        lvl = override.find(_w("lvl"))
        if lvl is not None:
            read(lvl, out)
        start = override.find(_w("startOverride"))
        if start is not None and level in out:
            out[level] = out[level][:2] + (_int(_wval(start), out[level][2]),)
    return out


def heading_from_word(appender, numbering_root, num_id, ilvl):
    """ensure_para_pr ``heading`` for a Word list paragraph (numId, ilvl), or None when unrepresentable.

    The Word level is kept as the HWPX heading level. A bullet level gets a
    one-character ``hh:bullet``; a numbered level gets a multi-level
    ``hh:numbering`` holding levels 0..ilvl (ensure_numbering_levels). Levels
    below ilvl that HWPX cannot number are replaced by DIGIT unless the shown
    text refers to them. numId 0/None means "no list".
    """
    if num_id in (None, "", "0", 0):
        return {"type": "NONE"}
    level = int(ilvl or 0)
    if not 0 <= level <= 9:
        return None
    levels = word_list_levels(numbering_root, num_id)
    if level not in levels:
        return None
    fmt, text, start = levels[level]
    try:
        if fmt == "bullet":
            symbol = BULLET_GLYPHS.get(text, text if text and not ("" <= text[0] <= "") else "•")
            return {"type": "BULLET", "id_ref": appender.ensure_bullet(symbol[:1] or "•"), "level": level}
        if fmt == "none" or WORD_NUMBER_FORMATS.get(fmt, fmt) not in HWPX_NUMBER_FORMATS:
            return None
        wanted = {}
        for lv in range(level + 1):
            item = levels.get(lv, ("decimal", "%%%d." % (lv + 1), 1))
            if WORD_NUMBER_FORMATS.get(item[0], item[0]) not in HWPX_NUMBER_FORMATS:
                if "%%%d" % (lv + 1) in (text or ""):
                    return None
                item = ("decimal", item[1], item[2])
            wanted[lv] = (item[0], item[1] or "%%%d." % (lv + 1), item[2])
        ident = appender.ensure_numbering_levels(wanted)
    except (ValueError, KeyError):
        return None
    return {"type": "NUMBER", "id_ref": ident, "level": level}


# ====================================================================== hyperlinks
def escape_command(value):
    """Escape a target for the Hancom ``Command`` parameter (inverse of hyperlinks.command_target)."""
    return str(value).replace("\\", "\\\\").replace(":", "\\:").replace(";", "\\;")


def next_field_id(*roots):
    """Field instance id above every fieldBegin@id / fieldEnd@beginIDRef in ``roots`` (sections)."""
    used = set()
    for root in roots:
        if root is None:
            continue
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            name = _local(el.tag)
            if name == "fieldBegin":
                used.add(_numeric(el.get("id")))
            elif name == "fieldEnd":
                used.add(_numeric(el.get("beginIDRef")))
    used.discard(None)
    candidate = max(used, default=0) + 1
    if candidate <= 0xFFFFFFFF:
        return candidate
    candidate = 1
    while candidate in used:
        candidate += 1
    return candidate


def build_hyperlink_runs(url, text, char_pr_id, *, field_id, text_char_pr_id=None):
    """Three ``hp:run`` elements: fieldBegin (HYPERLINK), the link text, fieldEnd.

    ``url`` must be an external target that ``hyperlinks.external_uri`` accepts; the
    normalized URI is stored. ``field_id`` must be unique in the section (see
    ``next_field_id``). ``text_char_pr_id`` defaults to ``char_pr_id``.
    """
    uri = external_uri(str(url or ""))
    if uri is None:
        raise ValueError("not a valid external hyperlink target: %r" % (url,))
    if not text:
        raise ValueError("hyperlink text must not be empty")
    if re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", str(text)):
        raise ValueError("hyperlink text contains control characters")
    ident = int(field_id)
    if not 0 < ident <= 0xFFFFFFFF:
        raise ValueError("field_id out of range")
    char = str(char_pr_id)
    body_char = str(char_pr_id if text_char_pr_id is None else text_char_pr_id)
    nsmap = {"hp": HP}
    begin_run = etree.Element(_hp("run"), nsmap=nsmap, charPrIDRef=char)
    begin = etree.SubElement(etree.SubElement(begin_run, _hp("ctrl")), _hp("fieldBegin"),
                             id=str(ident), type="HYPERLINK", name="", editable="0", dirty="0",
                             zorder="-1", fieldid=HYPERLINK_FIELD_ID)
    params = etree.SubElement(begin, _hp("parameters"), cnt="6", name="")
    etree.SubElement(params, _hp("integerParam"), name="Prop").text = "0"
    for name, value in (("Command", escape_command(uri) + ";1;0;0;"), ("Path", uri),
                        ("Category", "HWPHYPERLINK_TYPE_URL"),
                        ("TargetType", "HWPHYPERLINK_TARGET_BOOKMARK"),
                        ("DocOpenType", "HWPHYPERLINK_JUMP_CURRENTTAB")):
        etree.SubElement(params, _hp("stringParam"), name=name).text = value
    text_run = etree.Element(_hp("run"), nsmap=nsmap, charPrIDRef=body_char)
    etree.SubElement(text_run, _hp("t")).text = str(text)
    end_run = etree.Element(_hp("run"), nsmap=nsmap, charPrIDRef=char)
    etree.SubElement(etree.SubElement(end_run, _hp("ctrl")), _hp("fieldEnd"),
                     beginIDRef=str(ident), fieldid=HYPERLINK_FIELD_ID)
    return [begin_run, text_run, end_run]


# ====================================================================== DOCX deltas
RUN_KINDS = ("bold", "italic", "underline", "strike", "color", "size", "font", "highlight", "style",
             # Stage F1
             "vert_align", "char_scale", "char_spacing", "char_offset", "char_border")
PARA_KINDS = ("alignment", "spacing", "style", "list",
              # Stage F1
              "para_border", "tabs", "keep_next", "keep_lines", "page_break_before", "widow_control")
# Word's meaning of an absent element. widowControl is on unless switched off.
_RUN_DEFAULTS = {"bold": False, "italic": False, "underline": "none", "strike": False, "color": "auto",
                 "size": None, "font": {}, "_highlight": "none", "_shd": "none",
                 "vert_align": "baseline", "char_scale": 100, "char_spacing": 0, "char_offset": 0, "char_border": None,
                 "_fit": False}
_PARA_DEFAULTS = {"alignment": "left", "spacing": {"before": 0, "after": 0, "ind_left": 0, "ind_right": 0,
                                                    "ind_firstLine": 0}, "list": None,
                  "_pbdr": {}, "_pshd": None, "_tabs": {}, "keep_next": False, "keep_lines": False,
                  "page_break_before": False, "widow_control": True}
_FONT_SLOTS = ("ascii", "hAnsi", "eastAsia", "cs")
_PARA_FLAGS = {"keepNext": "keep_next", "keepLines": "keep_lines", "pageBreakBefore": "page_break_before",
               "widowControl": "widow_control"}
_PBDR_SIDES = ("top", "left", "bottom", "right", "between", "bar")


def word_font_identity(face):
    # Word for Mac rewrites the Korean family name to the English name.
    # Both are name ID 1 records in the same regular Malgun Gothic font.
    return "Malgun Gothic" if face == "맑은 고딕" else face


# Word property tag -> reported kind, for hwpx_align.FORMAT_KINDS (F-I replaces that table
# with this one). The first block is FORMAT_KINDS verbatim; 'spacing' is one tag for the
# paragraph (before/after/line) and the run (w:val, kind char_spacing): _property_values
# must read w:val as well for the run case. 'shd' stays 'highlight' for run and paragraph.
REPORTABLE_TAGS = {'b': 'bold', 'bCs': 'bold', 'i': 'italic', 'iCs': 'italic', 'u': 'underline', 'strike': 'strike',
                   'dstrike': 'strike', 'color': 'colour', 'sz': 'size', 'szCs': 'size', 'rFonts': 'font',
                   'jc': 'alignment', 'spacing': 'spacing', 'ind': 'spacing', 'highlight': 'highlight',
                   'shd': 'highlight', 'pStyle': 'style', 'rStyle': 'style', 'numPr': 'list',
                   # Stage F1: silently dropped before
                   'vertAlign': 'vert_align', 'w': 'char_scale', 'position': 'char_offset', 'bdr': 'char_border',
                   'pBdr': 'para_border', 'tabs': 'tabs', 'keepNext': 'keep_next', 'keepLines': 'keep_lines',
                   'pageBreakBefore': 'page_break_before', 'widowControl': 'widow_control'}
# Run-level w:spacing@w:val is reported under this kind (REPORTABLE_TAGS cannot tell run from paragraph).
RUN_SPACING_KIND = "char_spacing"


def _wval(el, name="val", default=None):
    return el.get(_w(name), default) if el is not None else default


def _toggle(el):
    return str(_wval(el, default="true")).lower() not in ("0", "false", "off", "none")


def _int(value, default=0):
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _run_values(rpr):
    """Explicit run properties of one ``w:rPr`` (partial, merged later)."""
    out = {}
    if rpr is None:
        return out
    for child in rpr:
        name = _local(child.tag) if isinstance(child.tag, str) and child.tag.startswith("{%s}" % W) else ""
        if name == "b":
            out["bold"] = _toggle(child)
        elif name == "i":
            out["italic"] = _toggle(child)
        elif name == "u":
            out["underline"] = _wval(child, default="single")
        elif name in ("strike", "dstrike"):
            out["strike"] = out.get("strike", False) or _toggle(child)
        elif name == "color":
            value = _wval(child, default="auto")
            out["color"] = "auto" if value.lower() == "auto" else value.upper()
        elif name == "sz":
            out["size"] = _int(_wval(child), None)
        elif name == "rFonts":
            out["font"] = {slot: _wval(child, slot) for slot in _FONT_SLOTS if _wval(child, slot)}
        elif name == "highlight":
            out["_highlight"] = _wval(child, default="none")
        elif name == "shd":
            fill = (_wval(child, "fill") or "auto")
            out["_shd"] = "none" if fill.lower() in ("auto", "") else "#" + fill.upper()
        elif name == "vertAlign":
            out["vert_align"] = _wval(child, default="baseline")
        elif name == "w":
            out["char_scale"] = _int(_wval(child), 100)
        elif name == "spacing":
            out["char_spacing"] = _int(_wval(child), 0)
        elif name == "position":
            out["char_offset"] = _int(_wval(child), 0)
        elif name == "bdr":
            out["char_border"] = word_border_side(child)
    if rpr.find(_w("fitText")) is not None:
        # Word recomputes the spacing and scale of fit-to-width text on every save.
        out.pop("char_spacing", None)
        out.pop("char_scale", None)
        out["_fit"] = True
    return out


def _para_values(ppr):
    out = {}
    if ppr is None:
        return out
    spacing = {}
    for child in ppr:
        name = _local(child.tag) if isinstance(child.tag, str) and child.tag.startswith("{%s}" % W) else ""
        if name == "jc":
            value = _wval(child, default="left")
            out["alignment"] = {"start": "left", "end": "right"}.get(value, value)
        elif name == "spacing":
            for key in ("before", "after", "line", "lineRule"):
                if _wval(child, key) is not None:
                    spacing[key] = _wval(child, key) if key == "lineRule" else _int(_wval(child, key))
        elif name == "ind":
            for key, value in child.attrib.items():
                key = {"start": "left", "end": "right"}.get(_local(key), _local(key))
                if key == "hanging":
                    spacing["ind_firstLine"] = -_int(value)
                elif key in ("left", "right", "firstLine"):
                    spacing["ind_" + key] = _int(value)
        elif name == "numPr":
            num, level = child.find(_w("numId")), child.find(_w("ilvl"))
            out["list"] = {"numId": _wval(num, default="0"), "ilvl": _int(_wval(level), 0)}
        elif name == "pStyle":
            out["style"] = _wval(child)
        elif name in _PARA_FLAGS:
            out[_PARA_FLAGS[name]] = _toggle(child)
        elif name == "pBdr":
            sides = {}
            for side in child:
                if isinstance(side.tag, str) and side.tag.startswith("{%s}" % W):
                    key = {"start": "left", "end": "right"}.get(_local(side.tag), _local(side.tag))
                    if key in _PBDR_SIDES:
                        sides[key] = word_border_side(side)
            out["_pbdr"] = sides
        elif name == "shd":
            out["_pshd"] = word_shading(child)
        elif name == "tabs":
            stops = {}
            for tab in child:
                if tab.tag != _w("tab"):
                    continue
                pos = _int(_wval(tab, "pos"), None)
                kind = _wval(tab, default="left")
                if pos is None or kind == "num":
                    continue
                stops[pos] = None if kind == "clear" else (kind, _wval(tab, "leader") or "none")
            out["_tabs"] = stops
    if spacing:
        out["spacing"] = spacing
    return out


class _Sheet:
    """styles.xml resolution through basedOn (docDefaults, then the chain, then direct)."""

    def __init__(self, root):
        self.styles, self.default = {}, {}
        self.doc_ppr, self.doc_rpr = {}, {}
        if root is None:
            return
        defaults = root.find(_w("docDefaults"))
        if defaults is not None:
            self.doc_ppr = _para_values(defaults.find("%s/%s" % (_w("pPrDefault"), _w("pPr"))))
            self.doc_rpr = _run_values(defaults.find("%s/%s" % (_w("rPrDefault"), _w("rPr"))))
        for style in root.findall(_w("style")):
            ident = style.get(_w("styleId"))
            name, based = style.find(_w("name")), style.find(_w("basedOn"))
            self.styles[ident] = {"name": (_wval(name) or ident), "based": _wval(based),
                                  "ppr": _para_values(style.find(_w("pPr"))),
                                  "rpr": _run_values(style.find(_w("rPr")))}
            if str(style.get(_w("default"))).lower() in ("1", "true", "on"):
                self.default[style.get(_w("type"))] = ident

    def chain(self, ident, kind):
        ident = ident if ident in self.styles else self.default.get(kind)
        out, seen = [], set()
        while ident in self.styles and ident not in seen:
            seen.add(ident)
            out.append(self.styles[ident])
            ident = self.styles[ident]["based"]
        return list(reversed(out))

    def name(self, ident, kind):
        chain = self.chain(ident, kind)
        return " ".join(chain[-1]["name"].split()).lower() if chain else (ident or "")


def _merge(target, values):
    for key, value in values.items():
        if key in ("spacing", "font", "_pbdr", "_tabs") and isinstance(value, dict):
            # Borders merge by side and tab stops by position; None (nil side, clear tab) removes.
            target[key] = {**target.get(key, {}), **value}
        else:
            target[key] = value


def _finish_para(para):
    """Turn merged raw border/shading/tab data into comparable para_border and tabs values."""
    sides = tuple(sorted((k, v) for k, v in para.pop("_pbdr", {}).items() if v is not None))
    shading = para.pop("_pshd", None)
    para["para_border"] = (sides, shading) if sides or shading else None
    para["tabs"] = tuple(sorted((pos, kind, leader) for pos, item in para.pop("_tabs", {}).items()
                                if item is not None for kind, leader in (item,)))
    return para


def _own_runs(p):
    """``w:r`` elements whose nearest paragraph is ``p`` (works for lxml and ElementTree)."""
    def walk(node):
        for child in node:
            if child.tag == _w("p"):
                continue
            if child.tag == _w("r"):
                yield child
            else:
                yield from walk(child)
    return list(walk(p))


def _effective(p, sheet):
    ppr = p.find(_w("pPr"))
    direct = _para_values(ppr)
    style_id = direct.get("style")
    para = deepcopy(_PARA_DEFAULTS)
    _merge(para, sheet.doc_ppr)
    for item in sheet.chain(style_id, "paragraph"):
        _merge(para, item["ppr"])
    _merge(para, direct)
    _finish_para(para)
    para["style"] = sheet.name(style_id, "paragraph")
    base = deepcopy(_RUN_DEFAULTS)
    _merge(base, sheet.doc_rpr)
    for item in sheet.chain(style_id, "paragraph"):
        _merge(base, item["rpr"])
    chars = []
    for run in _own_runs(p):
        text = "".join(t.text or "" for t in run.findall(_w("t")))
        if not text:
            continue
        rpr = run.find(_w("rPr"))
        values = deepcopy(base)
        rstyle = _wval(rpr.find(_w("rStyle"))) if rpr is not None and rpr.find(_w("rStyle")) is not None else None
        if rstyle is not None:
            for item in sheet.chain(rstyle, "character"):
                _merge(values, item["rpr"])
        _merge(values, _run_values(rpr))
        values["style"] = sheet.name(rstyle, "character") if rstyle is not None else ""
        highlight = values.pop("_highlight", "none")
        shading = values.pop("_shd", "none")
        values["highlight"] = (highlight if highlight not in ("none", "") else shading)
        chars.extend((ch, values) for ch in text)
    return para, chars


def _para_compare_values(para):
    """Comparable form: lists compare as in-list + level; indents are dropped when a list is involved."""
    values = {"alignment": para.get("alignment", "left"), "style": para.get("style", ""),
              "spacing": dict(para.get("spacing", {}))}
    for kind in ("para_border", "tabs", "keep_next", "keep_lines", "page_break_before", "widow_control"):
        values[kind] = para.get(kind, _PARA_DEFAULTS.get(kind))
    item = para.get("list")
    values["list"] = ({"ilvl": item["ilvl"]} if item and item.get("numId", "0") not in ("0", "") else None)
    return values


def detect_formatting_deltas(baseline_p, current_p, *, baseline_styles=None, current_styles=None, _sheets=None):
    """Formatting differences between a baseline and an edited DOCX ``w:p``.

    Optional ``baseline_styles``/``current_styles`` are the ``word/styles.xml`` roots;
    with both, values are resolved through docDefaults and style chains (Word
    rewrites raw properties on save), otherwise direct properties are compared.
    Run values are compared character by character over the matching text.

    Returns ``{"changed", "kinds", "paragraph", "runs", "text_changed", "resolved_styles"}``:
    ``paragraph`` maps a kind to {"before", "after"}; ``runs`` lists spans
    {"start", "end", "text", "changes"} with offsets into the current paragraph's
    ``w:t`` text. Run kinds: bold italic underline strike color size font highlight
    style (rStyle name); paragraph kinds: alignment spacing style (pStyle name) list.
    Stage F1 run kinds: vert_align char_scale (w) char_spacing (w:spacing@val, twips)
    char_offset (position, half-points) char_border (bdr); spacing/offset changes
    also carry the run's "size". Stage F1 paragraph kinds: para_border (pBdr + shd)
    tabs keep_next keep_lines page_break_before widow_control.
    hwpx_align.FORMAT_KINDS calls color 'colour'. Pass both styles.xml roots in
    practice: the forward converter keeps run values in HRun character styles.
    """
    resolved = baseline_styles is not None and current_styles is not None
    # One immutable pair per document comparison, shared across paragraphs.
    bsheet, csheet = _sheets or (_Sheet(baseline_styles if resolved else None),
                                 _Sheet(current_styles if resolved else None))
    bpara, bchars = _effective(baseline_p, bsheet)
    cpara, cchars = _effective(current_p, csheet)
    paragraph = {}
    in_list = bool(bpara.get("list") or cpara.get("list"))
    if in_list:
        for para in (bpara, cpara):
            para["spacing"] = {k: v for k, v in para.get("spacing", {}).items() if not k.startswith("ind_")}
    bvals, cvals = _para_compare_values(bpara), _para_compare_values(cpara)
    for kind in PARA_KINDS:
        before, after = bvals[kind], cvals[kind]
        if kind == "tabs" and in_list:
            # The forward converter puts a list's suffix stop (left, no leader) in the
            # paragraph and Word moves it into the numbering part, like the indents:
            # left stops alone do not count as a change. The full stops are reported.
            plain = lambda stops: tuple(s for s in stops if s[1:] not in (("left", "none"), ("start", "none")))
            if plain(before) == plain(after):
                continue
        if kind == "list":
            before, after = bpara.get("list"), cpara.get("list")
            if bvals["list"] == cvals["list"]:
                continue
        elif kind == "spacing":
            keys = set(before) | set(after)
            defaults = _PARA_DEFAULTS["spacing"]
            before = {k: before.get(k, defaults.get(k)) for k in sorted(keys)}
            after = {k: after.get(k, defaults.get(k)) for k in sorted(keys)}
        if before != after:
            paragraph[kind] = {"before": before, "after": after}
    btext = "".join(c for c, _ in bchars)
    ctext = "".join(c for c, _ in cchars)
    spans = []
    matcher = SequenceMatcher(None, btext, ctext, autojunk=False)
    for block in matcher.get_matching_blocks():
        for offset in range(block.size):
            a, b = bchars[block.a + offset][1], cchars[block.b + offset][1]
            if a is b:
                continue
            changes = {}
            fit = a.get("_fit") or b.get("_fit")   # Word-computed on either side
            for kind in RUN_KINDS:
                if fit and kind in ("char_spacing", "char_scale"):
                    continue
                before, after = a.get(kind), b.get(kind)
                if kind == "font":
                    slots = set(before or {}) | set(after or {})
                    before = {s: (before or {}).get(s) for s in sorted(slots)}
                    after = {s: (after or {}).get(s) for s in sorted(slots)}
                    for slot in after:
                        if word_font_identity(before[slot]) == word_font_identity(after[slot]):
                            after[slot] = before[slot]
                if before != after:
                    changes[kind] = {"before": before, "after": after}
                    if kind in ("char_spacing", "char_offset"):
                        # Percent of the font size in HWPX: char_overrides needs the size.
                        changes[kind]["size"] = b.get("size")
            if not changes:
                continue
            index = block.b + offset
            last = spans[-1] if spans else None
            if last and last["end"] == index and last["changes"] == changes:
                last["end"] = index + 1
            else:
                spans.append({"start": index, "end": index + 1, "changes": changes})
    for span in spans:
        span["text"] = ctext[span["start"]:span["end"]]
    kinds = sorted(set(paragraph) | {k for span in spans for k in span["changes"]})
    return {"changed": bool(kinds), "kinds": kinds, "paragraph": paragraph, "runs": spans,
            "text_changed": btext != ctext, "resolved_styles": resolved}


def char_overrides(changes):
    """Map one run span's ``changes`` to ensure_char_pr overrides; return (overrides, unmapped kinds)."""
    out, unmapped = {}, []
    for kind, delta in changes.items():
        after = delta["after"]
        if kind in ("bold", "italic", "strike"):
            out[kind] = bool(after)
        elif kind == "underline":
            out["underline"] = after or "none"
        elif kind == "color":
            out["text_color"] = after or "auto"
        elif kind == "size" and after:
            out["height_pt"] = after / 2
        elif kind == "font":
            faces = _font_groups(delta["before"] or {}, after or {})
            if faces is None:
                unmapped.append(kind)
            else:
                out["font_name"] = faces
        elif kind == "highlight":
            out["highlight_color"] = after or "none"
        elif kind == "vert_align":
            if (after or "baseline") in VERT_ALIGNS:
                out["vert_align"] = after or "baseline"
            else:
                unmapped.append(kind)
        elif kind == "char_scale":
            value = _int(after, None)
            if value is not None and _in_range("ratio", value):
                out["ratio"] = value
            else:
                unmapped.append(kind)
        elif kind in ("char_spacing", "char_offset"):
            # Inverse of the forward converter: w:spacing = height*pct/500 twips and
            # w:position = height*pct/5000 half-points, height = half-points * 50.
            size = _int(delta.get("size"), None) or 20
            raw = _int(after, None)
            key = "spacing" if kind == "char_spacing" else "offset"
            value = None if raw is None else round(raw * (10 if key == "spacing" else 100) / size)
            if value is not None and _in_range(key, value):
                out[key] = value
            else:
                unmapped.append(kind)
        elif kind == "char_border":
            if after is None or (isinstance(after, tuple) and len(after) == 3 and _border_ok(after)):
                out["char_border"] = after
            else:
                unmapped.append(kind)
        else:
            unmapped.append(kind)
    return out, unmapped


def _in_range(key, value):
    low, high = CHAR_PERCENT_RANGES[key]
    return low <= value <= high


def _border_ok(side):
    style, size, colour = side
    return _numeric(str(size)) is not None and (colour == "auto" or _hex6(colour) is not None) and bool(style)


def _font_groups(before, after):
    """Changed Word font slots as {HWPX group: face}, a single face for all four, or None if unmappable."""
    changed = [slot for slot in _FONT_SLOTS if before.get(slot) != after.get(slot)]
    if not changed or any(not after.get(slot) for slot in changed):
        return None
    if {"ascii", "hAnsi"} & set(changed) and len({after.get("ascii"), after.get("hAnsi")} - {None}) > 1:
        return None   # Latin slots disagree: one HWPX latin group cannot hold both
    if set(changed) == set(_FONT_SLOTS) and len({after[slot] for slot in changed}) == 1:
        return after[changed[0]]
    return {group: after[slot] for slot in changed for group in WORD_FONT_GROUPS[slot]}


def para_overrides(paragraph):
    """Map ``detect_formatting_deltas(...)['paragraph']`` to ensure_para_pr overrides.

    Returns (overrides, unmapped). Twips become HWPUNIT (x5). An automatic line
    spacing change is applied as a ratio of the template's own percentage, since
    the forward converter calibrates percentages by font. Style and list changes
    are returned as unmapped: lists need ensure_bullet/ensure_numbering first.
    """
    out, unmapped = {}, []
    for kind, delta in paragraph.items():
        before, after = delta["before"], delta["after"]
        if kind == "alignment":
            out["alignment"] = after
        elif kind == "spacing":
            for src, dst in (("before", "prev"), ("after", "next"), ("ind_right", "right"),
                             ("ind_firstLine", "intent")):
                if before.get(src) != after.get(src) and after.get(src) is not None:
                    out[dst] = int(after[src]) * 5
            # Word left includes a hanging indent (forward: left = HWPX left + hanging).
            if any(before.get(k) != after.get(k) for k in ("ind_left", "ind_firstLine")):
                left, first = int(after.get("ind_left") or 0), int(after.get("ind_firstLine") or 0)
                out["left"] = (left + min(0, first)) * 5
            if (before.get("line"), before.get("lineRule")) != (after.get("line"), after.get("lineRule")):
                rule, line = after.get("lineRule") or "auto", after.get("line")
                old_rule, old_line = before.get("lineRule") or "auto", before.get("line")
                if line is None:
                    unmapped.append("spacing.line")
                elif rule == "auto" and old_rule == "auto" and old_line:
                    out["line_spacing_scale"] = int(line) / int(old_line)
                elif rule in ("exact", "atLeast"):
                    out["line_spacing"] = int(line) * 5
                    out["line_spacing_type"] = "FIXED" if rule == "exact" else "AT_LEAST"
                else:
                    unmapped.append("spacing.line")
        elif kind in ("keep_next", "keep_lines"):
            out[kind] = bool(after)
        elif kind == "page_break_before":
            # The forward converter also writes pageBreakBefore for hp:p pageBreak="1"
            # (a page break, Stage F3): switching it off here cannot be guaranteed.
            if after:
                out[kind] = True
            else:
                unmapped.append(kind)
        elif kind == "widow_control":
            out["widow_orphan"] = bool(after)
        elif kind == "tabs":
            stops = word_tab_stops(after or ())
            if tab_representable(stops):
                out["tab_pr"] = stops
            else:
                unmapped.append(kind)
        elif kind == "para_border":
            sides, shading = after if after else ((), None)
            sides = dict(sides)
            if set(sides) - set(BORDER_SIDES) or not all(_border_ok(s) for s in sides.values()):
                unmapped.append(kind)   # between/bar borders have no paraPr equivalent
            else:
                out["border_fill"] = {"borders": sides, "shading": shading}
        else:
            unmapped.append(kind)
    return out, unmapped
