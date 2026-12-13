"""Intern DOCX effective properties into a 2011 OWPML header."""
from copy import deepcopy
import re
import xml.etree.ElementTree as ET

if __package__:
    from .hwpx_package import _header, _xml, qn
    from .font_metrics import resolve_face, hwpx_line_span as win_span
    from .pua_map import symbol_font_glyphs
    from .hwpx_rt_formatting import (HIGHLIGHTS, HWPUNIT_CHAR_NS, TAB_LEADERS, TAB_TYPES, UNDERLINE_SHAPES,
                                     VERT_ALIGNS, shading_color, tab_representable, word_tab_stops)
else:
    from hwpx_package import _header, _xml, qn
    from font_metrics import resolve_face, hwpx_line_span as win_span
    from pua_map import symbol_font_glyphs
    from hwpx_rt_formatting import (HIGHLIGHTS, HWPUNIT_CHAR_NS, TAB_LEADERS, TAB_TYPES, UNDERLINE_SHAPES,
                                    VERT_ALIGNS, shading_color, tab_representable, word_tab_stops)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
SLOTS = ("hangul", "latin", "hanja", "japanese", "other", "symbol", "user")
LANGS = tuple(s.upper() for s in SLOTS)
NUMBER_FORMATS = {
    "decimal": "DIGIT", "upperLetter": "LATIN_CAPITAL", "lowerLetter": "LATIN_SMALL",
    "upperRoman": "ROMAN_CAPITAL", "lowerRoman": "ROMAN_SMALL",
    "decimalEnclosedCircle": "CIRCLED_DIGIT", "ganada": "HANGUL_SYLLABLE",
    "koreanCounting": "HANGUL_SYLLABLE", "koreanLegal": "HANGUL_SYLLABLE",
    "koreanDigital": "HANGUL_SYLLABLE", "chosung": "HANGUL_PHONETIC",
    "ideographTraditional": "HANJA_DIGIT", "chineseCounting": "HANJA_DIGIT",
    "ideographDigital": "HANJA_DIGIT", "circledLowerLetter": "CIRCLED_LATIN_SMALL",
    "circledUpperLetter": "CIRCLED_LATIN_CAPITAL", "none": "DIGIT",
}

def w(name): return "{%s}%s" % (W, name)
def child(el, name): return el.find(w(name)) if el is not None else None
def val(el, name="val", default=None):
    return el.get(w(name), default) if el is not None else default
def integer(value, default=0):
    try: return int(value)
    except (ValueError, TypeError): return default
def enabled(el): return el is not None and val(el, default="1").lower() not in ("0", "false", "off", "no")
def key(el): return ET.tostring(el, encoding="unicode") if el is not None else ""
def _semantic(el):
    return (el.tag, tuple(sorted((k, v) for k, v in el.attrib.items() if k != "id")),
            el.text or "", tuple(_semantic(c) for c in el))
def sub(parent, prefix, name, **attrs):
    return ET.SubElement(parent, qn(prefix, name), {k: str(v) for k, v in attrs.items()})
def rgb(value, default="#000000"):
    return "#" + value.upper() if value and re.fullmatch(r"[0-9a-fA-F]{6}", value) else default

def paragraph_run(block):
    """Match the first text-bearing run used by the forward converter."""
    runs = block.get("runs", [])
    return next((run.get("rPr") for run in runs
                 if any(item.get("kind") == "text" for item in run.get("items", []))),
                runs[0].get("rPr") if runs else None)

class StylePool:
    def __init__(self, document):
        self.document = document
        self.target_font = document.get("target_font")
        self.source_font_restored = 0
        self.changed_fonts = 0
        self.diagnostics = document.setdefault("diagnostics", [])
        self.root = ET.fromstring(_header(1))
        self.refs = self.root.find(qn("hh", "refList"))
        self.fonts = {s: {"Arial": "0"} for s in SLOTS}
        self.chars, self.paras, self.borders, self.styles = {}, {}, {}, {}
        self.tabs, self.tab_semantics = {}, {}
        self.char_semantics, self.para_semantics, self.border_semantics = {}, {}, {}
        self.number_refs = {}
        self.char_id(None); self.para_id(None); self.style_id(None)
        for section in document.get("sections", []): self._scan(section.get("blocks", []))
        for blocks in document.get("stories", {}).values(): self._scan(blocks)
        for kind in ("footnotes", "endnotes"):
            for blocks in document.get(kind, {}).values(): self._scan(blocks)

    def _diagnostic(self, detail):
        if detail not in self.diagnostics: self.diagnostics.append(detail)

    def _scan(self, blocks):
        for block in blocks:
            if block.get("kind") == "p":
                self.para_id(block.get("pPr")); self.style_id(block.get("pPr"))
                rpr = paragraph_run(block)
                self.para_id(block.get("pPr"), rpr, calibrated=True)
                self.style_id(block.get("pPr"), rpr, calibrated=True)
                for run in block.get("runs", []): self.char_id(run.get("rPr"))
            elif block.get("kind") == "tbl":
                self.border_id(child(block.get("tblPr"), "tblBorders"), child(block.get("tblPr"), "shd"))
                for row in block.get("rows", []):
                    for cell in row.get("cells", []):
                        self.border_id(child(cell.get("tcPr"), "tcBorders"), child(cell.get("tcPr"), "shd"), child(block.get("tblPr"), "tblBorders"))
                        self._scan(cell.get("blocks", []))

    def _pool(self, name): return self.refs.find(qn("hh", name))
    def _append(self, name, element):
        pool = self._pool(name); pool.append(element); pool.set("itemCnt", str(len(pool)))
    def _font(self, slot, face):
        fontmap = self.fonts[slot]
        if face not in fontmap:
            ident = str(len(fontmap)); fontmap[face] = ident
            facepool = next(x for x in self._pool("fontfaces") if x.get("lang") == slot.upper())
            template = deepcopy(facepool[0]); template.set("id", ident); template.set("face", face); facepool.append(template)
            facepool.set("fontCnt", str(len(facepool)))
        return fontmap[face]

    def char_id(self, rPr):
        k = key(rPr)
        if k in self.chars: return self.chars[k]
        pool = self._pool("charProperties")
        ident = str(len(pool)) if self.chars else "0"
        node = pool[0] if not self.chars else deepcopy(pool[0])
        node.set("id", ident)
        if self.target_font:
            refs = node.find(qn("hh", "fontRef"))
            for slot in SLOTS: refs.set(slot, self._font(slot, self.target_font))
            self.source_font_restored += 1
        if rPr is not None:
            fonts = child(rPr, "rFonts")
            latin = val(fonts, "ascii", val(fonts, "hAnsi", "Arial"))
            east = val(fonts, "eastAsia", latin)
            refs = node.find(qn("hh", "fontRef"))
            if not self.target_font:
                other = val(fonts, "cs") or latin
                # A direct face or a resolved non-empty a:ea takes precedence.
                hangul = val(fonts, "eastAsia") or self.document.get("theme_hangul", {}).get(
                    val(fonts, "eastAsiaTheme"), east)
                sid = val(child(rPr, "rStyle"))
                baseline, originals = self.document.get("source_styles", {}).get(sid, (None, {}))
                restored = changed = False
                for slot in SLOTS:
                    face = (hangul if slot == "hangul" else east if slot in ("hanja", "japanese")
                            else other if slot == "other" else latin)
                    if slot in originals:
                        if face == baseline:
                            face = originals[slot]
                            restored = True
                        else:
                            changed = True
                    refs.set(slot, self._font(slot, face))
                self.source_font_restored += int(restored)
                self.changed_fonts += int(changed)
            size = integer(val(child(rPr, "sz")), 20)
            node.set("height", str(max(1, size * 50)))
            width = child(rPr, "w")
            if width is not None:
                ratio = integer(val(width), 100)
                for slot in SLOTS: node.find(qn("hh", "ratio")).set(slot, str(ratio))
            spacing = child(rPr, "spacing")
            if spacing is not None:
                # One OOXML half-point is ten twips; HWPX spacing is a percentage of height.
                percent = round(integer(val(spacing)) * 10 / max(1, size))
                for slot in SLOTS: node.find(qn("hh", "spacing")).set(slot, str(percent))
            node.set("textColor", rgb(val(child(rPr, "color"))))
            for flag, dst in (("b", "bold"), ("i", "italic")):
                existing = node.find(qn("hh", dst))
                if existing is not None: node.remove(existing)
                if enabled(child(rPr, flag)):
                    mark = ET.Element(qn("hh", dst))
                    underline = node.find(qn("hh", "underline"))
                    node.insert(list(node).index(underline), mark)
            underline = node.find(qn("hh", "underline"))
            u = child(rPr, "u")
            underline.set("type", "BOTTOM" if u is not None and val(u, default="single") not in ("none", "0") else "NONE")
            underline.set("color", rgb(val(u, "color"), node.get("textColor")) if underline.get("type") != "NONE" else "#000000")
            if underline.get("type") != "NONE":
                underline.set("shape", UNDERLINE_SHAPES.get(val(u, default="single"), "SOLID"))
            # Stage F1: the forward converter writes these from charPr; keep them symmetric.
            if enabled(child(rPr, "strike")) or enabled(child(rPr, "dstrike")):
                strike = node.find(qn("hh", "strikeout"))
                strike.set("shape", "CONTINUOUS"); strike.set("color", node.get("textColor"))
            mark = VERT_ALIGNS.get(val(child(rPr, "vertAlign"), default="baseline"))
            if mark:
                node.append(ET.Element(qn("hh", mark)))
            shade = HIGHLIGHTS.get(val(child(rPr, "highlight"), default="none"))
            shd = child(rPr, "shd")
            if shade is None and shd is not None:
                shade, coverage, approximated = shading_color(val(shd, default="clear"), val(shd, "fill"), val(shd, "color"))
                if shade and approximated:
                    self._diagnostic({"kind": "approximated_shading_pattern", "pattern": val(shd),
                                      "foreground": val(shd, "color"), "background": val(shd, "fill"),
                                      "coverage_percent": coverage})
            if shade:
                node.set("shadeColor", shade)
            position = child(rPr, "position")
            if position is not None:
                # Forward: w:position = height * offset / 5000 half-points (height = half-points * 50).
                offset = round(integer(val(position)) * 100 / max(1, size))
                if not -100 <= offset <= 100:
                    self._diagnostic({"kind": "degraded_word_feature", "feature": "position",
                                      "source_value": val(position), "resolution": "clamped to +/-100%"})
                    offset = max(-100, min(100, offset))
                for slot in SLOTS: node.find(qn("hh", "offset")).set(slot, str(offset))
            box = child(rPr, "bdr")
            if box is not None and val(box, default="none") not in ("nil", "none"):
                sides = ET.Element(w("pBdr"))
                for side in ("top", "left", "bottom", "right"):
                    copy = deepcopy(box); copy.tag = w(side); sides.append(copy)
                node.set("borderFillIDRef", self.border_id(sides))
        semantic = _semantic(node)
        if semantic in self.char_semantics:
            ident = self.char_semantics[semantic]
        else:
            if self.chars: self._append("charProperties", node)
            self.char_semantics[semantic] = ident
        self.chars[k] = ident
        return ident

    def _number(self, num_id, level):
        levels = self.document.get("numbering", {}).get(str(num_id), {})
        definition = levels.get(level, levels.get(str(level), {}))
        if not definition:
            raise ValueError("numbering definition missing for numId %s level %s" % (num_id, level))
        if isinstance(definition, ET.Element):
            def prop(name, default=None): return val(child(definition, name), default=default)
        elif isinstance(definition, dict):
            def prop(name, default=None):
                v = definition.get(name, default)
                return val(v, default=default) if isinstance(v, ET.Element) else v
        else:
            def prop(name, default=None): return default
        fmt = prop("numFmt", "decimal")
        label = prop("lvlText", "%1.")
        isbullet = fmt == "bullet"
        for lv, definition_item in levels.items():
            def get(n, default=None):
                if isinstance(definition_item, ET.Element): return val(child(definition_item,n), default=default)
                v = definition_item.get(n, default) if isinstance(definition_item,dict) else default
                return val(v, default=default) if isinstance(v,ET.Element) else v
            level_fmt = get("numFmt", "decimal")
            if level_fmt not in NUMBER_FORMATS and level_fmt != "bullet":
                self._diagnostic({"kind": "fallback_numbering_format", "numId": str(num_id),
                                  "level": str(lv), "format": str(level_fmt), "fallback": "DIGIT"})
            if (level_fmt == "bullet") != isbullet:
                self._diagnostic({"kind": "mixed_numbering_levels", "numId": str(num_id),
                                  "message": "Bullet and numbered levels use separate HWPX definitions; cross-level references may differ."})
            if get("lvlRestart") is not None or get("lvlPicBulletId") is not None:
                raise ValueError("unsupported numbering restart or picture bullet at numId %s level %s" % (num_id, lv))
            start = get("start", "1")
            if not re.fullmatch(r"[0-9]+", str(start)) or int(start) < 1:
                raise ValueError("unsupported numbering start %s at numId %s level %s" % (start, num_id, lv))
            if level_fmt == "bullet" and int(start) != 1:
                self._diagnostic({"kind": "ignored_bullet_start", "numId": str(num_id),
                                  "level": str(lv), "start": str(start)})
        k = (str(num_id), level if isbullet else None, isbullet)
        if k not in self.number_refs:
            name = "bullets" if isbullet else "numberings"
            pool = self._pool(name)
            if pool is None:
                pool = ET.Element(qn("hh", name), itemCnt="0")
                before = self._pool("paraProperties")
                self.refs.insert(list(self.refs).index(before), pool)
            ident = str(len(pool) + 1)
            if isbullet:
                label = self._bullet_glyph(str(label), definition, num_id, level)
                entry = sub(pool, "hh", "bullet", id=ident, **{"char": label, "useImage": 0})
                sub(entry, "hh", "paraHead", level=0, align="LEFT", useInstWidth=0, autoIndent=0, widthAdjust=0, textOffsetType="PERCENT", textOffset=0, numFormat="DIGIT", charPrIDRef=0)
            else:
                entry = sub(pool, "hh", "numbering", id=ident, start=1)
                for lv in sorted(levels, key=int):
                    d = levels[lv]
                    def get(n, default):
                        if isinstance(d, ET.Element): return val(child(d,n), default=default)
                        v = d.get(n, default) if isinstance(d,dict) else default
                        return val(v, default=default) if isinstance(v,ET.Element) else v
                    level_format = get("numFmt", "decimal")
                    head = sub(entry, "hh", "paraHead", level=int(lv)+1, start=integer(get("start",1),1), align="LEFT", useInstWidth=0, autoIndent=0, widthAdjust=0, textOffsetType="PERCENT", textOffset=0, numFormat=NUMBER_FORMATS.get(level_format, "DIGIT"), charPrIDRef=0)
                    head.text = "" if level_format == "none" else re.sub(r"%(\d+)", r"^\1", str(get("lvlText", "%%%s." % (int(lv)+1))))
            pool.set("itemCnt", str(len(pool))); self.number_refs[k] = ident
        return ("BULLET" if isbullet else "NUMBER", self.number_refs[k])

    def _bullet_glyph(self, label, definition, num_id, level):
        """Replace a symbol-font bullet code with the glyph Word draws for it."""
        if isinstance(definition, ET.Element):
            rpr = child(definition, "rPr")
        elif isinstance(definition, dict):
            rpr = definition.get("rPr")
            if not hasattr(rpr, "find"): rpr = None
        else:
            rpr = None
        fonts = child(rpr, "rFonts")
        font = val(fonts, "ascii") or val(fonts, "hAnsi") or ""
        glyph, unmapped = symbol_font_glyphs(label, font)
        if unmapped:
            self._diagnostic({"kind": "unmapped_symbol_bullet", "numId": str(num_id), "level": str(level),
                              "font": font, "codes": ["U+%04X" % ord(c) for c in unmapped],
                              "resolution": "bullet character kept unchanged"})
        return glyph

    def para_id(self, pPr, rPr=None, calibrated=False):
        k = (key(pPr), key(rPr) if calibrated else None)
        if k in self.paras: return self.paras[k]
        pool = self._pool("paraProperties"); ident = str(len(pool)) if self.paras else "0"
        node = pool[0] if not self.paras else deepcopy(pool[0]); node.set("id", ident)
        if not self.paras: node.find(qn("hh", "align")).set("horizontal", "LEFT")
        if pPr is not None:
            # pPr already includes the basedOn chain and direct overrides.
            outline = integer(val(child(pPr, "outlineLvl")), -1)
            if 0 <= outline <= 8:
                self._diagnostic({"kind": "degraded_word_feature", "feature": "outlineLvl",
                                  "source_value": str(outline),
                                  "resolution": "Word paragraph outline level is not preserved in HWPX."})
            alignment = val(child(pPr, "jc"), default="left")
            node.find(qn("hh", "align")).set("horizontal", {"both":"JUSTIFY", "center":"CENTER", "right":"RIGHT", "distribute":"DISTRIBUTE"}.get(alignment,"LEFT"))
            ind = child(pPr, "ind"); left = integer(val(ind,"left",val(ind,"start",0))); right = integer(val(ind,"right",val(ind,"end",0)))
            hanging = integer(val(ind,"hanging")); first = integer(val(ind,"firstLine"))
            spacing = child(pPr,"spacing"); margin = node.find(qn("hh","margin"))
            for name, value in (("left",left-hanging),("right",right),("intent",first-hanging),("prev",integer(val(spacing,"before"))),("next",integer(val(spacing,"after")))):
                margin.find(qn("hc",name)).set("value",str(value*5))
            line = integer(val(spacing,"line"),384); rule = val(spacing,"lineRule", "auto")
            percent = (line*100+120)//240
            if calibrated and rule == "auto" and val(spacing,"line") is not None:
                fonts = child(rPr, "rFonts")
                latin = val(fonts, "ascii", val(fonts, "hAnsi", "Arial"))
                face = resolve_face(val(fonts, "eastAsia", latin))
                # HWPX-to-DOCX calibrates percentage spacing for this face.
                # Encode its inverse so a round trip does not apply it twice.
                percent = max(1, round(line * win_span(face) * 41.5 / 32 / 2.4))
            line_el = node.find(qn("hh","lineSpacing")); line_el.set("type", {"auto":"PERCENT","exact":"FIXED","atLeast":"AT_LEAST"}.get(rule,"PERCENT")); line_el.set("value",str(percent if rule == "auto" else line*5))
            breaks = node.find(qn("hh","breakSetting"))
            for src, dst in (("keepNext","keepWithNext"),("keepLines","keepLines"),("pageBreakBefore","pageBreakBefore"),("widowControl","widowOrphan")):
                breaks.set(dst, "1" if enabled(child(pPr,src)) else "0")
            num = child(pPr, "numPr"); num_id = val(child(num,"numId")); level = integer(val(child(num,"ilvl")))
            if num_id and num_id != "0":
                kind, ref = self._number(num_id, level)
                heading = node.find(qn("hh","heading")); heading.set("type",kind); heading.set("idRef",ref); heading.set("level",str(level))
            borders, shading = child(pPr, "pBdr"), child(pPr, "shd")
            if borders is not None or shading is not None:
                node.find(qn("hh","border")).set("borderFillIDRef", self.border_id(borders, shading))
            tabs = child(pPr, "tabs")
            if tabs is not None:
                node.set("tabPrIDRef", self.tab_id(tabs))
        semantic = _semantic(node)
        if semantic in self.para_semantics:
            ident = self.para_semantics[semantic]
        else:
            if self.paras: self._append("paraProperties", node)
            self.para_semantics[semantic] = ident
        self.paras[k] = ident
        return ident

    def tab_id(self, tabs):
        """Intern Word tab stops as an hh:tabPr (forward: hwpx_styles.tab_stops); return its id.

        Positions are written as Hancom does: hp:case (HwpUnitChar) at twips x 5 with
        unit HWPUNIT, hp:default at twice that value. Stops without an HWPX tabItem
        (bar, negative or beyond 22 inches) are left out with a diagnostic.
        """
        stops = word_tab_stops(tabs)
        kept = tuple(stop for stop in stops if tab_representable([stop]))
        for stop in stops:
            if stop not in kept:
                self._diagnostic({"kind": "degraded_word_feature", "feature": "tab_stop",
                                  "source_style": stop[1], "position": stop[0], "resolution": "tab stop dropped"})
        if kept in self.tabs: return self.tabs[kept]
        pool = self._pool("tabProperties")
        if pool is None:
            pool = ET.Element(qn("hh", "tabProperties"), itemCnt="0")
            later = next((x for x in self.refs if x.tag in (qn("hh", "numberings"), qn("hh", "bullets"), qn("hh", "paraProperties"))), None)
            self.refs.insert(list(self.refs).index(later) if later is not None else len(self.refs), pool)
        node = ET.Element(qn("hh", "tabPr"), id="0", autoTabLeft="0", autoTabRight="0")
        if kept:
            switch = sub(node, "hp", "switch")
            case = ET.SubElement(switch, qn("hp", "case"), {qn("hp", "required-namespace"): HWPUNIT_CHAR_NS})
            default = sub(switch, "hp", "default")
            for pos, kind, leader in kept:
                sub(case, "hh", "tabItem", pos=pos * 5, type=TAB_TYPES[kind], leader=TAB_LEADERS[leader], unit="HWPUNIT")
                sub(default, "hh", "tabItem", pos=pos * 10, type=TAB_TYPES[kind], leader=TAB_LEADERS[leader])
        semantic = _semantic(node)
        if semantic in self.tab_semantics:
            ident = self.tab_semantics[semantic]
        else:
            existing = next((x.get("id") for x in pool if _semantic(x) == semantic), None)
            ident = existing if existing is not None else str(max([integer(x.get("id"), -1) for x in pool] + [-1]) + 1)
            if existing is None:
                node.set("id", ident); self._append("tabProperties", node)
            self.tab_semantics[semantic] = ident
        self.tabs[kept] = ident
        return ident

    def style_id(self, pPr, rPr=None, calibrated=False):
        ident = self.para_id(pPr, rPr, calibrated=calibrated)
        if ident in self.styles: return self.styles[ident]
        pool = self._pool("styles"); sid = str(len(self.styles))
        node = pool[0] if not self.styles else deepcopy(pool[0]); node.set("id",sid); node.set("paraPrIDRef",ident); node.set("name", "Normal" if sid=="0" else "Paragraph "+sid); node.set("engName",node.get("name")); node.set("nextStyleIDRef",sid)
        if self.styles: self._append("styles", node)
        self.styles[ident] = sid
        return sid

    def border_id(self, borders=None, shading=None, fallback=None):
        k = (key(borders),key(shading),key(fallback))
        if k in self.borders: return self.borders[k]
        pool = self._pool("borderFills")
        if not any(k): self.borders[k] = "1"; return "1"
        ident = str(len(pool)+1); node = deepcopy(pool[0]); node.set("id",ident)
        mapping = {"single":"SOLID", "dashed":"DASH", "dotted":"DOT", "double":"DOUBLE_SLIM", "dotDash":"DASH_DOT", "dotDotDash":"DASH_DOT_DOT", "wave":"WAVE"}
        mapping.update({"thinThickSmallGap": "SLIM_THICK", "thickThinSmallGap": "THICK_SLIM",
                        "thinThickThinSmallGap": "SLIM_THICK_SLIM", "doubleWave": "DOUBLE_WAVE"})
        approximations = {"thinThickMediumGap": "SLIM_THICK", "thinThickLargeGap": "SLIM_THICK",
                          "thickThinMediumGap": "THICK_SLIM", "thickThinLargeGap": "THICK_SLIM",
                          "thinThickThinMediumGap": "SLIM_THICK_SLIM", "thinThickThinLargeGap": "SLIM_THICK_SLIM",
                          "triple": "SLIM_THICK_SLIM"}
        def border_type_for(value):
            result = mapping.get(value, approximations.get(value))
            if result is None and value not in ("nil", "none"):
                result = "SOLID"
            if value in approximations or (value not in mapping and value not in ("nil", "none")):
                self._diagnostic({"kind": "degraded_word_feature", "feature": "border_style",
                                  "source_style": value, "resolution": result})
            return result or "NONE"
        widths = (0.1,0.12,0.15,0.2,0.25,0.3,0.4,0.5,0.6,0.7,1.0,1.5,2.0,3.0,4.0,5.0)
        for side in ("left","right","top","bottom"):
            e = child(borders,side)
            if e is None: e = child(fallback,side)
            out = node.find(qn("hh",side+"Border"))
            if e is not None:
                border_type = val(e,default="none")
                out.set("type",border_type_for(border_type)); out.set("color",rgb(val(e,"color")))
                mm = integer(val(e,"sz"), 4)*25.4/576
                out.set("width", "%s mm" % min(widths,key=lambda x:abs(x-mm)))
        diagonals = [(side, child(borders,side)) for side in ("tr2bl", "tl2br")]
        diagonals = [(side, e) for side, e in diagonals if e is not None and val(e,default="none") not in ("nil", "none")]
        if diagonals:
            signatures = {(val(e,default="none"), val(e,"sz","4"), val(e,"color","auto")) for _, e in diagonals}
            if len(signatures) != 1: raise ValueError("diagonal borders with different styles cannot be represented")
            typ, size, color = next(iter(signatures))
            diagonal = node.find(qn("hh", "diagonal")); diagonal.set("type",border_type_for(typ)); diagonal.set("color",rgb(color))
            diagonal.set("width", "%s mm" % min(widths,key=lambda x:abs(x-integer(size,4)*25.4/576)))
            for side, _ in diagonals:
                node.find(qn("hh", "slash" if side == "tr2bl" else "backSlash")).set("type", "CENTER")
        fill = val(shading,"fill")
        pattern = val(shading, default="clear")
        if shading is not None and pattern not in ("clear", "nil"):
            background, foreground = rgb(fill, "#FFFFFF"), rgb(val(shading, "color"))
            if pattern == "solid": coverage = 100.0
            elif re.fullmatch(r"pct(?:[0-9]|[1-9][0-9]|100)", pattern):
                n = int(pattern[3:]); coverage = n + 0.5 if n in (12, 37, 62, 87) else float(n)
            else:
                # OOXML stripes are patterns, not single colors. Use a stated area approximation.
                coverage = 12.5 if pattern.startswith("thin") else 25.0
                if "Cross" in pattern: coverage = 100 - (100 - coverage) ** 2 / 100
            if pattern != "solid":
                self._diagnostic({"kind": "approximated_shading_pattern", "pattern": pattern,
                                  "foreground": foreground, "background": background, "coverage_percent": coverage})
            channels = [int(int(background[i:i+2], 16) * (100-coverage) / 100 +
                            int(foreground[i:i+2], 16) * coverage / 100 + 0.5) for i in (1, 3, 5)]
            fill_color = "#" + "".join("%02X" % channel for channel in channels)
        else:
            fill_color = rgb(fill) if fill and re.fullmatch(r"[0-9a-fA-F]{6}", fill) else None
        if fill_color:
            brush = sub(node,"hc","fillBrush"); sub(brush,"hc","winBrush",faceColor=fill_color,hatchColor="#000000",alpha=0)
        semantic = _semantic(node)
        if semantic in self.border_semantics:
            ident = self.border_semantics[semantic]
        else:
            self._append("borderFills",node); self.border_semantics[semantic] = ident
        self.borders[k]=ident
        return ident

    def header(self, section_count):
        self.root.set("secCnt",str(section_count))
        return _xml(self.root)
