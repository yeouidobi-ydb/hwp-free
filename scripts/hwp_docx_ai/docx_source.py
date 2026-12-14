"""Read a DOCX OPC package into the structured input used by the HWPX writer.

The reader never follows external relationships.  XML elements in the returned
IR are detached copies, so consumers may safely modify them after the ZIP closes.
"""
from __future__ import annotations

from copy import deepcopy
import colorsys
from hashlib import sha256
from io import BytesIO
import posixpath
import re
import shlex
import warnings
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from lxml import etree as LET

if __package__:
    from .docx_math import OMATH, equation_text
    from .hwpx_rt_controls import checkbox_state
    from .hyperlinks import external_uri
    from .resource_guard import guarded_conversion, current_budget, checkpoint
    from .docx_vml import DRAWING_TAGS, V, UnsupportedVML, render_vml, vml_size, vml_style
else:
    from docx_math import OMATH, equation_text
    from hwpx_rt_controls import checkbox_state
    from hyperlinks import external_uri
    from resource_guard import guarded_conversion, current_budget, checkpoint
    from docx_vml import DRAWING_TAGS, V, UnsupportedVML, render_vml, vml_size, vml_style

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS = {"w": W, "r": R, "a": A, "wp": WP, "w14": W14, "w15": W15, "wps": WPS, "c": C}


def q(name):
    prefix, local = name.split(":", 1)
    return "{%s}%s" % (NS[prefix], local)


def val(element, name="val", default=None):
    return element.get(q("w:" + name), default) if element is not None else default


def follows_floating_table(preceding):
    """Look back across empty lines only, newest first, stopping at any boundary."""
    for block in preceding:
        if block.tag == q("w:tbl"):
            return block.find(q("w:tblPr") + "/" + q("w:tblpPr")) is not None
        if block.tag != q("w:p") or len(block) != 1 or block[0].tag != q("w:pPr"):
            return False
        props = block[0]
        if any(props.find(q("w:" + name)) is not None for name in ("sectPr", "numPr", "framePr")):
            return False
        page = props.find(q("w:pageBreakBefore"))
        if page is not None and val(page) not in ("0", "false", "off"):
            return False
    return False


def is_table_clearance(p, preceding, following):
    """Recognize only an otherwise empty HWP-generated float separator."""
    if (p is None or p.tag != q("w:p") or len(p) != 2
            or following is None or following.tag != q("w:tbl")
            or following.find(q("w:tblPr") + "/" + q("w:tblpPr")) is not None):
        return False
    props, run = p
    spacing = props.find(q("w:spacing"))
    line = val(spacing, "line", "")
    margins = (val(spacing, "before", ""), val(spacing, "after", ""))
    expected = [q("w:keepNext"), q("w:spacing"), q("w:rPr")]
    if margins != ("0", "0"):
        # Only margin-bearing synthetic spacers explicitly disable the grid.
        if (val(props.find(q("w:snapToGrid"))) != "0"
                or not all(re.fullmatch(r"0|[1-9][0-9]{0,8}", m) for m in margins)):
            return False
        expected.insert(1, q("w:snapToGrid"))
    return (props.tag == q("w:pPr") and [c.tag for c in props] == expected
            and run.tag == q("w:r") and len(run) == 1
            and run[0].tag == q("w:br") and val(run[0], "type") == "textWrapping"
            and val(run[0], "clear") == "all" and val(props[0]) in (None, "1")
            and val(spacing, "lineRule") == "exact"
            and re.fullmatch(r"[1-9][0-9]{0,4}", line) is not None and int(line) <= 31680
            and len(props[-1]) == 1 and val(props[-1].find(q("w:sz"))) == "2"
            and follows_floating_table(preceding))


def _on(element):
    return val(element, default="1").lower() not in ("0", "false", "off", "no")


def _page_field(instruction):
    match = re.match(r"\s*(PAGE|NUMPAGES)(?:\s|$)", instruction, re.I)
    return match.group(1).lower() if match else None


def _legacy_checkbox_mark(begin):
    """Read an unambiguous legacy checkbox. Missing metadata cannot imply consent."""
    data = begin.findall(q("w:ffData"))
    if len(data) != 1 or any(data[0].find(q("w:" + kind)) is not None for kind in ("ddList", "textInput")):
        return None
    boxes = data[0].findall(q("w:checkBox"))
    if len(boxes) != 1:
        return None
    allowed = {q("w:" + key) for key in ("size", "sizeAuto", "default", "checked")}
    if any(child.tag not in allowed for child in boxes[0]) or "".join(boxes[0].itertext()).strip():
        return None
    mark = None
    for kind in ("default", "checked"):
        nodes = boxes[0].findall(q("w:" + kind))
        if not nodes:
            continue
        node = nodes[0]
        if len(nodes) != 1 or len(node) or set(node.attrib) - {q("w:val")}:
            return None
        state = checkbox_state(node)
        if state is None:
            return None
        mark = "☑" if state else "☐"
    return mark


def image_orientation(transform):
    """Normalize DrawingML angle units and boolean spellings, keeping malformed values distinct."""
    if transform is None:
        return 0, False, False
    angle = transform.get("rot", "0") or "0"
    try:
        angle = int(angle) % (360 * 60000)
    except ValueError:
        pass
    def flag(key):
        value = transform.get(key, "0").lower()
        if value in ("0", "false", "off", ""):
            return False
        return True if value in ("1", "true", "on") else value
    return angle, flag("flipH"), flag("flipV")


def _picture_settings(holder, blip):
    """Only a direct DrawingML picture has an unambiguous local transform."""
    if __package__:
        from .hwpx_rt_objects import crop_edges
    else:
        from hwpx_rt_objects import crop_edges
    pic = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"
    picture = holder.find(q("a:graphic") + "/" + q("a:graphicData") + "/" + pic + "pic")
    if picture is None:
        return None
    fills = picture.findall(pic + "blipFill")
    transforms = picture.findall(pic + "spPr/" + q("a:xfrm"))
    rects = picture.findall(pic + "blipFill/" + q("a:srcRect"))
    if (len(fills) != 1 or fills[0].find(q("a:blip")) is not blip or blip.get(q("r:link"))
            or len(rects) > 1 or len(transforms) > 1
            or holder.findall(".//" + q("a:xfrm")) != transforms or holder.findall(".//" + q("a:srcRect")) != rects):
        raise ValueError("Ambiguous drawing transform")
    angle, horizontal, vertical = image_orientation(transforms[0] if transforms else None)
    if (not isinstance(angle, int) or angle % 60000 or not isinstance(horizontal, bool)
            or not isinstance(vertical, bool)):
        raise ValueError("Image rotation must use whole degrees and flips must be boolean")
    edges = crop_edges(rects[0]) if rects else (0, 0, 0, 0)
    if (edges is None or any(not 0 <= v < 100000 or int(v) != v for v in edges)
            or edges[0] + edges[2] >= 100000 or edges[1] + edges[3] >= 100000):
        raise ValueError("Invalid image crop")
    return (angle // 60000, int(horizontal), int(vertical), tuple(map(int, edges)))


def image_transform_warning(holder):
    """Describe orientation lost when only the original image bytes are used."""
    attrs = {name for transform in holder.iter(q("a:xfrm"))
             for name, value in zip(("rot", "flipH", "flipV"), image_orientation(transform)) if value}
    if attrs:
        return {"kind": "degraded_word_feature", "feature": "image_transform",
                "reason": "IMAGE_TRANSFORM_NOT_APPLIED",
                "attributes": [name for name in ("rot", "flipH", "flipV") if name in attrs],
                "detail": "Word picture rotation or flipping was not applied. Check orientation against the original."}


def _pct_fiftieths(width):
    """Return an OOXML pct preferred width in fiftieths of a percent."""
    raw = (val(width, "w") or "").strip()
    try:
        if raw.endswith("%"):
            return round(float(raw[:-1]) * 50)
        return int(raw)
    except ValueError:
        return 0


def repair_nonpositive_grid(widths, part, diagnostics=None):
    """Make explicit grid columns positive and report any required adjustment."""
    if not widths or all(x > 0 for x in widths):
        return widths
    original = list(widths)
    resolved = [max(1, x) for x in original]
    excess = sum(resolved) - sum(max(0, x) for x in original)
    for i in sorted(range(len(resolved)), key=lambda i: resolved[i], reverse=True):
        taken = min(excess, resolved[i] - 1)
        resolved[i] -= taken
        excess -= taken
        if not excess:
            break
    if diagnostics is not None:
        diagnostics.append({"kind": "degraded_table_geometry", "feature": "nonpositive_grid_width",
                            "part": part, "source_grid": original, "resolved_grid": list(resolved),
                            "resolution": "minimum 1 twip; nonnegative total retained when possible"})
    return resolved


def resolve_pct_grid(grid, table_pr, rows):
    """Rebuild a collapsed tblGrid of an autofit table from pct cell widths.

    Word recomputes autofit layouts from preferred widths, so a stale gridCol
    can be far narrower than every pct cell in that column. Only tables whose
    preferred cell widths are all pct (no dxa) and whose grid has a column
    below a quarter of the pct demand are rebuilt. Each column's demand is the
    largest single-span pct; a spanning cell adds any shortfall evenly over its
    columns. Demands over 100 percent scale down proportionally, as autofit
    does, and the stored grid total is kept. Returns None when unchanged.
    """
    count = len(grid)
    if not count or any(x <= 0 for x in grid) or not rows:
        return None
    if val(_child(table_pr, "tblLayout"), "type", "autofit") == "fixed":
        return None
    total = sum(grid)
    demand = [0] * count
    spanning = []
    collapsed = False
    for row in rows:
        col = _int(val(_child(row.get("trPr"), "gridBefore")))
        for cell in row.get("cells", []):
            cp = cell.get("tcPr")
            span = max(1, _int(val(_child(cp, "gridSpan")), 1))
            width = _child(cp, "tcW")
            kind = val(width, "type", "dxa") if width is not None else None
            if kind == "dxa":
                return None
            if kind == "pct" and 0 <= col and col + span <= count:
                pct = _pct_fiftieths(width)
                if pct > 0:
                    if sum(grid[col:col + span]) * 4 < pct * total / 5000:
                        collapsed = True
                    if span == 1:
                        demand[col] = max(demand[col], pct)
                    else:
                        spanning.append((col, span, pct))
            col += span
    if not collapsed:
        return None
    for col, span, pct in spanning:
        shortfall = pct - sum(demand[col:col + span])
        if shortfall > 0:
            for index in range(col, col + span):
                demand[index] += shortfall / span
    if any(x <= 0 for x in demand):
        return None
    scale = total / sum(demand)
    resolved = [max(1, int(x * scale)) for x in demand]
    widest = max(range(count), key=lambda i: resolved[i])
    resolved[widest] += total - sum(resolved)
    if resolved[widest] <= 0 or resolved == list(grid):
        return None
    return resolved


def _child(element, name):
    return element.find(q("w:" + name)) if element is not None else None


def _int(value, default=0):
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


_MOVE_MARKUP = {q("w:" + name) for name in (
    "moveFrom", "moveTo", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
)}
_TOGGLE = {q("w:" + n) for n in ("b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "vanish", "specVanish")}


def _tab_pos(value):
    try:
        return int(value)
    except (TypeError, ValueError):
        return 0


def _merge(base, overlay, *, style_toggle=False):
    """Merge property children and their attributes, without sharing nodes."""
    if overlay is None:
        return deepcopy(base) if base is not None else None
    out = deepcopy(base) if base is not None else ET.Element(overlay.tag)
    # A new explicit color/font is an override, not a partial update of an
    # inherited theme choice; otherwise inherited theme attributes win later.
    color_value = "val" if overlay.tag == q("w:color") else "color"
    for explicit, themed, extras in ((color_value, "themeColor", ("themeTint", "themeShade")),
                                     ("fill", "themeFill", ("themeFillTint", "themeFillShade"))):
        if q("w:" + explicit) in overlay.attrib or q("w:" + themed) in overlay.attrib:
            for attr in (explicit, themed, *extras):
                out.attrib.pop(q("w:" + attr), None)
    if overlay.tag == q("w:rFonts"):
        for explicit, theme in (("ascii", "asciiTheme"), ("hAnsi", "hAnsiTheme"),
                                ("eastAsia", "eastAsiaTheme"), ("cs", "cstheme")):
            if q("w:" + explicit) in overlay.attrib or q("w:" + theme) in overlay.attrib:
                out.attrib.pop(q("w:" + explicit), None)
                out.attrib.pop(q("w:" + theme), None)
    out.attrib.update(overlay.attrib)
    if overlay.tag == q("w:tabs"):
        # Tab stops merge by position (a later stop at the same position wins);
        # merging by tag would keep only the last w:tab.
        stops = {}
        for tab in list(out) + list(overlay):
            stops[tab.get(q("w:pos"))] = tab
        out[:] = []
        for _, tab in sorted(stops.items(), key=lambda item: _tab_pos(item[0])):
            out.append(deepcopy(tab))
        return out
    for child in overlay:
        prev = out.find(child.tag)
        if style_toggle and child.tag in _TOGGLE:
            if not _on(child):
                continue
            state = not _on(prev) if prev is not None else True
            replacement = deepcopy(child)
            replacement.set(q("w:val"), "1" if state else "0")
        elif prev is not None and (len(child) or child.attrib) and child.tag not in _TOGGLE:
            replacement = _merge(prev, child)
        else:
            replacement = deepcopy(child)
        if prev is not None:
            index = list(out).index(prev)
            out.remove(prev)
            out.insert(index, replacement)
        else:
            out.append(replacement)
    return out


def _rel_path(owner):
    if not owner:
        return "_rels/.rels"
    directory, name = posixpath.split(owner)
    return posixpath.join(directory, "_rels", name + ".rels")


def _target(owner, target):
    parts = urlsplit(target)
    if parts.scheme or parts.netloc or parts.query or parts.fragment or "\\" in target:
        raise ValueError("invalid internal OPC relationship target: " + target)
    raw = unquote(parts.path)
    if "\\" in raw or "\x00" in raw:
        raise ValueError("invalid OPC target: " + target)
    name = posixpath.normpath(raw.lstrip("/") if raw.startswith("/") else posixpath.join(posixpath.dirname(owner), raw))
    if name in ("", ".", "..") or name.startswith("../"):
        raise ValueError("OPC target escapes package: " + target)
    return name


class _Reader:
    def __init__(self, archive, rich_objects=False, *, annotations=False, recalculate_sum=False, editable_equations=False,
                 apply_picture_edits=False, inline_charts=False):
        self.inline_charts = inline_charts
        self.apply_picture_edits = apply_picture_edits
        self.editable_equations = editable_equations
        self.recalculate_sum = recalculate_sum
        self.z = archive
        self.rich = bool(rich_objects)
        self.annotations = self.rich or annotations
        self.charts = {}
        self._memos_started = set()
        self._hidden_text_parts = set()
        self._move_parts = set()
        self._text_revisions = set()
        self.names = set(archive.namelist())
        if len(self.names) != len(archive.namelist()):
            raise ValueError("duplicate ZIP entry names")
        self._rels = {}
        self._styles = {}
        self._style_cache = {}
        self._defaults = {"pPr": None, "rPr": None}
        self.numbering = {}
        self.stories = {}
        self._header_parts = set()
        self.media = {}
        self._vml_raster_bytes = 0
        self.diagnostics = []
        self.theme_fonts = {}
        self.theme_hangul = {}
        self.theme_colors = {}
        self.color_mapping = {}
        self.even_and_odd_headers = False

    def xml(self, part):
        checkpoint()
        if part not in self.names:
            raise ValueError("missing OPC part: " + part)
        data = self.z.read(part)
        # Parse safely before passing through ElementTree, including UTF-16 XML.
        try:
            parser = LET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
            safe = LET.fromstring(data, parser)
            if safe.getroottree().docinfo.doctype:
                raise ValueError("DTD declarations are not supported: " + part)
            return ET.fromstring(LET.tostring(safe, encoding="utf-8"))
        except (LET.XMLSyntaxError, ET.ParseError) as exc:
            raise ValueError("invalid XML in %s: %s" % (part, exc)) from exc

    def rels(self, owner):
        if owner in self._rels:
            return self._rels[owner]
        result = {}
        part = _rel_path(owner)
        if part in self.names:
            root = self.xml(part)
            for rel in root.findall("{%s}Relationship" % PKG):
                rid, typ, target = rel.get("Id"), rel.get("Type", ""), rel.get("Target")
                if not rid or not target or rid in result:
                    raise ValueError("invalid or duplicate relationship in " + part)
                external = rel.get("TargetMode", "Internal").lower() == "external"
                result[rid] = {"type": typ, "target": target if external else _target(owner, target), "external": external}
        self._rels[owner] = result
        return result

    def by_type(self, owner, suffix):
        found = [r for r in self.rels(owner).values() if r["type"].endswith("/" + suffix)]
        if len(found) > 1:
            raise ValueError("multiple %s relationships in %s" % (suffix, owner))
        if not found:
            return None
        if found[0]["external"]:
            raise ValueError("external %s relationship in %s" % (suffix, owner))
        return found[0]["target"]

    def load_styles(self, part):
        if not part:
            return
        root = self.xml(part)
        defaults = root.find(q("w:docDefaults"))
        if defaults is not None:
            for key in ("pPr", "rPr"):
                self._defaults[key] = deepcopy(defaults.find(q("w:" + key + "Default") + "/" + q("w:" + key)))
        for style in root.findall(q("w:style")):
            sid = val(style, "styleId")
            if sid:
                if sid in self._styles:
                    raise ValueError("duplicate style ID: " + sid)
                self._styles[sid] = style
        # Check cycles even for styles not referenced by visible text.
        for sid in self._styles:
            self.style_chain(sid)

    def style_chain(self, sid, visiting=None):
        if sid in self._style_cache:
            return self._style_cache[sid]
        if sid not in self._styles:
            return []
        visiting = set() if visiting is None else visiting
        if sid in visiting:
            raise ValueError("style inheritance cycle: " + sid)
        visiting.add(sid)
        node = self._styles[sid]
        parent = val(node.find(q("w:basedOn")))
        chain = (self.style_chain(parent, visiting) if parent else []) + [node]
        visiting.remove(sid)
        self._style_cache[sid] = chain
        return chain

    def default_style(self, kind):
        for sid, node in self._styles.items():
            if val(node, "type") == kind and val(node, "default", "0") in ("1", "true", "on"):
                return sid
        return None

    def styled(self, kind, sid, base=None):
        out = deepcopy(base if base is not None else self._defaults[kind])
        for node in self.style_chain(sid):
            out = _merge(out, node.find(q("w:" + kind)), style_toggle=(kind == "rPr"))
        return out

    def load_theme(self, part):
        if not part:
            return
        root = self.xml(part)
        scheme = root.find(".//{%s}clrScheme" % A)
        if scheme is not None:
            for entry in scheme:
                color = next(iter(entry), None)
                if color is not None:
                    value = color.get("lastClr") if color.tag == "{%s}sysClr" % A else color.get("val") if color.tag == "{%s}srgbClr" % A else None
                    if value and re.fullmatch(r"[0-9A-Fa-f]{6}", value) and not len(color):
                        self.theme_colors[entry.tag.rsplit("}", 1)[-1]] = value.upper()
        for family in ("major", "minor"):
            font = root.find(".//{%s}%sFont" % (A, family))
            if font is None:
                continue
            # Supplemental Hang applies to Korean glyphs, not every East
            # Asian character, even when themeFontLang names another locale.
            hangul = font.find("{%s}font[@script='Hang']" % A)
            if hangul is not None and hangul.get("typeface", "").strip():
                self.theme_hangul[family + "EastAsia"] = hangul.get("typeface")
            for name, child in (("HAnsi", "latin"), ("EastAsia", "ea"), ("Bidi", "cs")):
                elem = font.find("{%s}%s" % (A, child))
                if elem is not None and elem.get("typeface", "").strip():
                    self.theme_fonts[family + name] = elem.get("typeface")
                    if name == "HAnsi":
                        self.theme_fonts[family + "Ascii"] = elem.get("typeface")

    def load_settings(self, part):
        if part:
            settings = self.xml(part)
            even = settings.find(q("w:evenAndOddHeaders"))
            self.even_and_odd_headers = even is not None and str(val(even, "val", "1")).lower() not in ("0", "false", "off", "no")
            mapping = settings.find(q("w:clrSchemeMapping"))
            if mapping is not None:
                self.color_mapping = {key.rsplit("}", 1)[-1]: value for key, value in mapping.attrib.items()}

    def _theme_color(self, name, tint, shade):
        aliases = {"dark1": "dk1", "dark2": "dk2", "light1": "lt1", "light2": "lt2",
                   "hyperlink": "hlink", "followedHyperlink": "folHlink"}
        mapping_names = {"background1": "bg1", "background2": "bg2", "text1": "t1", "text2": "t2"}
        defaults = {"background1": "light1", "background2": "light2", "text1": "dark1", "text2": "dark2"}
        mapped = self.color_mapping.get(mapping_names.get(name, name), defaults.get(name, name))
        color = self.theme_colors.get(aliases.get(mapped, mapped))
        if color is None:
            return None
        # Word uses the tint when both attributes are present (MS-OI29500).
        modifier = tint if tint is not None else shade
        if modifier is not None:
            if not re.fullmatch(r"[0-9a-fA-F]{2}", modifier):
                return None
            rgb = [int(color[i:i + 2], 16) / 255 for i in (0, 2, 4)]
            hue, luminance, saturation = colorsys.rgb_to_hls(*rgb)
            factor = int(modifier, 16) / 255
            luminance = luminance * factor + (1 - factor if tint is not None else 0)
            color = "".join("%02X" % int(channel * 255 + 0.5) for channel in colorsys.hls_to_rgb(hue, luminance, saturation))
        return color

    def resolve_colors(self, properties):
        if properties is None:
            return None
        for node in properties.iter():
            # Run color uses w:val; border and underline color use w:color.
            target = "val" if node.tag == q("w:color") else "color"
            for attr, dest, tint, shade in (("themeColor", target, "themeTint", "themeShade"),
                                             ("themeFill", "fill", "themeFillTint", "themeFillShade")):
                name = val(node, attr)
                if name is None:
                    continue
                color = self._theme_color(name, val(node, tint), val(node, shade))
                if color is not None:
                    node.set(q("w:" + dest), color)
                else:
                    # Preserve cached explicit values, but report that they could
                    # not be independently resolved from this document's theme.
                    detail = {"kind": "unresolved_theme_color", "theme": name, "tint": val(node, tint), "shade": val(node, shade)}
                    if detail not in self.diagnostics:
                        self.diagnostics.append(detail)
        return properties

    def resolve_theme(self, rpr):
        if rpr is not None:
            fonts = rpr.find(q("w:rFonts"))
            if fonts is not None:
                for target, source in (("ascii", "asciiTheme"), ("hAnsi", "hAnsiTheme"), ("eastAsia", "eastAsiaTheme"), ("cs", "cstheme")):
                    theme = val(fonts, source)
                    if theme in self.theme_fonts:
                        fonts.set(q("w:" + target), self.theme_fonts[theme])
        return self.resolve_colors(rpr)

    def load_numbering(self, part):
        if not part:
            return
        root = self.xml(part)
        abstracts = {}
        for abstract in root.findall(q("w:abstractNum")):
            aid = val(abstract, "abstractNumId")
            abstracts[aid] = {int(val(lvl, "ilvl", "0")): deepcopy(lvl) for lvl in abstract.findall(q("w:lvl"))}
        for num in root.findall(q("w:num")):
            nid = val(num, "numId")
            aid = val(num.find(q("w:abstractNumId")))
            levels = deepcopy(abstracts.get(aid, {}))
            for override in num.findall(q("w:lvlOverride")):
                index = int(val(override, "ilvl", "0"))
                replacement = override.find(q("w:lvl"))
                if replacement is not None:
                    levels[index] = deepcopy(replacement)
                start = override.find(q("w:startOverride"))
                if start is not None:
                    lvl = levels.setdefault(index, ET.Element(q("w:lvl"), {q("w:ilvl"): str(index)}))
                    old = lvl.find(q("w:start"))
                    if old is not None:
                        lvl.remove(old)
                    ET.SubElement(lvl, q("w:start"), {q("w:val"): val(start, default="1")})
            if nid is not None:
                self.numbering[nid] = {index: self.flatten_level(lvl) for index, lvl in levels.items()}

    @staticmethod
    def flatten_level(lvl):
        result = {"ilvl": int(val(lvl, "ilvl", "0")), "element": deepcopy(lvl)}
        for child in lvl:
            local = child.tag.rsplit("}", 1)[-1]
            result[local] = deepcopy(child) if local in ("pPr", "rPr") else val(child, default="")
        return result

    def paragraph(self, element, owner, table_ppr=None, table_rpr=None, field=None):
        direct = element.find(q("w:pPr"))
        sid = val(direct.find(q("w:pStyle"))) if direct is not None else None
        sid = sid or self.default_style("paragraph")
        ppr = self.styled("pPr", sid, table_ppr)
        ppr = _merge(ppr, direct)
        # Number level formatting has lower priority than direct formatting.
        numpr = ppr.find(q("w:numPr")) if ppr is not None else None
        nid = val(numpr.find(q("w:numId"))) if numpr is not None else None
        ilvl = val(numpr.find(q("w:ilvl")), default="0") if numpr is not None else "0"
        try:
            level = self.numbering.get(nid, {}).get(int(ilvl), {})
        except ValueError:
            level = {}
        if level.get("pPr") is not None:
            ppr = _merge(self.styled("pPr", sid, table_ppr), level["pPr"])
            ppr = _merge(ppr, direct)
        paragraph_rpr = self.styled("rPr", sid, table_rpr)
        # Level rPr formats the numbering glyph, and pPr/rPr the paragraph mark;
        # neither applies to the paragraph's text runs.
        result = {"kind": "p", "pPr": self.resolve_colors(ppr), "runs": [], "bookmarks": [], "part": owner}
        own_field = field is None
        field = [] if field is None else field
        self.paragraph_children(element, owner, paragraph_rpr, result, field)
        if own_field:
            self.finish_fields(field, owner)
        return result

    def unsupported(self, feature, owner, **details):
        self.diagnostics.append({"kind": "degraded_word_feature", "feature": feature,
                                 "part": owner, **details})

    def warn_text_history(self, owner, tag):
        if (owner, tag) in self._text_revisions:
            return
        self._text_revisions.add((owner, tag))
        if tag == q("w:ins"):
            self.unsupported("ins", owner, reason="INSERT_HISTORY_NOT_PRESERVED",
                             detail="Inserted text is accepted. Revision history, author and time are not retained.")
        else:
            self.unsupported("del", owner, reason="DELETE_HISTORY_NOT_PRESERVED",
                             detail="Deleted text is omitted. Revision history, author and time are not retained.")

    def warn_move_history(self, owner):
        if owner not in self._move_parts:
            self._move_parts.add(owner)
            self.unsupported("move_revision", owner, reason="MOVE_HISTORY_NOT_PRESERVED",
                             detail="Word move history is not retained. Only the destination content is used.")

    def field_fallback(self, owner, instruction, feature="field"):
        """Keep the diagnostic in source order while its result is read."""
        if not re.match(r"\s*=\s*SUM\s*\(", instruction, re.I):
            self.unsupported(feature, owner, instruction=instruction)
            return None
        self.unsupported(feature, owner, instruction=instruction, has_cached_result=False, recalculated=False)
        return self.diagnostics[-1]

    def vml_image_part(self, image, owner):
        rid = image.get(q("r:id"))
        rel = self.rels(owner).get(rid)
        if not rid or not rel or rel["external"] or not rel["type"].endswith("/image"):
            return None, "external_or_missing_vml_image", {"relationship": rid}
        part = rel["target"]
        if part not in self.names:
            return None, "missing_vml_image_part", {"image_part": part}
        return part, None, {}

    def inline_header_box(self, node, owner, items):
        """Keep the contents of a simple transparent VML frame, not its empty bitmap."""
        if owner not in self._header_parts or len(node) != 1:
            return False
        rect = node[0]
        if (rect.tag != f"{{{V}}}rect" or len(rect) != 1 or
                rect.get("filled", "").lower() not in ("f", "false", "0")):
            return False
        style = vml_style(rect)
        height = vml_size(style.get("height"))
        if not height or height < 0 or set(style) - {"width", "height"}:
            return False
        box = rect.find(f"{{{V}}}textbox/" + q("w:txbxContent"))
        if box is None or len(box) != 1 or box[0].tag != q("w:p"):
            return False
        runs = [r for r in box[0] if r.tag != q("w:pPr")]
        if len(runs) != 1 or runs[0].tag != q("w:r"):
            return False
        content = [n for n in runs[0] if n.tag != q("w:rPr")]
        if len(content) != 1:
            return False
        child = content[0]
        start = len(items)
        if child.tag == q("w:drawing") and child.find(q("wp:inline")) is not None:
            if len(child.findall(".//" + q("a:blip"))) != 1 or child.find(".//" + q("w:txbxContent")) is not None:
                return False
            self.drawing(child, owner, items)
        elif child.tag == q("w:t") and child.text:
            items.append({"kind": "text", "text": child.text})
        else:
            return False
        for item in items[start:]:
            item["header_frame_height"] = height
        self.unsupported("vml_header_frame", owner, fallback="inline_contents",
                         detail="Inline header contents retained without the enclosing VML frame.")
        return True

    def vml_pictures(self, node, owner, items):
        """Render compound drawings and keep ordinary image previews untouched."""
        start = len(items)
        for child in node:
            checkpoint()
            name = child.tag.rsplit("}", 1)[-1]
            if child.tag in DRAWING_TAGS and child.find(f"{{{V}}}imagedata") is None:
                if self.vml_raster(child, name, owner, items):
                    continue
            elif (child.tag.startswith(f"{{{V}}}") and name not in ("shapetype", "imagedata")
                  and child.find(f"{{{V}}}imagedata") is None):
                self.unsupported("unsupported_vml_drawing", owner, shape=name)
            self.vml_previews(child, owner, items)
        return len(items) > start

    def vml_raster(self, shape, name, owner, items):
        image_bytes = 0

        def read_image(image):
            nonlocal image_bytes
            part, error, _ = self.vml_image_part(image, owner)
            if error:
                raise UnsupportedVML("group image is missing or external")
            byte_limit = 32 * 1024 ** 2
            if isinstance(self.z, ZipFile) and image_bytes + self.z.getinfo(part).file_size > byte_limit:
                raise UnsupportedVML("group image bytes exceed render limits")
            data = self.z.read(part)
            image_bytes += len(data)
            if image_bytes > byte_limit:
                raise UnsupportedVML("group image bytes exceed render limits")
            return data

        try:
            data, width, height, expanded = render_vml(shape, read_image)
            part = f"virtual:vml/{sha256(data).hexdigest()}.png"
            while part in self.names:
                part += ".png"
            if part not in self.media:
                if self._vml_raster_bytes + len(data) > 64 * 1024 ** 2:
                    raise UnsupportedVML("document VML raster bytes exceed render limits")
                self.media[part] = data
                self._vml_raster_bytes += len(data)
        except UnsupportedVML as exc:
            self.unsupported("vml_shape_render_failed", owner, shape=name, reason=str(exc))
            return False
        items.append({"kind": "image", "part": part, "width": width, "height": height, "anchored": False})
        self.unsupported("vml_shape_rasterized", owner, shape=name, image_part=part,
                         fallback="static_inline_picture", expanded_bounds=expanded)
        return True

    def vml_previews(self, node, owner, items):
        """Resolve VML previews strictly through this OPC part's image relationships."""
        def walk(element, shape=None):
            checkpoint()
            if element.tag in {f"{{{V}}}{key}" for key in ("shape", "rect", "roundrect", "oval")}:
                shape = element
            if element.tag == f"{{{V}}}imagedata":
                yield shape, element
            elif element.tag != q("w:txbxContent"):
                for child in element:
                    yield from walk(child, shape)

        for shape, image in walk(node):
            part, error, details = self.vml_image_part(image, owner)
            if error:
                self.unsupported(error, owner, **details)
                continue
            data = self.z.read(part)
            style = vml_style(shape) if shape is not None else {}
            width, height = (max(0, vml_size(style.get(key)) or 0) or None for key in ("width", "height"))
            if width is None or height is None:
                try:
                    from PIL import Image
                    with warnings.catch_warnings():
                        warnings.simplefilter("error", Image.DecompressionBombWarning)
                        with Image.open(BytesIO(data)) as bitmap:
                            pxw, pxh = bitmap.size
                    if pxw <= 0 or pxh <= 0:
                        raise ValueError("invalid intrinsic dimensions")
                    intrinsic_w, intrinsic_h = pxw * 9525, pxh * 9525
                    if width and not height:
                        height = max(1, round(width * pxh / pxw))
                    elif height and not width:
                        width = max(1, round(height * pxw / pxh))
                    else:
                        width, height = intrinsic_w, intrinsic_h
                    if max(width, height) >= 127 * (2 ** 31):
                        raise ValueError("intrinsic dimensions exceed HWPX bounds")
                    self.unsupported("vml_preview_intrinsic_dimensions", owner, image_part=part)
                except (OSError, ValueError, SyntaxError, Image.DecompressionBombWarning, Image.DecompressionBombError):
                    self.unsupported("vml_preview_missing_dimensions", owner, image_part=part)
                    continue
            self.media[part] = data
            items.append({"kind": "image", "part": part, "width": width, "height": height, "anchored": False})
            self.unsupported("vml_preview_layout", owner, image_part=part, fallback="inline")
            if any(image.get(attr) not in (None, "", "0", "0%", "0f") for attr in ("cropleft", "cropright", "croptop", "cropbottom")):
                self.unsupported("vml_preview_crop", owner, image_part=part)

    def object_text(self, node, owner, items, *, visual_preserved=False):
        """Flatten textbox paragraphs once, retaining visible text in reading order."""
        def descendants(parent, target, stop):
            for child in parent:
                if child.tag == target:
                    yield child
                elif child.tag not in stop:
                    yield from descendants(child, target, stop)

        boxes = list(descendants(node, q("w:txbxContent"), {q("w:txbxContent")}))
        for box in boxes:
            paragraphs = list(descendants(box, q("w:p"), {q("w:txbxContent")}))
            for index, para in enumerate(paragraphs):
                if index:
                    items.append({"kind": "br", "value": "textWrapping"})
                for run in descendants(para, q("w:r"), {q("w:p"), q("w:txbxContent")}):
                    for child in run:
                        if child.tag == q("w:t"):
                            items.append({"kind": "text", "text": child.text or ""})
                        elif child.tag == q("w:tab"):
                            items.append({"kind": "tab"})
                        elif child.tag in (q("w:br"), q("w:cr")):
                            items.append({"kind": "br", "value": "textWrapping"})
        if boxes or not visual_preserved:
            self.diagnostics.append({"kind": "degraded_word_feature" if boxes else "unsupported_word_object_skipped",
                                     "feature": node.tag.rsplit("}", 1)[-1], "part": owner,
                                     "textbox_text_preserved": bool(boxes)})

    def paragraph_children(self, parent, owner, base_rpr, result, field):
        # Keep the candidate local to one paragraph of uninterrupted runs.
        # Existing field parsing and diagnostics still handle every field.
        legacy_mark = None
        for child in parent:
            checkpoint()
            tag = child.tag
            if tag != q("w:r"):
                legacy_mark = None
            if tag in (q("w:pPr"), q("w:proofErr"), q("w:permStart"), q("w:permEnd")):
                continue
            if tag in (q("w:bookmarkStart"), q("w:bookmarkEnd")):
                result["bookmarks"].append({"kind": "start" if tag == q("w:bookmarkStart") else "end", "id": val(child, "id"), "name": val(child, "name")})
            elif tag == q("w:r"):
                direct = child.find(q("w:rPr"))
                rid = val(direct.find(q("w:rStyle"))) if direct is not None else None
                rpr = self.styled("rPr", rid, base_rpr) if rid else deepcopy(base_rpr)
                rpr = self.resolve_theme(_merge(rpr, direct))
                items = []
                for node in child:
                    if node.tag == q("w:fldChar") and val(node, "fldCharType") == "begin":
                        legacy_mark = (_legacy_checkbox_mark(node)
                                       if not field and parent.tag == q("w:p") else None)
                    elif legacy_mark is not None and node.tag != q("w:rPr"):
                        kind = val(node, "fldCharType") if node.tag == q("w:fldChar") else None
                        if kind == "end":
                            if not len(node) and re.fullmatch(r"\s*FORMCHECKBOX\s*", field[-1]["instruction"], re.I):
                                items.append({"kind": "text", "text": legacy_mark})
                                self.unsupported("legacy_checkbox", owner, reason="CHECKBOX_AS_TEXT",
                                                 detail="Only the printed mark of a Word checkbox can be retained.")
                            legacy_mark = None
                        elif (field[-1]["separate"] or len(node) or
                              (kind != "separate" and node.tag != q("w:instrText"))):
                            # A cached result, nested field or malformed token
                            # must never acquire an additional checkmark.
                            legacy_mark = None
                    self.run_item(node, owner, items, field)
                if items:
                    # Check the resolved toggle after filtering field instructions
                    # and replaced caches. Never put hidden content in diagnostics.
                    hidden = rpr.find(q("w:vanish")) if rpr is not None else None
                    if (hidden is not None and _on(hidden) and owner not in self._hidden_text_parts
                            and any(i["kind"] == "text" and i["text"].strip() for i in items)):
                        self._hidden_text_parts.add(owner)
                        self.unsupported("hidden_text", owner, reason="HIDDEN_TEXT_MAY_BE_VISIBLE",
                                         detail="Text hidden in Word may be visible in the HWPX output.")
                    result["runs"].append({"rPr": rpr, "items": items})
            elif tag in (OMATH + "oMath", OMATH + "oMathPara"):
                items = []
                self.math_items(child, owner, items)
                result["runs"].append({"rPr": self.resolve_theme(deepcopy(base_rpr)), "items": items})
            elif tag == q("w:fldSimple"):
                self.nested_instruction(field)
                instr = val(child, "instr", "")
                page = _page_field(instr)
                if page:
                    if self.visible_result(field):
                        result["runs"].append({"rPr": self.resolve_theme(deepcopy(base_rpr)), "items": [{"kind": page, "value": instr}]})
                else:
                    url = self.field_link(instr, owner) if self.annotations and self.can_link(field) else None
                    if url is not None:
                        marker = self.resolve_theme(deepcopy(base_rpr))
                        result["runs"].append({"rPr": marker, "items": [{"kind": "link_start", "url": url}]})
                    else:
                        summary = self.field_fallback(owner, instr)
                        start = len(result["runs"])
                    self.paragraph_children(child, owner, base_rpr, result, field)
                    if url is not None:
                        result["runs"].append({"rPr": deepcopy(marker), "items": [{"kind": "link_end"}]})
                    elif summary is not None:
                        summary["has_cached_result"] = any(
                            item["kind"] == "text" and item["text"].strip()
                            for run in result["runs"][start:] for item in run["items"])
            elif tag == q("w:sdt"):
                box = child.find(q("w:sdtPr") + "/" + q("w14:checkbox"))
                if box is not None:
                    state = checkbox_state(box.find(q("w14:checked")))
                    self.unsupported("checkbox_control", owner, reason="CHECKBOX_AS_TEXT",
                                     detail="Only the printed mark of a Word checkbox can be retained.")
                    content = child.find(q("w:sdtContent"))
                    start = len(result["runs"])
                    if content is not None:
                        self.paragraph_children(content, owner, base_rpr, result, field)
                    if state is None:
                        self.unsupported("checkbox_state_unknown", owner)
                        continue  # Retain the displayed glyph instead of guessing its state.
                    replaced = False
                    for run in result["runs"][start:]:
                        for item in run["items"]:
                            if item.get("kind") == "text" and not replaced:
                                text = item.get("text", "")
                                for index, char in enumerate(text):
                                    if char in "☐☑☒\uf0fe\uf0a8":
                                        item["text"] = text[:index] + ("☑" if state else "☐") + text[index + 1:]
                                        replaced = True
                                        break
                    if not replaced:
                        self.unsupported("checkbox_display_not_identified", owner)
                else:
                    content = child.find(q("w:sdtContent"))
                    if content is not None:
                        self.paragraph_children(content, owner, base_rpr, result, field)
            elif tag in _MOVE_MARKUP:
                self.warn_move_history(owner)
                if tag == q("w:moveTo"):
                    self.paragraph_children(child, owner, base_rpr, result, field)
            elif tag in (q("w:ins"), q("w:del")):
                self.warn_text_history(owner, tag)
                if tag == q("w:ins"):
                    self.paragraph_children(child, owner, base_rpr, result, field)
            elif tag in (q("w:hyperlink"), q("w:smartTag"), q("w:customXml")):
                url = None
                if tag == q("w:hyperlink") and self.annotations and self.can_link(field):
                    url = self.external_link(child, owner)
                if url is not None:
                    marker = self.resolve_theme(deepcopy(base_rpr))
                    result["runs"].append({"rPr": marker, "items": [{"kind": "link_start", "url": url}]})
                elif tag == q("w:hyperlink"):
                    self.unsupported("hyperlink", owner, relationship=child.get(q("r:id")), anchor=val(child, "anchor"))
                self.paragraph_children(child, owner, base_rpr, result, field)
                if url is not None:
                    result["runs"].append({"rPr": deepcopy(marker), "items": [{"kind": "link_end", "url": url}]})
            elif tag in (q("w:commentRangeStart"), q("w:commentRangeEnd")):
                if self.annotations and val(child, "id") is not None:
                    start = tag == q("w:commentRangeStart")
                    if start:
                        self._memos_started.add(val(child, "id"))
                    result["runs"].append({"rPr": self.resolve_theme(deepcopy(base_rpr)),
                                           "items": [{"kind": "memo_start" if start else "memo_end", "id": val(child, "id")}]})
                else:
                    self.unsupported(tag.rsplit("}", 1)[-1], owner, id=val(child, "id"))
            else:
                self.unsupported(tag.rsplit("}", 1)[-1], owner)

    def run_item(self, node, owner, items, field):
        tag = node.tag
        if tag == q("w:rPr"):
            return
        if tag == q("w:fldChar"):
            typ = val(node, "fldCharType")
            if typ == "begin":
                self.nested_instruction(field)
                field.append({"instruction": "", "separate": False, "page": False})
            elif typ == "separate" and field and not field[-1]["separate"]:
                f = field[-1]
                f["separate"] = True
                f["page"] = _page_field(f["instruction"])
                if f["page"]:
                    if self.visible_result(field[:-1]):
                        items.append({"kind": f["page"], "value": f["instruction"]})
                else:
                    offsets = f.get("nested_offsets")
                    url = (self.field_link(f["instruction"], owner, offsets)
                           if self.annotations and self.can_link(field[:-1]) else None)
                    if url is None:
                        if offsets and re.match(r"\s*HYPERLINK(?:\s|$)", f["instruction"], re.I):
                            self.unsupported("dynamic_hyperlink", owner, fallback="no_link")
                        else:
                            f["sum_warning"] = self.field_fallback(owner, f["instruction"])
                    else:
                        marker = {"kind": "link_start", "url": url}
                        f["link_start"] = items, marker
                        items.append(marker)
            elif typ == "end" and field:
                f = field.pop()
                if f.get("link_start"):
                    items.append({"kind": "link_end"})
                if not f["separate"]:
                    page = _page_field(f["instruction"])
                    if page:
                        if self.visible_result(field):
                            items.append({"kind": page, "value": f["instruction"]})
                    else:
                        self.field_fallback(owner, f["instruction"], "field_without_result")
            else:
                self.unsupported("unmatched_field_" + str(typ), owner)
            return
        if tag == q("w:instrText"):
            if field and not field[-1]["separate"]:
                field[-1]["instruction"] += node.text or ""
            else:
                self.unsupported("orphan_field_instruction", owner)
            return
        if not self.visible_result(field):
            return
        if tag in (q("w:t"), q("w:delText")):
            items.append({"kind": "text", "text": node.text or ""})
            # This text reaches the output only after every enclosing field
            # has entered its result. A nested instruction cannot supply it.
            if field and (node.text or "").strip():
                for active in field:
                    if active.get("sum_warning") is not None:
                        active["sum_warning"]["has_cached_result"] = True
        elif tag == q("w:tab"):
            items.append({"kind": "tab"})
        elif tag in (q("w:br"), q("w:cr")):
            typ = val(node, "type", "textWrapping")
            items.append({"kind": "br", "value": typ})
        elif tag in (q("w:footnoteReference"), q("w:endnoteReference")):
            items.append({"kind": "footnote" if tag == q("w:footnoteReference") else "endnote", "id": val(node, "id")})
        elif tag == q("w:drawing"):
            self.drawing(node, owner, items)
        elif tag in (OMATH + "oMath", OMATH + "oMathPara"):
            self.math_items(node, owner, items)
        elif tag in (q("w:pict"), q("w:object")):
            if tag == q("w:pict") and self.inline_header_box(node, owner, items):
                return
            visual_preserved = self.vml_pictures(node, owner, items)
            if tag == q("w:object"):
                self.unsupported("ole_object_payload_skipped", owner)
            self.object_text(node, owner, items, visual_preserved=visual_preserved)
        elif tag == "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent":
            # Choice is a complete alternative; do not also emit the fallback.
            branch = next(iter(node), None)
            if branch is not None:
                for child in branch:
                    self.run_item(child, owner, items, field)
        elif tag == q("w:noBreakHyphen"):
            items.append({"kind": "text", "text": "‑"})
        elif tag == q("w:softHyphen"):
            items.append({"kind": "text", "text": "\u00ad"})
        elif tag in (q("w:footnoteRef"), q("w:endnoteRef")):
            pass  # The note control supplies its own marker.
        elif self.annotations and tag == q("w:annotationRef"):
            pass  # The memo control supplies its own marker.
        elif self.annotations and tag == q("w:commentReference"):
            # A comment without a range is anchored at its reference mark.
            ident = val(node, "id")
            if ident is not None and ident not in self._memos_started:
                self._memos_started.add(ident)
                items.append({"kind": "memo_start", "id": ident})
                items.append({"kind": "memo_end", "id": ident})
        else:
            self.unsupported(tag.rsplit("}", 1)[-1], owner)

    def math_items(self, node, owner, items):
        if self.editable_equations:
            if node.tag == OMATH + "oMathPara" and all(
                    c.tag in (OMATH + "oMathParaPr", OMATH + "oMath") for c in node):
                equations = node.findall(OMATH + "oMath")
                if equations:
                    for index, formula in enumerate(equations):
                        if index:
                            items.append({"kind": "br", "value": "textWrapping"})
                        self.math_items(formula, owner, items)
                    return
            if __package__:
                from .hwpx_editable_math import editable_item
            else:
                from hwpx_editable_math import editable_item
            item = editable_item(node, advanced=self.editable_equations == "advanced")
            if item is not None:
                items.append(item)
                return
        unsupported = set()
        text = equation_text(node, unsupported=unsupported)
        details = {"unsupported_constructs": sorted(unsupported)} if unsupported else {}
        self.unsupported(node.tag.removeprefix(OMATH), owner, fallback="linear_equation_text", **details)
        for index, line in enumerate(text.split("\n")):
            if index:
                items.append({"kind": "br", "value": "textWrapping"})
            items.append({"kind": "text", "text": line})

    @staticmethod
    def nested_instruction(field):
        if field and not field[-1]["separate"]:
            outer = field[-1]
            outer.setdefault("nested_offsets", []).append(len(outer["instruction"]))

    @staticmethod
    def visible_result(field):
        # A PAGE control replaces its cache. Instructions and that cache
        # must not emit nested controls, just as they suppress literal text.
        return all(f["separate"] and not f["page"] for f in field)

    @staticmethod
    def can_link(field):
        return all(f["separate"] and not f["page"] and "link_start" not in f for f in field)

    def finish_fields(self, field, owner):
        if field:
            self.unsupported("unclosed_field", owner)
        for open_field in field:
            start = open_field.get("link_start")
            if start:
                # No matching end: retain the cached display as ordinary text.
                items, marker = start
                items[:] = [item for item in items if item is not marker]

    @staticmethod
    def link_target(address, fragment=None):
        if not address:
            return None  # A bare fragment is a jump within the same document.
        if fragment:
            address = address.split("#", 1)[0] + "#" + fragment
        uri = external_uri(address)
        if uri and urlsplit(uri).scheme not in {"javascript", "vbscript", "data"}:
            return uri
        return None

    def external_link(self, node, owner):
        """Resolve an external relationship and the optional separate URL fragment."""
        rid = node.get(q("r:id"))
        rel = self.rels(owner).get(rid) if rid else None
        if not rel or not rel["external"] or not rel["type"].endswith("/hyperlink"):
            return None
        url = self.link_target(rel["target"], val(node, "anchor"))
        metadata = [key for attr, key in (("tooltip", "tooltip"), ("tgtFrame", "target_frame"),
                                         ("docLocation", "document_location")) if val(node, attr)]
        if url and metadata:
            self.unsupported("hyperlink_metadata", owner, metadata=metadata)
        return url

    def field_link(self, instruction, owner, offsets=None):
        """Read a static URL from a Word HYPERLINK field instruction."""
        if not re.match(r"\s*HYPERLINK(?:\s|$)", instruction, re.I):
            return None
        try:
            if offsets:
                # NUL cannot occur in XML. Only a discarded tooltip or target
                # frame may contain a hole; never build a URL from a cache.
                cuts = [0, *offsets, len(instruction)]
                instruction = "\0".join(instruction[a:b] for a, b in zip(cuts, cuts[1:]))
            tokens = shlex.split(instruction, posix=False)
            if offsets and "\0" in tokens[0]:
                return None
            args = iter(tokens[1:])
            address = fragment = None
            metadata = set()
            for arg in args:
                if "\0" in arg:
                    return None
                switch = arg.lower()
                if switch == r"\l":
                    fragment = next(args).strip('"')
                    if "\0" in fragment:
                        return None
                elif switch in (r"\o", r"\t"):
                    next(args)
                    metadata.add("tooltip" if switch == r"\o" else "target_frame")
                elif switch in (r"\m", r"\n"):
                    metadata.add("image_map" if switch == r"\m" else "target_frame")
                elif switch == r"\h":
                    continue
                elif address is None and not switch.startswith("\\"):
                    address = arg.strip('"')
                else:
                    return None
        except (StopIteration, ValueError):
            return None
        url = self.link_target(address, fragment)
        if url and metadata:
            self.unsupported("hyperlink_metadata", owner, metadata=sorted(metadata))
        return url

    def standalone_chart(self, part):
        """Only publish self-contained line series. Do not detach workbooks or drawings."""
        if _rel_path(part) in self.names:
            return False
        root = self.xml(part)
        if root.tag != q("c:chartSpace") or any(
                el.tag in (q("c:externalData"), q("c:userShapes"), q("c:f"))
                or any(key.startswith("{%s}" % R) for key in el.attrib)
                for el in root.iter()):
            return False
        series = root.findall(".//" + q("c:lineChart") + "/" + q("c:ser"))
        return bool(series) and len(series) == len(list(root.iter(q("c:ser")))) and all(
            ser.find(q("c:val") + "/" + q("c:numLit") + "/" + q("c:pt")) is not None
            for ser in series)

    def rich_drawing(self, node, holder, anchored, owner, items):
        """Read a chart or, for rich_objects callers, a text box."""
        graphic = holder.find(q("a:graphic") + "/" + q("a:graphicData"))
        if graphic is None:
            return False
        extent = holder.find(q("wp:extent"))
        try:
            width = int(extent.get("cx", "0")) if extent is not None else 0
            height = int(extent.get("cy", "0")) if extent is not None else 0
        except ValueError:
            return False
        item = {"width": width, "height": height, "anchored": anchored}
        if anchored:
            item["anchor_element"] = deepcopy(holder)
        if graphic.get("uri") == C:
            chart = graphic.find(q("c:chart"))
            rid = chart.get(q("r:id")) if chart is not None else None
            rel = self.rels(owner).get(rid) if rid else None
            if not rel or rel["external"] or not rel["type"].endswith("/chart") or rel["target"] not in self.names:
                self.unsupported("external_or_missing_chart", owner, relationship=rid)
                return True
            if not self.rich and (min(width, height) < 127 or not self.standalone_chart(rel["target"])):
                return False
            self.charts[rel["target"]] = self.z.read(rel["target"])
            items.append(dict(item, kind="chart", part=rel["target"]))
            return True
        if self.rich and graphic.get("uri") == WPS:
            shapes = graphic.findall(q("wps:wsp"))
            box = shapes[0].find(q("wps:txbx") + "/" + q("w:txbxContent")) if len(shapes) == 1 else None
            if box is None or holder.find(".//" + q("a:blip")) is not None:
                return False
            items.append(dict(item, kind="textbox", blocks=self.blocks(box, owner), shape=deepcopy(shapes[0])))
            return True
        return False

    def drawing(self, node, owner, items):
        holder = node.find(q("wp:inline"))
        anchored = holder is None
        if holder is None:
            holder = node.find(q("wp:anchor"))
        if holder is None:
            self.object_text(node, owner, items)
            return
        # The first box owns the story. A linked continuation can be empty
        # and still carry the flow relationship lost when boxes are flattened.
        if holder.find(".//" + q("wps:wsp") + "/" + q("wps:linkedTxbx")) is not None:
            self.unsupported("linked_textbox", owner, reason="TEXTBOX_LINK_NOT_APPLIED")
        if (self.rich or (self.inline_charts and not anchored)) and self.rich_drawing(
                node, holder, anchored, owner, items):
            return
        blips = holder.findall(".//" + q("a:blip"))
        if len(blips) != 1:
            self.object_text(node, owner, items)
            return
        rid = blips[0].get(q("r:embed"))
        rel = self.rels(owner).get(rid)
        if not rel or rel["external"] or not rel["type"].endswith("/image"):
            self.unsupported("external_or_missing_image", owner, relationship=rid)
            return
        path = rel["target"]
        if path not in self.names:
            raise ValueError("missing image part: " + path)
        self.media[path] = self.z.read(path)
        extent = holder.find(q("wp:extent"))
        try:
            width = int(extent.get("cx", "0")) if extent is not None else 0
            height = int(extent.get("cy", "0")) if extent is not None else 0
        except ValueError as exc:
            raise ValueError("invalid image extent in " + owner) from exc
        item = {"kind": "image", "part": path, "width": width, "height": height, "anchored": anchored}
        if anchored:
            item["anchor_element"] = deepcopy(holder)
        items.append(item)
        if node.find(".//" + q("w:txbxContent")) is not None:
            self.object_text(node, owner, items)
        settings = None
        if self.apply_picture_edits and self.media[path].startswith((bytes.fromhex("89504E470D0A1A0A"), bytes.fromhex("FFD8FF"))):
            settings = _picture_settings(holder, blips[0])
            if settings is not None:
                item["picture_settings"] = settings
        crop = holder.find(".//" + q("a:srcRect"))
        if settings is None and crop is not None and any(v not in ("0", "0%", "") for v in crop.attrib.values()):
            self.unsupported("cropped_image", owner, image_part=path)
        fill_rect = holder.find(".//" + q("a:stretch") + "/" + q("a:fillRect"))
        if holder.find(".//" + q("a:tile")) is not None or (fill_rect is not None and any(v not in ("0", "0%", "") for v in fill_rect.attrib.values())):
            self.unsupported("image_fill_transform", owner, image_part=path)
        orientation = image_transform_warning(holder)
        if orientation and settings is None:
            self.diagnostics.append(dict(orientation, part=owner, image_part=path))
        effects = holder.findall(".//" + q("a:effectLst")) + holder.findall(".//" + q("a:effectDag"))
        if any(child.tag != q("a:extLst") for child in blips[0]) or any(len(effect) or effect.attrib for effect in effects):
            self.unsupported("image_effect", owner, image_part=path)

    def table_style(self, direct, node, owner):
        """Resolve the unconditional table style before direct table properties."""
        reference = direct.find(q("w:tblStyle")) if direct is not None else None
        sid = val(reference) if reference is not None else self.default_style("table")
        chain = self.style_chain(sid) if sid else []
        if sid and (sid not in self._styles or val(self._styles[sid], "type") != "table"):
            self.diagnostics.append({"kind": "unresolved_table_style", "style": sid, "part": owner})
            chain = []
        table_pr, row_pr, cell_pr = None, None, None
        paragraph_pr, run_pr = deepcopy(self._defaults["pPr"]), deepcopy(self._defaults["rPr"])
        conditionals = []
        for style in chain:
            table_pr = _merge(table_pr, style.find(q("w:tblPr")))
            row_pr = _merge(row_pr, style.find(q("w:trPr")))
            cell_pr = _merge(cell_pr, style.find(q("w:tcPr")))
            paragraph_pr = _merge(paragraph_pr, style.find(q("w:pPr")))
            # Word table style toggles reset their state, rather than toggling.
            run_pr = _merge(run_pr, style.find(q("w:rPr")))
            conditionals.extend(style.findall(q("w:tblStylePr")))
        table_pr = _merge(table_pr, direct)
        if conditionals:
            look = table_pr.find(q("w:tblLook")) if table_pr is not None else None
            try:
                mask = int(val(look, default="04A0"), 16) if look is not None else 0x04A0
            except ValueError:
                mask = 0x04A0
                self.diagnostics.append({"kind": "invalid_table_style_look", "style": sid, "part": owner})
            def flag(name, bit):
                explicit = val(look, name) if look is not None else None
                return explicit.lower() not in ("0", "false", "off", "no") if explicit is not None else bool(mask & bit)
            first_row, last_row = flag("firstRow", 0x20), flag("lastRow", 0x40)
            first_col, last_col = flag("firstColumn", 0x80), flag("lastColumn", 0x100)
            hband, vband = not flag("noHBand", 0x200), not flag("noVBand", 0x400)
            enabled = {"firstRow": first_row, "lastRow": last_row,
                       "firstCol": first_col, "lastCol": last_col,
                       "band1Horz": hband, "band2Horz": hband,
                       "band1Vert": vband, "band2Vert": vband,
                       # Corner orientation depends on table direction and Word
                       # compatibility rules; report conservatively if any corner
                       # could be enabled rather than omit a relevant condition.
                       "nwCell": (first_row or last_row) and (first_col or last_col),
                       "neCell": (first_row or last_row) and (first_col or last_col),
                       "swCell": (first_row or last_row) and (first_col or last_col),
                       "seCell": (first_row or last_row) and (first_col or last_col),
                       "wholeTable": True}
            # cnfStyle may override region detection; avoid claiming inactive.
            overrides = any(e.tag == q("w:cnfStyle") for e in node.iter())
            ignored = sorted({val(c, "type", "unknown") for c in conditionals
                              if len(c) and (overrides or enabled.get(val(c, "type"), True))})
            if ignored:
                self.diagnostics.append({"kind": "unsupported_conditional_table_style", "style": sid,
                                         "part": owner, "conditions": ignored,
                                         "reason": "conditional table formatting was not applied"})
        return table_pr, row_pr, cell_pr, paragraph_pr, run_pr

    @staticmethod
    def _continuations(row, row_pr, cell_pr):
        """Column and span must both match a surviving vertical merge owner."""
        props = _merge(row_pr, row.find(q("w:trPr")))
        col = int(val(_child(props, "gridBefore"), default="0"))
        slots = set()
        for cell in row.findall(q("w:tc")):
            cp = _merge(cell_pr, cell.find(q("w:tcPr")))
            span = int(val(_child(cp, "gridSpan"), default="1"))
            merge = _child(cp, "vMerge")
            if merge is not None and val(merge, default="continue") == "continue":
                slots.add((col, span))
            col += span
        return slots

    def table(self, node, owner):
        sum_rules = []
        sum_plain = False
        if self.recalculate_sum:
            if __package__:
                from .word_sum import recalculate_table, supports_binding
            else:
                from word_sum import recalculate_table, supports_binding
            calculated = recalculate_table(node, owner, self.diagnostics, rules=sum_rules)
            sum_plain = bool(sum_rules) or (not calculated and supports_binding(node))
        allowed_table = {q("w:tblPr"), q("w:tblGrid"), q("w:tr"), q("w:bookmarkStart"), q("w:bookmarkEnd"), q("w:proofErr")}
        for child in node:
            if child.tag not in allowed_table:
                raise ValueError("unsupported table structure %s in %s" % (child.tag, owner))
        grid = node.find(q("w:tblGrid"))
        widths = []
        if grid is not None:
            for col in grid.findall(q("w:gridCol")):
                try:
                    widths.append(int(val(col, "w", "0")))
                except ValueError as exc:
                    raise ValueError("invalid table grid width in " + owner) from exc
        table_pr, row_pr, cell_pr, paragraph_pr, run_pr = self.table_style(node.find(q("w:tblPr")), node, owner)
        rows = []
        bridge = None
        tracked_rows = False
        for row in node.findall(q("w:tr")):
            allowed_row = {q("w:trPr"), q("w:tblPrEx"), q("w:tc"), q("w:bookmarkStart"), q("w:bookmarkEnd"), q("w:proofErr")}
            for child in row:
                if child.tag not in allowed_row:
                    raise ValueError("unsupported table row structure %s in %s" % (child.tag, owner))
            # Only direct row revisions affect membership. Nested run deletions
            # and historical properties in trPrChange do not delete a row.
            deleted = row.find("w:trPr/w:del", NS) is not None
            inserted = row.find("w:trPr/w:ins", NS) is not None
            if deleted and inserted:
                raise ValueError("conflicting tracked row deletion and insertion in " + owner)
            tracked_rows |= deleted or inserted
            if deleted:
                slots = self._continuations(row, row_pr, cell_pr)
                bridge = slots if bridge is None else bridge & slots
                continue
            if bridge is not None:
                # Do not let the surviving row attach to an unrelated owner
                # when its own restart was deleted. _grid checks the owner.
                if not self._continuations(row, row_pr, cell_pr) <= bridge:
                    raise ValueError("tracked row deletion breaks a vertical merge in " + owner)
                bridge = None
            exceptions = row.findall(q("w:tblPrEx"))
            if len(exceptions) > 1:
                raise ValueError("duplicate table row property exceptions in " + owner)
            exception = exceptions[0] if exceptions else None
            ignored = sorted({item.tag.rsplit("}", 1)[-1] for item in exception
                              if item.tag != q("w:tblCellMar")}) if exception is not None else []
            if ignored:
                self.diagnostics.append({"kind": "degraded_word_feature", "feature": "table_row_properties",
                                         "part": owner, "properties": ignored,
                                         "reason": "table row property exceptions were not applied"})
            cells = [{"tcPr": self.resolve_colors(_merge(cell_pr, cell.find(q("w:tcPr")))),
                      "blocks": self.blocks(cell, owner, paragraph_pr, run_pr)} for cell in row.findall(q("w:tc"))]
            rows.append({"trPr": self.resolve_colors(_merge(row_pr, row.find(q("w:trPr")))),
                         "tblPrEx": deepcopy(exception), "cells": cells})
        if tracked_rows:
            if not rows:
                raise ValueError("tracked row deletion removes the entire table in " + owner)
            self.unsupported("table_row_revision", owner, reason="ROW_HISTORY_NOT_PRESERVED",
                             detail="Word table row revisions are accepted. Their history is not retained.")
        widths = repair_nonpositive_grid(widths, owner, self.diagnostics)
        resolved = resolve_pct_grid(widths, table_pr, rows)
        if resolved is not None:
            self.diagnostics.append({"kind": "degraded_table_geometry", "feature": "collapsed_grid_pct_widths",
                                     "part": owner, "source_grid": list(widths), "resolved_grid": list(resolved),
                                     "resolution": "column widths rebuilt from pct cell widths; table width kept"})
            widths = resolved
        return {"kind": "tbl", "tblPr": self.resolve_colors(table_pr), "grid": widths, "rows": rows, "part": owner,
                "sum_rules": sum_rules, "sum_plain": sum_plain}

    def blocks(self, parent, owner, table_ppr=None, table_rpr=None, field=None):
        out = []
        own_field = field is None
        field = [] if field is None else field
        for child in parent:
            if child.tag == q("w:p"):
                out.append(self.paragraph(child, owner, table_ppr, table_rpr, field))
            elif child.tag == q("w:tbl"):
                out.append(self.table(child, owner))
            elif child.tag == q("w:sdt"):
                content = child.find(q("w:sdtContent"))
                if content is not None:
                    out.extend(self.blocks(content, owner, table_ppr, table_rpr, field))
            elif child.tag in _MOVE_MARKUP:
                self.warn_move_history(owner)
                if child.tag == q("w:moveTo"):
                    out.extend(self.blocks(child, owner, table_ppr, table_rpr, field))
            elif child.tag in (q("w:ins"), q("w:del")):
                self.warn_text_history(owner, child.tag)
                if child.tag == q("w:ins"):
                    out.extend(self.blocks(child, owner, table_ppr, table_rpr, field))
            elif child.tag == q("w:customXml"):
                out.extend(self.blocks(child, owner, table_ppr, table_rpr, field))
            elif child.tag not in (q("w:sectPr"), q("w:tcPr"), q("w:tblPr"), q("w:tblGrid"), q("w:trPr")):
                self.unsupported(child.tag.rsplit("}", 1)[-1], owner)
        if own_field:
            self.finish_fields(field, owner)
        return out

    def notes(self, part, kind):
        result = {}
        if part:
            root = self.xml(part)
            for note in root.findall(q("w:" + kind)):
                nid = val(note, "id")
                if nid is not None and val(note, "type", "normal") == "normal":
                    result[nid] = self.blocks(note, part)
        return result

    def comments(self, main):
        """Comment stories by id: author, date, initials, blocks and Word's done flag."""
        part = self.by_type(main, "comments")
        result = {}
        if not part:
            return result
        done, replies = {}, set()
        extended = self.by_type(main, "commentsExtended")
        if extended:
            for entry in self.xml(extended).iter(q("w15:commentEx")):
                pid = entry.get(q("w15:paraId"), "").upper()
                if not pid:
                    continue
                done[pid] = entry.get(q("w15:done"), "0") in ("1", "true", "on")
                if entry.get(q("w15:paraIdParent")):
                    replies.add(pid)
        for comment in self.xml(part).findall(q("w:comment")):
            ident = val(comment, "id")
            if ident is None:
                continue
            paragraphs = comment.findall(q("w:p"))
            last = paragraphs[-1].get(q("w14:paraId"), "").upper() if paragraphs else None
            if last in replies:
                self.unsupported("comment_reply", extended, id=ident, reason="MEMO_REPLY_THREAD_NOT_APPLIED",
                                 detail="HWPX memos cannot retain the Word reply's link to its parent comment")
            result[ident] = {"author": val(comment, "author", ""), "date": val(comment, "date"),
                             "initials": val(comment, "initials", ""), "done": done.get(last, False),
                             "blocks": self.blocks(comment, part)}
        return result

    def check_memo_ranges(self, document):
        """Keep complete ranges and split body memos at HWPX section boundaries."""
        marker_kinds = ("memo_start", "memo_end")

        def paragraphs(blocks):
            for block in blocks:
                checkpoint()
                if block["kind"] == "p":
                    yield block
                elif block["kind"] == "tbl":
                    for row in block["rows"]:
                        for cell in row["cells"]:
                            yield from paragraphs(cell["blocks"])

        def memo_runs(blocks):
            for block in paragraphs(blocks):
                for run in block["runs"]:
                    if any(item["kind"] in marker_kinds for item in run["items"]):
                        yield run

        body_stories = [section["blocks"] for section in document["sections"]]
        stories = [*body_stories, *document["stories"].values(), *document["footnotes"].values(),
                   *document["endnotes"].values()]
        markers, groups = {}, []
        for story_index, story in enumerate(stories):
            for run in memo_runs(story):
                groups.append(run)
                for item in run["items"]:
                    if item["kind"] in marker_kinds:
                        markers.setdefault(item["id"], []).append((story_index, run, item))
        comments = document["comments"]
        owner = self.by_type(document["main_part"], "comments") or document["main_part"]
        for comment in comments.values():
            for run in memo_runs(comment["blocks"]):
                for item in run["items"]:
                    if item["kind"] in marker_kinds:
                        self.unsupported("comment", owner, id=item["id"], detail="Nested comment anchor")
                run["items"] = [item for item in run["items"] if item["kind"] not in marker_kinds]

        valid = set()
        ranges_to_split = []
        for ident in dict.fromkeys((*markers, *comments)):
            ranges = markers.get(ident, [])
            if ident in comments and len(ranges) == 1:
                _, run, begin = ranges[0]
                if begin["kind"] == "memo_start":
                    run["items"].insert(run["items"].index(begin) + 1, {"kind": "memo_end", "id": ident})
                    valid.add(ident)
                    self.unsupported("comment_range_point", owner, id=ident, fallback="point_memo")
                    continue
            if ident in comments and len(ranges) == 2:
                (first, _, begin), (last, _, end) = ranges
                if (begin["kind"], end["kind"]) == marker_kinds:
                    if first == last:
                        valid.add(ident)
                        continue
                    if first < last < len(body_stories):
                        ranges_to_split.append((ident, first, last, end))
                        valid.add(ident)
                        continue
            self.unsupported("comment", owner, id=ident, detail="Missing comment body or invalid anchor range")

        if ranges_to_split:
            # Use the first and last paragraph within each section, including
            # paragraphs in cells. Skip a completely empty intermediate section.
            edges = []
            for story in body_stories:
                paras = list(paragraphs(story))
                has_content = any(
                    item["kind"] not in marker_kinds and (item["kind"] != "text" or item.get("text"))
                    for block in paras for run in block["runs"] for item in run["items"]
                )
                edges.append((paras[0], paras[-1], has_content) if paras else (None, None, False))

            opening = {}
            for ident, first, last, end in ranges_to_split:
                segment = ident
                segments = 1
                previous = first
                for index in range(first + 1, last + 1):
                    checkpoint()
                    _, _, has_content = edges[index]
                    if index != last and not has_content:
                        continue
                    edges[previous][1]["runs"].append(
                        {"rPr": None, "items": [{"kind": "memo_end", "id": segment}]})
                    segment = f"{ident}:section:{index + 1}"
                    while segment in comments:
                        segment += ":"
                    comments[segment] = comments[ident]
                    valid.add(segment)
                    opening.setdefault(index, []).append(
                        {"rPr": None, "items": [{"kind": "memo_start", "id": segment}]})
                    previous = index
                    segments += 1
                end["id"] = segment
                self.unsupported("comment_range_split", owner, id=ident, segments=segments,
                                 fallback="section_local_memos")
            for index, runs in opening.items():
                edges[index][0]["runs"][:0] = runs

        for run in groups:
            run["items"] = [item for item in run["items"]
                            if item["kind"] not in marker_kinds or item["id"] in valid]

    def read(self):
        main = self.by_type("", "officeDocument")
        if not main:
            raise ValueError("OPC package has no officeDocument relationship")
        root = self.xml(main)
        if root.tag != q("w:document"):
            raise ValueError("unsupported main document namespace or root")
        body = root.find(q("w:body"))
        if body is None:
            raise ValueError("DOCX document has no body")
        self.load_styles(self.by_type(main, "styles"))
        self.load_theme(self.by_type(main, "theme"))
        self.load_settings(self.by_type(main, "settings"))
        self.load_numbering(self.by_type(main, "numbering"))
        sections, blocks = [], []
        inherited_headers, inherited_footers = {}, {}

        def finish(sect):
            nonlocal blocks, inherited_headers, inherited_footers
            headers, footers = dict(inherited_headers), dict(inherited_footers)
            if sect is not None:
                for name, mapping in (("headerReference", headers), ("footerReference", footers)):
                    seen = set()
                    for ref in sect.findall(q("w:" + name)):
                        typ = val(ref, "type", "default")
                        if typ not in ("default", "even", "first") or typ in seen:
                            raise ValueError("invalid or duplicate %s type: %s" % (name, typ))
                        seen.add(typ)
                        rid = ref.get(q("r:id"))
                        rel = self.rels(main).get(rid)
                        expected = "header" if name == "headerReference" else "footer"
                        if not rel or rel["external"] or not rel["type"].endswith("/" + expected):
                            raise ValueError("invalid %s relationship: %s" % (name, rid))
                        part = rel["target"]
                        mapping[typ] = part
                        if expected == "header":
                            self._header_parts.add(part)
                        if part not in self.stories:
                            self.stories[part] = self.blocks(self.xml(part), part)
            sections.append({"blocks": blocks, "sectPr": deepcopy(sect), "headers": headers, "footers": footers,
                             "even_and_odd_headers": self.even_and_odd_headers})
            inherited_headers, inherited_footers = headers, footers
            blocks = []

        field = []
        for index, child in enumerate(body):
            if child.tag == q("w:sectPr"):
                finish(child)
                continue
            if (child.tag == q("w:p") and index + 1 < len(body)
                    and is_table_clearance(child, (body[i] for i in range(index - 1, -1, -1)), body[index + 1])):
                child = deepcopy(child)
                child.remove(child[1])
            blocks.extend(self.blocks(_container(child), main, field=field))
            if child.tag == q("w:p"):
                ppr = child.find(q("w:pPr"))
                sect = ppr.find(q("w:sectPr")) if ppr is not None else None
                if sect is not None:
                    finish(sect)
        if blocks or not sections or (len(body) and body[-1].tag != q("w:sectPr")):
            finish(None)
        self.finish_fields(field, main)
        footnotes = self.notes(self.by_type(main, "footnotes"), "footnote")
        endnotes = self.notes(self.by_type(main, "endnotes"), "endnote")
        custom = {name: self.z.read(name) for name in self.names if name.startswith("customXml/") and name.lower().endswith(".xml")}
        result = {"sections": sections, "stories": self.stories, "main_part": main, "footnotes": footnotes, "endnotes": endnotes, "media": self.media, "numbering": self.numbering, "customXml": custom, "diagnostics": self.diagnostics}
        if self.annotations:
            result["theme_hangul"] = self.theme_hangul
            result["comments"] = self.comments(main)
            self.check_memo_ranges(result)
        if self.rich or self.charts:
            theme = self.by_type(main, "theme")
            result.update(charts=self.charts,
                          theme=self.z.read(theme) if theme else None, color_mapping=dict(self.color_mapping))
        return result


def _container(child):
    node = ET.Element("container")
    node.append(child)
    return node


@guarded_conversion
def read_docx(path, *, rich_objects=False, annotations=False, recalculate_sum=False, editable_equations=False,
              apply_picture_edits=False, inline_charts=False):
    """Return sections, stories, notes, media and resolved numbering from DOCX.

    With ``annotations`` the result also carries external hyperlinks
    (``link_start``/``link_end`` items) and comments (``memo_start``/``memo_end``
    items and ``comments``). ``rich_objects`` enables these as well as text
    boxes (``textbox`` items) and charts (``chart`` items, ``charts``,
    ``theme``, ``color_mapping``).
    """
    with ZipFile(path) as archive:
        budget = current_budget()
        budget.zip_directory(archive)
        budget.xml_parts(archive)
        return _Reader(archive, rich_objects=rich_objects, annotations=annotations,
                       recalculate_sum=recalculate_sum, editable_equations=editable_equations,
                       apply_picture_edits=apply_picture_edits, inline_charts=inline_charts).read()
