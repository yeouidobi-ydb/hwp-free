"""Read a DOCX OPC package into the structured input used by the HWPX writer.

The reader never follows external relationships.  XML elements in the returned
IR are detached copies, so consumers may safely modify them after the ZIP closes.
"""
from __future__ import annotations

from copy import deepcopy
import colorsys
from decimal import Decimal, InvalidOperation
from io import BytesIO
import posixpath
import re
import warnings
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from lxml import etree as LET

if __package__:
    from .resource_guard import guarded_conversion, current_budget, checkpoint
else:
    from resource_guard import guarded_conversion, current_budget, checkpoint

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
V = "urn:schemas-microsoft-com:vml"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS = {"w": W, "r": R, "a": A, "wp": WP, "w14": W14, "w15": W15, "wps": WPS, "c": C}


def q(name):
    prefix, local = name.split(":", 1)
    return "{%s}%s" % (NS[prefix], local)


def val(element, name="val", default=None):
    return element.get(q("w:" + name), default) if element is not None else default


def _on(element):
    return val(element, default="1").lower() not in ("0", "false", "off", "no")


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
    def __init__(self, archive, rich_objects=False):
        self.z = archive
        # rich_objects adds link, memo, textbox and chart items (Stage F4). The
        # default keeps the items, diagnostics and keys that Mode A publication
        # (verify_hwpx._semantic_compare) compares today.
        self.rich = bool(rich_objects)
        self.charts = {}
        self._memos_started = set()
        self.names = set(archive.namelist())
        if len(self.names) != len(archive.namelist()):
            raise ValueError("duplicate ZIP entry names")
        self._rels = {}
        self._styles = {}
        self._style_cache = {}
        self._defaults = {"pPr": None, "rPr": None}
        self.numbering = {}
        self.stories = {}
        self.media = {}
        self.diagnostics = []
        self.theme_fonts = {}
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
            for name, child in (("HAnsi", "latin"), ("EastAsia", "ea"), ("Bidi", "cs")):
                elem = font.find("{%s}%s" % (A, child))
                if elem is not None and elem.get("typeface"):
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
        if own_field and field:
            self.unsupported("unclosed_field", owner)
        return result

    def unsupported(self, feature, owner, **details):
        self.diagnostics.append({"kind": "degraded_word_feature", "feature": feature,
                                 "part": owner, **details})

    def vml_previews(self, node, owner, items):
        """Resolve VML previews strictly through this OPC part's image relationships."""
        def size(value):
            match = re.fullmatch(r"\s*([+]?(?:\d+(?:\.\d*)?|\.\d+))\s*(pt|px|in|cm|mm|pc)\s*", value or "", re.I)
            if not match:
                return None
            factors = {"pt": Decimal(12700), "px": Decimal(9525), "in": Decimal(914400),
                       "cm": Decimal(360000), "mm": Decimal(36000), "pc": Decimal(152400)}
            try:
                emu = int(Decimal(match.group(1)) * factors[match.group(2).lower()])
            except (InvalidOperation, ValueError, OverflowError):
                return None
            return emu if 0 < emu < 127 * (2 ** 31) else None

        def walk(parent, shape=None):
            for child in parent:
                checkpoint()
                if child.tag.startswith("{%s}" % V) and child.tag.rsplit("}", 1)[-1] in ("shape", "rect", "roundrect", "oval"):
                    yield from walk(child, child)
                elif child.tag == "{%s}imagedata" % V:
                    yield shape, child
                elif child.tag != q("w:txbxContent"):
                    yield from walk(child, shape)

        for shape, image in walk(node):
            rid = image.get(q("r:id"))
            rel = self.rels(owner).get(rid)
            if not rid or not rel or rel["external"] or not rel["type"].endswith("/image"):
                self.unsupported("external_or_missing_vml_image", owner, relationship=rid)
                continue
            part = rel["target"]
            if part not in self.names:
                self.unsupported("missing_vml_image_part", owner, image_part=part)
                continue
            data = self.z.read(part)
            style = {}
            if shape is not None:
                for decl in shape.get("style", "").split(";"):
                    if ":" in decl:
                        key, value = decl.split(":", 1)
                        style[key.strip().lower()] = value.strip()
            width, height = size(style.get("width")), size(style.get("height"))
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

    def object_text(self, node, owner, items):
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
        self.diagnostics.append({"kind": "degraded_word_feature" if boxes else "unsupported_word_object_skipped",
                                 "feature": node.tag.rsplit("}", 1)[-1], "part": owner,
                                 "textbox_text_preserved": bool(boxes)})

    def paragraph_children(self, parent, owner, base_rpr, result, field):
        for child in parent:
            checkpoint()
            tag = child.tag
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
                    self.run_item(node, owner, items, field)
                if items:
                    result["runs"].append({"rPr": rpr, "items": items})
            elif tag == q("w:fldSimple"):
                instr = val(child, "instr", "")
                if re.match(r"\s*PAGE(?:\s|$)", instr, re.I):
                    result["runs"].append({"rPr": self.resolve_theme(deepcopy(base_rpr)), "items": [{"kind": "page", "value": instr}]})
                else:
                    self.unsupported("field", owner, instruction=instr)
                    self.paragraph_children(child, owner, base_rpr, result, field)
            elif tag == q("w:sdt"):
                checked = child.find(".//" + q("w14:checkbox") + "/" + q("w14:checked"))
                if checked is not None:
                    state = checked.get(q("w14:val"), "0").lower() not in ("0", "false", "off")
                    content = child.find(q("w:sdtContent"))
                    start = len(result["runs"])
                    if content is not None:
                        self.paragraph_children(content, owner, base_rpr, result, field)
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
            elif tag in (q("w:hyperlink"), q("w:smartTag"), q("w:ins"), q("w:customXml")):
                url = self.external_link(child, owner) if tag == q("w:hyperlink") and self.rich else None
                if url is not None:
                    marker = self.resolve_theme(deepcopy(base_rpr))
                    result["runs"].append({"rPr": marker, "items": [{"kind": "link_start", "url": url}]})
                elif tag == q("w:hyperlink"):
                    self.unsupported("hyperlink", owner, relationship=child.get(q("r:id")), anchor=val(child, "anchor"))
                self.paragraph_children(child, owner, base_rpr, result, field)
                if url is not None:
                    result["runs"].append({"rPr": deepcopy(marker), "items": [{"kind": "link_end", "url": url}]})
            elif tag in (q("w:commentRangeStart"), q("w:commentRangeEnd")):
                if self.rich and val(child, "id") is not None:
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
                field.append({"instruction": "", "separate": False, "page": False})
            elif typ == "separate" and field:
                f = field[-1]
                f["separate"] = True
                f["page"] = bool(re.match(r"\s*PAGE(?:\s|$)", f["instruction"], re.I))
                if f["page"]:
                    items.append({"kind": "page", "value": f["instruction"]})
                else:
                    self.unsupported("field", owner, instruction=f["instruction"])
            elif typ == "end" and field:
                f = field.pop()
                if not f["separate"]:
                    self.unsupported("field_without_result", owner, instruction=f["instruction"])
            else:
                self.unsupported("unmatched_field_" + str(typ), owner)
            return
        if tag == q("w:instrText"):
            if field and not field[-1]["separate"]:
                field[-1]["instruction"] += node.text or ""
            else:
                self.unsupported("orphan_field_instruction", owner)
            return
        if any(not f["separate"] or f["page"] for f in field):
            return
        if tag in (q("w:t"), q("w:delText")):
            items.append({"kind": "text", "text": node.text or ""})
        elif tag == q("w:tab"):
            items.append({"kind": "tab"})
        elif tag in (q("w:br"), q("w:cr")):
            typ = val(node, "type", "textWrapping")
            items.append({"kind": "br", "value": typ})
        elif tag in (q("w:footnoteReference"), q("w:endnoteReference")):
            items.append({"kind": "footnote" if tag == q("w:footnoteReference") else "endnote", "id": val(node, "id")})
        elif tag == q("w:drawing"):
            self.drawing(node, owner, items)
        elif tag in (q("w:pict"), q("w:object")):
            self.vml_previews(node, owner, items)
            if tag == q("w:object"):
                self.unsupported("ole_object_payload_skipped", owner)
            self.object_text(node, owner, items)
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
        elif self.rich and tag == q("w:annotationRef"):
            pass  # The memo control supplies its own marker.
        elif self.rich and tag == q("w:commentReference"):
            # A comment without a range is anchored at its reference mark.
            ident = val(node, "id")
            if ident is not None and ident not in self._memos_started:
                self._memos_started.add(ident)
                items.append({"kind": "memo_start", "id": ident})
                items.append({"kind": "memo_end", "id": ident})
        else:
            self.unsupported(tag.rsplit("}", 1)[-1], owner)

    def external_link(self, node, owner):
        """The URL of an external `w:hyperlink`, or None (internal anchor, missing relationship)."""
        rid = node.get(q("r:id"))
        rel = self.rels(owner).get(rid) if rid else None
        if not rel or not rel["external"] or not rel["type"].endswith("/hyperlink") or val(node, "anchor"):
            return None
        return rel["target"]

    def rich_drawing(self, node, holder, anchored, owner, items):
        """Chart and text box items of a `w:drawing` (rich_objects only); False if neither."""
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
            self.charts[rel["target"]] = self.z.read(rel["target"])
            items.append(dict(item, kind="chart", part=rel["target"]))
            return True
        if graphic.get("uri") == WPS:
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
        if self.rich and self.rich_drawing(node, holder, anchored, owner, items):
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
        crop = holder.find(".//" + q("a:srcRect"))
        if crop is not None and any(v not in ("0", "0%", "") for v in crop.attrib.values()):
            self.unsupported("cropped_image", owner, image_part=path)
        fill_rect = holder.find(".//" + q("a:stretch") + "/" + q("a:fillRect"))
        if holder.find(".//" + q("a:tile")) is not None or (fill_rect is not None and any(v not in ("0", "0%", "") for v in fill_rect.attrib.values())):
            self.unsupported("image_fill_transform", owner, image_part=path)
        for transform in holder.findall(".//" + q("a:xfrm")):
            if (transform.get("rot", "0") not in ("0", "") or
                any(transform.get(k, "0").lower() not in ("0", "false", "off", "") for k in ("flipH", "flipV"))):
                self.unsupported("image_transform", owner, image_part=path)
                break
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

    def table(self, node, owner):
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
        for row in node.findall(q("w:tr")):
            allowed_row = {q("w:trPr"), q("w:tblPrEx"), q("w:tc"), q("w:bookmarkStart"), q("w:bookmarkEnd"), q("w:proofErr")}
            for child in row:
                if child.tag not in allowed_row:
                    raise ValueError("unsupported table row structure %s in %s" % (child.tag, owner))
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
        widths = repair_nonpositive_grid(widths, owner, self.diagnostics)
        resolved = resolve_pct_grid(widths, table_pr, rows)
        if resolved is not None:
            self.diagnostics.append({"kind": "degraded_table_geometry", "feature": "collapsed_grid_pct_widths",
                                     "part": owner, "source_grid": list(widths), "resolved_grid": list(resolved),
                                     "resolution": "column widths rebuilt from pct cell widths; table width kept"})
            widths = resolved
        return {"kind": "tbl", "tblPr": self.resolve_colors(table_pr), "grid": widths, "rows": rows, "part": owner}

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
            elif child.tag in (q("w:customXml"), q("w:ins")):
                out.extend(self.blocks(child, owner, table_ppr, table_rpr, field))
            elif child.tag not in (q("w:sectPr"), q("w:tcPr"), q("w:tblPr"), q("w:tblGrid"), q("w:trPr")):
                self.unsupported(child.tag.rsplit("}", 1)[-1], owner)
        if own_field and field:
            self.unsupported("unclosed_field", owner)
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
        done = {}
        extended = self.by_type(main, "commentsExtended")
        if extended:
            for entry in self.xml(extended).iter(q("w15:commentEx")):
                done[entry.get(q("w15:paraId"))] = entry.get(q("w15:done"), "0") in ("1", "true", "on")
        for comment in self.xml(part).findall(q("w:comment")):
            ident = val(comment, "id")
            if ident is None:
                continue
            paragraphs = comment.findall(q("w:p"))
            last = paragraphs[-1].get(q("w14:paraId")) if paragraphs else None
            result[ident] = {"author": val(comment, "author", ""), "date": val(comment, "date"),
                             "initials": val(comment, "initials", ""), "done": done.get(last, False),
                             "blocks": self.blocks(comment, part)}
        return result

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
                        if part not in self.stories:
                            self.stories[part] = self.blocks(self.xml(part), part)
            sections.append({"blocks": blocks, "sectPr": deepcopy(sect), "headers": headers, "footers": footers,
                             "even_and_odd_headers": self.even_and_odd_headers})
            inherited_headers, inherited_footers = headers, footers
            blocks = []

        field = []
        for child in body:
            if child.tag == q("w:sectPr"):
                finish(child)
                continue
            blocks.extend(self.blocks(_container(child), main, field=field))
            if child.tag == q("w:p"):
                ppr = child.find(q("w:pPr"))
                sect = ppr.find(q("w:sectPr")) if ppr is not None else None
                if sect is not None:
                    finish(sect)
        if blocks or not sections or (len(body) and body[-1].tag != q("w:sectPr")):
            finish(None)
        if field:
            self.unsupported("unclosed_field", main)
        footnotes = self.notes(self.by_type(main, "footnotes"), "footnote")
        endnotes = self.notes(self.by_type(main, "endnotes"), "endnote")
        custom = {name: self.z.read(name) for name in self.names if name.startswith("customXml/") and name.lower().endswith(".xml")}
        result = {"sections": sections, "stories": self.stories, "main_part": main, "footnotes": footnotes, "endnotes": endnotes, "media": self.media, "numbering": self.numbering, "customXml": custom, "diagnostics": self.diagnostics}
        if self.rich:
            theme = self.by_type(main, "theme")
            result.update(comments=self.comments(main), charts=self.charts,
                          theme=self.z.read(theme) if theme else None, color_mapping=dict(self.color_mapping))
        return result


def _container(child):
    node = ET.Element("container")
    node.append(child)
    return node


@guarded_conversion
def read_docx(path, *, rich_objects=False):
    """Return sections, stories, notes, media and resolved numbering from DOCX.

    With ``rich_objects`` the result also carries external hyperlinks
    (``link_start``/``link_end`` items), comments (``memo_start``/``memo_end``
    items and ``comments``), text boxes (``textbox`` items) and charts
    (``chart`` items, ``charts``, ``theme``, ``color_mapping``). The default
    keeps today's items, which Mode A publication compares.
    """
    with ZipFile(path) as archive:
        budget = current_budget()
        budget.zip_directory(archive)
        budget.xml_parts(archive)
        return _Reader(archive, rich_objects=rich_objects).read()
