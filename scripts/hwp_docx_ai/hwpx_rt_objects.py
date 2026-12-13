"""Stage D helpers for fill-back: new Word pictures and tables, and Word relationships.

These helpers are standalone. They do not change `hwpx_roundtrip.py`; the
integration pass calls them from the planner/apply step.

* `TemplateResources` holds the template's `header.xml` and `content.hpf` as
  lxml trees. It appends header entries and `BinData` items; it never changes or
  renumbers an entry the template already has. `to_bytes()` rebuilds the
  package with the original ZIP entry order, so `mimetype` stays first and
  stored. Stage F4 adds `add_part()` (new ZIP entries such as the unregistered
  `Chart/chartN.xml`), `restructure_sections()` (section renumbering with
  manifest, spine and `secCnt`; F3's section split uses it) and
  `next_field_id()`; `_InsertWriter.finish()` also renumbers field ids and
  moves chart parts into the template.
* `build_inserted_picture_run()` turns the bytes of a picture inserted in Word
  into an `hp:run/hp:pic`. It reuses the geometry and anchor rules of
  `hwpx_writer` (docx-to-hwpx).
* `build_inserted_table_para()` turns a `w:tbl` inserted in Word into an
  `hp:p/hp:run/hp:tbl`. It reuses `docx_source` (reading) and
  `hwpx_write_tables`/`hwpx_write_styles` (writing). New `charPr`, `paraPr`,
  `borderFill`, `tabPr`, `numbering`, `bullet` and font entries are appended to
  the template header.
* `classify_word_relationship()` names every standard relationship type Word
  writes, by its full URI, so the relationship check can itemize ordinary Word
  saves instead of refusing them as untrusted.

Pure Python and lxml. Pillow is imported only to convert GIF, BMP, TIFF or WEBP
pictures to PNG; without Pillow those pictures are refused cleanly.
"""
from __future__ import annotations

import copy
import hashlib
import posixpath
import re
from collections.abc import Mapping
from dataclasses import dataclass
from io import BytesIO
from urllib.parse import quote, unquote
from xml.etree import ElementTree as StdET
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from lxml import etree as LET

if __package__:
    from . import hwpx_writer as _hw
    from .docx_source import _Reader, image_transform_warning
    from .hwpx_package import qn
    from .hwpx_write_tables import write_table
else:
    import hwpx_writer as _hw
    from docx_source import _Reader, image_transform_warning
    from hwpx_package import qn
    from hwpx_write_tables import write_table

HH = "http://www.hancom.co.kr/hwpml/2011/head"
HP = "http://www.hancom.co.kr/hwpml/2011/paragraph"
HC = "http://www.hancom.co.kr/hwpml/2011/core"
OPF = "http://www.idpf.org/2007/opf/"
OCF = "urn:oasis:names:tc:opendocument:xmlns:container"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"

_MAX_XML = 64 * 1024 * 1024
_INHERITED = "4294967295"
# Order of the header pools in a Hancom refList; a missing pool is created in place.
_POOL_ORDER = ("fontfaces", "borderFills", "charProperties", "tabProperties", "numberings",
               "bullets", "paraProperties", "styles", "memoProperties", "trackChanges",
               "trackChangeAuthors")
_POOLS = {"borderFill": "borderFills", "charPr": "charProperties", "tabPr": "tabProperties",
          "numbering": "numberings", "bullet": "bullets", "paraPr": "paraProperties",
          "style": "styles"}
_REF_ATTRS = {"charPrIDRef": "charPr", "paraPrIDRef": "paraPr", "borderFillIDRef": "borderFill",
              "tabPrIDRef": "tabPr"}
_FONT_SLOTS = ("hangul", "latin", "hanja", "japanese", "other", "symbol", "user")
# hp elements whose id/instid identify a drawing object in the section.
_OBJECT_TAGS = {"{%s}%s" % (HP, n) for n in ("tbl", "pic", "rect", "ellipse", "line", "arc", "polygon",
                                              "curve", "connectLine", "container", "ole", "equation",
                                              "textart", "chart", "video", "compose", "dutmal")}


class InsertionRefused(ValueError):
    """A new Word object that cannot be written into the template.

    `reason` is a stable code for an unapplied item; `detail` is the cause.
    """

    def __init__(self, reason, detail=""):
        super().__init__("%s: %s" % (reason, detail) if detail else reason)
        self.reason = reason
        self.detail = detail


# --------------------------------------------------------------------------- XML

def _parse(data):
    if len(data) > _MAX_XML:
        raise ValueError("XML part exceeds the 64 MiB limit")
    root = LET.fromstring(data, LET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False,
                                              remove_blank_text=False, huge_tree=False))
    if root.getroottree().docinfo.doctype:
        raise ValueError("XML must not contain a DTD")
    return root


def _to_lxml(element):
    """Copy an ElementTree element (or lxml element) into a new lxml element."""
    if isinstance(element, LET._Element):
        return copy.deepcopy(element)
    return LET.fromstring(StdET.tostring(element, encoding="utf-8"))


def _to_std(element):
    """Copy an lxml (or ElementTree) element into a new ElementTree element."""
    if isinstance(element, LET._Element):
        return StdET.fromstring(LET.tostring(element, encoding="utf-8"))
    return copy.deepcopy(element)


def _semantic(el, skip_id=True):
    """Expanded names, attributes (without the entry's own id), text and children."""
    attrs = tuple(sorted((k, v) for k, v in el.attrib.items() if not (skip_id and k == "id")))
    return (el.tag, attrs, (el.text or "").strip(),
            tuple(_semantic(c, False) for c in el if isinstance(c.tag, str)))


def _numeric(value):
    return int(value) if isinstance(value, str) and value.isascii() and value.isdecimal() else None


def _serialize(root):
    return LET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


# --------------------------------------------------------------------------- template

class TemplateResources:
    """Append-only view of a template HWPX header, manifest and new BinData parts.

    Existing header entries and manifest items are never modified, removed or
    renumbered; only `itemCnt`/`fontCnt` counters grow with appended entries.
    """

    def __init__(self, raw_template):
        self.raw = bytes(raw_template)
        with ZipFile(BytesIO(self.raw)) as archive:
            self.infos = archive.infolist()
            names = [i.filename for i in self.infos]
            if len(set(names)) != len(names):
                raise ValueError("Duplicate template ZIP entries are not allowed")
            self.names = set(names)
            self.hpf_path = self._rootfile(archive)
            self.hpf = _parse(archive.read(self.hpf_path))
            manifest = self.hpf.find("{%s}manifest" % OPF)
            if manifest is None:
                raise ValueError("Template content.hpf has no manifest")
            self.manifest = manifest
            self.header_path = self._item_path("header") or "Contents/header.xml"
            if self.header_path not in self.names:
                raise ValueError("Template has no header part")
            self.header = _parse(archive.read(self.header_path))
            if self.header.tag != "{%s}head" % HH:
                raise ValueError("Template header root is not hh:head")
            self.refs = self.header.find("{%s}refList" % HH)
            if self.refs is None:
                raise ValueError("Template header has no refList")
            self.section_paths = [n for n in names if re.fullmatch(r"Contents/section\d+\.xml", n)]
            self._template_sections = tuple(self.section_paths)
            self._max_para = -1
            self._max_object = 0
            self._max_field = 0
            self._memos = 0
            for name in self.section_paths:
                self.observe(_parse(archive.read(name)))
        self._original = {"header": LET.tostring(self.header, method="c14n"),
                          "hpf": LET.tostring(self.hpf, method="c14n")}
        self.new_parts = {}
        self.diagnostics = []
        self._by_digest = {}
        self._header_dirty = False
        self._hpf_dirty = False
        # Set by restructure_sections: [(output name, source name or None, payload or None)].
        self._section_plan = None

    def transaction(self):
        """Context manager: on an exception, undo every append made inside it."""
        return _Transaction(self)

    def _state(self):
        return (copy.deepcopy(self.header), copy.deepcopy(self.hpf), dict(self.new_parts),
                dict(self._by_digest), self._max_para, self._max_object, self._header_dirty,
                self._hpf_dirty, len(self.diagnostics), (self._max_field, self._memos), list(self.section_paths),
                None if self._section_plan is None else list(self._section_plan))

    def _restore(self, state):
        header, hpf, self.new_parts, self._by_digest, self._max_para, self._max_object, \
            self._header_dirty, self._hpf_dirty, count, (self._max_field, self._memos), self.section_paths, \
            self._section_plan = state
        # Restore in place: callers (for example W1's header appender) may hold these roots.
        for live, saved in ((self.header, header), (self.hpf, hpf)):
            live.clear()
            live.attrib.update(saved.attrib)
            live.text = saved.text
            for child in list(saved):
                live.append(child)
        self.refs = self.header.find("{%s}refList" % HH)
        self.manifest = self.hpf.find("{%s}manifest" % OPF)
        del self.diagnostics[count:]

    def mark_header_changed(self):
        """Record a change made to `header` by another module (also detected by `to_bytes`)."""
        self._header_dirty = True

    @classmethod
    def from_path(cls, path):
        with open(path, "rb") as stream:
            return cls(stream.read())

    def _rootfile(self, archive):
        if "META-INF/container.xml" in self.names:
            root = _parse(archive.read("META-INF/container.xml"))
            for item in root.iter("{%s}rootfile" % OCF):
                path = item.get("full-path", "")
                if path.endswith(".hpf") and path in self.names:
                    return path
        if "Contents/content.hpf" in self.names:
            return "Contents/content.hpf"
        raise ValueError("Template has no content.hpf")

    def _item_path(self, ident):
        base = posixpath.dirname(self.hpf_path)
        for item in self.manifest.findall("{%s}item" % OPF):
            if item.get("id") == ident:
                href = unquote(item.get("href", ""))
                for candidate in (href, posixpath.join(base, href)):
                    if candidate in self.names:
                        return candidate
        return None

    # -- ids
    def observe(self, *roots):
        """Raise the paragraph/object id floor above every id in these section roots."""
        for root in roots:
            for el in root.iter():
                if not isinstance(el.tag, str):
                    continue
                if el.tag == "{%s}p" % HP:
                    value = _numeric(el.get("id"))
                    if value is not None:
                        self._max_para = max(self._max_para, value)
                elif el.tag in _OBJECT_TAGS:
                    for key in ("id", "instid"):
                        value = _numeric(el.get(key))
                        if value is not None:
                            self._max_object = max(self._max_object, value)
                elif el.tag in ("{%s}fieldBegin" % HP, "{%s}fieldEnd" % HP):
                    value = _numeric(el.get("id" if el.tag == "{%s}fieldBegin" % HP else "beginIDRef"))
                    if value is not None and value <= 0xFFFFFFFF:
                        self._max_field = max(self._max_field, value)
                    if el.tag == "{%s}fieldBegin" % HP and el.get("type") == "MEMO":
                        self._memos += 1

    def next_memo_number(self):
        """Memo number above the template's memos and the ones built on this instance."""
        self._memos += 1
        return self._memos

    def observe_field_id(self, value):
        """Count a field instance id used outside this instance (e.g. a link written into a live section)."""
        if value is not None and 0 <= value <= 0xFFFFFFFF:
            self._max_field = max(self._max_field, value)

    def next_field_id(self):
        """A field instance id (fieldBegin@id) above every one in the observed sections."""
        if self._max_field >= 0xFFFFFFFF:
            raise ValueError("No field id left in the template")
        self._max_field += 1
        return self._max_field

    def section_root(self, name=None):
        """A fresh parse of a template section (the first one when `name` is None)."""
        name = name or (self._template_sections[0] if self._template_sections else None)
        if name not in self._template_sections:
            raise ValueError("Not a template section: %s" % name)
        with ZipFile(BytesIO(self.raw)) as archive:
            return _parse(archive.read(name))

    def next_paragraph_id(self):
        self._max_para += 1
        return self._max_para

    def next_object_id(self):
        # Hancom ids are unsigned 32-bit values; keep new ones in range.
        if self._max_object >= 0xFFFFFFFE:
            raise ValueError("No object id left in the template")
        self._max_object += 1
        return self._max_object

    # -- header pools
    def pool(self, name, create=False):
        node = self.refs.find("{%s}%s" % (HH, name))
        if node is None and create:
            node = LET.Element("{%s}%s" % (HH, name), itemCnt="0")
            later = [self.refs.find("{%s}%s" % (HH, n)) for n in _POOL_ORDER[_POOL_ORDER.index(name) + 1:]]
            later = [x for x in later if x is not None]
            if later:
                later[0].addprevious(node)
            else:
                self.refs.append(node)
            self._header_dirty = True
        return node

    def ids(self, kind):
        node = self.pool(_POOLS[kind])
        if node is None:
            return set()
        return {_numeric(x.get("id")) for x in node.findall("{%s}%s" % (HH, kind))} - {None}

    def has(self, kind, ident):
        return _numeric(str(ident)) in self.ids(kind)

    def default_style_id(self):
        ids = self.ids("style")
        if not ids:
            raise ValueError("Template header has no paragraph style")
        return str(0 if 0 in ids else min(ids))

    def append_entry(self, kind, element):
        """Reuse an identical entry (ignoring its id) or append it with a new id."""
        pool = self.pool(_POOLS[kind], create=True)
        members = pool.findall("{%s}%s" % (HH, kind))
        wanted = _semantic(element)
        for member in members:
            if _semantic(member) == wanted and _numeric(member.get("id")) is not None:
                return member.get("id")
        existing = {_numeric(x.get("id")) for x in members} - {None}
        start = 1 if kind in ("borderFill", "numbering", "bullet") else 0
        ident = max(existing | {start - 1}) + 1
        element.set("id", str(ident))
        members[-1].addnext(element) if members else pool.append(element)
        pool.set("itemCnt", str(len(pool.findall("{%s}%s" % (HH, kind)))))
        self._header_dirty = True
        return str(ident)

    def font_id(self, lang, face, prototype=None):
        """Template font id of `face` in one language group, appending it if absent."""
        group = None
        fontfaces = self.pool("fontfaces")
        if fontfaces is not None:
            group = next((g for g in fontfaces.findall("{%s}fontface" % HH)
                          if g.get("lang", "").upper() == lang.upper()), None)
        if group is None:
            raise ValueError("Template header has no %s font group" % lang)
        fonts = group.findall("{%s}font" % HH)
        for font in fonts:
            if font.get("face") == face and _numeric(font.get("id")) is not None:
                return font.get("id")
        if prototype is not None:
            node = _to_lxml(prototype)
        elif fonts:
            node = copy.deepcopy(fonts[0])
            for extra in [c for c in node if c.tag != "{%s}typeInfo" % HH]:
                node.remove(extra)
        else:
            node = LET.Element("{%s}font" % HH, type="TTF", isEmbedded="0")
        node.set("face", face)
        node.set("isEmbedded", "0")
        for extra in node.findall("{%s}substFont" % HH):
            node.remove(extra)
        ident = max({_numeric(f.get("id")) for f in fonts} - {None} | {-1}) + 1
        node.set("id", str(ident))
        fonts[-1].addnext(node) if fonts else group.append(node)
        group.set("fontCnt", str(len(group.findall("{%s}font" % HH))))
        self._header_dirty = True
        return str(ident)

    # -- BinData
    def allocate_bindata(self, data, ext, media_type):
        """Register picture bytes; returns the manifest item id (identical bytes share one)."""
        if not re.fullmatch(r"[a-z0-9]{1,8}", ext) or not re.fullmatch(r"[a-z]+/[a-z0-9.+-]+", media_type):
            raise ValueError("invalid picture extension or media type")
        digest = hashlib.sha256(data).hexdigest()
        if digest in self._by_digest:
            return self._by_digest[digest]
        taken_ids = {(i.get("id") or "").casefold() for i in self.manifest.findall("{%s}item" % OPF)}
        taken_paths = {n.casefold() for n in self.names | set(self.new_parts)}
        base = posixpath.dirname(self.hpf_path)
        for item in self.manifest.findall("{%s}item" % OPF):
            href = unquote(item.get("href", ""))
            taken_paths.add(href.casefold())
            taken_paths.add(posixpath.join(base, href).casefold())
        n = 1
        while True:
            ident = "image%d" % n
            path = "BinData/%s.%s" % (ident, ext)
            stems = {p.rsplit(".", 1)[0] for p in taken_paths if p.startswith("bindata/")}
            if ident.casefold() not in taken_ids and path.casefold() not in taken_paths and \
                    ("bindata/" + ident).casefold() not in stems:
                break
            n += 1
        item = LET.SubElement(self.manifest, "{%s}item" % OPF)
        item.set("id", ident)
        item.set("href", quote(path, safe="/"))
        item.set("media-type", media_type)
        item.set("isEmbeded", "1")
        self.new_parts[path] = bytes(data)
        self._by_digest[digest] = ident
        self._hpf_dirty = True
        return ident

    # -- new parts
    def _taken(self, name):
        folded = name.casefold()
        names = self.names | set(self.new_parts) | set(self.section_paths)
        return any(n.casefold() == folded for n in names)

    def free_part_name(self, pattern, start=1):
        """The first `pattern % n` (n >= start) that is not a template, section or new part."""
        n = start
        while self._taken(pattern % n):
            n += 1
        return pattern % n

    def add_part(self, name, data, *, item_id=None, media_type=None):
        """Add a new ZIP entry `name` holding `data`; returns `name`.

        The part is written after the template entries (deflated). It is not
        registered in `content.hpf` unless `item_id` and `media_type` are given,
        as Hancom leaves `Chart/chartN.xml` unregistered. A name the template,
        a section or an earlier part already uses (case ignored) is refused;
        sections themselves are added with `restructure_sections`.
        """
        if not isinstance(name, str) or not name or name.startswith("/") or "\\" in name or \
                any(ord(c) < 32 for c in name) or any(p in ("", ".", "..") for p in name.split("/")):
            raise ValueError("unsafe part name: %r" % (name,))
        if name in ("mimetype", "version.xml") or name.upper().startswith("META-INF/") or \
                re.fullmatch(r"Contents/section\d+\.xml", name, re.I):
            raise ValueError("reserved part name: %s" % name)
        if self._taken(name):
            raise ValueError("part already exists: %s" % name)
        if (item_id is None) != (media_type is None):
            raise ValueError("item_id and media_type go together")
        if item_id is not None:
            taken = {(i.get("id") or "").casefold() for i in self.manifest.findall("{%s}item" % OPF)}
            if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.-]*", item_id) or item_id.casefold() in taken:
                raise ValueError("invalid or duplicate manifest id: %s" % item_id)
            base = posixpath.dirname(self.hpf_path)
            href = posixpath.relpath(name, base) if base and name.startswith(base + "/") else name
            item = LET.SubElement(self.manifest, "{%s}item" % OPF)
            item.set("id", item_id)
            item.set("href", quote(href, safe="/"))
            item.set("media-type", media_type)
            self._hpf_dirty = True
        self.new_parts[name] = bytes(data)
        return name

    # -- sections
    def restructure_sections(self, order, roots):
        """Replace the section sequence: renumber parts, rewrite manifest/spine and `secCnt`.

        `order` lists the sections of the result, first to last. Each key is
        either a template section name (`Contents/sectionN.xml`; its content is
        `roots[key]` when given, else the template bytes) or a new key, which
        must be in `roots`. A template section left out of `order` is dropped.
        `roots` values are lxml roots or bytes. The result writes section i to
        `Contents/section{i}.xml`, so a template section can change its name
        (F3: split `section0` -> `order=[section0, 'new', section1]` gives
        section0, section1 (new), section2 (old section1)).

        The manifest items and spine itemrefs of the template sections are
        replaced, in place of the first one, by `section{i}` entries; the
        header `secCnt` becomes `len(order)`. Afterwards `section_paths` are the
        new names, and `to_bytes(sections)` takes edits under the new names.
        Callable once per instance.
        """
        if self._section_plan is not None:
            raise ValueError("Sections were already restructured")
        order = list(order)
        roots = dict(roots or {})
        if not order:
            raise ValueError("A package needs at least one section")
        if len(set(order)) != len(order):
            raise ValueError("A section key appears twice in order")
        unused = set(roots) - set(order)
        if unused:
            raise ValueError("roots given for keys not in order: %s" % sorted(map(str, unused)))
        for key in order:
            if key not in self._template_sections and key not in roots:
                raise ValueError("New section %r has no root" % (key,))
        folder = posixpath.dirname(self._template_sections[0]) if self._template_sections else "Contents"
        outputs = [posixpath.join(folder, "section%d.xml" % i) for i in range(len(order))]
        clash = [n for n in outputs if n in self.names and n not in self._template_sections]
        clash += [n for n in outputs if n in self.new_parts]
        if clash:
            raise ValueError("Section names already used by other parts: %s" % clash)
        base = posixpath.dirname(self.hpf_path)
        template = set(self._template_sections)
        items = self.manifest.findall("{%s}item" % OPF)
        section_items = []
        for item in items:
            href = unquote(item.get("href", ""))
            if href in template or posixpath.join(base, href) in template:
                section_items.append(item)
        if not section_items:
            raise ValueError("Template manifest lists no section")
        ids = {i.get("id") for i in section_items}
        new_ids = ["section%d" % i for i in range(len(order))]
        others = {(i.get("id") or "").casefold() for i in items if i not in section_items}
        if any(x.casefold() in others for x in new_ids):
            raise ValueError("A non-section manifest item already uses a section id")
        relative = not unquote(section_items[0].get("href", "")) in template
        media = section_items[0].get("media-type", "application/xml")
        anchor = section_items[0]
        created = []
        for ident, name in zip(new_ids, outputs):
            item = LET.Element("{%s}item" % OPF)
            item.set("id", ident)
            item.set("href", quote(posixpath.relpath(name, base) if relative and base else name, safe="/"))
            item.set("media-type", media)
            created.append(item)
        for item in created:
            anchor.addprevious(item)
        for item in section_items:
            self.manifest.remove(item)
        spine = self.hpf.find("{%s}spine" % OPF)
        if spine is not None:
            refs = [r for r in spine.findall("{%s}itemref" % OPF) if r.get("idref") in ids]
            if refs:
                for ident in new_ids:
                    ref = LET.Element("{%s}itemref" % OPF)
                    ref.set("idref", ident)
                    if refs[0].get("linear") is not None:
                        ref.set("linear", refs[0].get("linear"))
                    refs[0].addprevious(ref)
                for ref in refs:
                    spine.remove(ref)
        self.header.set("secCnt", str(len(order)))
        plan = []
        for key, name in zip(order, outputs):
            value = roots.get(key)
            if value is not None and not isinstance(value, (bytes, bytearray)):
                self.observe(value)
            plan.append((name, key if key in template else None, value))
        self._section_plan = plan
        self.section_paths = list(outputs)
        self._header_dirty = True
        self._hpf_dirty = True
        return list(outputs)

    # -- package
    def to_bytes(self, sections=None):
        """Rebuild the template package with the appended header, manifest and parts.

        `sections` maps a section part name to its (edited) lxml root or bytes.
        Entry order and per-entry compression are kept from the template. After
        `restructure_sections` the names are the new ones and the sections are
        written, in their new order, where the template's first section was.
        """
        sections = dict(sections or {})
        unknown = set(sections) - set(self.section_paths)
        if unknown:
            raise ValueError("Not a template section: %s" % sorted(unknown))

        def encode(value):
            return value if isinstance(value, (bytes, bytearray)) else _serialize(value)

        out = BytesIO()
        with ZipFile(BytesIO(self.raw)) as source, ZipFile(out, "w") as dest:
            emitted = False
            for info in source.infolist():
                name = info.filename
                if self._section_plan is not None and name in self._template_sections:
                    if emitted:
                        continue
                    emitted = True
                    for out_name, origin, value in self._section_plan:
                        if out_name in sections:
                            payload = encode(sections[out_name])
                        elif value is not None:
                            payload = encode(value)
                        else:
                            payload = source.read(origin)
                        clone = ZipInfo(out_name, info.date_time)
                        clone.compress_type = info.compress_type
                        clone.external_attr = info.external_attr
                        dest.writestr(clone, payload)
                    continue
                if name == self.header_path and (self._header_dirty or
                                                 LET.tostring(self.header, method="c14n") != self._original["header"]):
                    payload = _serialize(self.header)
                elif name == self.hpf_path and (self._hpf_dirty or
                                                LET.tostring(self.hpf, method="c14n") != self._original["hpf"]):
                    payload = _serialize(self.hpf)
                elif name in sections:
                    payload = encode(sections[name])
                else:
                    payload = source.read(name)
                dest.writestr(info, payload)
            for name, data in self.new_parts.items():
                info = ZipInfo(name, (1980, 1, 1, 0, 0, 0))
                info.compress_type = ZIP_DEFLATED
                dest.writestr(info, data)
        return out.getvalue()


class _Transaction:
    def __init__(self, resources):
        self.resources = resources

    def __enter__(self):
        self.state = self.resources._state()
        return self.resources

    def __exit__(self, kind, value, traceback):
        if kind is not None:
            self.resources._restore(self.state)
        return False


# --------------------------------------------------------------------------- header translation

class _Translator:
    """Copy entries of a fresh StylePool header into the template header."""

    def __init__(self, resources, fresh_root):
        self.res = resources
        self.fresh = fresh_root
        self.cache = {}

    def _fresh_entry(self, kind, ident):
        refs = self.fresh.find(qn("hh", "refList"))
        pool = refs.find(qn("hh", _POOLS[kind])) if refs is not None else None
        if pool is not None:
            for entry in pool.findall(qn("hh", kind)):
                if entry.get("id") == str(ident):
                    return entry
        raise ValueError("Fresh %s %s is missing" % (kind, ident))

    def translate(self, kind, ident):
        ident = str(ident)
        if kind == "charPr" and ident == _INHERITED:
            return ident
        key = (kind, ident)
        if key in self.cache:
            return self.cache[key]
        node = _to_lxml(self._fresh_entry(kind, ident))
        for el in node.iter():
            if not isinstance(el.tag, str):
                continue
            for attr, target in _REF_ATTRS.items():
                value = el.get(attr)
                if value is not None and not (attr == "charPrIDRef" and value == _INHERITED):
                    el.set(attr, self.translate(target, value))
            if el.tag == "{%s}heading" % HH and el.get("type") in ("NUMBER", "BULLET"):
                el.set("idRef", self.translate("numbering" if el.get("type") == "NUMBER" else "bullet",
                                               el.get("idRef", "0")))
            if el.tag == "{%s}fontRef" % HH:
                for slot in _FONT_SLOTS:
                    if el.get(slot) is not None:
                        el.set(slot, self._font(slot, el.get(slot)))
        result = self.res.append_entry(kind, node)
        self.cache[key] = result
        return result

    def _font(self, slot, ident):
        refs = self.fresh.find(qn("hh", "refList"))
        faces = refs.find(qn("hh", "fontfaces"))
        group = next(g for g in faces.findall(qn("hh", "fontface")) if g.get("lang", "").upper() == slot.upper())
        font = next(f for f in group.findall(qn("hh", "font")) if f.get("id") == str(ident))
        return self.res.font_id(slot, font.get("face"), font)


class _TemplatePool:
    """The StylePool interface that `hwpx_write_tables`/`hwpx_writer` use, answering with template ids."""

    def __init__(self, fresh, translator, style_id):
        self.fresh = fresh
        self.translator = translator
        self.diagnostics = fresh.diagnostics
        self.style = style_id

    def char_id(self, rPr):
        return self.translator.translate("charPr", self.fresh.char_id(rPr))

    def para_id(self, pPr, rPr=None, calibrated=False):
        return self.translator.translate("paraPr", self.fresh.para_id(pPr, rPr, calibrated=calibrated))

    def style_id(self, pPr, rPr=None, calibrated=False):
        # Direct paraPr/charPr carry the formatting; new HWPX styles are not created.
        return self.style

    def border_id(self, borders=None, shading=None, fallback=None):
        return self.translator.translate("borderFill", self.fresh.border_id(borders, shading, fallback))


class _InsertWriter(_hw._Writer):
    """The docx-to-hwpx writer, answering with template header ids."""

    def __init__(self, document, resources, style_id, in_table):
        super().__init__(document)
        self.resources = resources
        self.translator = _Translator(resources, self.pool.root)
        self.pool = _TemplatePool(self.pool, self.translator, style_id)
        self.table_depth = 1 if in_table else 0

    def finish(self, element):
        """Move registered pictures into the template and give the subtree fresh ids."""
        node = _to_lxml(element)
        mapping = {}
        for item_id, href, media_type, data in self.package._resources:
            ext = href.rsplit(".", 1)[-1].lower()
            mapping[item_id] = self.resources.allocate_bindata(data, ext, media_type)
        for img in node.iter("{%s}img" % HC):
            ref = img.get("binaryItemIDRef")
            if ref not in mapping:
                raise ValueError("Picture refers to an unregistered resource: %s" % ref)
            img.set("binaryItemIDRef", mapping[ref])
        # Unregistered parts (OOXML charts) get a free name in the template.
        renamed = {}
        for name, data in self.package._parts:
            folder, leaf = posixpath.split(name)
            stem, ext = posixpath.splitext(leaf)
            pattern = posixpath.join(folder, re.sub(r"\d+$", "", stem).replace("%", "%%") + "%d" + ext)
            renamed[name] = self.resources.add_part(self.resources.free_part_name(pattern), data)
        for chart in node.iter("{%s}chart" % HP):
            ref = chart.get("chartIDRef")
            if ref in renamed:
                chart.set("chartIDRef", renamed[ref])
        # Field instance ids must be unique in the template section.
        fields = {}
        for begin in node.iter("{%s}fieldBegin" % HP):
            fields[begin.get("id")] = str(self.resources.next_field_id())
            begin.set("id", fields[begin.get("id")])
        for end in node.iter("{%s}fieldEnd" % HP):
            if end.get("beginIDRef") in fields:
                end.set("beginIDRef", fields[end.get("beginIDRef")])
        for el in node.iter():
            if not isinstance(el.tag, str):
                continue
            if el.tag == "{%s}p" % HP:
                el.set("id", str(self.resources.next_paragraph_id()))
            elif el.tag in _OBJECT_TAGS:
                ident = str(self.resources.next_object_id())
                el.set("id", ident)
                if el.get("instid") is not None:
                    el.set("instid", ident)
        return node


def _document(media=None, numbering=None, diagnostics=None):
    return {"sections": [], "stories": {}, "footnotes": {}, "endnotes": {}, "media": dict(media or {}),
            "numbering": numbering or {}, "diagnostics": diagnostics if diagnostics is not None else [],
            "target_font": None}


def _require(resources, kind, ident):
    if ident is not None and not resources.has(kind, ident):
        raise ValueError("Template header has no %s %s" % (kind, ident))


# --------------------------------------------------------------------------- pictures

_PILLOW_FORMATS = {b"GIF87a": "gif", b"GIF89a": "gif"}


def sniff_picture(data, media_type=None):
    """Return (ext, mime) for PNG/JPEG kept as is, or ('convert', format) for Pillow formats."""
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        kind = ("png", "image/png")
    elif data.startswith(b"\xff\xd8\xff"):
        kind = ("jpg", "image/jpeg")
    elif data[:6] in _PILLOW_FORMATS:
        kind = ("convert", "gif")
    elif data.startswith(b"BM"):
        kind = ("convert", "bmp")
    elif data[:4] in (b"II*\x00", b"MM\x00*"):
        kind = ("convert", "tiff")
    elif data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        kind = ("convert", "webp")
    else:
        raise InsertionRefused("PICTURE_FORMAT_UNSUPPORTED", "not PNG, JPEG, GIF, BMP, TIFF or WEBP")
    declared = (media_type or "").lower()
    if declared and kind[0] != "convert" and declared not in (kind[1], "image/jpg" if kind[0] == "jpg" else kind[1]):
        raise InsertionRefused("PICTURE_FORMAT_UNSUPPORTED", "bytes are %s but media type is %s" % (kind[1], declared))
    return kind


def crop_edges(rect):
    """Parse DrawingML edges in thousandths of a percent without rounding."""
    from decimal import Decimal
    edges = []
    for side in 'ltrb':
        raw = rect.get(side, '0').strip()
        if re.fullmatch(r'[+-]?[0-9]+', raw):
            edges.append(Decimal(raw))
        elif re.fullmatch(r'[+-]?[0-9]+(?:\.[0-9]+)?%', raw):
            edges.append(Decimal(raw[:-1] + 'E3'))
        else:
            return None
    return tuple(edges)


def _crop_from_holder(holder):
    if holder is None:
        return None
    rect = holder.find(".//{%s}srcRect" % A)
    if rect is None:
        return None
    edges = crop_edges(rect)
    if edges is None or any(v != v.to_integral_value() or not 0 <= v <= 100000 for v in edges):
        raise InsertionRefused("PICTURE_GEOMETRY_INVALID", "invalid crop")
    return dict(zip("ltrb", map(int, edges)))


def _apply_crop(pic, crop, width, height):
    """Show the cropped part at the displayed size: original picture size grows, clip selects."""
    l, t, r, b = (int(crop.get(k, 0)) for k in ("l", "t", "r", "b"))
    if min(l, t, r, b) < 0 or l + r >= 100000 or t + b >= 100000:
        raise InsertionRefused("PICTURE_GEOMETRY_INVALID", "crop removes the whole picture")
    if not (l or t or r or b):
        return False
    full_w = round(width * 100000 / (100000 - l - r))
    full_h = round(height * 100000 / (100000 - t - b))
    clip = pic.find(qn("hp", "imgClip"))
    clip.set("left", str(round(full_w * l / 100000)))
    clip.set("right", str(full_w - round(full_w * r / 100000)))
    clip.set("top", str(round(full_h * t / 100000)))
    clip.set("bottom", str(full_h - round(full_h * b / 100000)))
    dim = pic.find(qn("hp", "imgDim"))
    dim.set("dimwidth", str(full_w))
    dim.set("dimheight", str(full_h))
    return True


def apply_picture_crop(pic, edges, width, height):
    """Write l/t/r/b (0.001 percent) to a detached picture and return the projected edges."""
    clip, dim = pic.find(qn("hp", "imgClip")), pic.find(qn("hp", "imgDim"))
    if (clip is None or dim is None or edges is None or len(edges) != 4 or min(width, height) <= 0
            or any(not 0 <= v < 100000 or int(v) != v for v in edges)):
        raise InsertionRefused("PICTURE_GEOMETRY_INVALID", "invalid crop")
    if not _apply_crop(pic, dict(zip("ltrb", edges)), width, height):
        clip.attrib.update({"left": "0", "top": "0", "right": str(width), "bottom": str(height)})
        dim.attrib.update({"dimwidth": str(width), "dimheight": str(height)})
    dw, dh = int(dim.get("dimwidth")), int(dim.get("dimheight"))
    if min(dw, dh) <= 0 or max(dw, dh) > 2147483647:
        raise InsertionRefused("PICTURE_GEOMETRY_INVALID", "cropped image size out of range")
    units = (int(clip.get("left")), int(clip.get("top")), dw - int(clip.get("right")), dh - int(clip.get("bottom")))
    projected = tuple(round(100000 * n / d) for n, d in zip(units, (dw, dh, dw, dh)))
    if (any(v and not n for v, n in zip(edges, projected))
            or projected[0] + projected[2] >= 100000 or projected[1] + projected[3] >= 100000):
        raise InsertionRefused("PICTURE_GEOMETRY_INVALID", "crop cannot be represented in HWPX units")
    return projected


def crop_rounding(picture_index, requested, projected):
    """Report exactly which edges differ after the integer HWPX coordinate conversion."""
    return {"picture": picture_index,
            "requested": dict(zip("ltrb", map(int, requested))), "projected": dict(zip("ltrb", projected))}


def build_inserted_picture_run(resources, data, media_type=None, cx=None, cy=None, *, char_pr_id,
                               holder=None, crop=None, alt=None, in_table=False):
    """Build an `hp:run` holding one `hp:pic` for a picture inserted in Word.

    `data` are the picture bytes of the Word media part, `cx`/`cy` the
    `wp:extent` in EMU (read from `holder` when omitted). `holder` is the
    picture's `wp:inline` or `wp:anchor` (lxml or ElementTree); an anchor whose
    layout HWPX cannot express is written inline and reported in
    `resources.diagnostics`. `crop` is `{'l','t','r','b'}` in 1/1000 percent
    (`a:srcRect`), read from `holder` when omitted. `alt` becomes the picture's
    shape comment. `char_pr_id` must be an existing template charPr.

    The picture bytes are registered in `resources` (PNG and JPEG unchanged;
    GIF, BMP, TIFF and WEBP converted to PNG with Pillow). The returned lxml
    element is detached; insert it into an `hp:p` of a template section.
    """
    with resources.transaction():
        return _picture_run(resources, data, media_type, cx, cy, char_pr_id=char_pr_id, holder=holder,
                            crop=crop, alt=alt, in_table=in_table)


def _picture_run(resources, data, media_type, cx, cy, *, char_pr_id, holder, crop, alt, in_table):
    _require(resources, "charPr", char_pr_id)
    std_holder = _to_std(holder) if holder is not None else None
    if std_holder is not None and std_holder.tag not in ("{%s}inline" % WP, "{%s}anchor" % WP):
        raise InsertionRefused("PICTURE_GEOMETRY_INVALID", "holder must be wp:inline or wp:anchor")
    if cx is None or cy is None:
        extent = std_holder.find("{%s}extent" % WP) if std_holder is not None else None
        if extent is None:
            raise InsertionRefused("PICTURE_GEOMETRY_INVALID", "no picture extent")
        cx = extent.get("cx") if cx is None else cx
        cy = extent.get("cy") if cy is None else cy
    try:
        cx, cy = int(cx), int(cy)
    except (TypeError, ValueError) as exc:
        raise InsertionRefused("PICTURE_GEOMETRY_INVALID", "invalid picture extent") from exc
    if cx <= 0 or cy <= 0 or _hw._round_div(cx, 127) <= 0 or _hw._round_div(cy, 127) <= 0:
        raise InsertionRefused("PICTURE_GEOMETRY_INVALID", "picture extent must be positive")
    kind = sniff_picture(bytes(data), media_type)
    if kind[0] == "convert":
        try:
            import PIL  # noqa: F401  (hwpx_writer imports Pillow itself)
        except ImportError as exc:
            raise InsertionRefused("PICTURE_FORMAT_UNSUPPORTED",
                                   "%s needs Pillow to become PNG" % kind[1].upper()) from exc
    if std_holder is not None:
        orientation = image_transform_warning(std_holder)
        if orientation:
            resources.diagnostics.append(orientation)
    anchored = std_holder is not None and std_holder.tag == "{%s}anchor" % WP
    item = {"kind": "image", "part": "word/media/inserted", "width": cx, "height": cy, "anchored": anchored}
    if anchored:
        try:
            _hw._anchor_layout(std_holder, in_table)
            item["anchor_element"] = std_holder
        except (ValueError, TypeError) as exc:
            resources.diagnostics.append({"kind": "degraded_word_feature", "feature": "floating_image_layout",
                                          "detail": str(exc), "fallback": "inline"})
            item["anchored"] = False
    writer = _InsertWriter(_document({item["part"]: bytes(data)}, diagnostics=resources.diagnostics),
                           resources, resources.default_style_id(), in_table)
    run = StdET.Element(qn("hp", "run"), charPrIDRef=str(char_pr_id))
    try:
        writer._image(run, item)
    except ValueError as exc:
        raise InsertionRefused("PICTURE_FORMAT_UNSUPPORTED", str(exc)) from exc
    pic = run.find(qn("hp", "pic"))
    if pic is None:
        raise InsertionRefused("PICTURE_FORMAT_UNSUPPORTED", "the picture could not be decoded")
    crop = crop if crop is not None else _crop_from_holder(std_holder)
    if crop and _apply_crop(pic, crop, _hw._round_div(cx, 127), _hw._round_div(cy, 127)):
        resources.diagnostics.append({"kind": "picture_crop_applied", "rendering": "unverified in Hancom"})
    if alt:
        StdET.SubElement(pic, qn("hp", "shapeComment")).text = str(alt)
    return writer.finish(run)


def picture_from_word_drawing(drawing, docx_parts, owner="word/document.xml"):
    """Read bytes, media type and holder of a single-picture `w:drawing` of a DOCX.

    Returns `(data, media_type, holder)` for `build_inserted_picture_run`, or
    raises InsertionRefused when the drawing is not one embedded picture.
    """
    holder = drawing.find("{%s}inline" % WP)
    if holder is None:
        holder = drawing.find("{%s}anchor" % WP)
    blips = holder.findall(".//{%s}blip" % A) if holder is not None else []
    if holder is None or len(blips) != 1 or holder.find(".//{%s}txbxContent" % W) is not None:
        raise InsertionRefused("OBJECT_NOT_A_PICTURE", "the drawing is not one embedded picture")
    reader = _Reader(_MappingArchive(docx_parts))
    rid = blips[0].get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
    rel = reader.rels(owner).get(rid)
    if not rel or rel["external"] or not rel["type"].endswith("/image") or rel["target"] not in reader.names:
        raise InsertionRefused("PICTURE_LINKED_OR_MISSING", "the picture is linked or its part is missing")
    data = docx_parts[rel["target"]]
    ext = rel["target"].rsplit(".", 1)[-1].lower()
    mime = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg", "gif": "image/gif",
            "bmp": "image/bmp", "tif": "image/tiff", "tiff": "image/tiff", "webp": "image/webp"}.get(ext)
    return data, mime, holder


# --------------------------------------------------------------------------- tables

class _MappingArchive:
    """The two ZipFile methods `docx_source._Reader` uses, over a part mapping."""

    def __init__(self, parts):
        self.parts = parts if parts is not None else {}

    def namelist(self):
        return list(self.parts)

    def read(self, name):
        return self.parts[name]


def _reader(docx_parts, owner):
    reader = _Reader(_MappingArchive(docx_parts))
    if docx_parts:
        try:
            reader.load_styles(reader.by_type(owner, "styles"))
            reader.load_theme(reader.by_type(owner, "theme"))
            reader.load_settings(reader.by_type(owner, "settings"))
            reader.load_numbering(reader.by_type(owner, "numbering"))
        except ValueError as exc:
            raise InsertionRefused("TABLE_STRUCTURE_UNSUPPORTED", "Word styles could not be read: %s" % exc) from exc
    return reader


def build_inserted_table_para(resources, table, *, docx_parts=None, owner="word/document.xml",
                              para_pr_id=None, char_pr_id=None, style_id=None, in_cell=False):
    """Build an `hp:p` holding one `hp:run/hp:tbl` for a table inserted in Word.

    `table` is the inserted `w:tbl` (lxml or ElementTree). `docx_parts` maps
    DOCX part names to bytes (for example `_ZipParts`); with it, Word styles,
    theme, numbering and pictures in cells resolve as in docx-to-hwpx. The new
    paragraph uses `para_pr_id`/`char_pr_id`/`style_id` when given (they must be
    template entries, typically those of the neighbouring paragraph), else
    entries derived from Word defaults. Set `in_cell` for a table inside a cell.

    New charPr/paraPr/borderFill/tabPr/numbering/bullet/font entries are
    appended to `resources.header`; existing entries keep their ids.
    Diagnostics (degraded borders, shading, conditional styles) are appended to
    `resources.diagnostics`. Raises InsertionRefused with reason
    TABLE_STRUCTURE_UNSUPPORTED for a table the writer cannot represent.
    """
    with resources.transaction():
        return _table_para(resources, table, docx_parts, owner, para_pr_id, char_pr_id, style_id, in_cell)


def _table_para(resources, table, docx_parts, owner, para_pr_id, char_pr_id, style_id, in_cell):
    _require(resources, "paraPr", para_pr_id)
    _require(resources, "charPr", char_pr_id)
    _require(resources, "style", style_id)
    node = _to_std(table)
    if node.tag != "{%s}tbl" % W:
        raise InsertionRefused("TABLE_STRUCTURE_UNSUPPORTED", "not a w:tbl element")
    reader = _reader(docx_parts, owner)
    try:
        block = reader.table(node, owner)
    except (ValueError, KeyError) as exc:
        raise InsertionRefused("TABLE_STRUCTURE_UNSUPPORTED", str(exc)) from exc
    style = str(style_id) if style_id is not None else resources.default_style_id()
    diagnostics = resources.diagnostics
    writer = _InsertWriter(_document(reader.media, reader.numbering, diagnostics), resources, style, in_cell)
    diagnostics.extend(d for d in reader.diagnostics if d not in diagnostics)
    pool = writer.pool
    para = StdET.Element(qn("hp", "p"), {
        "id": "0", "paraPrIDRef": str(para_pr_id) if para_pr_id is not None else pool.para_id(None),
        "styleIDRef": style, "pageBreak": "0", "columnBreak": "0", "merged": "0"})
    run = StdET.SubElement(para, qn("hp", "run"),
                           charPrIDRef=str(char_pr_id) if char_pr_id is not None else pool.char_id(None))
    writer.table_depth += 1
    try:
        write_table(run, block, pool, writer.write_blocks)
    except (ValueError, KeyError) as exc:
        raise InsertionRefused("TABLE_STRUCTURE_UNSUPPORTED", str(exc)) from exc
    finally:
        writer.table_depth -= 1
    return writer.finish(para)


# --------------------------------------------------------------------------- relationships

_TR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
_STRICT = "http://purl.oclc.org/ooxml/officeDocument/relationships/"
_PKG = "http://schemas.openxmlformats.org/package/2006/relationships/"
_MS = "http://schemas.microsoft.com/office/"

# category, action. Actions:
#   compare - the relationship check accepts it; its part is compared as today
#   ignore  - accept and leave out of the comparison (package/Word metadata)
#   warn    - accept, leave out, report a warning (review annotations)
#   itemize - accept, report the new object as not applied
#   refuse  - not trusted (macros, external custom XML, unknown types)
_OFFICE = {
    "officeDocument": ("document", "compare"),
    "styles": ("formatting", "compare"), "numbering": ("formatting", "compare"),
    "header": ("story", "compare"), "footer": ("story", "compare"),
    "footnotes": ("story", "compare"), "endnotes": ("story", "compare"),
    "hyperlink": ("link", "compare"), "image": ("media", "compare"),
    "settings": ("metadata", "ignore"), "webSettings": ("metadata", "ignore"),
    "fontTable": ("metadata", "ignore"), "font": ("metadata", "ignore"),
    "theme": ("metadata", "ignore"), "customXml": ("metadata", "ignore"),
    "customXmlProps": ("metadata", "ignore"), "extended-properties": ("metadata", "ignore"),
    "custom-properties": ("metadata", "ignore"), "attachedTemplate": ("metadata", "ignore"),
    "printerSettings": ("metadata", "ignore"), "glossaryDocument": ("metadata", "ignore"),
    "comments": ("annotation", "warn"),
    "chart": ("object", "itemize"), "chartUserShapes": ("object", "itemize"),
    "diagramData": ("object", "itemize"), "diagramLayout": ("object", "itemize"),
    "diagramQuickStyle": ("object", "itemize"), "diagramColors": ("object", "itemize"),
    "oleObject": ("object", "itemize"), "package": ("object", "itemize"),
    "control": ("object", "itemize"), "audio": ("object", "itemize"), "video": ("object", "itemize"),
    "subDocument": ("object", "itemize"), "aFChunk": ("object", "itemize"),
    "frame": ("object", "itemize"),
}
_PACKAGE = {
    "metadata/core-properties": ("metadata", "ignore"), "metadata/thumbnail": ("metadata", "ignore"),
    "digital-signature/origin": ("metadata", "ignore"), "digital-signature/signature": ("metadata", "ignore"),
}
_MICROSOFT = {
    "2007/relationships/stylesWithEffects": ("metadata", "ignore"),
    "2007/relationships/diagramDrawing": ("object", "itemize"),
    "2007/relationships/hdphoto": ("media", "itemize"),
    "2007/relationships/ui/extensibility": ("metadata", "ignore"),
    "2006/relationships/ui/userCustomization": ("metadata", "ignore"),
    "2011/relationships/chartStyle": ("object", "itemize"),
    "2011/relationships/chartColorStyle": ("object", "itemize"),
    "2011/relationships/commentsExtended": ("annotation", "warn"),
    "2011/relationships/people": ("annotation", "warn"),
    "2016/09/relationships/commentsIds": ("annotation", "warn"),
    "2018/08/relationships/commentsExtensible": ("annotation", "warn"),
    "2011/relationships/webextension": ("metadata", "ignore"),
    "2011/relationships/webextensiontaskpanes": ("metadata", "ignore"),
    "2014/relationships/chartEx": ("object", "itemize"),
    "2017/06/relationships/model3d": ("object", "itemize"),
    "2006/relationships/vbaProject": ("macro", "refuse"),
    "2006/relationships/wordVbaData": ("macro", "refuse"),
    "2006/relationships/keyMapCustomizations": ("macro", "refuse"),
}

STANDARD_WORD_RELATIONSHIP_TYPES = frozenset(
    [_TR + leaf for leaf in _OFFICE] + [_STRICT + leaf for leaf in _OFFICE]
    + [_PKG + leaf for leaf in _PACKAGE] + [_MS + leaf for leaf in _MICROSOFT])


@dataclass(frozen=True)
class RelationshipClass:
    type: str
    leaf: str
    family: str      # transitional | strict | package | microsoft | unknown
    category: str    # document | formatting | story | link | media | metadata | annotation | object | macro | unknown
    action: str      # compare | ignore | warn | itemize | refuse
    standard: bool


def classify_word_relationship(rel_type, target_mode="Internal"):
    """Classify a relationship type URI a Word save can write.

    Matching is by the full URI; a matching last segment under another
    namespace is unknown and refused, as in `roundtrip_opc.compare`.
    """
    rel_type = rel_type or ""
    family, table, leaf = "unknown", None, rel_type.rsplit("/", 1)[-1]
    for prefix, name, mapping in ((_TR, "transitional", _OFFICE), (_STRICT, "strict", _OFFICE),
                                  (_PKG, "package", _PACKAGE), (_MS, "microsoft", _MICROSOFT)):
        if rel_type.startswith(prefix) and rel_type[len(prefix):] in mapping:
            family, table, leaf = name, mapping, rel_type[len(prefix):]
            break
    if table is None:
        return RelationshipClass(rel_type, leaf, "unknown", "unknown", "refuse", False)
    category, action = table[leaf]
    short = leaf.rsplit("/", 1)[-1]
    if target_mode == "External":
        if short in ("customXml", "customXmlProps"):
            action = "refuse"
        elif short == "image":
            category, action = "media", "itemize"   # a linked picture has no embedded bytes
        elif category in ("formatting", "story", "document", "annotation"):
            action = "refuse"
    return RelationshipClass(rel_type, short, family, category, action, True)


def audit_word_relationships(rels_by_source, trusted_types=()):
    """Group the relationships of a saved DOCX by action.

    `rels_by_source` is `roundtrip_opc.validate()`'s second result:
    `{source_part: {rel_id: (type, target, mode)}}`. Types in `trusted_types`
    (those the prepared DOCX already had) are always accepted, as today, even
    when this table does not know them.
    Returns a dict with keys `accept` (set of type URIs the relationship check
    should allow), `ignore` (set of type URIs to leave out of the signature
    comparison), and lists `warn`, `itemize`, `refuse` of
    `{'source','id','type','leaf','target','mode','category'}`.
    """
    trusted = set(trusted_types)
    result = {"accept": set(), "ignore": set(), "warn": [], "itemize": [], "refuse": []}
    for source, rels in sorted(rels_by_source.items(), key=lambda x: x[0] or ""):
        for ident, value in sorted(rels.items()):
            typ, target, mode = value
            info = classify_word_relationship(typ, mode)
            entry = {"source": source or "/", "id": ident, "type": typ, "leaf": info.leaf,
                     "target": target, "mode": mode, "category": info.category}
            if typ in trusted:
                result["accept"].add(typ)
                continue
            if info.action == "refuse":
                result["refuse"].append(entry)
                continue
            result["accept"].add(typ)
            if info.action in ("ignore", "warn"):
                result["ignore"].add(typ)
            if info.action in ("warn", "itemize"):
                result[info.action].append(entry)
    return result
