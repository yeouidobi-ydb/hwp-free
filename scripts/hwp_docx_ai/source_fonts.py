"""Source typography metadata stored outside Word document parts."""
from collections import Counter
from pathlib import Path
import os
import tempfile
import xml.etree.ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

NS = "urn:hwp-free:source-fonts"
ITEM = "customXml/hwpFreeSourceFonts.xml"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"

def weight(text):
    korean = sum(1 for c in text if "\uac00" <= c <= "\ud7a3" or "\u3130" <= c <= "\u318f")
    return korean

def profile_xml(counts, substitutions):
    counts = {k: v for k, v in counts.items() if k and v > 0}
    if not counts:
        return None
    dominant = min(counts, key=lambda name: (-counts[name], name))
    root = ET.Element("{%s}sourceFonts" % NS, {"version": "1", "dominant": dominant})
    for name, count in sorted(counts.items(), key=lambda item: (-item[1], item[0])):
        ET.SubElement(root, "{%s}font" % NS, {"name": name, "weight": str(count)})
    for original, fallback in sorted(substitutions.items()):
        ET.SubElement(root, "{%s}substitution" % NS, {"original": original, "fallback": fallback})
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)

LANGUAGES = ("hangul", "latin", "hanja", "japanese", "other", "symbol", "user")


def with_styles(data, style_fonts):
    if not data or not style_fonts:
        return data
    root = ET.fromstring(data)
    for sid, (word, original) in sorted(style_fonts.items()):
        slots = {k: original[k] for k in LANGUAGES if original.get(k)}
        if slots and word:
            ET.SubElement(root, "{%s}style" % NS, {"id": sid, "word": word, **slots})
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def embed(path, counts, substitutions, *, style_fonts=None):
    from lxml import etree
    data = with_styles(profile_xml(counts, substitutions), style_fonts)
    if data is None:
        return
    path = Path(path)
    fd, name = tempfile.mkstemp(dir=path.parent, suffix=".docx")
    os.close(fd)
    try:
        with ZipFile(path) as src, ZipFile(name, "w") as dst:
            names = set(src.namelist())
            if ITEM in names:
                raise ValueError("source font metadata part already exists")
            for info in src.infolist():
                content = src.read(info.filename)
                if info.filename == "word/_rels/document.xml.rels":
                    root = etree.fromstring(content, etree.XMLParser(resolve_entities=False, no_network=True))
                    ids = {e.get("Id") for e in root}
                    index = 1
                    while "rIdSourceFonts%d" % index in ids: index += 1
                    etree.SubElement(root, "{%s}Relationship" % REL, {"Id": "rIdSourceFonts%d" % index, "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml", "Target": "../" + ITEM})
                    content = etree.tostring(root, encoding="utf-8", xml_declaration=True)
                elif info.filename == "[Content_Types].xml":
                    root = etree.fromstring(content, etree.XMLParser(resolve_entities=False, no_network=True))
                    etree.SubElement(root, "{%s}Override" % CT, {"PartName": "/" + ITEM, "ContentType": "application/xml"})
                    content = etree.tostring(root, encoding="utf-8", xml_declaration=True)
                dst.writestr(info, content)
            dst.writestr(ITEM, data, compress_type=ZIP_DEFLATED)
        os.replace(name, path)
    finally:
        Path(name).unlink(missing_ok=True)

def read(parts):
    return read_profile(parts)[0]


def read_profile(parts):
    if __package__:
        from .roundtrip_opc import custom_roots, parse
    else:
        from roundtrip_opc import custom_roots, parse
    matches = custom_roots(parts, "{%s}sourceFonts" % NS)
    if len(matches) > 1:
        raise ValueError("Ambiguous source font metadata")
    if not matches:
        return None, {}
    try:
        root = parse(parts[matches[0]])
        name = root.get("dominant", "").strip()
        if not name or root.get("version") != "1":
            return None, {}
        styles = {}
        for item in root.findall("{%s}style" % NS):
            sid, word = item.get("id"), item.get("word")
            if not sid or not word or sid in styles:
                return name, {}
            styles[sid] = (word, {k: item.get(k) for k in LANGUAGES if item.get(k)})
        return name, styles
    except (ET.ParseError, ValueError):
        return None, {}


def _legacy_text(data):
    """Reproduce the pre-tail profile for existing protected manifests."""
    from lxml import etree
    root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
    for run in root.iter("{http://www.hancom.co.kr/hwpml/2011/paragraph}run"):
        if any(node.tag.endswith(("}header", "}footer", "}footNote", "}endNote")) for node in run.iterancestors()):
            continue
        yield run, "".join((t.text or "") for t in run if t.tag.endswith("}t"))


def _body_text(data):
    if __package__:
        from .hwpx_xml import advance_revision_markers, attr, local, selected, xml
        from .hwpx_drawings import SHAPES
    else:
        from hwpx_xml import advance_revision_markers, attr, local, selected, xml
        from hwpx_drawings import SHAPES

    def walk(node, deleted):
        kind = local(node)
        if kind in ("header", "footer", "footNote", "endNote") or (kind == "fieldBegin" and node.get("type") == "MEMO"):
            return
        if kind == "drawText":
            deleted = set()
        if kind == "deleteBegin":
            deleted.add(attr(node, "Id", attr(node, "id")))
        elif kind == "deleteEnd":
            deleted.discard(attr(node, "Id", attr(node, "id")))
        if deleted and (kind == "tbl" or kind in SHAPES):
            advance_revision_markers(node, deleted)
            return
        if kind == "switch":
            branch = selected(node)
            if hasattr(branch, "tag"):
                yield from walk(branch, deleted)
            return
        # Count only the hp:t directly owned by a run. A tab or line break
        # splits this text across the node and its direct children's tails.
        text = kind == "t" and node.getparent().tag == "{http://www.hancom.co.kr/hwpml/2011/paragraph}run"
        if text and not deleted and node.text:
            yield node.getparent(), node.text
        for child in node:
            yield from walk(child, deleted)
            if text and not deleted and child.tail:
                yield node.getparent(), child.tail

    yield from walk(xml(data), set())


def hwpx_profile(engine, *, legacy=False):
    counts, fallback = {}, {}
    texts = _legacy_text if legacy else _body_text
    for path in engine.src.sections:
        for run, value in texts(engine.src.z.read(path)):
            char = engine.styles.maps["charPr"].get(run.get("charPrIDRef"))
            refs = next((x for x in char if x.tag.endswith("}fontRef")), None) if char is not None else None
            name = engine.styles.faces.get("hangul", {}).get(refs.get("hangul")) if refs is not None else None
            if name:
                counts[name] = counts.get(name, 0) + weight(value)
                fallback[name] = fallback.get(name, 0) + sum(not c.isspace() for c in value)
    return profile_xml(counts if any(counts.values()) else fallback, engine.subst)

def add_to_package(engine, *, expected_digest=None):
    from lxml import etree
    from hashlib import sha256
    plain = hwpx_profile(engine)
    data = with_styles(plain, engine.style_fonts)
    if expected_digest and plain and sha256(plain).hexdigest() == expected_digest:
        data = plain
    # Only during restore, reproduce an older protected part from the original
    # template. The entire regenerated manifest is still compared by the caller.
    if expected_digest and (data is None or sha256(data).hexdigest() != expected_digest):
        old = hwpx_profile(engine, legacy=True)
        for candidate in (old, with_styles(old, engine.style_fonts)):
            if candidate is not None and sha256(candidate).hexdigest() == expected_digest:
                data = candidate
                break
    if data is None:
        return
    pkg = engine.pkg
    pkg.part(ITEM, data, "application/xml")
    # Desktop Word discards custom data referenced only by the package.
    # Recreate the package-level link only for historical protected manifests.
    if not engine.roundtrip_anchors or ET.fromstring(data).find("{%s}style" % NS) is not None:
        pkg.rel("word/document.xml", ITEM, "customXml")
        return
    rels = pkg.tree("_rels/.rels")
    ids = {e.get("Id") for e in rels}
    index = 1
    while "rIdSourceFonts%d" % index in ids: index += 1
    etree.SubElement(rels, "{%s}Relationship" % REL, Id="rIdSourceFonts%d" % index, Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml", Target=ITEM)
