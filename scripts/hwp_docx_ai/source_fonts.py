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

def embed(path, counts, substitutions):
    from lxml import etree
    data = profile_xml(counts, substitutions)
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
                if info.filename == "_rels/.rels":
                    root = etree.fromstring(content, etree.XMLParser(resolve_entities=False, no_network=True))
                    ids = {e.get("Id") for e in root}
                    index = 1
                    while "rIdSourceFonts%d" % index in ids: index += 1
                    etree.SubElement(root, "{%s}Relationship" % REL, {"Id": "rIdSourceFonts%d" % index, "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml", "Target": ITEM})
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
    if __package__:
        from .roundtrip_opc import custom_roots, parse
    else:
        from roundtrip_opc import custom_roots, parse
    matches = custom_roots(parts, "{%s}sourceFonts" % NS)
    if len(matches) > 1:
        raise ValueError("Ambiguous source font metadata")
    if not matches:
        return None
    try:
        root = parse(parts[matches[0]])
        name = root.get("dominant", "").strip()
        return name if root.tag == "{%s}sourceFonts" % NS and root.get("version") == "1" and name else None
    except (ET.ParseError, ValueError):
        return None


def hwpx_profile(engine):
    from lxml import etree
    counts, fallback = {}, {}
    for path in engine.src.sections:
        root = etree.fromstring(engine.src.z.read(path), etree.XMLParser(resolve_entities=False, no_network=True))
        for run in root.iter("{http://www.hancom.co.kr/hwpml/2011/paragraph}run"):
            if any(node.tag.endswith(("}header", "}footer", "}footNote", "}endNote")) for node in run.iterancestors()):
                continue
            char = engine.styles.maps["charPr"].get(run.get("charPrIDRef"))
            refs = next((x for x in char if x.tag.endswith("}fontRef")), None) if char is not None else None
            name = engine.styles.faces.get("hangul", {}).get(refs.get("hangul")) if refs is not None else None
            if name:
                value = "".join((t.text or "") for t in run if t.tag.endswith("}t"))
                counts[name] = counts.get(name, 0) + weight(value)
                fallback[name] = fallback.get(name, 0) + sum(not c.isspace() for c in value)
    return profile_xml(counts if any(counts.values()) else fallback, engine.subst)

def add_to_package(engine):
    from lxml import etree
    data = hwpx_profile(engine)
    if data is None:
        return
    pkg = engine.pkg
    pkg.part(ITEM, data, "application/xml")
    rels = pkg.tree("_rels/.rels")
    ids = {e.get("Id") for e in rels}
    index = 1
    while "rIdSourceFonts%d" % index in ids: index += 1
    etree.SubElement(rels, "{%s}Relationship" % REL, Id="rIdSourceFonts%d" % index, Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml", Target=ITEM)
