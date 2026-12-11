"""Independent, bounded verification of an HWPX ZIP package.

This checks package structure, not visual fidelity or round-trip semantics.
"""
from __future__ import annotations

import hashlib
import lzma
import posixpath
import re
import struct
import zlib
from pathlib import Path
from urllib.parse import unquote, urlsplit
from zipfile import BadZipFile, ZipFile, ZIP_STORED

from lxml import etree

try:
    from .resource_guard import BudgetLimits, ConversionBudget
except ImportError:  # Direct CLI/module use from the scripts directory.
    from resource_guard import BudgetLimits, ConversionBudget

HH = "http://www.hancom.co.kr/hwpml/2011/head"
HP = "http://www.hancom.co.kr/hwpml/2011/paragraph"
HS = "http://www.hancom.co.kr/hwpml/2011/section"
HV = "http://www.hancom.co.kr/hwpml/2011/version"
OPF = "http://www.idpf.org/2007/opf/"
OCF = "urn:oasis:names:tc:opendocument:xmlns:container"
HPF = "http://www.hancom.co.kr/schema/2011/hpf"
ODF_MANIFEST = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"
CHECKS = ("mimetype_first_stored", "container_rootfile", "hpf_manifest_and_spine",
          "xml_wellformed_and_namespaces", "header_id_references", "table_grid_occupancy",
          "bindata_parity", "encryption_check", "zip_entry_integrity")

# These additional limits bound tree construction and the occupancy algorithm,
# neither of which is bounded by the generic ZIP/depth limits alone.
MAX_XML_BYTES = 256 * 1024 * 1024
MAX_XML_NODES = 2_000_000
MAX_TABLE_SLOTS = 2_000_000
MAX_ISSUES = 200
SECTION = re.compile(r"^Contents/section\d+\.xml$", re.I)
MIMETYPE = b"application/hwp+zip"
LOCAL_HEADER = struct.Struct("<4s5H3I2H")
FONT_SLOTS = frozenset(("hangul", "latin", "hanja", "japanese", "other", "symbol", "user"))
POOL_TYPES = {"fontfaces": "fontface", "charProperties": "charPr", "paraProperties": "paraPr",
              "borderFills": "borderFill", "styles": "style", "tabProperties": "tabPr",
              "bullets": "bullet", "numberings": "numbering", "memoProperties": "memoPr"}

# These two previously published test inputs intentionally replaced section
# content. Scope compatibility to the exact package and part, never to metadata
# supplied by the producer, a file name, or a new document with similar content.
FIXTURE_SECTION_EXCEPTIONS = {
    "9d3978b85154b686bd633ce34c03efb631aaef37add54b0a6e1d084994e96c0f": {
        "Contents/section0.xml": "link_cases: test paragraphs precede section properties"},
    "51d68b7c69e36224fed7b16bb8c4ffaa267ae48723a6416510a6532ca2c209d4": {
        "Contents/section0.xml": "mixed_legacy_font: test paragraph omits section properties",
        "Contents/section1.xml": "mixed_legacy_font: intentionally empty second section"},
}


def _q(ns, name):
    return "{%s}%s" % (ns, name)


def _valid_mimetype(stream, entry):
    if (entry is None or entry.filename != "mimetype" or entry.header_offset != 0
            or entry.compress_type != ZIP_STORED or entry.extra
            or entry.compress_size != len(MIMETYPE) or entry.file_size != len(MIMETYPE)):
        return False
    stream.seek(0)
    header = stream.read(LOCAL_HEADER.size)
    if len(header) != LOCAL_HEADER.size:
        return False
    signature, _, flags, method, _, _, crc, compressed, size, name_len, extra_len = LOCAL_HEADER.unpack(header)
    return (signature == b"PK\x03\x04" and flags == entry.flag_bits and not flags & ~0x800
            and method == ZIP_STORED and crc == entry.CRC == zlib.crc32(MIMETYPE)
            and compressed == size == len(MIMETYPE) and name_len == 8 and extra_len == 0
            and stream.read(8 + len(MIMETYPE)) == b"mimetype" + MIMETYPE)


def _check_entry_integrity(z, budget, counts, issue):
    """Drain every member in bounded chunks so zipfile verifies its stored CRC."""
    total = 0
    for info in z.infolist():
        budget.check()
        size = 0
        try:
            with z.open(info) as member:
                while True:
                    budget.check()
                    chunk = member.read(65536)
                    if not chunk:
                        break
                    total += len(chunk)
                    size += len(chunk)
                    if total > budget.limits.max_zip_uncompressed:
                        raise ValueError("ZIP uncompressed byte budget exceeded")
            if size != info.file_size:
                raise BadZipFile("Uncompressed length differs from the directory")
        except (BadZipFile, OSError, EOFError, zlib.error, lzma.LZMAError, NotImplementedError) as exc:
            message = f"{info.filename}: {exc}"
            issue("zip_entry_integrity", message)
            if info.filename.startswith("BinData/"):
                issue("bindata_parity", message)
            return False
        counts["crc_verified_entries"] += 1
    return True


def _numeric_id(value):
    if value is not None and value.isascii() and value.isdecimal():
        return value.lstrip("0") or "0"
    return None


def _definition_ids(definitions, label, report):
    ids = set()
    for definition in definitions:
        ident = _numeric_id(definition.get("id"))
        if ident is None or ident in ids:
            report(f"Missing, invalid or duplicate {label} ID: {definition.get('id')}")
        else:
            ids.add(ident)
    return ids


def _header_pools(header, report):
    """Read the typed pools and reject ambiguous definitions before resolving references."""
    ids = {kind: set() for kind in POOL_TYPES.values()}
    fonts = {}
    seen = set()
    refs = header.findall(_q(HH, "refList"))
    if len(refs) != 1:
        report("Expected exactly one header refList")
    for ref in refs:
        for pool_name, kind in POOL_TYPES.items():
            for pool in ref.findall(_q(HH, pool_name)):
                if pool_name in seen:
                    report("Duplicate header pool: " + pool_name)
                seen.add(pool_name)
                members = pool.findall(_q(HH, kind))
                if _numeric_id(pool.get("itemCnt")) != str(len(members)):
                    report("Wrong or missing itemCnt in " + pool_name)
                if kind != "fontface":
                    ids[kind] = _definition_ids(members, kind, report)
                    if kind == "charPr" and any(len(m.findall(_q(HH, "fontRef"))) != 1 for m in members):
                        report("Expected one fontRef in each charPr")
                    continue
                for face in members:
                    lang = face.get("lang", "").lower()
                    if lang in fonts:
                        report("Duplicate font language group: " + lang)
                    definitions = face.findall(_q(HH, "font"))
                    if not definitions or _numeric_id(face.get("fontCnt")) != str(len(definitions)):
                        report("Wrong or missing fontCnt in " + lang)
                    fonts[lang] = _definition_ids(definitions, "font in " + lang, report)
    if set(fonts) != FONT_SLOTS:
        report("Expected all seven font language groups")
    if "0" in ids["borderFill"] or "1" not in ids["borderFill"]:
        report("borderFill IDs must begin at 1")
    return ids, fonts


def _resolve(href, names):
    if not href or urlsplit(href).scheme or urlsplit(href).netloc:
        return None
    # href is a URI, ZIP names are literal. Decode exactly once.
    value = unquote(href, errors="strict").replace("\\", "/")
    if value.startswith("/") or any(p == ".." for p in value.split("/")):
        return None
    value = posixpath.normpath(value)
    for candidate in (value, posixpath.join("Contents", value)):
        if candidate in names:
            return candidate
    return None


def verify_hwpx(path, *, source_docx=None, template_hwpx=None, allow_legacy_fixtures=True, skipped_image_parts=()):
    """Return checks, diagnostics and counts from a freshly opened package.

    Set allow_legacy_fixtures=False for unconditional authoring checks on every
    package, including the two pinned historical test inputs.
    Source comparison checks ordered story content and table geometry; it does
    not establish visual layout or general style equivalence.
    """
    checks = dict.fromkeys(CHECKS, False)
    issues = []
    counts = {"zip_entries": 0, "sections": 0, "tables": 0, "table_slots": 0,
              "bindata_files": 0, "xml_bytes": 0, "xml_nodes": 0,
              "inactive_char_style_parapr_refs": 0, "crc_verified_entries": 0}
    result = {"ok": False, "checks": checks, "issues": issues, "counts": counts, "sha256": None}
    result["compatibility_notes"] = []
    budget = ConversionBudget(BudgetLimits())

    def issue(check, message):
        checks[check] = False
        if len(issues) < MAX_ISSUES:
            issues.append({"check": check, "message": str(message)})
        elif len(issues) == MAX_ISSUES:
            issues.append({"check": check, "message": "Additional issues omitted"})

    if template_hwpx is not None:
        issue("template_hwpx_preservation", "Template preservation comparison is not implemented")

    def xml(z, name):
        info = z.getinfo(name)
        if counts["xml_bytes"] + info.file_size > MAX_XML_BYTES:
            raise ValueError("XML byte budget exceeded")
        parser = etree.XMLPullParser(events=("start", "end"), resolve_entities=False,
                                     no_network=True, load_dtd=False, huge_tree=True)
        depth = 0
        with z.open(info) as stream:
            while True:
                budget.check()
                chunk = stream.read(65536)
                if not chunk:
                    break
                counts["xml_bytes"] += len(chunk)
                if counts["xml_bytes"] > MAX_XML_BYTES:
                    raise ValueError("XML byte budget exceeded")
                parser.feed(chunk)
                for event, _ in parser.read_events():
                    if event == "start":
                        depth += 1
                        counts["xml_nodes"] += 1
                        if depth > budget.limits.max_xml_depth:
                            raise ValueError("XML nesting depth budget exceeded: " + name)
                        if counts["xml_nodes"] > MAX_XML_NODES:
                            raise ValueError("XML node budget exceeded")
                    else:
                        depth -= 1
        root = parser.close()
        if root.getroottree().docinfo.doctype or any(isinstance(e, etree._Entity) for e in root.iter()):
            raise ValueError("DTD or entity declarations are not supported: " + name)
        return root

    try:
        with Path(path).open("rb") as f:
            digest = hashlib.sha256()
            while True:
                budget.check()
                block = f.read(1024 * 1024)
                if not block:
                    break
                digest.update(block)
            result["sha256"] = digest.hexdigest()
            f.seek(0)
            with ZipFile(f) as z:
                budget.zip_directory(z)
                infos = z.infolist()
                counts["zip_entries"] = len(infos)
                names = {i.filename for i in infos}
                if len(names) != len(infos):
                    raise ValueError("Duplicate ZIP entry names are ambiguous")
                if any(i.flag_bits & 1 for i in infos):
                    issue("encryption_check", "ZIP-encrypted entries cannot be verified")
                    return result
                checks["encryption_check"] = True
                first = min(infos, key=lambda i: i.header_offset) if infos else None
                if _valid_mimetype(f, first):
                    checks["mimetype_first_stored"] = True
                else:
                    issue("mimetype_first_stored", "Invalid first local mimetype header or payload (offset, flags, method, length, CRC, extra or bytes)")

                try:
                    container = xml(z, "META-INF/container.xml")
                    roots = container.findall("./" + _q(OCF, "rootfiles") + "/" + _q(OCF, "rootfile"))
                    paths = [r.get("full-path") for r in roots]
                    if container.tag != _q(OCF, "container") or "Contents/content.hpf" not in paths or any(p not in names for p in paths):
                        raise ValueError("Missing or unresolved container rootfile")
                    checks["container_rootfile"] = True
                except (KeyError, ValueError, etree.XMLSyntaxError) as e:
                    issue("container_rootfile", e)

                hpf = None
                try:
                    hpf = xml(z, "Contents/content.hpf")
                    if hpf.tag != _q(OPF, "package"):
                        raise ValueError("Unexpected content.hpf root QName")
                    if hpf.get(_q(HPF, "distribution"), "").lower() in ("1", "true"):
                        issue("encryption_check", "Distribution-encrypted HWPX cannot be verified without decryption")
                        return result
                except (KeyError, ValueError, etree.XMLSyntaxError) as e:
                    issue("hpf_manifest_and_spine", e)
                    hpf = None

                # The ODF manifest is optional in existing HWPX packages. When
                # present it can declare encrypted parts even without the HPF
                # distribution flag; a present but unreadable part fails closed.
                has_odf_manifest = "META-INF/manifest.xml" in names
                if has_odf_manifest:
                    try:
                        odf_manifest = xml(z, "META-INF/manifest.xml")
                        for entry in odf_manifest.iter(_q(ODF_MANIFEST, "file-entry")):
                            budget.check()
                            if entry.find(_q(ODF_MANIFEST, "encryption-data")) is not None:
                                issue("encryption_check", "Encrypted HWPX part declared in META-INF/manifest.xml; decryption is required")
                                return result
                    except (KeyError, ValueError, etree.XMLSyntaxError, OSError, BadZipFile,
                            TimeoutError, RuntimeError, EOFError, NotImplementedError,
                            zlib.error, lzma.LZMAError, struct.error, OverflowError) as e:
                        issue("encryption_check", "Cannot inspect META-INF/manifest.xml: " + str(e))
                        return result
                elif hpf is None:
                    issue("encryption_check", "Cannot inspect HPF distribution flag without a readable content.hpf")

                if not _check_entry_integrity(z, budget, counts, issue):
                    return result
                checks["zip_entry_integrity"] = True
                sections = sorted((n for n in names if SECTION.fullmatch(n)), key=lambda n: int(re.search(r"(\d+)\.xml$", n, re.I).group(1)))
                counts["sections"] = len(sections)
                if not has_odf_manifest and not sections:
                    issue("encryption_check", "Cannot inspect HWPX section payload without optional manifest")
                trees = {}
                checks["xml_wellformed_and_namespaces"] = True
                for name, tag in [("version.xml", _q(HV, "HCFVersion")), ("Contents/header.xml", _q(HH, "head"))] + [(s, _q(HS, "sec")) for s in sections]:
                    try:
                        root = xml(z, name)
                        if root.tag != tag:
                            raise ValueError("Unexpected root QName in " + name)
                        if tag == _q(HS, "sec"):
                            first_paragraph = root.find(_q(HP, "p"))
                            first_run = first_paragraph.find(_q(HP, "run")) if first_paragraph is not None else None
                            if first_run is None or first_run.find(_q(HP, "secPr")) is None:
                                exception = None
                                if allow_legacy_fixtures:
                                    exception = FIXTURE_SECTION_EXCEPTIONS.get(result["sha256"], {}).get(name)
                                if exception is None:
                                    raise ValueError(name + ": first direct paragraph/run must contain section properties")
                                result["compatibility_notes"].append(f"{name}: {exception}")
                        trees[name] = root
                    except (KeyError, ValueError, etree.XMLSyntaxError) as e:
                        issue("xml_wellformed_and_namespaces", e)
                        if not has_odf_manifest and name != "version.xml":
                            issue("encryption_check", "Cannot inspect HWPX payload without optional manifest: " + name)
                header = trees.get("Contents/header.xml")

                items = {}
                checks["hpf_manifest_and_spine"] = hpf is not None
                if hpf is not None:
                    manifest = hpf.find(_q(OPF, "manifest"))
                    spine = hpf.find(_q(OPF, "spine"))
                    if manifest is None or spine is None:
                        issue("hpf_manifest_and_spine", "Missing manifest or spine")
                    else:
                        for item in manifest.findall(_q(OPF, "item")):
                            budget.check()
                            key, href = item.get("id"), item.get("href")
                            target = _resolve(href, names)
                            if not key or key in items or not target:
                                issue("hpf_manifest_and_spine", "Invalid, duplicate or unresolved manifest item: %s (%s)" % (key, href))
                            if key:
                                items[key] = target
                        sequence = [items.get(e.get("idref")) for e in spine.findall(_q(OPF, "itemref"))]
                        try:
                            sec_count = int(header.get("secCnt")) if header is not None else -1
                        except (ValueError, TypeError):
                            sec_count = -1
                        # Hancom may include script and other manifest resources in
                        # the spine. They are not document sections, but every
                        # spine reference still has to resolve.
                        document_sequence = [p for p in sequence if p == "Contents/header.xml" or (p and SECTION.fullmatch(p))]
                        if (None in sequence or not sections or
                                document_sequence != ["Contents/header.xml"] + sections or sec_count != len(sections)):
                            issue("hpf_manifest_and_spine", "Spine/header section count does not match section parts")

                checks["bindata_parity"] = hpf is not None
                binfiles = {n for n in names if n.startswith("BinData/") and not n.endswith("/")}
                counts["bindata_files"] = len(binfiles)
                declared = set()
                for target in items.values():
                    if target and target.startswith("BinData/"):
                        if target in declared:
                            issue("bindata_parity", "Multiple manifest IDs target the same BinData entry: " + target)
                        declared.add(target)
                for name in sorted(binfiles - declared):
                    issue("bindata_parity", "Undeclared BinData entry: " + name)
                for name in sorted(declared - binfiles):
                    issue("bindata_parity", "Missing BinData entry: " + name)
                if hpf is not None:
                    for item in hpf.findall("./" + _q(OPF, "manifest") + "/" + _q(OPF, "item")):
                        href = item.get("href", "")
                        if unquote(href).replace("\\", "/").startswith("BinData/") and not _resolve(href, names):
                            issue("bindata_parity", "Missing or invalid BinData manifest target: " + href)

                checks["header_id_references"] = header is not None and len(trees) == len(sections) + 2 and hpf is not None
                checks["table_grid_occupancy"] = len(trees) == len(sections) + 2 and bool(sections)
                if header is not None:
                    ids, fonts = _header_pools(header, lambda message: issue("header_id_references", message))
                    mapping = {"charPrIDRef": "charPr", "paraPrIDRef": "paraPr", "borderFillIDRef": "borderFill", "styleIDRef": "style"}
                    for name in ["Contents/header.xml"] + sections:
                        root = trees.get(name)
                        if root is None:
                            continue
                        for el in root.iter():
                            budget.check()
                            for attr, kind in mapping.items():
                                val = el.get(attr)
                                # Hancom uses UINT32_MAX for an inherited numbering
                                # paragraph-head character style, not a pool ID.
                                inherited = el.tag == _q(HH, "paraHead") and attr == "charPrIDRef" and val == "4294967295"
                                # HStyle's paragraph shape is unused for CHAR styles.
                                inactive = el.tag == _q(HH, "style") and el.get("type") == "CHAR" and attr == "paraPrIDRef"
                                if inactive and val is not None and _numeric_id(val) not in ids[kind]:
                                    counts["inactive_char_style_parapr_refs"] += 1
                                if val is not None and not inherited and not inactive and _numeric_id(val) not in ids[kind]:
                                    issue("header_id_references", "%s: unresolved %s=%s" % (name, attr, val))
                            val = el.get("binaryItemIDRef")
                            # Empty substitution-font reference denotes no embedded font.
                            absent_font = el.tag == _q(HH, "substFont") and val == ""
                            if val is not None and not absent_font and (val not in items or not (items[val] or "").startswith("BinData/")):
                                issue("header_id_references", "%s: unresolved binaryItemIDRef=%s" % (name, val))
                                issue("bindata_parity", "%s: unresolved binaryItemIDRef=%s" % (name, val))
                            if el.tag == _q(HH, "fontRef"):
                                if not FONT_SLOTS.issubset(el.attrib):
                                    issue("header_id_references", name + ": missing fontRef language slot")
                                for lang, val in el.attrib.items():
                                    if lang.lower() in FONT_SLOTS and _numeric_id(val) not in fonts.get(lang.lower(), set()):
                                        issue("header_id_references", "%s: unresolved fontRef %s=%s" % (name, lang, val))
                        for table in root.iter(_q(HP, "tbl")):
                            budget.check()
                            counts["tables"] += 1
                            try:
                                rows, cols = int(table.get("rowCnt")), int(table.get("colCnt"))
                                if rows <= 0 or cols <= 0:
                                    raise ValueError("non-positive table dimensions")
                                slots = rows * cols
                                if slots > MAX_TABLE_SLOTS - counts["table_slots"]:
                                    raise ValueError("table slot budget exceeded")
                                counts["table_slots"] += slots
                                grid = bytearray(slots)
                                physical_rows = table.findall(_q(HP, "tr"))
                                if len(physical_rows) != rows:
                                    raise ValueError("physical row count does not match rowCnt")
                                for row_index, row in enumerate(physical_rows):
                                    for cell in row.findall(_q(HP, "tc")):
                                        budget.check()
                                        addr, span = cell.find(_q(HP, "cellAddr")), cell.find(_q(HP, "cellSpan"))
                                        if addr is None or span is None:
                                            raise ValueError("cell missing address or span")
                                        r, c = int(addr.get("rowAddr")), int(addr.get("colAddr"))
                                        rs, cs = int(span.get("rowSpan")), int(span.get("colSpan"))
                                        if r != row_index:
                                            raise ValueError("cell rowAddr does not match owning row")
                                        if r < 0 or c < 0 or rs <= 0 or cs <= 0 or r + rs > rows or c + cs > cols:
                                            raise ValueError("cell outside table grid")
                                        for rr in range(r, r + rs):
                                            budget.check()
                                            start = rr * cols + c
                                            if any(grid[start:start + cs]):
                                                raise ValueError("overlapping table cells")
                                            grid[start:start + cs] = b"\x01" * cs
                                if 0 in grid:
                                    raise ValueError("uncovered table slots")
                            except (TypeError, ValueError) as e:
                                issue("table_grid_occupancy", "%s table %s: %s" % (name, counts["tables"], e))
                # Stage F checks of entries the alignment path appends. Tab
                # properties (F1) and chart parts (F4) fail closed; row-width
                # sums (F2) are notes only: Hancom's own saved forms leave some
                # rows narrower than their table.
                if __package__:
                    from .hwpx_rt_fmtgate import verify_tab_references
                    from .hwpx_rt_tables import verify_table_widths
                    from .hwpx_rt_charts import verify_chart_references
                else:
                    from hwpx_rt_fmtgate import verify_tab_references
                    from hwpx_rt_tables import verify_table_widths
                    from hwpx_rt_charts import verify_chart_references
                if header is not None:
                    for message in verify_tab_references(z, trees):
                        issue("header_id_references", message)
                section_trees = {n: trees[n] for n in sections if n in trees}
                for message in verify_chart_references(z, section_trees):
                    issue("bindata_parity", message)
                result["compatibility_notes"].extend(verify_table_widths(z, section_trees)[:20])
    except (OSError, BadZipFile, ValueError, TimeoutError, RuntimeError, EOFError,
            NotImplementedError, zlib.error, lzma.LZMAError, struct.error, OverflowError) as e:
        issue("encryption_check" if isinstance(e, RuntimeError) and "password" in str(e).lower() else "xml_wellformed_and_namespaces", "Package verification stopped: " + str(e))
        return result

    if source_docx is not None:
        checks["source_docx_semantics"] = False
        try:
            comparison = _semantic_compare(path, source_docx, skipped_image_parts=skipped_image_parts)
            result["semantic_comparison"] = comparison
            if comparison["equal"]:
                checks["source_docx_semantics"] = True
            else:
                issue("source_docx_semantics", comparison.get("first_difference", "Story contents differ"))
        except Exception as e:
            issue("source_docx_semantics", "Semantic comparison failed: " + str(e))
    result["ok"] = all(checks.values())
    return result


def _semantic_compare(hwpx_path, docx_path, *, skipped_image_parts=()):
    """Compare ordered stories, paragraph content and table ownership.

    DOCX input is projected through its package reader; HWPX is traversed
    independently.  The projection retains spaces, tabs, line breaks, PAGE
    fields, note content, image bytes, cell addresses/spans and nested blocks.
    Paragraphs split at page/column breaks are matched to the original paragraph.
    """
    import io
    import json
    from PIL import Image
    try:
        from .docx_source import read_docx, q as wq, val as wval
    except ImportError:
        from docx_source import read_docx, q as wq, val as wval

    source = read_docx(docx_path)
    budget = ConversionBudget(BudgetLimits())
    table_counts = [0, 0]
    active_notes = set()

    def on(element):
        return element is not None and str(wval(element, default="1")).lower() not in ("0", "false", "off", "no")

    def number(element, key="val", default=0):
        value = wval(element, key, str(default))
        try:
            return int(value)
        except (ValueError, TypeError) as exc:
            raise ValueError("Invalid DOCX table property: " + str(value)) from exc

    def add(tokens, kind, value=None):
        if kind == "text":
            if not value:
                return
            if tokens and tokens[-1][0] == "text":
                tokens[-1] = ("text", tokens[-1][1] + value)
                return
        tokens.append((kind, value))

    def digest(data):
        return hashlib.sha256(data).hexdigest()

    def pixels(data):
        # Compare decoded RGBA pixels independently of the writer's encoder.
        with Image.open(io.BytesIO(data)) as image:
            image.load()
            with image.convert('RGBA') as rgba:
                value = hashlib.sha256(('%dx%d:' % rgba.size).encode('ascii'))
                value.update(rgba.tobytes())
                return value.hexdigest()

    skipped_image_parts = set(skipped_image_parts)
    skipped_verified = set()

    def source_p(block):
        ppr = block.get("pPr")
        before = ppr.find(wq("w:pageBreakBefore")) if ppr is not None else None
        pieces = [["page" if on(before) else None, []]]
        for run in block.get("runs", []):
            for item in run.get("items", []):
                budget.check()
                kind = item.get("kind")
                value = item.get("value")
                if kind == "text":
                    add(pieces[-1][1], "text", item.get("text", ""))
                elif kind == "tab":
                    add(pieces[-1][1], "tab")
                elif kind == "br" and value in ("page", "column"):
                    pieces.append([value, []])
                elif kind == "br" and value in (None, "textWrapping"):
                    add(pieces[-1][1], "lineBreak")
                elif kind == "page":
                    add(pieces[-1][1], "PAGE")
                elif kind in ("footnote", "endnote"):
                    ident = str(item.get("id"))
                    notes = source.get(kind + "s", {})
                    if ident not in notes:
                        raise ValueError("Missing DOCX %s %s" % (kind, ident))
                    key = (kind, ident)
                    if key in active_notes:
                        raise ValueError("Cyclic DOCX note reference: %s %s" % key)
                    active_notes.add(key)
                    try:
                        note_blocks = source_blocks(notes[ident])
                    finally:
                        active_notes.remove(key)
                    add(pieces[-1][1], kind, (ident, note_blocks))
                elif kind == "image":
                    part = item.get("part")
                    if part not in source["media"]:
                        raise ValueError("Missing DOCX image: " + str(part))
                    data = source["media"][part]
                    if part in skipped_image_parts:
                        vector = (Path(part).suffix.lower() in ('.emf', '.wmf') or
                                  data.startswith(b'\xd7\xcd\xc6\x9a') or
                                  data.startswith((b'\x01\x00\x09\x00', b'\x02\x00\x09\x00')) or
                                  (len(data) >= 44 and data[40:44] == b' EMF'))
                        if not vector:
                            raise ValueError('Only unsupported vector images may be skipped: ' + str(part))
                        try:
                            pixels(data)
                        except (OSError, ValueError, SyntaxError):
                            skipped_verified.add(part)
                            continue
                        raise ValueError('Skipped vector image is rasterizable: ' + str(part))
                    direct = data.startswith((b'\x89PNG\r\n\x1a\n', b'\xff\xd8\xff'))
                    add(pieces[-1][1], "image", {"bytes" if direct else "pixels": digest(data) if direct else pixels(data)})
                else:
                    raise ValueError("Unsupported DOCX semantic run item: " + str(kind))
        return {"kind": "p", "pieces": pieces}

    def source_table(table):
        table_counts[0] += 1
        rows = table.get("rows", [])
        widths = list(table.get("grid", []))
        if not rows:
            raise ValueError("DOCX table has no rows")
        if not widths or any(int(x) <= 0 for x in widths):
            # Reconstruct a missing grid only when all boundaries are fixed by
            # independent dxa cell-width constraints.
            count = max((number(r.get("trPr").find(wq("w:gridBefore"))) if r.get("trPr") is not None else 0)
                        + sum(max(1, number(c.get("tcPr").find(wq("w:gridSpan")), default=1)) if c.get("tcPr") is not None else 1 for c in r.get("cells", []))
                        + (number(r.get("trPr").find(wq("w:gridAfter"))) if r.get("trPr") is not None else 0) for r in rows)
            count = max(count, len(widths))
            if count <= 0 or len(rows) * count > MAX_TABLE_SLOTS:
                raise ValueError("Invalid or oversized DOCX table grid")
            edges = [[] for _ in range(count + 1)]
            def edge(a, b, width):
                if width > 0 and 0 <= a < b <= count:
                    edges[a].append((b, width)); edges[b].append((a, -width))
            for index, width in enumerate(widths):
                edge(index, index + 1, int(width))
            for row in rows:
                rp = row.get("trPr")
                col = number(rp.find(wq("w:gridBefore"))) if rp is not None else 0
                for cell in row.get("cells", []):
                    cp = cell.get("tcPr")
                    span = number(cp.find(wq("w:gridSpan")), default=1) if cp is not None else 1
                    width = cp.find(wq("w:tcW")) if cp is not None else None
                    if width is not None and wval(width, "type", "dxa") == "dxa":
                        edge(col, col + span, number(width, "w"))
                    col += span
            positions, todo = {0: 0}, [0]
            while todo:
                start = todo.pop()
                for end, delta in edges[start]:
                    expected = positions[start] + delta
                    if end in positions and positions[end] != expected:
                        raise ValueError("Inconsistent DOCX table widths")
                    if end not in positions:
                        positions[end] = expected; todo.append(end)
            if not count or len(positions) != count + 1:
                raise ValueError("Underdetermined DOCX table grid")
            widths = [positions[i + 1] - positions[i] for i in range(count)]
        widths = [int(x) for x in widths]
        if any(x <= 0 for x in widths) or len(rows) * len(widths) > MAX_TABLE_SLOTS:
            raise ValueError("Invalid or oversized DOCX table grid")
        owners, active = [], {}
        heights = []
        for ri, row in enumerate(rows):
            budget.check()
            rp = row.get("trPr")
            height = rp.find(wq("w:trHeight")) if rp is not None else None
            heights.append(number(height) * 5 if height is not None else None)
            col = number(rp.find(wq("w:gridBefore"))) if rp is not None else 0
            if col < 0 or col > len(widths):
                raise ValueError("Invalid DOCX gridBefore")
            if col:
                owners.append({"r": ri, "c": 0, "rs": 1, "cs": col,
                               "width": sum(widths[:col]) * 5, "blocks": []})
            current = {}
            for cell in row.get("cells", []):
                cp = cell.get("tcPr")
                span = number(cp.find(wq("w:gridSpan")), default=1) if cp is not None else 1
                merge = cp.find(wq("w:vMerge")) if cp is not None else None
                vm = wval(merge, default="continue") if merge is not None else None
                if span <= 0 or col < 0 or col + span > len(widths):
                    raise ValueError("Invalid DOCX cell span")
                if vm == "continue":
                    owner = active.get((col, span))
                    if owner is None:
                        raise ValueError("Invalid DOCX vertical merge continuation")
                    continuation = source_blocks(cell.get("blocks", []))
                    if any(b["kind"] != "p" or any(piece[0] or piece[1] for piece in b["pieces"]) for b in continuation):
                        raise ValueError("Nonempty DOCX vertical merge continuation")
                    owner["rs"] += 1; current[(col, span)] = owner
                elif vm in (None, "restart"):
                    owner = {"r": ri, "c": col, "rs": 1, "cs": span,
                             "width": sum(widths[col:col + span]) * 5,
                             "blocks": source_blocks(cell.get("blocks", []))}
                    owners.append(owner)
                    if vm == "restart":
                        current[(col, span)] = owner
                else:
                    raise ValueError("Invalid DOCX vertical merge value")
                col += span
            after = number(rp.find(wq("w:gridAfter"))) if rp is not None else 0
            if col + after != len(widths) or col < 0 or after < 0:
                raise ValueError("DOCX table row does not cover its grid")
            if after:
                owners.append({"r": ri, "c": col, "rs": 1, "cs": after,
                               "width": sum(widths[col:col + after]) * 5, "blocks": []})
            active = current
        for owner in owners:
            relevant = heights[owner["r"]:owner["r"] + owner["rs"]]
            owner["height"] = sum(relevant) if all(v is not None for v in relevant) else None
        return {"kind": "table", "rows": len(rows), "cols": len(widths), "cells": owners}

    def source_blocks(blocks):
        out = []
        for block in blocks:
            budget.check()
            if block.get("kind") == "p":
                out.append(source_p(block))
            elif block.get("kind") == "tbl":
                out.append(source_table(block))
            else:
                raise ValueError("Unsupported DOCX semantic block: " + str(block.get("kind")))
        return out

    with ZipFile(hwpx_path) as z:
        budget.zip_directory(z)
        budget.xml_parts(z)
        names = set(z.namelist())
        if len(names) != len(z.infolist()):
            raise ValueError("Duplicate HWPX ZIP names")
        parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
        def xml(name):
            info = z.getinfo(name)
            if info.file_size > MAX_XML_BYTES:
                raise ValueError("HWPX semantic XML byte budget exceeded")
            node = etree.fromstring(z.read(name), parser)
            if node.getroottree().docinfo.doctype or any(isinstance(e, etree._Entity) for e in node.iter()):
                raise ValueError("DTD or entity in HWPX semantic input")
            return node
        hpf = xml("Contents/content.hpf")
        manifest, spine = hpf.find(_q(OPF, "manifest")), hpf.find(_q(OPF, "spine"))
        if manifest is None or spine is None:
            raise ValueError("HWPX manifest or spine missing")
        items = {e.get("id"): _resolve(e.get("href"), names) for e in manifest.findall(_q(OPF, "item"))}
        section_paths = [items.get(e.get("idref")) for e in spine.findall(_q(OPF, "itemref"))]
        section_paths = [p for p in section_paths if p and SECTION.fullmatch(p)]
        if not section_paths:
            raise ValueError("HWPX has no body sections")
        media = {}
        for ident, name in items.items():
            if name and name.startswith("BinData/"):
                budget.check()
                data = z.read(name)
                media[ident] = {"bytes": digest(data), "name": name}
                del data

        def hwp_text(node, tokens):
            add(tokens, "text", node.text or "")
            for child in node:
                if child.tag == _q(HP, "tab"):
                    add(tokens, "tab")
                elif child.tag == _q(HP, "lineBreak"):
                    add(tokens, "lineBreak")
                else:
                    raise ValueError("Unsupported HWPX text child: " + str(child.tag))
                add(tokens, "text", child.tail or "")

        def hwp_control(ctrl, tokens):
            for node in ctrl:
                if node.tag in (_q(HP, "colPr"), _q(HP, "header"), _q(HP, "footer")):
                    continue
                if node.tag == _q(HP, "autoNum") and node.get("numType") == "PAGE":
                    add(tokens, "PAGE")
                elif node.tag in (_q(HP, "footNote"), _q(HP, "endNote")):
                    sub = node.find(_q(HP, "subList"))
                    if sub is None:
                        raise ValueError("HWPX note lacks subList")
                    kind = "footnote" if node.tag == _q(HP, "footNote") else "endnote"
                    add(tokens, kind, (str(node.get("number")), hwp_blocks(sub)))
                else:
                    raise ValueError("Unsupported HWPX semantic control: " + str(node.tag))

        def hwp_table(node):
            table_counts[1] += 1
            try:
                rows, cols = int(node.get("rowCnt")), int(node.get("colCnt"))
            except (TypeError, ValueError) as exc:
                raise ValueError("Invalid HWPX table size") from exc
            if rows <= 0 or cols <= 0 or rows * cols > MAX_TABLE_SLOTS:
                raise ValueError("Invalid or oversized HWPX table")
            cells = []
            for row in node.findall(_q(HP, "tr")):
                for cell in row.findall(_q(HP, "tc")):
                    budget.check()
                    addr, span, size = (cell.find(_q(HP, name)) for name in ("cellAddr", "cellSpan", "cellSz"))
                    sub = cell.find(_q(HP, "subList"))
                    if any(x is None for x in (addr, span, size, sub)):
                        raise ValueError("Incomplete HWPX table cell")
                    cells.append({"r": int(addr.get("rowAddr")), "c": int(addr.get("colAddr")),
                                  "rs": int(span.get("rowSpan")), "cs": int(span.get("colSpan")),
                                  "width": int(size.get("width")), "height": int(size.get("height")),
                                  "blocks": hwp_blocks(sub)})
            return {"kind": "table", "rows": rows, "cols": cols, "cells": cells}

        def hwp_p(node):
            tokens, tables = [], []
            page, column = node.get("pageBreak", "0") == "1", node.get("columnBreak", "0") == "1"
            if page and column:
                raise ValueError("HWPX paragraph has simultaneous page and column breaks")
            if any(child.tag not in (_q(HP, "run"), _q(HP, "linesegarray")) for child in node):
                raise ValueError("Unsupported HWPX paragraph content")
            for run in node.findall(_q(HP, "run")):
                for child in run:
                    budget.check()
                    if child.tag == _q(HP, "t"):
                        hwp_text(child, tokens)
                    elif child.tag == _q(HP, "ctrl"):
                        hwp_control(child, tokens)
                    elif child.tag == _q(HP, "pic"):
                        image = child.find(_q("http://www.hancom.co.kr/hwpml/2011/core", "img"))
                        ident = image.get("binaryItemIDRef") if image is not None else None
                        if ident not in media:
                            raise ValueError("Missing HWPX image reference")
                        add(tokens, "image", {"bytes": media[ident]["bytes"], "id": ident})
                    elif child.tag == _q(HP, "tbl"):
                        tables.append(hwp_table(child))
                    elif child.tag != _q(HP, "secPr"):
                        raise ValueError("Unsupported HWPX run content: " + str(child.tag))
            if tables:
                if tokens or len(tables) != 1 or page or column:
                    raise ValueError("HWPX mixed-content table paragraph is not comparable")
                return tables[0]
            return {"kind": "p", "pieces": [["page" if page else "column" if column else None, tokens]]}

        def hwp_blocks(parent):
            if any(node.tag != _q(HP, "p") for node in parent):
                raise ValueError("Unsupported HWPX story block")
            return [hwp_p(node) for node in parent]

        def stories(root):
            result = {"headers": {}, "footers": {}}
            for p in root.findall(_q(HP, "p")):
                for run in p.findall(_q(HP, "run")):
                    for ctrl in run.findall(_q(HP, "ctrl")):
                        for node in ctrl:
                            if node.tag not in (_q(HP, "header"), _q(HP, "footer")):
                                continue
                            kind = "headers" if node.tag == _q(HP, "header") else "footers"
                            typ = {"BOTH": "default", "EVEN_PAGE": "even", "ODD_PAGE": "odd"}.get(node.get("applyPageType"))
                            sub = node.find(_q(HP, "subList"))
                            if typ is None or typ in result[kind] or sub is None:
                                raise ValueError("Unsupported or duplicate HWPX header/footer story")
                            result[kind][typ] = hwp_blocks(sub)
            visibility = root.find(".//" + _q(HP, "secPr") + "/" + _q(HP, "visibility"))
            result["first_hidden"] = {kind: visibility is not None and visibility.get("hideFirst" + kind[:-1].capitalize(), "0").lower() in ("1", "true") for kind in ("headers", "footers")}
            for kind in ("headers", "footers"):
                mapping = result[kind]
                default = mapping.get("odd", mapping.get("default", []))
                even = mapping.get("even", mapping.get("default", []))
                result[kind] = {"default": default, "even": even}
            return result

        roots = [xml(p) for p in section_paths]
        actual = [{"blocks": hwp_blocks(root), **stories(root)} for root in roots]
        expected = []
        for section in source["sections"]:
            sect = section.get("sectPr")
            title = sect.find(wq("w:titlePg")) if sect is not None else None
            title_enabled = title is not None and str(wval(title, default="1")).lower() not in ("0", "false", "off", "no")
            row = {"blocks": source_blocks(section.get("blocks", [])), "headers": {}, "footers": {},
                   "first_hidden": {}, "first_stories": {}, "title_enabled": title_enabled,
                   "even_and_odd_headers": section.get("even_and_odd_headers", False)}
            for kind in ("headers", "footers"):
                mapping = section.get(kind, {})
                for typ in ("default", "even"):
                    part = mapping.get(typ if typ != "even" or section.get("even_and_odd_headers") else "default")
                    if not part:
                        row[kind][typ] = []
                        continue
                    if part not in source["stories"]:
                        raise ValueError("Missing DOCX story " + str(part))
                    row[kind][typ] = source_blocks(source["stories"][part])
                if title_enabled:
                    part = mapping.get("first")
                    if part and part not in source["stories"]:
                        raise ValueError("Missing DOCX story " + str(part))
                    first_blocks = source_blocks(source["stories"][part]) if part else []
                    row["first_stories"][kind] = first_blocks
                    row["first_hidden"][kind] = not any(b.get("kind") != "p" or any(piece[0] or piece[1] for piece in b["pieces"]) for b in first_blocks)
                else:
                    row["first_hidden"][kind] = False
            expected.append(row)

    differences = []
    lossy_features = []
    def fail(path, message):
        if len(differences) < 20:
            differences.append(path + ": " + message)

    pixel_cache = {}
    def hwpx_pixels(ident):
        if ident not in pixel_cache:
            with ZipFile(hwpx_path) as package:
                pixel_cache[ident] = pixels(package.read(media[ident]['name']))
        return pixel_cache[ident]

    def compare_tokens(a, b, path):
        if len(a) != len(b):
            fail(path, "content token count differs (%d vs %d)" % (len(a), len(b)))
        for i, (x, y) in enumerate(zip(a, b)):
            p = "%s/token[%d]" % (path, i)
            if x[0] != y[0]:
                fail(p, "token types differ (%s vs %s)" % (x[0], y[0]))
            elif x[0] in ("footnote", "endnote"):
                if x[1][0] != y[1][0]:
                    fail(p, "note reference IDs differ")
                compare_blocks(x[1][1], y[1][1], p + "/note")
            elif x[0] == 'image':
                if 'bytes' in x[1]:
                    if x[1]['bytes'] != y[1]['bytes']:
                        fail(p, 'image bytes differ')
                elif x[1]['pixels'] != hwpx_pixels(y[1]['id']):
                    fail(p, 'decoded image pixels differ')
            elif x[1] != y[1]:
                fail(p, "content differs")

    def compare_table(a, b, path):
        if (a["rows"], a["cols"]) != (b["rows"], b["cols"]):
            fail(path, "table dimensions differ")
        ac = {(c["r"], c["c"]): c for c in a["cells"]}
        bc = {(c["r"], c["c"]): c for c in b["cells"]}
        if len(ac) != len(a["cells"]) or len(bc) != len(b["cells"]) or set(ac) != set(bc):
            fail(path, "table cell origins differ")
        for addr in sorted(ac.keys() & bc.keys()):
            x, y = ac[addr], bc[addr]
            cp = "%s/cell[%d,%d]" % (path, *addr)
            for key in ("rs", "cs", "width", "height"):
                if x[key] is not None and x[key] != y[key]:
                    fail(cp, "%s differs (%s vs %s)" % (key, x[key], y[key]))
            compare_blocks(x["blocks"], y["blocks"], cp)

    def empty_p(block):
        return block.get("kind") == "p" and block.get("pieces") == [[None, []]]

    def compare_blocks(a, b, path, section=False):
        # A section starting with a table gets a structural first paragraph for
        # secPr; a truly empty story likewise gets a mandatory empty paragraph.
        if section and a and a[0]["kind"] == "table" and b and empty_p(b[0]):
            b = b[1:]
        if not a and len(b) == 1 and empty_p(b[0]):
            b = []
        j = 0
        for i, block in enumerate(a):
            p = "%s/block[%d]" % (path, i)
            if block["kind"] == "table":
                if j >= len(b) or b[j]["kind"] != "table":
                    fail(p, "table missing or out of order")
                else:
                    compare_table(block, b[j], p)
                j += 1
            else:
                for part, (br, tokens) in enumerate(block["pieces"]):
                    if j >= len(b) or b[j]["kind"] != "p":
                        fail(p, "paragraph or split segment missing")
                        j += 1
                        continue
                    actual_break, actual_tokens = b[j]["pieces"][0]
                    if br != actual_break:
                        fail(p + "/segment[%d]" % part, "page or column break differs")
                    compare_tokens(tokens, actual_tokens, p + "/segment[%d]" % part)
                    j += 1
        if j != len(b):
            fail(path, "extra or missing blocks (%d source segments, %d HWPX blocks)" % (j, len(b)))

    if len(expected) != len(actual):
        fail("sections", "section count differs (%d vs %d)" % (len(expected), len(actual)))
    for i, (src, dst) in enumerate(zip(expected, actual)):
        prefix = "section[%d]" % i
        compare_blocks(src["blocks"], dst["blocks"], prefix + "/body", section=True)
        for kind in ("headers", "footers"):
            if src["first_hidden"][kind] != dst["first_hidden"][kind]:
                fail(prefix + "/" + kind, "first-page visibility differs")
            if set(src[kind]) != set(dst[kind]):
                fail(prefix + "/" + kind, "story types differ")
            for typ in sorted(src[kind].keys() & dst[kind].keys()):
                compare_blocks(src[kind][typ], dst[kind][typ], prefix + "/" + kind + "/" + typ)
            if src["title_enabled"]:
                first = src["first_stories"][kind]
                if all(empty_p(block) for block in first):
                    first = []
                regular = [] if dst["first_hidden"][kind] else dst[kind]["default"]
                # HWPX cannot encode a distinct nonempty first-page story.
                # Continue checking both regular stories independently and
                # disclose that first-page content is outside this projection.
                source_default = src[kind]["default"]
                source_even = src[kind]["even"]
                if first and (first != source_default or
                              (src["even_and_odd_headers"] and first != source_even)):
                    lossy_features.append(prefix + "/" + kind + "/distinct_first_page_story")
                else:
                    compare_blocks(first, regular, prefix + "/" + kind + "/first")
                    if src["even_and_odd_headers"] and not dst["first_hidden"][kind]:
                        compare_blocks(first, dst[kind]["even"], prefix + "/" + kind + "/first-even")

    def projection_hash(value):
        return digest(json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8"))
    if skipped_image_parts != skipped_verified:
        fail('images', 'Skipped image list contains unverified or unused parts')
    equal = not differences
    return {"scope": "section bodies and per-section header/footer stories, notes, PAGE fields, images and table cells (subject to lossy_features)",
            "lossy_features": lossy_features,
            "source_degradations": [d for d in source.get("diagnostics", [])
                                    if d.get("kind") in ("degraded_word_feature", "unsupported_word_object_skipped")],
            "equal": equal, "text_equal": equal and not lossy_features,
            "full_text_fidelity": equal and not lossy_features and not any(
                d.get("kind") in ("degraded_word_feature", "unsupported_word_object_skipped")
                for d in source.get("diagnostics", [])),
            "table_count_equal": table_counts[0] == table_counts[1],
            "docx_table_count": table_counts[0], "hwpx_table_count": table_counts[1],
            "docx_projection_sha256": projection_hash(expected), "hwpx_projection_sha256": projection_hash(actual),
            "first_difference": differences[0] if differences else None, "differences": differences,
            "skipped_image_parts": sorted(skipped_verified)}


