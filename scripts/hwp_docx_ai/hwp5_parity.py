"""Compare source HWP records with the final OOXML stories and embedded media."""
from collections import Counter, defaultdict
from hashlib import sha256
from pathlib import PurePosixPath
from zipfile import ZipFile
import posixpath
import re

from . import hwp5_records as hw
from .docx_source import is_table_clearance
from .pua_map import PUA, hwp5_pua_font, translate_control, translate_pua
from .hwp5_ole import extract_preview, image_stream
from .hwp5_ooxml import NUMFORMAT
from .hwpx_xml import NS, q, xml

STORIES = {"head": "header", "secd": "header", "foot": "footer", "fn  ": "footnote", "en  ": "endnote"}


def _number_label(definition, level):
    """Translate the HWP numbering placeholders without resolving their counters."""
    text = definition["template"].replace("^10", "%1" if level >= 9 else "%9")
    text = re.sub(r"\^([1-9])", r"%\1", text)
    last = 1 if level >= 9 else level + 1
    path = ".".join(f"%{n}" for n in range(1, last + 1))
    text = text.replace("^n", path).replace("^N", path + ".") or f"%{last}"
    # A private glyph can require a renderer-dependent fallback.
    return None if any(0xe000 <= ord(c) <= 0xf8ff or ord(c) >= 0xf0000 for c in text) else text


def _number_mismatch(source, ref, definition, instances, owners):
    if not definition or "number" not in source:
        return "number_definition_missing"
    key, expected_start, fmt, label = source["number"]
    if ref[1] != str(0 if source["level"] >= 9 else source["level"]):
        return "number_level_mismatch"
    if definition[0] != fmt:
        return "number_format_mismatch"
    if label is not None and definition[1] != label:
        return "number_label_mismatch"
    if definition[2] != expected_start:
        return "number_start_mismatch"
    # IDs can be freely reassigned, but an instance must remain a single
    # counter sequence, including restarts at the same original start value.
    if instances.setdefault(key, ref[0]) != ref[0] or owners.setdefault(ref[0], key) != key:
        return "number_sequence_mismatch"
    return None


def _plain_story_text(root):
    """Read literal header/footer text, apart from the generated PAGE paragraph."""
    parts = []
    for child in root:
        if child.tag == q("w:p") and child.getnext() is None:
            instructions = [f.get(q("w:instr"), "") for f in child.iter(q("w:fldSimple"))]
            instructions.append("".join(f.text or "" for f in child.iter(q("w:instrText"))))
            if any(code.strip().upper().split()[:1] == ["PAGE"] for code in instructions):
                continue
        for item in child.iter(q("w:t"), q("w:tab"), q("w:br")):
            if item.tag == q("w:t"):
                parts.append(item.text or "")
            elif item.tag == q("w:tab") and item.getparent().tag == q("w:r"):
                parts.append("\t")
            elif item.tag == q("w:br") and item.get(q("w:type")) in (None, "textWrapping"):
                parts.append("\n")
    return "".join(parts)


def verify_source(source, docx, counts, grid):
    texts = defaultdict(list)
    cells = []
    notes = Counter()
    media = Counter()
    source_image_order = defaultdict(list)
    target_image_order = defaultdict(list)
    source_table_order = defaultdict(list)
    target_table_order = defaultdict(list)
    background_hashes = Counter()
    inventory = Counter()
    unresolved_bullet_refs = []
    source_paragraphs = defaultdict(list)
    story_controls = Counter()
    complex_stories = set()
    file = hw.HwpFile(source)
    try:
        restart = None
        sequences = {}
        def begin_list(paragraph):
            nonlocal restart
            kind, raw, level = paragraph["heading"], paragraph["raw_ref"], paragraph["level"]
            if kind == 2 and 0 < raw < len(file.info.nums) and level < len(file.info.nums[raw]):
                key = (raw, level >= 9)
                serial, at, start = sequences.get(key, (0, None, None))
                if restart is not None:
                    serial, at, start = serial + 1, level, restart
                    sequences[key] = serial, at, start
                definition = file.info.nums[raw][level]
                paragraph["number"] = ((key, serial), start if at == level else definition["start"],
                                       NUMFORMAT[min(definition["fmt"], len(NUMFORMAT)-1)],
                                       _number_label(definition, level))
                restart = None
            elif kind == 1 or (kind == 3 and 0 < raw < len(file.info.bullets)):
                restart = None

        def visit(node, story="body", depth=0, width=7200, cs=0):
            nonlocal restart
            if node.tag == 0x47:
                if story in ("header", "footer"):
                    complex_stories.add(story)
                story = STORIES.get(node.id, story)
                if node.id in ("head", "foot"):
                    story_controls[story] += 1
                if node.id in ("fn  ", "en  "):
                    notes[story] += 1
                if node.id == "atno":
                    number, _, prefix, suffix = hw.read("4H", node.data, 8)
                    kind = hw.u32(node.data, 4) & 15
                    texts[story].append(translate_pua((chr(prefix) if prefix else "") + (str(number) if kind in (0,3,4,5) else "") + (chr(suffix) if suffix else "")))
                if node.id in ("tdut", "tcps"):
                    text, pos = hw.bstr(node.data, 4)
                    texts[story].append(translate_control(text,node.id))
                    if node.id == "tdut":
                        annotation = hw.bstr(node.data, pos)[0]
                        if annotation:
                            texts[story].append(translate_control(annotation,"tdut"))
                if node.id == "form":
                    label = hw.form_control_text(node)
                    if label:
                        texts[story].append(translate_pua(label))
                if node.id == "gso ":
                    width = hw.u32(node.data, 16) or width
                    # A picture/textbox caption is stored before SHAPE_COMPONENT
                    # even when its source side is explicitly below the object.
                    from .hwp5_tables import list_groups
                    bottom={p.index for header,paras in list_groups(node) if hw.u32(header.data,8)&3==3 for p in paras}
                    if bottom:
                        for child in sorted(node.children,key=lambda c:c.index in bottom):
                            visit(child,story,depth,width)
                        return
                if node.id == "tbl ":
                    start = next(c.index for c in node.children if c.tag == 0x4d)
                    spans = []
                    for child in node.children:
                        if child.tag == 0x48 and child.index > start:
                            col, row, cs, rs = hw.read("4H", child.data, 8)
                            spans.append((row, col, rs, cs))
                    table_record = next(c for c in node.children if c.index == start)
                    rows = hw.u16(table_record.data, 4)
                    at = 20 + 2 * rows
                    default_fill = hw.u16(table_record.data, at - 2)
                    zones = [hw.read("5H", table_record.data, at+2+i*10)
                             for i in range(hw.u16(table_record.data, at))] if len(table_record.data)>=at+2 else []
                    for cell in node.children:
                        if cell.tag != 0x48 or cell.index <= start:
                            continue
                        col,row,_,_,width_cell,_ = hw.read("4H2I",cell.data,8)
                        fid = hw.u16(cell.data,32) or next((z[-1] for z in reversed(zones)
                                   if z[0]<=col<=z[2] and z[1]<=row<=z[3]),default_fill)
                        fill = file.info.borders[fid] if 0<fid<len(file.info.borders) else {}
                        if not fill or "image" not in fill:
                            continue
                        _,bright,contrast,effect,bid = fill["image"]
                        data,ext = file.binary(bid)
                        if data is None:
                            inventory["missing_source_images"] += 1
                            continue
                        from .hwp5_shapes import background_stream
                        stream = background_stream(data,ext,width_cell,bright,contrast,effect)
                        signature = sha256(stream.getvalue()).hexdigest()
                        background_hashes[signature] += 1
                        media[signature] += 1
                        inventory["cell_backgrounds"] += 1
                    cells.append((depth, tuple(sorted(spans))))
                    source_table_order[story].append(cells[-1])
                    depth += 1
                    # Caption LIST_HEADERs precede TABLE on disk regardless of
                    # their displayed side. Visit each group once in reading order.
                    from .hwp5_tables import list_groups
                    groups = list_groups(node)
                    bottom = {p.index for header, paragraphs in groups
                              if header.index < start and hw.u32(header.data, 8) & 3 == 3
                              for p in paragraphs}
                    if bottom:
                        for child in node.children:
                            if child.index not in bottom:
                                visit(child, story, depth, width)
                        for child in node.children:
                            if child.index in bottom:
                                visit(child, story, depth, width)
                        return
            if node.tag == 0x42:
                para_id = hw.u16(node.data, 8)
                para = file.info.paras[para_id] if para_id < len(file.info.paras) else {}
                heading = para.get("heading", 0)
                marker = None
                if heading == 3 and 0 < para["num"] < len(file.info.bullets):
                    bullet = file.info.bullets[para["num"]]
                    marker = translate_pua(bullet["glyph"], hwp5_pua_font(file.info, bullet["cs"]))
                    # Untranslated private glyphs require renderer/font evidence.
                    if any(0xe000 <= ord(ch) <= 0xf8ff or ord(ch) >= 0xf0000 for ch in marker):
                        marker = None
                source_paragraphs[story].append({
                    "token_index": len(texts[story]), "heading": heading,
                    "raw_ref": para.get("num", 0), "level": para.get("level", 0),
                    "marker": marker, "location": f"Section{section_index}@{node.index}",
                })
                if para_id < len(file.info.paras):
                    if para["heading"] == 3 and para["num"] == 0:
                        unresolved_bullet_refs.append({
                            "code": "unresolved_bullet_ref_zero", "para_shape_id": para_id,
                            "head_type": para["heading"], "raw_ref": para["num"],
                            "location": f"Section{section_index}@{node.index}", "story": story,
                        })
                    elif para["heading"]:
                        # Keep every other list reference in the strict count, even
                        # malformed or absent definitions, so those cannot pass silently.
                        inventory["list_paragraphs"] += 1
                paragraph = source_paragraphs[story][-1]
                pending = bool(heading)
                for kind, value, shape in hw.layout_tokens(node,heading,body=story=="body" and not depth):
                    # A restart before the first text applies here, one after
                    # the text applies to the next list. Page resets are separate.
                    if pending and kind in ("text", "tab", "break"):
                        begin_list(paragraph)
                        pending = False
                    if kind in ("ctrl", "unanchored"):
                        if value.id == "nwno" and story == "body" and not depth and (hw.u32(value.data, 4) & 15) > 5:
                            restart = hw.u16(value.data, 8)
                        visit(value, story, depth, width, shape)
                    elif kind in ("text", "tab", "break"):
                        texts[story].append(translate_pua(value,hwp5_pua_font(file.info,shape)) if kind == "text" else "\t" if kind == "tab" else "\n")
                if pending:
                    begin_list(paragraph)
                return
            if node.tag in (0x54, 0x55):
                ole = node.tag == 0x54
                inventory["ole_records" if ole else "picture_records"] += 1
                bid = hw.u16(node.data, 12 if ole else 71)
                data, ext = file.binary(bid)
                if data is None:
                    inventory["missing_source_images"] += 1
                else:
                    if ole:
                        width = hw.read("i", node.data, 4)[0] or width
                        stream, _, _ = extract_preview(data, width)
                    else:
                        stream = image_stream(data, ext, width)
                    signature = sha256(stream.getvalue()).hexdigest()
                    media[signature] += 1
                    source_image_order[story].append(signature)
            if node.tag == 0x5f:
                inventory["charts"] += 1
            for child in node.children:
                visit(child, story, depth, width)

        for section_index, section in enumerate(file.sections):
            visit(hw.tree(file.stream(section)))
    finally:
        file.ole.close()
    plain_stories = {story: [] for story, count in story_controls.items()
                     if count == 1 and story not in complex_stories and len(source_paragraphs[story]) == 1
                     and not source_paragraphs[story][0]["heading"] and texts[story]}
    output = defaultdict(list)
    relationships = Counter()
    target_backgrounds = Counter()
    note_ids = defaultdict(list)
    anchors = defaultdict(list)
    list_refs = []
    target_paragraphs = defaultdict(list)
    with ZipFile(docx) as archive:
        for name in sorted(archive.namelist()):
            match = re.fullmatch(r"word/(document|header\d+|footer\d+|footnotes|endnotes)\.xml", name)
            if not match:
                continue
            story = re.sub(r"\d+", "", match[1]).removesuffix("s")
            if story == "document":
                story = "body"
            root = xml(archive.read(name))
            if story in plain_stories:
                literal = _plain_story_text(root)
                if literal:  # unused first/even slots can be empty
                    plain_stories[story].append(literal)
            targets = {}
            relpart = f"word/_rels/{PurePosixPath(name).name}.rels"
            if relpart in archive.namelist():
                targets = {r.get("Id"): posixpath.normpath(posixpath.join("word", r.get("Target"))).lstrip("/") for r in xml(archive.read(relpart))}
            for element in root.iter():
                if element.tag == q("w:p"):
                    numpr = element.find(q("w:pPr") + "/" + q("w:numPr"))
                    ref = None
                    if numpr is not None:
                        num_id = numpr.find(q("w:numId"))
                        level = numpr.find(q("w:ilvl"))
                        ref = (num_id.get(q("w:val")) if num_id is not None else None,
                               level.get(q("w:val")) if level is not None else None)
                    target_paragraphs[story].append({"token_index": len(output[story]), "ref": ref})
                if element.tag == q("w:t"):
                    output[story].append(element.text or "")
                elif element.tag == q("w:tab") and element.getparent().tag == q("w:r"):
                    output[story].append("\t")
                elif element.tag == q("w:br") and element.get(q("w:type")) in (None, "textWrapping"):
                    p = element.getparent().getparent()
                    if (story != "body" or p is None or p.getparent() is None or p.getparent().tag != q("w:body")
                            or not is_table_clearance(p, p.itersiblings(preceding=True), p.getnext())):
                        output[story].append("\n")
                elif element.tag in (q("a:blip"), q("v:imagedata")):
                    target = targets[element.get(q("r:embed")) or element.get(q("r:id"))]
                    relationships[target] += 1
                    anchor = next((a for a in element.iterancestors() if a.tag==q("wp:anchor")),None)
                    docpr = anchor.find(q("wp:docPr")) if anchor is not None else None
                    in_cell=any(a.tag==q("w:tc") for a in element.iterancestors())
                    legacy_fill=(anchor is not None and in_cell and anchor.get("behindDoc")=="1"
                                 and anchor.get("layoutInCell")=="1" and anchor.find(q("wp:wrapNone")) is not None)
                    if legacy_fill or (docpr is not None and docpr.get("name","").startswith("HWP cell background ")):
                        target_backgrounds[target] += 1
                    else:
                        target_image_order[story].append(target)
                elif element.tag == q("w:tbl"):
                    from .verifier import geometry
                    depth, spans = geometry(element)
                    target_table_order[story].append((depth, tuple(sorted(spans))))
                elif element.tag == q("w:numPr"):
                    list_refs.append((element.find("w:numId", NS).get(q("w:val")), element.find("w:ilvl", NS).get(q("w:val"))))
                for k in ("footnote", "endnote"):
                    if element.tag == q("w:"+k) and element.get(q("w:type"), "normal") == "normal":
                        note_ids[k].append(element.get(q("w:id")))
                    elif element.tag == q("w:"+k+"Reference"):
                        anchors[k].append(element.get(q("w:id")))
        actual_media = Counter()
        hashes = {target: sha256(archive.read(target)).hexdigest() for target in relationships}
        for target, instances in relationships.items():
            actual_media[hashes[target]] += instances
        valid_lists = set()
        list_definition = {}
        if "word/numbering.xml" in archive.namelist():
            numbering = xml(archive.read("word/numbering.xml"))
            abstract = {el.get(q("w:abstractNumId")): {lv.get(q("w:ilvl")): lv for lv in el.findall(q("w:lvl"))}
                        for el in numbering.findall(q("w:abstractNum"))}
            for num in numbering.findall(q("w:num")):
                levels = dict(abstract[num.find(q("w:abstractNumId")).get(q("w:val"))])
                starts = {}
                for override in num.findall(q("w:lvlOverride")):
                    start = override.find(q("w:startOverride"))
                    if start is not None:
                        starts[override.get(q("w:ilvl"))] = start
                    override_level = override.find(q("w:lvl"))
                    if override_level is not None:
                        levels[override.get(q("w:ilvl"))] = override_level
                for level, definition in levels.items():
                    key = (num.get(q("w:numId")), level)
                    valid_lists.add(key)
                    fmt, marker = definition.find(q("w:numFmt")), definition.find(q("w:lvlText"))
                    start = starts.get(level, definition.find(q("w:start")))
                    try:
                        initial = int(start.get(q("w:val"))) if start is not None else 0
                    except (TypeError, ValueError):
                        initial = None
                    list_definition[key] = (fmt.get(q("w:val")) if fmt is not None else None,
                                            marker.get(q("w:val")) if marker is not None else None, initial)
    # In stories with a zero-ref bullet, counts alone can hide a marker moved to
    # that paragraph. Align paragraphs by source/target text-stream position and
    # their order at that position; extra ambiguous paragraphs fail closed.
    mapping_issues = []
    strict_stories = {item["story"] for item in unresolved_bullet_refs}
    numbered = {name for name, paragraphs in source_paragraphs.items()
                if name in ("body", "footnote", "endnote") and any(p["heading"] == 2 for p in paragraphs)}
    instances, owners = {}, {}
    for story in sorted(strict_stories | numbered):
        if "".join(texts[story]) != "".join(output[story]):
            mapping_issues.append({"story": story, "reason": "text_stream_mismatch"})
            continue
        def groups(paragraphs, chunks):
            offsets = [0]
            for chunk in chunks:
                offsets.append(offsets[-1] + len(chunk))
            result = defaultdict(list)
            for paragraph in paragraphs:
                result[offsets[paragraph["token_index"]]].append(paragraph)
            return result
        src_groups = groups(source_paragraphs[story], texts[story])
        dst_groups = groups(target_paragraphs[story], output[story])
        for offset in sorted(src_groups.keys() | dst_groups.keys()):
            src, dst = src_groups[offset], dst_groups[offset]
            if not any(p["heading"] for p in src) and not any(p["ref"] for p in dst):
                continue
            if story not in strict_stories:
                # Word can insert unnumbered host paragraphs at this offset.
                src = [p for p in src if p["heading"]]
                dst = [p for p in dst if p["ref"]]
            if len(src) != len(dst):
                mapping_issues.append({"story": story, "offset": offset, "reason": "ambiguous_paragraph_alignment",
                                       "source_count": len(src), "docx_count": len(dst)})
                continue
            for s, d in zip(src, dst):
                expected = bool(s["heading"]) and not (s["heading"] == 3 and s["raw_ref"] == 0)
                actual_ref = d["ref"]
                reason = None
                if expected != bool(actual_ref):
                    reason = "marker_on_wrong_paragraph"
                elif expected and s["heading"] == 2:
                    reason = _number_mismatch(s, actual_ref, list_definition.get(actual_ref), instances, owners)
                elif expected and s["heading"] == 3:
                    expected_level = str(0 if s["level"] >= 9 else s["level"])
                    definition = list_definition.get(actual_ref)
                    if actual_ref[1] != expected_level:
                        reason = "bullet_level_mismatch"
                    elif definition is None or definition[0] != "bullet":
                        reason = "bullet_format_mismatch"
                    elif s["marker"] is not None and definition[1] != s["marker"]:
                        reason = "bullet_marker_mismatch"
                if reason:
                    mapping_issues.append({"story": story, "offset": offset, "location": s["location"],
                                           "reason": reason, "docx_ref": actual_ref})
    decoded = {s: "".join(v) for s, v in texts.items()}
    actual = {s: "".join(v) for s, v in output.items()}
    checks = {
        "cell_coordinates": Counter(cells) == Counter((d, tuple(sorted(c))) for d, c in grid),
        "body_image_anchor_order": source_image_order["body"] == [hashes[t] for t in target_image_order["body"]],
        "body_table_order": source_table_order["body"] == target_table_order["body"],
        "table_records": len(cells) == counts["tables"],
        "source_image_payloads_and_instances": media == actual_media,
        "cell_background_instances": background_hashes == sum((Counter({hashes[t]:n}) for t,n in target_backgrounds.items()),Counter()),
        "list_paragraphs": inventory["list_paragraphs"] == len(list_refs) and all(ref in valid_lists for ref in list_refs) and not mapping_issues,
        "chart_parts": inventory["charts"] == counts["charts"],
    }
    for k in ("footnote", "endnote"):
        checks[k+"_references"] = len(anchors[k]) == notes[k] and Counter(anchors[k]) == Counter(note_ids[k])
    for story in ("body", "footnote", "endnote"):
        checks["accepted_"+story+"_text"] = decoded.get(story, "") == actual.get(story, "")
    # Word can duplicate headers for first/even-page scopes and add page fields.
    for story in ("header", "footer"):
        checks[story+"_source_characters"] = not (Counter(decoded.get(story, "")) - Counter(actual.get(story, "")))
        if story in plain_stories and decoded.get(story):
            copies = plain_stories[story]
            checks[story+"_text_order"] = bool(copies) and all(s == decoded[story] for s in copies)
    evidence = dict(inventory, source_tables=len(cells), source_images_available=sum(media.values()),
                    docx_image_instances=sum(actual_media.values()), notes=dict(notes),
                    unresolved_bullet_ref_zero_count=len(unresolved_bullet_refs),
                    unresolved_bullet_ref_zero=unresolved_bullet_refs,
                    list_paragraph_mapping_issues=mapping_issues,
                    source_text_sha256={s: sha256(t.encode()).hexdigest() for s, t in decoded.items()})
    return checks, evidence
