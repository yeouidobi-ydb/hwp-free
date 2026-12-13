"""Independent package, table-grid, accepted-text, media and PDF parity checks."""
from __future__ import annotations

from collections import Counter, defaultdict
from hashlib import sha256
import json
import os
from pathlib import Path
import posixpath
import re
import shutil
import subprocess
from zipfile import ZipFile

import pymupdf
from PIL import Image
from lxml import etree as E

if __package__:
    from .pua_map import PUA, hwpx_pua_font, is_pua, translate_pua
    from .hwpx_xml import NS, Source, attr, button_char_key, button_label, digest, first, local, num, q, xml, advance_revision_markers
    from .hwpx_charts import series_signature
    from .ai_pack import detect
    from .hyperlinks import external_uri
    from .docx_math import math_children
    from .resource_guard import guarded_conversion, current_budget, checkpoint
else:
    from pua_map import PUA, hwpx_pua_font, is_pua, translate_pua
    from hwpx_xml import NS, Source, attr, button_char_key, button_label, digest, first, local, num, q, xml, advance_revision_markers
    from hwpx_charts import series_signature
    from ai_pack import detect
    from hyperlinks import external_uri
    from docx_math import math_children
    from resource_guard import guarded_conversion, current_budget, checkpoint


def require(test,message):
    if not test:raise ValueError(message)


def sha_text(s):
    return sha256(s.encode("utf8")).hexdigest()


def _body_number(heading, definitions):
    """Only explicit, first-level decimal lists have a checked counter here."""
    if attr(heading, "type") != "NUMBER" or attr(heading, "level", "0") != "0":
        return None
    ref = heading.get("idRef")
    head = definitions.get(ref)
    if (head is None or head.get("numFormat") != "DIGIT" or not head.text
            or not head.text.isascii() or set(re.findall(r"\^(\d+)", head.text)) != {"1"}):
        return None
    return ref, max(1, num(head, "start", 1)), "decimal", head.text.replace("^1", "%1")


def _source_page_breaks(section):
    """Only plain, non-initial body paragraphs with an explicit source break."""
    paragraphs = section.findall("{*}p")
    if len(paragraphs) != len(section) or section.find(".//{*}tbl") is not None:
        return set()
    required = set()
    for index, para in enumerate(paragraphs):
        if not index or para.get("pageBreak") != "1":
            continue
        if any(local(n) not in ("p", "run", "t", "linesegarray", "lineseg") for n in para.iter()):
            continue
        text = "".join(t.text or "" for t in para.findall("{*}run/{*}t"))
        if text.strip():
            required.add((len(paragraphs), index, text))
    return required


def _word_page_breaks(main):
    """An omitted flag may be inherited. Compare only direct Word values."""
    body = main.find(q("w:body"))
    if body is None or any(n.tag not in (q("w:p"), q("w:sectPr")) for n in body):
        return {}
    if body.find("w:p/w:pPr/w:sectPr", NS) is not None:
        return {}
    paragraphs = body.findall(q("w:p"))
    flags = {}
    for index, para in enumerate(paragraphs):
        marks = para.findall("w:pPr/w:pageBreakBefore", NS)
        if not index or len(marks) != 1 or len(para.findall(q("w:pPr"))) != 1:
            continue
        # A hard break after the previous text may replace the paragraph flag.
        if paragraphs[index - 1].find(".//w:br[@w:type='page']", NS) is not None:
            continue
        if any(local(n) not in ("pPr", "r", "bookmarkStart", "bookmarkEnd") for n in para):
            continue
        if any(local(n) not in ("rPr", "t") for run in para.findall(q("w:r")) for n in run):
            continue
        text = "".join(t.text or "" for t in para.findall("w:r/w:t", NS))
        value = marks[0].get(q("w:val"), "1")
        if value in ("0", "false", "off", "1", "true", "on"):
            flags[len(paragraphs), index, text] = value in ("1", "true", "on")
    return flags


def source_model(source, *, annotation_types=None, sections=None, body_numbers=None, inline_cells=None,
                 page_breaks=None):
    if __package__:
        from .hwpx_drawings import SHAPES
    else:
        from hwpx_drawings import SHAPES
    story_tables=defaultdict(list);images=[];charts=[];text=defaultdict(list);sizes=[];list_count=0
    with ZipFile(source) as z:
        pkg=Source(z)
        if annotation_types is not None and 'META-INF/hwp-free-linked-textboxes-v1.json' in z.namelist():
            annotation_types.add('linked_boxes')
        head=xml(z.read(pkg.header))
        charprs={p.get("id"):p for p in head.iterfind(".//{*}charPr")}
        faces={p.get("lang","").lower():{f.get("id"):f.get("face") for f in p}
               for p in head.iterfind(".//{*}fontface")}
        headed = {p.get("id"): first(p, "heading") for p in head.iterfind(".//{*}paraPr")
                  if attr(first(p, "heading"), "type", "NONE") in ("BULLET", "NUMBER", "OUTLINE")}
        if body_numbers is not None:
            definitions = {n.get("id"): n.find("{*}paraHead[@level='1']") for n in head.iterfind(".//{*}numbering")}
        borders={f.get("id"):f for f in head.iterfind(".//{*}borderFill")}
        symbols={"tab":"\t","fwSpace":" ","nbSpace":"\u00a0","hyphen":"-","lineBreak":"\n"}
        def visit(n,deleted,story,inside=False,char_key=None):
            nonlocal list_count, page, columns
            t=local(n)
            if t=="run":char_key=n.get("charPrIDRef",char_key)
            if t=="switch":
                options=n.findall("{*}case")
                chosen=next((v for v in options if v.find("{*}chart") is not None),None)
                if chosen is None:chosen=first(n,"default")
                if chosen is None and options:chosen=options[0]
                if chosen is not None:visit(chosen,deleted,story,inside,char_key)
                return
            if t in ("header","footer","footNote","endNote"):
                story=t.lower();deleted=set()
            if annotation_types is not None and t=="fieldBegin" and n.get("type") in ("MEMO","HYPERLINK"):
                annotation_types.add(n.get("type"))
            if annotation_types is not None and t in ("footNote", "endNote", "equation"):
                annotation_types.add(t)
            if t=="fieldBegin" and n.get("type")=="MEMO":story="comment";deleted=set()
            if t=="pageNum" and attr(n,"pos","BOTTOM_CENTER")!="NONE":
                target="header" if attr(n,"pos","BOTTOM_CENTER").startswith("TOP") else "footer"
                # The converter replaces an earlier page-number paragraph in
                # the same section and story, while retaining other story text.
                previous=page_fields.get(target)
                if previous is not None:
                    del text[target][previous:previous+2]
                page_fields[target]=len(text[target])
                text[target].extend([attr(n,"sideChar"), attr(n,"sideChar")])
            if t=="drawText":deleted=set()
            if deleted and (t=="tbl" or t in SHAPES):
                advance_revision_markers(n,deleted)
                return
            if t=="p":
                from .hwpx_xml import arrange_blocks
                numbered=n.get("paraPrIDRef") in headed
                list_count+=int(numbered)
                if body_numbers is not None and numbered and story == "body" and n.getparent().getparent() is None:
                    body_numbers.append(_body_number(headed[n.get("paraPrIDRef")], definitions))
                arrange_blocks(n,numbered)
            if t=="pagePr":
                wd=num(n,"width");ht=num(n,"height")
                if n.get("landscape")=="NARROWLY" and wd<ht:wd,ht=ht,wd
                sizes.append([round(wd/5),round(ht/5)])
                page = (*sizes[-1], "landscape" if wd > ht else "portrait")
            if t=="colPr" and sections is not None:
                # Only a changed body column count or gap creates a Word
                # continuous section. It inherits the current page geometry.
                spec = (max(1, num(n, "colCount", 1)), round(num(n, "sameGap") / 5))
                if (columns is not None and columns != spec and story == "body"
                        and not any(local(a) in ("tc", "drawText") for a in n.iterancestors())):
                    sections.append(page)
                columns = spec
            if t=="tbl":
                caption=first(n,"caption")
                if caption is not None and attr(caption,"side").upper()!="BOTTOM":
                    visit(caption,deleted,story,inside,char_key)
                cells=[]
                for row in n.findall("{*}tr"):
                    for tc in row.findall("{*}tc"):
                        a=first(tc,"cellAddr");sp=first(tc,"cellSpan")
                        cells.append((num(a,"rowAddr"),num(a,"colAddr"),num(sp,"rowSpan",1),num(sp,"colSpan",1)))
                if inline_cells is not None and story == "body":
                    table_numbers[n] = len(story_tables[story])
                story_tables[story].append((sum(local(a)=="tc" for a in n.iterancestors()),cells))
            if t=="pic":
                images.append(attr(first(n,"img"),"binaryItemIDRef"))
                if (inline_cells is not None and story == "body" and attr(first(n, "pos"), "treatAsChar") != "0"
                        and not any(local(a) in ("container", "drawText") for a in n.iterancestors())):
                    cell = next((a for a in n.iterancestors() if local(a) == "tc"), None)
                    if cell is not None:
                        address = first(cell, "cellAddr")
                        table = cell.getparent().getparent()
                        inline_cells[table_numbers[table], num(address, "rowAddr"), num(address, "colAddr")] += 1
            if t=="ole" and pkg.lookup(n.get("binaryItemIDRef")):
                preview=n.find(".//{*}img")
                if preview is not None:
                    if pkg.lookup(preview.get("binaryItemIDRef")):images.append(preview.get("binaryItemIDRef"))
                else:
                    from .hwpx_ole_preview import extract_preview
                    from .hwpx_drawings import box
                    import struct
                    try:extract_preview(z.read(pkg.lookup(n.get("binaryItemIDRef"))),box(n)[0])
                    except (ValueError,OSError,struct.error):pass
                    else:images.append(n.get("binaryItemIDRef"))
            if t=="tc":
                fill=borders.get(n.get("borderFillIDRef"))
                img=fill.find(".//{*}imgBrush/{*}img") if fill is not None else None
                if img is not None and pkg.lookup(img.get("binaryItemIDRef")):images.append(img.get("binaryItemIDRef"))
            if t=="chart":charts.append(series_signature(z.read(pkg.lookup(n.get("chartIDRef")))))
            if t=="deleteBegin":deleted.add(attr(n,"Id",attr(n,"id")))
            if t=="deleteEnd":deleted.discard(attr(n,"Id",attr(n,"id")))
            if not deleted:
                if t in ("checkBtn","radioBtn"):
                    form_key=button_char_key(n,char_key)
                    text[story].append(translate_pua(button_label(n),hwpx_pua_font(charprs.get(form_key),faces)))
                    return
                if t in symbols:text[story].append(symbols[t])
                if (inside or t=="t") and n.text:text[story].append(translate_pua(n.text,hwpx_pua_font(charprs.get(char_key),faces)))
            content=list(n)
            if t=="tbl" and caption is not None:
                content.remove(caption)
                if attr(caption,"side").upper()=="BOTTOM":content.append(caption)
            for ch in content:
                visit(ch,deleted,story,inside or t=="t",char_key)
                if (inside or t=="t") and ch.tail and not deleted:text[story].append(translate_pua(ch.tail,hwpx_pua_font(charprs.get(char_key),faces)))
        for path in pkg.sections:
            page_fields={}
            table_numbers = {}
            page = columns = None
            section = xml(z.read(path))
            if page_breaks is not None and len(pkg.sections) == 1:
                page_breaks.update(_source_page_breaks(section))
            visit(section,set(),"body")
            del section
            if sections is not None:
                sections.append(page)
    # read_doc traverses the body first, then separate Word parts by name.
    tables = [table for story in sorted(story_tables, key=lambda s: (s != "body", s))
              for table in story_tables[story]]
    return tables,images,charts,{k:"".join(v) for k,v in text.items()},sizes,list_count


def _table_children(parent, tag):
    """Follow only row/cell wrappers at this level, never properties or nested tables."""
    for child in parent:
        if child.tag == tag:
            yield child
        elif child.tag == q("w:sdt"):
            content = child.find(q("w:sdtContent"))
            if content is not None:
                yield from _table_children(content, tag)
        elif child.tag == q("w:customXml"):
            yield from _table_children(child, tag)


def geometry(t, *, visit_cell=None):
    rows=_table_children(t, q("w:tr"));out=[];active={}
    for i,row in enumerate(rows):
        start=row.find("w:trPr/w:gridBefore",NS)
        col=int(start.get(q("w:val"),0)) if start is not None else 0
        next_active={}
        for tc in _table_children(row, q("w:tc")):
            if visit_cell is not None:
                visit_cell(tc, i, col)
            csp=tc.find("w:tcPr/w:gridSpan",NS);vm=tc.find("w:tcPr/w:vMerge",NS)
            width=int(csp.get(q("w:val"))) if csp is not None else 1
            if vm is not None and vm.get(q("w:val"),"continue")=="continue":
                require((col,width) in active,"Orphan vertical continuation")
                owner=active[col,width];owner[2]+=1
            else:
                owner=[i,col,1,width];out.append(owner)
            if vm is not None:next_active[col,width]=owner
            col+=width
        active=next_active
    return sum(a.tag==q("w:tbl") for a in t.iterancestors()),[tuple(c) for c in out]


def _print_geometry(table, cells):
    """Project independently validated source rectangles onto the rows that print."""
    if any(row.find("w:trPr/w:del", NS) is not None for row in table.iterancestors(q("w:tr"))):
        return None  # nested table under a deleted outer row
    rows = list(_table_children(table, q("w:tr")))
    prefix = [0]
    for row in rows:
        prefix.append(prefix[-1] + (row.find("w:trPr/w:del", NS) is None))
    if prefix[-1] == len(rows):
        return len(rows), cells
    require(prefix[-1] > 0, "AI pack cannot display a table with all rows deleted")
    visible = []
    for row, col, height, width in cells:
        count = prefix[row + height] - prefix[row]
        if count:
            require(prefix[row + 1] > prefix[row], "Deleted row breaks a vertical merge in the AI pack")
            visible.append((prefix[row], col, count, width))
    return prefix[-1], visible


def _paragraph_pages(p):
    """Keep literal text outside a complete page field, including adjacent digits."""
    pages, instruction, result = [], [], []
    state = None
    for run in p:
        if run.tag != q("w:r"):
            if state or next(run.iter(q("w:fldChar")), None) is not None:
                return []
            continue
        for n in run:
            if n.tag == q("w:rPr"):
                continue
            if n.tag == q("w:fldChar"):
                kind = n.get(q("w:fldCharType"))
                if len(n):
                    return []
                if kind == "begin" and not state:
                    state, instruction, result = "code", [], []
                elif kind == "separate" and state == "code":
                    state = "result"
                elif kind == "end" and state == "result":
                    code = "".join(instruction).strip()
                    if (code in ("PAGE", "NUMPAGES") and
                            re.fullmatch(r"[0-9]+", "".join(t.text or "" for t in result))):
                        pages.append((code, result))
                    state = None
                else:
                    return []
            elif state == "code" and n.tag == q("w:instrText") and not len(n):
                instruction.append(n.text or "")
            elif state == "result" and n.tag == q("w:t") and not len(n):
                result.append(n)
            elif state or n.tag == q("w:instrText"):
                return []
    return [] if state else pages


def _complex_pages(root):
    """Word expands generated header and footer PAGE fields on save."""
    if root.tag in (q("w:hdr"), q("w:ftr")):
        for p in root.findall(q("w:p")):
            if next(p.iter(q("w:fldChar")), None) is not None:
                yield from _paragraph_pages(p)


def accepted_word_text(root):
    cache = {n for _, page in _complex_pages(root) for n in page}
    out=[]
    def walk(n):
        if n.tag in {q("w:del"),q("w:moveFrom"),q("w:pPr"),q("w:rPr"),q("m:oMath")}:return
        if n.tag==q("w:fldSimple") and n.get(q("w:instr"),"").strip() in ("PAGE", "NUMPAGES"):return
        if n.tag==q("w:t") and n not in cache:out.append(n.text or "")
        elif n.tag==q("w:tab"):out.append("\t")
        elif n.tag==q("w:br") and n.get(q("w:type")) not in ("column","page"):out.append("\n")
        else:
            for c in n:walk(c)
    walk(root)
    return "".join(out)


_STORY_PART = re.compile(r"word/(document|header|footer|footnotes|endnotes|comments)\d*\.xml")
_MEMO_MARKS = (q("w:commentRangeStart"), q("w:commentRangeEnd"), q("w:commentReference"))
_NOTE_REFS = {q("w:" + kind + "Reference"): kind for kind in ("footnote", "endnote")}
_NOTE_BODIES = {q("w:" + kind): kind for kind in ("footnote", "endnote", "comment")}
_ANNOTATIONS = (q("w:hyperlink"), q("w:comment"), q("m:oMath"), *_MEMO_MARKS, *_NOTE_REFS)


def _math_tree(n):
    return n.tag, tuple(sorted(n.attrib.items())), n.text or "", tuple(_math_tree(x) for x in math_children(n))


def _link_destination(node, relationships):
    anchor = node.get(q("w:anchor"), "")
    rid = node.get(q("r:id"))
    if rid is None:
        return "#" + anchor if anchor else ""
    target = relationships.get(rid)
    uri = external_uri(target) if target else None
    if not uri:
        return ""
    if anchor:
        uri += "#" + anchor
    # Decode only unreserved ASCII. An escaped slash, plus or hash may
    # change the destination if decoded before comparison.
    def escape(match):
        c = chr(int(match[0][1:], 16))
        return c if c.isascii() and (c.isalnum() or c in "-._~") else match[0].upper()
    return re.sub(r"%[0-9a-fA-F]{2}", escape, uri)


def _comment_threads(stories, part, comments, markers):
    """Compare reply chains by their native roots and spans, independently of IDs."""
    if __package__:
        from .comment_threads import word_graph, EXT, REL, EXT_CONTENT_TYPE
    else:
        from comment_threads import word_graph, EXT, REL, EXT_CONTENT_TYPE
    ext = part(EXT)
    refs = [r for r in part("word/_rels/document.xml.rels") if r.get("Type") == REL]
    if isinstance(ext, tuple) and not refs:
        return set(), []
    if (len(refs) != 1 or refs[0].get("TargetMode", "Internal") != "Internal" or
            refs[0].get("Target") not in ("commentsExtended.xml", "/"+EXT) or isinstance(ext, tuple)):
        raise ValueError("Invalid Word comment extension relationship")
    content_types = [item.get("ContentType") for item in part("[Content_Types].xml")
                     if item.get("PartName") == "/"+EXT]
    if content_types != [EXT_CONTENT_TYPE]:
        raise ValueError("Invalid Word comment extension content type")
    graph = word_graph(stories.get("word/comments.xml"), ext)
    if graph.keys() != comments.keys():
        raise ValueError("Inconsistent Word comment definitions")
    detached, chains = set(), []
    for key, (parent, _) in graph.items():
        if key not in markers and parent is not None:
            detached.add(key)
        chain = []
        while key is not None:
            parent, done = graph[key]
            anchor = tuple(markers[key][tag] for tag in _MEMO_MARKS) if key in markers else ()
            chain.append((anchor, comments[key], done))
            key = parent
        chains.append(tuple(chain))
    return detached, sorted(chains)


def _annotations(stories, rels):
    """Resolve IDs locally and compare accepted ranges, independently of run breaks."""
    from datetime import datetime, timezone
    links, comments, markers = [], {}, defaultdict(dict)
    invalid = set()
    ordered_text = []
    references = defaultdict(list)
    equations, note_equations = [], defaultdict(list)

    def scan(part, root, targets, spans):
        cell = paragraph = 0
        cache = {n for _, page in _complex_pages(root) for n in page}
        def visit(node, cursor, owner=None):
            nonlocal cell, paragraph
            if node in cache:
                return
            tag = node.tag
            if tag in (q("w:del"), q("w:moveFrom"), q("w:pPr"), q("w:rPr")):
                return
            if tag in _NOTE_BODIES:
                owner = ((_NOTE_BODIES[tag], node.get(q("w:id"))), cell, paragraph)
            if tag == q("m:oMath"):
                # Equations consume no ordinary text. Retain traversal order for
                # adjacent expressions, and local coordinates within each note.
                if owner is None:
                    equations.append((tuple(cursor), _math_tree(node)))
                else:
                    key, first_cell, first_para = owner
                    local = (part, cursor[1] - first_cell if cursor[1] else 0,
                             cursor[2] - first_para, cursor[3])
                    note_equations[key].append((local, _math_tree(node)))
                return
            if tag == q("w:fldSimple") and node.get(q("w:instr"), "").strip() in ("PAGE", "NUMPAGES"):
                return
            if tag == q("w:tc"):
                cell += 1
                cursor = [part, cell, 0, 0]
            if tag == q("w:p"):
                checkpoint()
                paragraph += 1
                cursor = [part, cursor[1], paragraph, 0]
            if tag == q("w:t"):
                cursor[3] += len(node.text or "")
            elif tag == q("w:tab") or (tag == q("w:br") and node.get(q("w:type")) not in ("column", "page")):
                cursor[3] += 1
            elif tag in _NOTE_REFS:
                references[_NOTE_REFS[tag]].append((tuple(cursor), node.get(q("w:id"))))
            elif tag in _MEMO_MARKS:
                ident = node.get(q("w:id"))
                if not ident or tag in markers[ident]:
                    invalid.add("memo_ranges_and_contents")
                markers[ident][tag] = tuple(cursor)
            else:
                start = tuple(cursor) if tag == q("w:hyperlink") else None
                for child in node:
                    visit(child, cursor, owner)
                if start is not None:
                    uri = _link_destination(node, targets)
                    if not uri:
                        invalid.add("hyperlink_ranges")
                    if spans and spans[-1][1:] == (start, uri):
                        start = spans.pop()[0]
                    spans.append((start, tuple(cursor), uri))
        visit(root, [part, 0, 0, 0])

    for part, root in sorted(stories.items()):
        if not any(True for _ in root.iter(*_ANNOTATIONS)):
            continue
        targets = {}
        for rel in rels("word/_rels/" + posixpath.basename(part) + ".rels"):
            if rel.get("Type") == NS["r"] + "/hyperlink" and rel.get("TargetMode") == "External":
                if rel.get("Id") in targets:
                    invalid.add("hyperlink_ranges")
                targets[rel.get("Id")] = rel.get("Target")
        if root.tag != q("w:comments"):
            scan(part, root, targets, links)
            continue
        for comment in root.findall(q("w:comment")):
            ident = comment.get(q("w:id"))
            if not ident or ident in comments:
                invalid.add("memo_ranges_and_contents")
            date = comment.get(q("w:date"), "")
            if date:
                try:
                    stamp = datetime.fromisoformat(date)
                    if stamp.tzinfo:
                        date = stamp.astimezone(timezone.utc).isoformat()
                except (ValueError, OverflowError):
                    pass
            spans = []
            scan(part, comment, targets, spans)
            body = accepted_word_text(comment)
            ordered_text.append(body)
            comments[ident] = (body, comment.get(q("w:author"), ""), date, tuple(spans))
    notes, memo_math = [], []
    try:
        detached, threads = _comment_threads(stories, rels, comments, markers)
    except (ValueError, KeyError, TypeError):
        detached, threads = set(), []
        invalid.add("memo_ranges_and_contents")
    if markers.keys() != comments.keys() - detached:
        invalid.add("memo_ranges_and_contents")
    for ident, record in comments.items():
        if ident in detached:
            continue
        marks = markers.get(ident, {})
        if len(marks) != len(_MEMO_MARKS):
            invalid.add("memo_ranges_and_contents")
        else:
            anchor = tuple(marks[t] for t in _MEMO_MARKS)
            notes.append(anchor + record)
            if ("comment", ident) in note_equations:
                memo_math.append((anchor, record, note_equations.pop(("comment", ident))))
    for anchor, record, expressions in sorted(memo_math):
        equations.extend((pos, anchor, record, tree) for pos, tree in expressions)
    result = {"hyperlink_ranges": links, "memo_ranges_and_contents": sorted(notes),
              "invalid": invalid, "text": "".join(ordered_text), "threads": threads,
              "native_comment_text": "".join(v[0] for k, v in comments.items() if k not in detached)}
    for kind in _NOTE_REFS.values():
        key = kind + "_positions_and_contents"
        root = stories.get("word/" + kind + "s.xml")
        definitions = {}
        seen = set()
        if root is not None:
            for note in root.findall(q("w:" + kind)):
                ident = note.get(q("w:id"))
                if not ident or ident in seen:
                    invalid.add(key)
                seen.add(ident)
                if note.get(q("w:type"), "normal") == "normal":
                    definitions[ident] = accepted_word_text(note)
        refs = references[kind]
        if Counter(ident for _, ident in refs) != Counter(definitions.keys()):
            invalid.add(key)
        result[key] = [(position, definitions.get(ident)) for position, ident in refs]
        result[kind + "_text"] = "".join(definitions.values())
        # Definition order and numeric IDs can change on save.
        for index, (_, ident) in enumerate(refs):
            equations.extend((pos, index, tree) for pos, tree in note_equations.pop((kind, ident), ()))
    if note_equations:
        invalid.add("equation_positions")
    result["equation_positions"] = equations
    return result


@guarded_conversion
def _expected_annotations(source, *, linked_boxes=False):
    # Reuse the converter's handling of story splits, unsupported links and
    # point memos. No temporary DOCX, source-font metadata or anchors needed.
    if __package__:
        from .converter_hwpx import Engine
    else:
        from converter_hwpx import Engine
    with ZipFile(source) as archive:
        budget = current_budget()
        budget.zip_directory(archive)
        budget.xml_parts(archive)
        engine = Engine(Source(archive), True)
        engine.convert()
        # An exported text box adds a paragraph to the Word story before
        # later comment/footnote ranges. Rebuild the layout from the verified
        # source map and compare the actual anchors separately below.
        if linked_boxes:
            if __package__:
                from .linked_textboxes import restore_boxes
            else:
                from linked_textboxes import restore_boxes
            layout = restore_boxes(engine)
        trees = engine.pkg.trees
        result = _annotations({k: v for k, v in trees.items() if _STORY_PART.fullmatch(k)},
                              lambda name: trees.get(name, ()))
        if linked_boxes:
            result['linked_boxes'] = layout
        return result


def _compare_annotations(expected, actual, checks, issues):
    if expected["threads"] or actual.get("threads"):
        checks["comment_threads"] = expected["threads"] == actual.get("threads")
        if not checks["comment_threads"]:
            issues.append({"check": "comment_threads"})
    for key in ("hyperlink_ranges", "memo_ranges_and_contents", "equation_positions",
                "footnote_positions_and_contents", "endnote_positions_and_contents"):
        left, right = expected[key], actual.get(key, [])
        checks[key] = left == right and key not in expected["invalid"] and key not in actual.get("invalid", ())
        if not checks[key]:
            index = next((i for i, pair in enumerate(zip(left, right)) if pair[0] != pair[1]), min(len(left), len(right)))
            issue = {"check": key, "index": index}
            for side, rows in (("source", left), ("docx", right)):
                if index < len(rows):
                    part, cell, para, offset = rows[index][0]
                    issue[side] = {"part": part, "cell": cell, "paragraph": para, "offset": offset}
            issues.append(issue)


def _live_sections(main):
    """Keep unsized sections and ignore old properties inside change records."""
    body = main.find(q("w:body"))
    if body is None:
        return []
    result = []
    for section in body.xpath("./w:p/w:pPr/w:sectPr | ./w:sectPr", namespaces=NS):
        pages = section.findall(q("w:pgSz"))
        if not pages:
            result.append(None)
            continue
        try:
            page, = pages
            result.append((int(page.get(q("w:w"))), int(page.get(q("w:h"))),
                           page.get(q("w:orient"), "portrait")))
        except (TypeError, ValueError):
            result.append("invalid page size")
    if len(body.findall(q("w:sectPr"))) != 1:
        result.append("invalid final section")
    return result


def _word_body_numbers(main, archive, parts):
    """Resolve level zero through the actual internal numbering relationship."""
    refs = main.findall("w:body/w:p/w:pPr/w:numPr", NS)
    if not refs or len(parts) != 1:
        return []
    root = xml(archive.read(parts[0]))

    def value(parent, name, default=None):
        child = parent.find(q("w:" + name)) if parent is not None else None
        return child.get(q("w:val")) if child is not None else default

    levels = {a.get(q("w:abstractNumId")): a.find("w:lvl[@w:ilvl='0']", NS)
              for a in root.findall(q("w:abstractNum"))}
    definitions = {}
    for instance in root.findall(q("w:num")):
        ident = instance.get(q("w:numId"))
        level = levels.get(value(instance, "abstractNumId"))
        override = instance.find("w:lvlOverride[@w:ilvl='0']", NS)
        if override is not None and override.find(q("w:lvl")) is not None:
            level = override.find(q("w:lvl"))
        try:
            start = int(value(override, "startOverride", value(level, "start")))
        except (TypeError, ValueError):
            start = None
        definitions[ident] = (ident, start, value(level, "numFmt"), value(level, "lvlText"))
    return [definitions.get(value(ref, "numId")) if value(ref, "ilvl", "0") == "0" and value(ref, "numId") != "0"
            else None for ref in refs]


def _same_body_numbers(expected, actual):
    if len(expected) != len(actual):
        return False
    instances, owners = {}, {}
    for before, after in zip(expected, actual):
        if before is None:
            continue
        if after is None or before[1:] != after[1:]:
            return False
        # Word IDs may be renamed, but distinct sequences must stay distinct.
        a, b = before[0], after[0]
        if instances.setdefault(a, b) != b or owners.setdefault(b, a) != a:
            return False
    return True


def read_doc(path, *, annotations=None, sections=None, print_grids=None, body_numbers=None,
             inline_cells=None, inspect_main=None):
    with ZipFile(path) as z:
        require(z.testzip() is None,"ZIP CRC mismatch")
        names=set(z.namelist())
        number_parts = []
        for name in names:
            if not name.endswith(".rels"):continue
            folder=posixpath.dirname(posixpath.dirname(name))
            for r in xml(z.read(name)):
                if r.get("TargetMode")=="External":continue
                dest=posixpath.normpath(posixpath.join(folder,r.get("Target"))).lstrip("/")
                require(dest in names,f"Dangling relationship {name} -> {dest}")
                if name == "word/_rels/document.xml.rels" and r.get("Type") == NS["r"] + "/numbering":
                    number_parts.append(dest)
        main=xml(z.read("word/document.xml"))
        if inspect_main is not None:
            inspect_main(main)
        if body_numbers is not None:
            body_numbers.extend(_word_body_numbers(main, z, number_parts))
        texts={"body":accepted_word_text(main)}
        roots=[main];root_parts=["word/document.xml"]
        for name in sorted(names):
            m=re.fullmatch(r"word/(header|footer|footnotes|endnotes|comments)\d*\.xml",name)
            if m:
                root=xml(z.read(name));roots.append(root);root_parts.append(name)
                k=m[1].removesuffix("s")
                texts[k]=texts.get(k,"")+accepted_word_text(root)
        if annotations is not None and any(next(r.iter(*_ANNOTATIONS), None) is not None for r in roots):
            annotations.update(_annotations(dict(zip(root_parts, roots)),
                                            lambda name: xml(z.read(name)) if name in names else ()))
        if annotations is not None and main.find('.//' + q('wps:linkedTxbx')) is not None:
            if __package__:
                from .linked_textboxes import word_layout
            else:
                from linked_textboxes import word_layout
            try:
                annotations['linked_boxes'] = word_layout(main)
            except (ValueError, TypeError, KeyError, IndexError, OverflowError):
                annotations['linked_boxes'] = False
        tables = []
        owners = Counter()
        if inline_cells is not None:
            # A grouped picture or an inline picture inside a textbox is not
            # a direct cell picture. Floating objects use a separate anchor.
            for pic in main.iterfind(".//wp:inline/a:graphic/a:graphicData/pic:pic", NS):
                if next(pic.iterancestors(q("w:txbxContent")), None) is None:
                    cell = next(pic.iterancestors(q("w:tc")), None)
                    if cell is not None:
                        owners[cell] += 1

        def record_cell(cell, row, col):
            if cell in owners:
                inline_cells[len(tables), row, col] += owners.pop(cell)

        for root in roots:
            for table in root.iter(q("w:tbl")):
                raw = geometry(table, visit_cell=record_cell if owners else None)
                tables.append(raw)
                if print_grids is not None:
                    view = _print_geometry(table, raw[1])
                    if view is not None:
                        print_grids.append(view)
        imgs=sum(sum(1 for _ in root.iter(q("a:blip"),q("v:imagedata")))+sum(bool(f.get(q("r:id"))) for f in root.iter(q("v:fill"))) for root in roots)
        chartrefs=sum(len(list(root.iter(q("c:chart")))) for root in roots)
        chartpaths=sorted(n for n in names if re.fullmatch(r"word/charts/[^/]+\.xml",n))
        chart_hashes=[]
        for owner,root in zip(root_parts,roots):
            refs=list(root.iter(q("c:chart")))
            if not refs:continue
            relationships=posixpath.join(posixpath.dirname(owner),"_rels",posixpath.basename(owner)+".rels")
            targets={r.get("Id"):posixpath.normpath(posixpath.join(posixpath.dirname(owner),r.get("Target"))).lstrip("/")
                     for r in xml(z.read(relationships)) if r.get("TargetMode")!="External"}
            chart_hashes.extend(series_signature(z.read(targets[r.get(q("r:id"))])) for r in refs)
        if sections is not None:
            sections.extend(_live_sections(main))
            sizes = [list(s[:2]) for s in sections if isinstance(s, tuple)]
        else:
            sizes=[[int(e.get(q("w:w"))),int(e.get(q("w:h")))] for e in main.iter(q("w:pgSz"))]
        counts={"tables":len(tables),"nested_tables":sum(bool(d) for d,c in tables),
                "logical_cells":sum(len(c) for d,c in tables),"merged_regions":sum(rs*cs>1 for d,c in tables for _,_,rs,cs in c),
                "images":imgs,"charts":chartrefs,"chart_series":sum(len(list(xml(z.read(n)).iter(q("c:ser")))) for n in chartpaths),
                "chart_values":sum(len(list(xml(z.read(n)).iter(q("c:v")))) for n in chartpaths),
                "list_paragraphs":sum(len(root.findall(".//w:p/w:pPr/w:numPr",NS)) for root in roots),
                "groups":sum(len(list(main.iter(q(tag)))) for tag in ("wpg:wgp","wpg:grpSp")),
                "textboxes":len(list(main.iter(q("w:txbxContent")))),"sizes_twips":sizes}
        return counts,tables,texts,chart_hashes


def controls_match(source,docx,*,invalid_totals=None):
    if __package__:
        from .hwpx_equations import equation
    else:
        from hwpx_equations import equation
    expected=[];actual=[];src_pages=0;dst_pages=0
    src_totals, dst_totals = Counter(), Counter()
    source_notes = Counter()
    anchors = defaultdict(list)
    note_ids = defaultdict(list)
    with ZipFile(source) as z:
        pkg=Source(z)
        for path in pkg.sections:
            root=xml(z.read(path))
            for kind in ("footNote", "endNote"):
                source_notes[kind.lower()] += len(root.findall(".//{*}"+kind))
            for el in root.findall(".//{*}equation"):
                node=first(el,"script")
                parsed,_=equation(node.text or "" if node is not None else "")
                expected.append(_math_tree(parsed))
            src_pages+=len({"header" if attr(n,"pos","BOTTOM_CENTER").startswith("TOP") else "footer"
                            for n in root.findall(".//{*}pageNum") if attr(n,"pos","BOTTOM_CENTER")!="NONE"})
            # Keep PAGE / NUMPAGES in order within a paragraph. Counting them
            # globally would accept a swapped numerator and denominator.
            by_para = defaultdict(list)
            for el in root.findall(".//{*}autoNum"):
                kind = el.get("numType")
                if kind not in ("PAGE", "TOTAL_PAGE"):
                    continue
                if kind == "PAGE":
                    src_pages += 1
                para = next((n for n in el.iterancestors() if local(n) == "p"), root)
                by_para[para].append("PAGE" if kind == "PAGE" else "NUMPAGES")
            for para, codes in by_para.items():
                if "NUMPAGES" in codes:
                    story = next((local(n).lower() for n in para.iterancestors()
                                  if local(n) in ("header", "footer", "footNote", "endNote")), "body")
                    src_totals[story, tuple(codes)] += 1
    with ZipFile(docx) as z:
        for path in z.namelist():
            if not re.fullmatch(r"word/(document|(?:header|footer)\d+|footnotes|endnotes|comments)\.xml",path):continue
            root=xml(z.read(path))
            for kind in ("footnote", "endnote"):
                anchors[kind].extend(n.get(q("w:id")) for n in root.iter(q("w:"+kind+"Reference")))
                note_ids[kind].extend(n.get(q("w:id")) for n in root.iter(q("w:"+kind)) if n.get(q("w:type"),"normal")=="normal")
            actual.extend(_math_tree(n) for n in root.iter(q("m:oMath")))
            story = {"hdr": "header", "ftr": "footer", "document": "body"}.get(local(root), local(root).removesuffix("s"))
            # A complex field's first cached digit marks its position among
            # simple fields after Word rewrites some or all of a footer.
            expanded = {result[0]: code for code, result in _complex_pages(root)}
            by_para = defaultdict(list)
            for el in root.iter(q("w:fldSimple"), q("w:t")):
                code = expanded.get(el) if el.tag == q("w:t") else el.get(q("w:instr"), "").strip()
                if code not in ("PAGE", "NUMPAGES"):
                    continue
                if code == "PAGE":
                    dst_pages += 1
                para = next(el.iterancestors(q("w:p")), root)
                by_para[para].append(code)
            for codes in by_para.values():
                if "NUMPAGES" in codes:
                    dst_totals[story, tuple(codes)] += 1
    if invalid_totals is not None:
        invalid_totals.update(key[0] for key in src_totals.keys() | dst_totals.keys()
                              if src_totals[key] != dst_totals[key])
    notes = {k+"_references": len(anchors[k]) == source_notes[k] and Counter(anchors[k]) == Counter(note_ids[k]) for k in ("footnote","endnote")}
    return {"equation_structures":Counter(expected)==Counter(actual),"page_fields":src_pages==dst_pages and src_totals==dst_totals, **notes}

def unmapped_pua(docx):
    """Report private-use characters in story text, list labels and style names."""
    found=[]
    labels={q("w:lvlText"),q("w:name")}
    val=q("w:val")
    with ZipFile(docx) as archive:
        for part in sorted(archive.namelist()):
            if not part.startswith("word/") or not part.endswith(".xml"):continue
            codes=Counter()
            for node in xml(archive.read(part)).iter():
                value=node.get(val,"") if node.tag in labels else node.text or ""
                codes.update(ord(c) for c in value if is_pua(ord(c)))
            found.extend({"part":part,"codepoint":f"U+{cp:04X}","count":count}
                         for cp,count in sorted(codes.items()))
    return found


def sdk_validation(docx):
    script = Path(__file__).resolve().with_name("sdk") / "validate.ps1"
    if os.name != "nt" or not shutil.which("powershell.exe"):
        return {"skipped": True, "reason": "Open XML SDK validation needs Windows PowerShell", "errors": None}
    if not (script.with_name("DocumentFormat.OpenXml.dll")).is_file():
        return {"skipped": True, "reason": "sdk/DocumentFormat.OpenXml.dll not installed (NuGet DocumentFormat.OpenXml 2.9.1)", "errors": None}
    proc = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy",
                           "Bypass", "-File", str(script), str(Path(docx).resolve())],
                          capture_output=True, timeout=600)
    if proc.returncode:
        raise RuntimeError("Open XML SDK failed: " + proc.stderr.decode("utf8", "replace")[-1500:])
    return json.loads(proc.stdout.decode("utf-8-sig"))


def _font_name(name):
    name=re.sub(r"^[A-Z]{6}\+", "", name or "")
    return "".join(ch for ch in name.casefold() if ch.isalnum())


_FONT_ALIASES=(
    ("HY헤드라인M", "HYHeadLine-Medium", "H2hdrM"),
    ("HY중고딕", "HYGothic-Medium", "H2gtrM"),
    ("HY견고딕", "HYGothic-Extra", "H2gtrE"),
    ("함초롬바탕", "HCR Batang", "HCRBatang"),
    ("함초롬돋움", "HCR Dotum", "HCRDotum"),
    ("맑은 고딕", "Malgun Gothic", "MalgunGothic"),
    ("굴림", "Gulim"), ("굴림체", "GulimChe"), ("돋움", "Dotum"),
    ("휴먼둥근헤드라인", "Headline R", "HeadlineR-HM"),
)
_FONT_CANONICAL={_font_name(alias):_font_name(group[0])
                 for group in _FONT_ALIASES for alias in group}


def _canonical_font(name):
    normalized=_font_name(name)
    return _FONT_CANONICAL.get(normalized, normalized)


def explicit_docx_fonts(docx):
    """Collect explicit run fonts only; style and script substitutions remain uncertain."""
    names=set()
    with ZipFile(docx) as z:
        if "word/document.xml" not in z.namelist():return names
        root=E.fromstring(z.read("word/document.xml"))
        ns={"w":"http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        for run in root.xpath(".//w:r[w:t]",namespaces=ns):
            for font in run.xpath("./w:rPr/w:rFonts",namespaces=ns):
                for attr_name in ("ascii","hAnsi","eastAsia","cs"):
                    value=font.get("{"+ns["w"]+"}"+attr_name)
                    if value:names.add(value)
    return names


def visual_sanity(pdf, model, expected_fonts=()):
    """Return advisory observations; text attribution and font substitutions are heuristic."""
    if __package__:
        from .aiview.sync_view import flatten
    else:
        from aiview.sync_view import flatten
    blocks=list(flatten(model.get("body",[]),True))
    expected_pages={page for b in blocks if b.get("kind")=="paragraph" and b.get("text","").strip()
                    for page in b.get("pages",[])}
    warnings=[]; observed_fonts=set()
    for page in pdf:
        page_no=page.number+1
        pix=page.get_pixmap(dpi=72,colorspace=pymupdf.csRGB,alpha=False)
        image=Image.frombytes("RGB",(pix.width,pix.height),pix.samples).convert("L")
        ink=image.point(lambda value: 255 if value < 245 else 0)
        ink_count=ink.histogram()[255]
        fraction=ink_count/(pix.width*pix.height) if pix.width and pix.height else 0
        if fraction < 0.00002 and (page_no in expected_pages or (len(pdf)>1 and page_no==len(pdf))):
            warnings.append({"code":"unexpected_blank_page","page":page_no,"ink_fraction":fraction,
                             "basis":"assigned_source_text" if page_no in expected_pages else "trailing_blank_page"})
        for edge,box in (("right",(max(0,pix.width-1),0,pix.width,pix.height)),
                         ("bottom",(0,max(0,pix.height-1),pix.width,pix.height))):
            count=ink.crop(box).histogram()[255]
            if count>=3:warnings.append({"code":"page_edge_ink","page":page_no,"edge":edge,"ink_pixels":count})
        for font in page.get_fonts():
            xref,extension,kind,base=font[:4]
            observed_fonts.add(base)
            if re.search(r"last.?resort|fallback|replacement|notdef",base,re.I):
                warnings.append({"code":"font_fallback_indicator","page":page_no,"font":base})
            if xref and kind != "Type3":
                try:embedded=bool(pdf.extract_font(xref)[-1])
                except (ValueError,RuntimeError):embedded=None
                if embedded is False:warnings.append({"code":"font_not_embedded","page":page_no,"font":base})
    normalized={_canonical_font(font) for font in observed_fonts}
    missing=sorted(name for name in expected_fonts if _canonical_font(name)
                   and _canonical_font(name) not in normalized)
    if missing and observed_fonts:
        warnings.append({"code":"possible_font_substitution","requested_fonts":missing,
                         "pdf_fonts":sorted(observed_fonts),
                         "basis":"Explicit DOCX run fonts absent from PDF font names; aliases and unused script fonts can cause false positives."})
    return warnings


def _same_record(stored, expected):
    # Compare decoded JSON, including integer vs boolean, regardless of key order.
    return json.dumps(stored, sort_keys=True) == json.dumps(expected, sort_keys=True)


def _page_index_matches(db, manifest, model, blocks):
    if __package__:
        from .aiview.page_index import unpack
        from .aiview.read_page import page_data
    else:
        from aiview.page_index import unpack
        from aiview.read_page import page_data

    count = manifest["page_count"]
    if len(manifest["pages"]) != count or len(model["pdf_pages"]) != count:
        return False
    # Group page assignments once. The fallback reader normally scans every block per request.
    objects, ambiguous = defaultdict(list), defaultdict(list)
    for block in blocks:
        if block["kind"] != "paragraph":
            for page in dict.fromkeys(block.get("pages", [])):
                objects[page].append(block)
        for page in dict.fromkeys(block.get("ambiguous_pages", [])):
            ambiguous[page].append(block)
    seen = 0
    for key, data in db.execute("select page,data from pages order by page"):
        seen += 1
        if type(key) is not int or key != seen or key > count:
            return False
        number = manifest["pages"][key-1].get("page")
        if type(number) is not int or number != key:
            return False
        expected = page_data(key, manifest, model, objects.get(key, []), ambiguous.get(key, []))
        if not _same_record(unpack(data), expected):
            return False
    return seen == count


def verify(path, source=None, *, source_path=None, recalculate_sum=False):
    if source_path is not None:
        if source is not None and Path(source) != Path(source_path):
            raise ValueError("Conflicting source paths")
        source = source_path
    path=Path(path)
    folder=path if path.is_dir() else None
    docx=folder/"source.docx" if folder else path
    annotations = {}
    kind = detect(Path(source)) if source else None
    if recalculate_sum and kind != "hwpx":
        raise ValueError("--recalculate-sum requires an HWPX source")
    checks={"package_crc":True,"internal_relationships":True,"merged_cell_continuations":True};issues=[]

    word_breaks = {}

    def inspect_main(main):
        word_breaks.update(_word_page_breaks(main))
        # An ordinary export may intentionally have only cached text. When
        # fields are present, equal cached values cannot prove equal formulas.
        if not recalculate_sum and next(main.iter(q("w:fldSimple"), q("w:fldChar"), q("w:instrText")), None) is None:
            return
        if __package__:
            from .word_sum_bindings import validate_word
        else:
            from word_sum_bindings import validate_word
        with ZipFile(source) as archive:
            checks["word_sum_fields"] = validate_word(archive, main, required=recalculate_sum)
        if not checks["word_sum_fields"]:
            issues.append({"check": "word_sum_fields"})

    live_sections = [] if kind == "hwpx" else None
    print_grids = [] if folder else None
    body_numbers = [] if kind == "hwpx" else None
    inline_cells = Counter() if kind == "hwpx" else None
    counts,grid,texts,charts=read_doc(docx, annotations=annotations if kind=="hwpx" else None,
                                     sections=live_sections, print_grids=print_grids, body_numbers=body_numbers,
                                     inline_cells=inline_cells, inspect_main=inspect_main if kind=="hwpx" else None)
    result={"ok":True,"docx":str(docx.resolve()),"counts":counts,"checks":checks,"issues":issues}
    result["unmapped_pua"]=unmapped_pua(docx)
    result["open_xml_sdk"] = sdk_validation(docx)
    if result["open_xml_sdk"].get("skipped"):
        result["skipped_checks"] = {"open_xml_schema": result["open_xml_sdk"]["reason"]}
    else:
        checks["open_xml_schema"] = result["open_xml_sdk"]["errors"] == 0
    if source:
        source=Path(source)
        # Native Word documents can intentionally use a symbol font's private
        # character map. Only HWP conversion promises Unicode normalization.
        if kind in ("hwpx","hwp5"):
            checks["no_unmapped_pua"]=not result["unmapped_pua"]
        if kind=="hwpx":
            if __package__:
                from .hwpx_image_checks import check_images
            else:
                from hwpx_image_checks import check_images
            invalid_totals = set()
            checks.update(controls_match(source,docx,invalid_totals=invalid_totals))
            image_evidence=check_images(source,docx)
            checks["picture_content_crop_order"]=image_evidence["ok"]
            result["picture_parity"]=image_evidence
            annotation_types = set()
            expected_sections = []
            expected_numbers = []
            expected_cells = Counter()
            expected_breaks = set()
            grid_src,img,chart_src,src_text,sizes,lists=source_model(source, annotation_types=annotation_types,
                                                               sections=expected_sections, body_numbers=expected_numbers,
                                                               inline_cells=expected_cells, page_breaks=expected_breaks)
            comparable = expected_breaks.intersection(word_breaks)
            if comparable:
                disabled = [key[1] + 1 for key in comparable if not word_breaks[key]]
                checks["explicit_page_breaks"] = not disabled
                if disabled:
                    issues.append({"check": "explicit_page_breaks", "paragraph": min(disabled)})
            checks["inline_picture_cells"] = expected_cells == inline_cells
            if not checks["inline_picture_cells"]:
                for side, delta in (("source", expected_cells - inline_cells), ("docx", inline_cells - expected_cells)):
                    if delta:
                        table, row, col = next(iter(delta))
                        issues.append({"check": "inline_picture_cells", "side": side,
                                       "table": table, "row": row, "col": col})
            if any(expected_numbers):
                checks["body_number_sequences"] = _same_body_numbers(expected_numbers, body_numbers)
            if annotation_types or annotations:
                linked = ('linked_boxes' in annotations or
                          ('linked_boxes' in annotation_types and counts['textboxes'] > 0))
                expected = _expected_annotations(source, linked_boxes=linked)
                if linked:
                    checks['linked_textboxes'] = (expected['linked_boxes'] is not None and
                                                   annotations.get('linked_boxes') == expected['linked_boxes'])
                    if not checks['linked_textboxes']:
                        issues.append({'check': 'linked_textboxes'})
                _compare_annotations(expected, annotations, checks, issues)
                # Accept only a proven permutation of entire comments. Keep
                # comparing the independently extracted source story text.
                if (checks["memo_ranges_and_contents"] and checks.get("comment_threads", True)
                        and texts.get("comment") == annotations.get("text")):
                    texts["comment"] = expected["native_comment_text"]
                # The XML order of note definitions need not follow their references.
                # Reorder only after proving the entire mapping and accounting for
                # every character in the actual part, including separator stories.
                for note in _NOTE_REFS.values():
                    if checks[note + "_positions_and_contents"] and texts.get(note) == annotations.get(note + "_text"):
                        texts[note] = expected[note + "_text"]
            checks.update(cell_coordinates=grid_src==grid,picture_instances=len(img)==counts["images"],
                          chart_parts=chart_src==charts and len(chart_src)==counts["charts"],
                          list_paragraphs=lists==counts["list_paragraphs"],
                          section_geometry=(expected_sections == live_sections
                                            and set(map(tuple, sizes)) <= set(map(tuple, counts["sizes_twips"]))))
            for k,s in src_text.items():
                # PAGE field caches/decorations are generated and verified separately.
                value=texts.get(k,"")
                checks["accepted_"+k+"_text"]=s==value and k not in invalid_totals
                if s!=value:
                    pos=next((i for i,(a,b) in enumerate(zip(s,value)) if a!=b),min(len(s),len(value)))
                    issue = {"story": k, "first_difference": pos, "source_chars": len(s), "docx_chars": len(value)}
                    if k != "comment":
                        issue.update(source=s[max(0, pos-12):pos+30], docx=value[max(0, pos-12):pos+30])
                    issues.append(issue)
            result["accepted_text_sha256"]={k:sha_text(v) for k,v in src_text.items()}
        elif kind=="hwp5":
            from .hwp5_parity import verify_source
            parity, result["source_records"] = verify_source(source, docx, counts, grid)
            checks.update(parity)
        else:
            rc,rg,rt,rh=read_doc(source)
            checks.update(source_document_bytes=digest(source)==digest(docx), cell_coordinates=rg==grid,accepted_text=rt==texts,chart_parts=rh==charts,images=rc["images"]==counts["images"])
    if folder:
        manifest=json.loads((folder/"manifest.json").read_text("utf8"))
        def member(name):
            item=(folder/name).resolve(strict=True)
            require(item.is_relative_to(folder.resolve()) and item.is_file(),f"Invalid pack member {name}")
            return item
        # Pages have their own PNG digests. The six artifacts below are
        # always published, even for packs built directly from a DOCX.
        required = {"source.docx", "document.pdf", "document.json", "document.md",
                    "overview_grid.png", "read_index.sqlite"}
        conversion = folder / "conversion_report.json"
        if conversion.is_file() or "original_source" in manifest:
            required.add(conversion.name)
        files = manifest["files"]
        missing = required.difference(files)
        if missing:
            issues.append({"check": "artifact_hashes", "missing_entries": sorted(missing)})
        source_hash = digest(member("source.docx"))
        checks["manifest_source_hash"] = manifest["source"]["sha256"] == source_hash
        checks["artifact_hashes"] = not missing and all(
            (source_hash if name == "source.docx" else digest(member(name))) == val for name, val in files.items())
        if conversion.is_file():
            report=json.loads(member(conversion.name).read_text("utf8"))
            checks["conversion_output_hash"]=report["output_sha256"]==source_hash
            checks["manifest_original_source_hash"] = (manifest.get("original_source", {}).get("sha256")
                                                       == report["input_sha256"])
            if source and kind!="docx":
                checks["original_source_hash"]=report["input_sha256"]==digest(source)
        evidence=manifest["renderer_evidence"]
        if "pid" in evidence:
            checks["private_word_pid"]=evidence["pid"] not in evidence["pids_before"]+evidence["pids_after"]
            before=set(evidence["pids_before"])
            after=set(evidence["pids_after"])
            checks["preexisting_word_pids"]=not (after-before)
            if before-after:result["concurrent_word_exits"]=sorted(before-after)
        model=json.loads((folder/"document.json").read_text("utf8"))
        with pymupdf.open(folder/"document.pdf") as pdf:
            result["visual_warnings"]=visual_sanity(pdf, model, explicit_docx_fonts(docx))
            checks["page_inventory"]=len(pdf)==len(manifest["pages"])==manifest["page_count"]
            png_ok=True;pdf_text_ok=len(model["pdf_pages"])==len(pdf)
            for page,item in zip(pdf,manifest["pages"]):
                source_text=page.get_text("dict",flags=pymupdf.TEXTFLAGS_DICT & ~pymupdf.TEXT_PRESERVE_IMAGES)
                actual=[span["text"] for block in source_text["blocks"] for line in block.get("lines",[]) for span in line["spans"]]
                stored=[span["text"] for line in model["pdf_pages"][page.number]["pdf_lines"] for span in line["spans"]]
                pdf_text_ok=pdf_text_ok and actual==stored
                path=member(item["png"])
                if digest(path)!=item["png_sha256"]:png_ok=False;break
                with Image.open(path) as im:
                    pix=page.get_pixmap(dpi=manifest["dpi"],colorspace=pymupdf.csRGB,alpha=False)
                    if im.size!=(pix.width,pix.height) or im.convert("RGB").tobytes()!=pix.samples:png_ok=False;break
            checks["pdf_png_pixels"]=png_ok
            checks["pdf_page_text_spans"]=pdf_text_ok
        if __package__:
            from .aiview.read_page import block_summary, document_blocks
            from .aiview.page_index import unpack
        else:
            from aiview.read_page import block_summary, document_blocks
            from aiview.page_index import unpack
        blocks = list(document_blocks(model))
        import sqlite3
        from contextlib import closing
        def valid_pages(value):
            return isinstance(value,list) and all(type(i) is int and 1<=i<=manifest["page_count"] for i in value)
        def page_lists(block):
            yield block.get("pages",[])
            yield block.get("ambiguous_pages",[])
            if block["kind"]=="table":
                for row in block["rows"]:
                    yield row.get("pages",[])
                    for cell in row["cells"]:yield cell.get("pages",[])
        checks["block_page_bounds"]=all(valid_pages(v) for b in blocks for v in page_lists(b))
        by_id={b["id"]:b for b in blocks}
        indexed=set()
        consistent=len(by_id)==len(blocks)
        uri=member("read_index.sqlite").as_uri()+"?mode=ro&immutable=1"
        with closing(sqlite3.connect(uri,uri=True)) as db:
            checks["page_index"] = _page_index_matches(db, manifest, model, blocks)
            for bid,kind,summary,detail in db.execute("select id,kind,summary,detail from blocks"):
                if bid in indexed:
                    consistent=False
                indexed.add(bid)
                b=by_id.get(bid)
                stored=unpack(detail)
                record=unpack(summary)
                summary_pages=record.get("pages",[])
                consistent=(consistent and b is not None and valid_pages(summary_pages)
                            and all(valid_pages(v) for v in page_lists(stored))
                            and kind==b["kind"] and _same_record(record, block_summary(b))
                            and b.get("pages",[])==summary_pages and stored==b)
        checks["block_page_index"]=consistent and indexed==set(by_id)
        inventory=Counter(b["kind"] for b in blocks)
        for kind,key in [("chart","charts"),("image","images")]:checks["pack_"+key]=inventory[kind]==counts[key]
        checks["pack_tables"] = inventory["table"] == len(print_grids)
        def topology_signature(cells):
            return tuple(sorted(tuple(cell) for cell in cells))
        pack_tables = [b for b in blocks if b["kind"] == "table"]
        pack_grids = [(len(table["rows"]), topology_signature(
            (ri, cell["col"], cell["rowspan"], cell["colspan"])
            for ri, row in enumerate(table["rows"]) for cell in row["cells"])) for table in pack_tables]
        checks["pack_logical_cell_coordinates"] = Counter(pack_grids) == Counter(
            (n, topology_signature(cells)) for n, cells in print_grids)
        word_pages = evidence.get("word_page_count")
        if word_pages is not None:
            checks["word_pdf_page_count"] = word_pages == manifest["page_count"] == evidence["pdf_page_count"]
        checks["pack_chart_series"]=sum(len(b["series"]) for b in blocks if b["kind"]=="chart")==counts["chart_series"]
        if __package__:
            from .aiview.verify_pack import check_chart_points, source_text_model, paragraph_text_mismatch, table_text_mismatch
        else:
            from aiview.verify_pack import check_chart_points, source_text_model, paragraph_text_mismatch, table_text_mismatch
        with ZipFile(docx) as z:
            result["verified_chart_points"]=check_chart_points(z,blocks)
            original = source_text_model(z)
            paragraph_issue = paragraph_text_mismatch(original, model)
            checks["pack_paragraph_text"] = paragraph_issue is None
            if paragraph_issue is not None:
                issues.append({"check": "pack_paragraph_text", **paragraph_issue})
            mismatch = table_text_mismatch(z, model, source=original) if print_grids or pack_tables else None
            checks["pack_table_cell_text"] = mismatch is None
            if mismatch is not None:
                issues.append({"check": "pack_table_cell_text", **mismatch})
        checks["pack_chart_caches"]=True
        result["pdf_pages"]=len(manifest["pages"])
    result["ok"]=all(checks.values())
    return result

