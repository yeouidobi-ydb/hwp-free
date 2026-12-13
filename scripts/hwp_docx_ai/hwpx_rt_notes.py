"""Stage F4: footnotes, endnotes and memos (Word comments) for both modes.

Footnotes and endnotes use the Mode A note control (`hwpx_writer._Writer._items`,
footnote branch): `hp:ctrl/hp:footNote|hp:endNote number=N/hp:subList/hp:p...`.
No Hancom-saved footnote or endnote sample was available, so
this XML is rebuilt from the forward reader and the Mode A writer; Hancom
display is an acceptance item, not verified here.

Memos follow the Hancom-saved structure (a MEMO field):
`hp:ctrl/hp:fieldBegin type="MEMO" fieldid="623209829"` with seven parameters
(Prop, Command, ID, Number, Author, MemoShapeIDRef=65535, CreateDateTime) and an
`hp:subList` holding the memo text, then the commented text, then
`hp:ctrl/hp:fieldEnd beginIDRef=<id>`. The two numbers inside the Command
string have no known meaning; they are derived from a hash of the memo, so the
output is deterministic. Word's "done" state has no HWPX field: such a memo is
written and `MEMO_DONE_STATE_NOT_APPLIED` is reported.

Character offsets (`note_items`, `memo_ranges`, `insert_ctrl_at`) count, in a
Word paragraph, the characters of `w:t` plus one per `w:tab`, `w:br`, `w:cr`,
`w:noBreakHyphen`, `w:softHyphen`; deleted text, field codes and the content
of nested text boxes are not counted. In an HWPX paragraph they count the
characters of `hp:t` plus one per `hp:tab` and `hp:lineBreak`; controls count 0.

Pure Python and lxml.
"""
from __future__ import annotations

import hashlib
import re
from xml.etree import ElementTree as StdET

from lxml import etree as LET

if __package__:
    from .hwpx_package import qn
else:
    from hwpx_package import qn

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
HP = "http://www.hancom.co.kr/hwpml/2011/paragraph"
MEMO_FIELD_ID = "623209829"     # 0x25256D65, Hancom's MEMO field type id
MEMO_SHAPE_DEFAULT = "65535"
_NOTE_PARTS = {"footnote": "word/footnotes.xml", "endnote": "word/endnotes.xml"}
_MEMO_PARTS = ("word/comments.xml", "word/commentsExtended.xml", "word/commentsIds.xml",
               "word/commentsExtensible.xml", "word/people.xml")


def _w(name):
    return "{%s}%s" % (W, name)


def _hp(name):
    return "{%s}%s" % (HP, name)


def _sub_list(parent):
    return StdET.SubElement(parent, qn("hp", "subList"), {
        "id": "", "textDirection": "HORIZONTAL", "lineWrap": "BREAK", "vertAlign": "TOP",
        "linkListIDRef": "0", "linkListNextIDRef": "0", "textWidth": "0", "textHeight": "0",
        "hasTextRef": "0", "hasNumRef": "0"})


def _write_story(writer, parent, blocks):
    sub = _sub_list(parent)
    writer.write_blocks(sub, blocks or [])
    if not len(sub):
        writer.write_blocks(sub, [{"kind": "p", "pPr": None, "runs": []}])
    return sub


# --------------------------------------------------------------------------- notes

def note_ctrl(writer, kind, blocks, number):
    """`hp:ctrl` (ElementTree) with one footnote or endnote written by `writer`."""
    if kind not in ("footnote", "endnote"):
        raise ValueError("note kind must be footnote or endnote")
    ctrl = StdET.Element(qn("hp", "ctrl"))
    note = StdET.SubElement(ctrl, qn("hp", "footNote" if kind == "footnote" else "endNote"), number=str(number))
    _write_story(writer, note, blocks)
    return ctrl


def has_note_properties(section_root, kind):
    """True when the section's `hp:secPr` defines `footNotePr`/`endNotePr`."""
    sec = section_root.find(".//" + _hp("secPr"))
    return sec is not None and sec.find(_hp("footNotePr" if kind == "footnote" else "endNotePr")) is not None


def build_note_ctrl(resources, kind, blocks, number, *, docx_parts=None, owner=None, section_root=None,
                    in_table=False):
    """Mode B: a detached lxml `hp:ctrl` holding a new footnote or endnote.

    `blocks` are `docx_source` blocks, or the Word `w:footnote`/`w:endnote`
    element (read with the styles of `docx_parts`). The note numbering of the
    template applies; `number` is the Word note id kept for reference.
    Refused with `NOTE_PROPERTIES_MISSING` when the template's first section
    (or `section_root`) has no note properties, and `NOTE_NOT_APPLIED` when the
    note cannot be written. Header entries are appended to `resources`.
    """
    if __package__:
        from .hwpx_rt_objects import InsertionRefused, _InsertWriter, _document, _reader, _to_std
    else:
        from hwpx_rt_objects import InsertionRefused, _InsertWriter, _document, _reader, _to_std
    if kind not in ("footnote", "endnote"):
        raise InsertionRefused("NOTE_NOT_APPLIED", "unknown note kind %r" % (kind,))
    with resources.transaction():
        root = section_root if section_root is not None else resources.section_root()
        if not has_note_properties(root, kind):
            raise InsertionRefused("NOTE_PROPERTIES_MISSING", "template section has no %sPr" %
                                   ("footNote" if kind == "footnote" else "endNote"))
        owner = owner or _NOTE_PARTS[kind]
        reader = _reader(docx_parts, "word/document.xml")
        if not isinstance(blocks, list):
            try:
                blocks = reader.blocks(_to_std(blocks), owner)
            except (ValueError, KeyError) as exc:
                raise InsertionRefused("NOTE_NOT_APPLIED", str(exc)) from exc
        diagnostics = resources.diagnostics
        writer = _InsertWriter(_document(reader.media, reader.numbering, diagnostics), resources,
                               resources.default_style_id(), in_table)
        diagnostics.extend(d for d in reader.diagnostics if d not in diagnostics)
        try:
            ctrl = note_ctrl(writer, kind, blocks, number)
        except (ValueError, KeyError) as exc:
            raise InsertionRefused("NOTE_NOT_APPLIED", str(exc)) from exc
        return writer.finish(ctrl)


def _word_offsets(paragraph, hit):
    """Walk a Word paragraph; call hit(node, offset) for every element, return the length."""
    offset = 0
    skip = {_w("del"), _w("instrText"), _w("delInstrText"), _w("txbxContent"), _w("pPr"), _w("rPr")}

    def walk(node):
        nonlocal offset
        for child in node:
            if not isinstance(child.tag, str) or child.tag in skip:
                continue
            hit(child, offset)
            if child.tag == _w("t"):
                offset += len(child.text or "")
            elif child.tag in (_w("tab"), _w("br"), _w("cr"), _w("noBreakHyphen"), _w("softHyphen")):
                offset += 1
            else:
                walk(child)
    walk(paragraph)
    return offset


def note_items(c_para, notes=None):
    """[(offset, kind, note)] of the note references in a Word paragraph.

    `notes` maps 'footnote'/'endnote' to the parsed `w:footnotes`/`w:endnotes`
    root (or the DOCX part bytes); `note` is then the matching note element,
    else the note id.
    """
    found = []

    def hit(node, offset):
        if node.tag in (_w("footnoteReference"), _w("endnoteReference")):
            kind = "footnote" if node.tag == _w("footnoteReference") else "endnote"
            found.append((offset, kind, node.get(_w("id"))))
    _word_offsets(c_para, hit)
    result = []
    for offset, kind, ident in found:
        note = ident
        root = (notes or {}).get(kind)
        if isinstance(root, (bytes, bytearray)):
            root = LET.fromstring(root, LET.XMLParser(resolve_entities=False, no_network=True))
        if root is not None:
            note = next((n for n in root.findall(_w(kind)) if n.get(_w("id")) == ident), ident)
        result.append((offset, kind, note))
    return result


def memo_ranges(c_para):
    """{comment id: [start, end]} of comment ranges/references in one Word paragraph.

    A range open at the end of the paragraph has end None; a reference without
    a range in this paragraph gives a zero-length range at the reference.
    """
    ranges = {}

    def hit(node, offset):
        ident = node.get(_w("id"))
        if node.tag == _w("commentRangeStart"):
            ranges[ident] = [offset, None]
        elif node.tag == _w("commentRangeEnd"):
            ranges.setdefault(ident, [None, None])[1] = offset
        elif node.tag == _w("commentReference") and ident not in ranges:
            ranges[ident] = [offset, offset]
    _word_offsets(c_para, hit)
    return ranges


def explain_note_parts(issues, ops, *, gained_relationships=None):
    """Drop package issues that planned notes and memos explain.

    `ops` are planned ops; `{'op': 'note', 'kind': 'footnote'|'endnote'}` and
    `{'op': 'memo'}` count. `UNREPRESENTED_PART_ADDED` for the note part of a
    planned kind, or for Word's comment parts when a memo is planned, is
    dropped. `UNREPRESENTED_RELATIONSHIP_CHANGE` of `word/document.xml` is
    dropped only when `gained_relationships` (the relationship type leaves the
    document gained, e.g. {'footnotes', 'comments'}) is given and every leaf
    is explained by a planned kind.
    """
    kinds = {op.get("kind") for op in ops if op.get("op") == "note"}
    memo = any(op.get("op") == "memo" for op in ops)
    parts = {_NOTE_PARTS[k] for k in kinds if k in _NOTE_PARTS}
    if memo:
        parts.update(_MEMO_PARTS)
    explained = {k + "s" for k in kinds}
    if memo:
        explained.update({"comments", "commentsExtended", "commentsIds", "commentsExtensible", "people"})
    kept = []
    for issue in issues:
        reason, part = issue.get("reason"), issue.get("part")
        if reason == "UNREPRESENTED_PART_ADDED" and part in parts:
            continue
        if reason == "UNREPRESENTED_RELATIONSHIP_CHANGE" and part == "word/document.xml" and \
                gained_relationships is not None and set(gained_relationships) <= explained and explained:
            continue
        kept.append(issue)
    return kept


# --------------------------------------------------------------------------- memos

def memo_author(value):
    """Author text safe inside the slash-separated MEMO command."""
    return re.sub(r"[/;\\\x00-\x1f]", "", str(value or ""))[:64]


def _memo_numbers(author, created, blocks, number):
    text = []
    for block in blocks or []:
        for run in block.get("runs", []) if isinstance(block, dict) else []:
            text.extend(i.get("text", "") for i in run.get("items", []) if i.get("kind") == "text")
    digest = hashlib.sha256(("%s\x00%s\x00%s\x00%s" % (author, created, number, "".join(text))).encode("utf-8")).digest()
    return int.from_bytes(digest[:4], "big"), int.from_bytes(digest[4:8], "big") & 0x1FFFFFF


def memo_ctrls(writer, field_id, number, author, blocks, created=None):
    """(begin `hp:ctrl`, end `hp:ctrl`) of one memo, ElementTree, body written by `writer`."""
    author = memo_author(author)
    created = created or ""
    first, second = _memo_numbers(author, created, blocks, number)
    begin_ctrl = StdET.Element(qn("hp", "ctrl"))
    begin = StdET.SubElement(begin_ctrl, qn("hp", "fieldBegin"), {
        "id": str(field_id), "type": "MEMO", "name": "", "editable": "1", "dirty": "1", "zorder": "1",
        "fieldid": MEMO_FIELD_ID, "metaTag": ""})
    params = StdET.SubElement(begin, qn("hp", "parameters"), cnt="7", name="")
    StdET.SubElement(params, qn("hp", "integerParam"), name="Prop").text = "0"
    StdET.SubElement(params, qn("hp", "stringParam"), name="Command").text = \
        "MEMO/%s/1/%d/%d/%s/\\;;" % (MEMO_SHAPE_DEFAULT, first, second, author)
    StdET.SubElement(params, qn("hp", "stringParam"), name="ID").text = "memo%d" % number
    StdET.SubElement(params, qn("hp", "integerParam"), name="Number").text = str(number)
    StdET.SubElement(params, qn("hp", "stringParam"), name="Author").text = author
    StdET.SubElement(params, qn("hp", "stringParam"), name="MemoShapeIDRef").text = MEMO_SHAPE_DEFAULT
    StdET.SubElement(params, qn("hp", "stringParam"), name="CreateDateTime").text = created
    _write_story(writer, begin, blocks)
    end_ctrl = StdET.Element(qn("hp", "ctrl"))
    StdET.SubElement(end_ctrl, qn("hp", "fieldEnd"), beginIDRef=str(field_id), fieldid=MEMO_FIELD_ID)
    return begin_ctrl, end_ctrl


def count_memos(*roots):
    """Number of MEMO fields in these section roots."""
    return sum(1 for root in roots for node in root.iter(_hp("fieldBegin")) if node.get("type") == "MEMO")


def _hwpx_pieces(para):
    """[(hp:t, index, length)] of a paragraph's direct runs: index -1 = t.text, k = tail of child k."""
    pieces = []
    for run in para.findall(_hp("run")):
        for t in run.findall(_hp("t")):
            pieces.append((t, -1, len(t.text or "")))
            for index, child in enumerate(t):
                if isinstance(child.tag, str) and child.tag in (_hp("tab"), _hp("lineBreak")):
                    pieces.append((t, ("child", index), 1))
                pieces.append((t, index, len(child.tail or "")))
    return pieces


def paragraph_length(para):
    return sum(length for _, _, length in _hwpx_pieces(para))


def insert_ctrl_at(para, offset, ctrl, *, char_pr_id=None):
    """Insert `ctrl` (lxml) into an HWPX paragraph at a character offset.

    The `hp:t` holding the offset is split in two inside its run, so the
    control sits between them. An offset at the end goes after the last text.
    `char_pr_id` is used only when the paragraph has no run.
    """
    if offset < 0:
        raise ValueError("negative offset")
    position = 0
    for t, index, length in _hwpx_pieces(para):
        if isinstance(index, tuple):        # hp:tab / hp:lineBreak
            position += length
            continue
        # The first text piece that reaches the offset: at a boundary the
        # control goes after the earlier text, before a following tab/break.
        if position <= offset <= position + length:
            local = offset - position
            tail = LET.Element(_hp("t"))
            if index == -1:
                tail.text, t.text = (t.text or "")[local:], (t.text or "")[:local]
                moved = list(t)
            else:
                child = t[index]
                tail.text, child.tail = (child.tail or "")[local:], (child.tail or "")[:local]
                moved = list(t)[index + 1:]
            for node in moved:
                tail.append(node)
            t.addnext(ctrl)
            if tail.text or len(tail):
                ctrl.addnext(tail)
            return ctrl
        position += length
    if offset > position:
        raise ValueError("offset %d is past the paragraph end (%d)" % (offset, position))
    # No hp:t in the paragraph: the control goes into its last run.
    runs = para.findall(_hp("run"))
    if not runs:
        run = LET.SubElement(para, _hp("run"), charPrIDRef=str(char_pr_id if char_pr_id is not None else 0))
        last = para.find(_hp("linesegarray"))
        if last is not None:
            last.addprevious(run)
        run.append(ctrl)
        return ctrl
    texts = runs[-1].findall(_hp("t"))
    if texts:
        texts[-1].addnext(ctrl)
    else:
        runs[-1].append(ctrl)
    return ctrl


def build_memo_runs(resources, author, blocks, start, end, *, para, number=None, created=None, done=False,
                    docx_parts=None, in_table=False):
    """Mode B: insert one memo into a template paragraph; returns (begin ctrl, end ctrl).

    `start`/`end` are character offsets in `para` (lxml `hp:p` of a template
    section; end None = start). `blocks` are `docx_source` blocks or the Word
    `w:comment` element. `number` defaults to one more than the memos in the
    template. `done` (Word's resolved state) is reported as
    `MEMO_DONE_STATE_NOT_APPLIED`. Refused with `NOTE_NOT_APPLIED`.
    """
    if __package__:
        from .hwpx_rt_objects import InsertionRefused, _InsertWriter, _document, _reader, _to_lxml, _to_std
    else:
        from hwpx_rt_objects import InsertionRefused, _InsertWriter, _document, _reader, _to_lxml, _to_std
    end = start if end is None else end
    if start is None or end < start:
        raise InsertionRefused("NOTE_NOT_APPLIED", "invalid memo range")
    snapshot = LET.tostring(para)
    with resources.transaction():
        try:
            reader = _reader(docx_parts, "word/document.xml")
            if not isinstance(blocks, list):
                blocks = reader.blocks(_to_std(blocks), "word/comments.xml")
            if number is None:
                number = resources.next_memo_number()
            diagnostics = resources.diagnostics
            writer = _InsertWriter(_document(reader.media, reader.numbering, diagnostics), resources,
                                   resources.default_style_id(), in_table)
            begin, finish = memo_ctrls(writer, 0, number, author, blocks, created)
            holder = StdET.Element("holder")
            holder.append(begin)
            holder.append(finish)
            holder = writer.finish(holder)
            begin, finish = holder[0], holder[1]
            length = paragraph_length(para)
            if end > length:
                raise ValueError("memo range ends past the paragraph (%d > %d)" % (end, length))
            insert_ctrl_at(para, end, finish)
            insert_ctrl_at(para, start, begin)
        except (ValueError, KeyError) as exc:
            restored = LET.fromstring(snapshot)
            para[:] = list(restored)
            raise InsertionRefused("NOTE_NOT_APPLIED", str(exc)) from exc
        if done:
            resources.diagnostics.append({"kind": "warning", "reason": "MEMO_DONE_STATE_NOT_APPLIED",
                                          "detail": "Word marked the comment done; HWPX memos have no such state"})
        return begin, finish


def memo_story_issues(hwpx_comments, word_comments):
    """Gate: [] when the memo bodies match the Word comment bodies in order.

    Both arguments are lists of body texts (forward-converted HWPX comments and
    the edited DOCX's comments), compared after whitespace normalisation.
    """
    def norm(values):
        return [re.sub(r"\s+", " ", v or "").strip() for v in values]
    if norm(hwpx_comments) != norm(word_comments):
        return [{"reason": "NOTE_NOT_CONSERVED", "detail": "memo bodies or their order differ"}]
    return []
