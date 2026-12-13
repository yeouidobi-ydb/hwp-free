"""Stage F3 helper for fill-back: Word check-box content controls (Mode B only).

The forward converter writes a Hancom `hp:checkBtn` as its printable mark
(`☐`/`☑`) followed by its caption (`hwpx_xml.button_label`). When a user
clicks that glyph in Word and inserts a check box, Word replaces the glyph by a
`w:sdt` holding `w14:checkbox` and often moves the paragraph's Db bookmark
start out of the paragraph (for example to the table row, just before the cell).
The strict path then loses the anchor (`ANCHOR_MISSING_OR_AMBIGUOUS`) or, with
the anchor, sees a `('control', 'checkbox')` extra
(`CONTENT_CONTROL_NOT_APPLIED`).

`normalize_checkbox_controls` rewrites such a control in the comparison view
(and the raw current document) to the forward form - one plain run holding
`☑` or `☐` - and puts the bookmark start back into the paragraph. The aligned
path's ordinary `set` op then writes the new state through
`hwpx_roundtrip._replace_source_text`, whose `kind == 'checkbox'` branch sets
`hp:checkBtn value` (CHECKED/UNCHECKED).

A control is rewritten only when every condition holds; otherwise it is left
for the existing report:
- the paragraph's anchor record has `kind == 'checkbox'`;
- each check-box `w:sdt` is a direct child of the paragraph, holds one glyph,
  and sits at one of the record's `check_positions`;
- the checked state in the raw document (`w14:checked`) agrees with the glyph;
- after the rewrite, the paragraph text equals the record text except at the
  check positions.

A check box inserted where the template has no `hp:checkBtn` stays
`CONTENT_CONTROL_NOT_APPLIED` (a new `hp:checkBtn` is future work).

Pure Python and lxml.
"""
from __future__ import annotations

import copy

from lxml import etree as ET

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'

CHECKED = '☑'     # ☑, what button_label writes for CHECKED
UNCHECKED = '☐'   # ☐
# Glyphs Word or a user may show for each state.
CHECKED_GLYPHS = ('☑', '☒')     # ☑ ☒
UNCHECKED_GLYPHS = ('☐', '□')   # ☐ □
_ON = ('1', 'true', 'on')
_OFF = ('0', 'false', 'off')


def w(name):
    return '{%s}%s' % (W, name)


def w14(name):
    return '{%s}%s' % (W14, name)


def _local(tag):
    return tag.rsplit('}', 1)[-1] if isinstance(tag, str) else ''


def _text(node):
    return ''.join(t.text or '' for t in node.iter(w('t')))


def is_checkbox_sdt(node):
    if node is None or node.tag != w('sdt'):
        return False
    props = node.find(w('sdtPr'))
    return props is not None and any(_local(x.tag) == 'checkbox' for x in props.iter() if isinstance(x.tag, str))


def _sdt_id(sdt):
    props = sdt.find(w('sdtPr'))
    node = props.find(w('id')) if props is not None else None
    return node.get(w('val')) if node is not None else None


def _sdt_glyph(sdt):
    """The single glyph shown by the control, or None if the content is not one plain glyph."""
    content = sdt.find(w('sdtContent'))
    if content is None:
        return None
    pieces = []
    for child in content:
        if not isinstance(child.tag, str):
            continue
        if child.tag != w('r'):
            return None
        for c in child:
            if c.tag == w('rPr'):
                continue
            if c.tag != w('t') or len(c):
                return None
            pieces.append(c.text or '')
    text = ''.join(pieces)
    return text if len(text) == 1 else None


def _raw_state(sdt):
    """True/False from `w14:checkbox/w14:checked`, or None if it cannot be read."""
    props = sdt.find(w('sdtPr'))
    box = next((x for x in props.iter() if _local(x.tag) == 'checkbox'), None) if props is not None else None
    if box is None:
        return None
    node = next((x for x in box if _local(x.tag) == 'checked'), None)
    return checkbox_state(node)


def checkbox_state(node):
    """Shared state semantics for new imports and template comparisons."""
    if node is None:
        return False
    value = next((v for k, v in node.attrib.items() if _local(k) == 'val'), None)
    if value is None or value.lower() in _ON:
        return True   # an on/off element without val is on
    if value.lower() in _OFF:
        return False
    return None


def _glyph_state(glyph):
    if glyph in CHECKED_GLYPHS:
        return True
    if glyph in UNCHECKED_GLYPHS:
        return False
    return None


def _nearest(node, tag):
    return next((a for a in node.iterancestors() if a.tag == tag), None)


def _bookmark_starts(root, name):
    return [m for m in root.iter(w('bookmarkStart')) if m.get(w('name')) == name]


def _row_anchor_names(row):
    names = []
    for mark in row.iter(w('bookmarkStart')):
        value = mark.get(w('name'), '')
        if value.startswith('Db'):
            names.append(value)
    return names


def _canonical(node):
    if node is None:
        return None
    return (node.tag, tuple(sorted(node.attrib.items())), (node.text or '').strip(),
            tuple(_canonical(c) for c in node if isinstance(c.tag, str)))


def _displaced_start(start, paragraph):
    """True if Word moved the start just in front of the paragraph's cell (or the paragraph).

    Only bookmark marks may sit between the start and the cell, and the
    paragraph must be the cell's first paragraph.
    """
    if _nearest(start, w('p')) is not None:
        return False
    holder = paragraph
    cell = paragraph.getparent()
    if cell is not None and cell.tag == w('tc'):
        if cell.find(w('p')) is not paragraph:
            return False
        holder = cell
    if start.getparent() is not holder.getparent():
        return False
    node = start.getnext()
    while node is not None and node is not holder:
        if _local(node.tag) not in ('bookmarkStart', 'bookmarkEnd'):
            return False
        node = node.getnext()
    return node is holder


def _end_in(paragraph, ident):
    return next((m for m in paragraph if m.tag == w('bookmarkEnd') and m.get(w('id')) == ident), None)


def _locate(baseline_view, current_view, name):
    """(paragraph, start, displaced) for an anchor in the current view, or None."""
    starts = _bookmark_starts(current_view, name)
    if len(starts) == 1:
        start = starts[0]
        p = _nearest(start, w('p'))
        if p is not None:
            return p, start, False
        # Displaced start: find the paragraph that holds its end.
        ends = [e for e in current_view.iter(w('bookmarkEnd')) if e.get(w('id')) == start.get(w('id'))]
        if len(ends) != 1:
            return None
        p = _nearest(ends[0], w('p'))
        if p is None or not _displaced_start(start, p):
            return None
        return p, start, True
    if starts:
        return None
    # The start is gone: use the baseline position, but only with an orphan end
    # and unchanged neighbouring anchors in the same row.
    originals = [m for m in _bookmark_starts(baseline_view, name)]
    if len(originals) != 1:
        return None
    original = _nearest(originals[0], w('p'))
    if original is None:
        return None
    try:
        p = current_view.find(baseline_view.getroottree().getelementpath(original))
    except (SyntaxError, ValueError):
        return None
    if p is None or p.tag != w('p'):
        return None
    known = {m.get(w('id')) for m in current_view.iter(w('bookmarkStart'))}
    orphans = [e for e in p if e.tag == w('bookmarkEnd') and e.get(w('id')) not in known]
    if len(orphans) != 1:
        return None
    oldrow, newrow = _nearest(original, w('tr')), _nearest(p, w('tr'))
    if oldrow is None or newrow is None:
        return None
    if [n for n in _row_anchor_names(oldrow) if n != name] != _row_anchor_names(newrow):
        return None
    oldtable, newtable = _nearest(original, w('tbl')), _nearest(p, w('tbl'))
    for prop in ('tblPr', 'tblGrid'):
        if _canonical(oldtable.find(w(prop))) != _canonical(newtable.find(w(prop))):
            return None
    return p, None, True


def _expected_text(paragraph, record):
    """The paragraph text with every check-box sdt shown as its forward glyph, or None."""
    pieces = []
    positions = []
    for child in paragraph:
        if is_checkbox_sdt(child):
            glyph = _sdt_glyph(child)
            state = _glyph_state(glyph)
            if state is None:
                return None
            positions.append(len(''.join(pieces)))
            pieces.append(CHECKED if state else UNCHECKED)
        elif child.tag == w('sdt'):
            return None
        else:
            pieces.append(_text(child))
    return ''.join(pieces), positions


def _replacement_run(sdt, glyph, raw):
    run = ET.Element(w('r'))
    if raw:
        # The control's own run properties are the formatting of the text it
        # replaced; the inner run carries Word's check-box font.
        props = sdt.find(w('sdtPr'))
        rpr = props.find(w('rPr')) if props is not None else None
        if rpr is None:
            inner = sdt.find(w('sdtContent'))
            inner = inner.find(w('r')) if inner is not None else None
            rpr = inner.find(w('rPr')) if inner is not None else None
            if rpr is not None:
                rpr = copy.deepcopy(rpr)
                for fonts in rpr.findall(w('rFonts')):
                    rpr.remove(fonts)
        if rpr is not None and (len(rpr) or rpr.attrib):
            run.append(copy.deepcopy(rpr))
    ET.SubElement(run, w('t')).text = glyph
    return run


def _raw_sdts(raw_current):
    found = {}
    for sdt in raw_current.iter(w('sdt')):
        if is_checkbox_sdt(sdt):
            found.setdefault(_sdt_id(sdt), []).append(sdt)
    return found


def normalize_checkbox_controls(baseline_view, current_view, raw_current, records):
    """Rewrite check-box controls over template check boxes; return the anchor names rewritten.

    `baseline_view`/`current_view` are the comparison views of the prepared and
    the edited `word/document.xml`; `raw_current` is the edited document before
    normalization (its sdt keeps `w14:checked w14:val`, which the view drops).
    Both `current_view` and `raw_current` are modified in place. Call it in
    `prepare_views`, after the other view repairs and before planning.
    """
    if raw_current is None:
        return []   # the checked state is only in the raw document
    raw_by_id = _raw_sdts(raw_current)
    done = []
    for record in records:
        if record.get('kind') != 'checkbox':
            continue
        name = record.get('name')
        positions = record.get('check_positions') or []
        original = record.get('text') or ''
        if not name or not positions or any(not isinstance(i, int) or not 0 <= i < len(original) for i in positions):
            continue
        found = _locate(baseline_view, current_view, name)
        if found is None:
            continue
        paragraph, start, displaced = found
        sdts = [c for c in paragraph if is_checkbox_sdt(c)]
        if not sdts or any(c.tag == w('sdt') and not is_checkbox_sdt(c) for c in paragraph):
            continue
        if any(is_checkbox_sdt(x) for x in paragraph.iter() if x.getparent() is not paragraph):
            continue   # a nested control (inside a hyperlink, field or another sdt)
        expected = _expected_text(paragraph, record)
        if expected is None:
            continue
        text, sdt_positions = expected
        if len(text) != len(original) or not set(sdt_positions) <= set(positions):
            continue
        if any(a != b for i, (a, b) in enumerate(zip(original, text)) if i not in positions):
            continue
        # Pair each view control with its raw control by w:id: the raw document
        # is not re-split like the view, so element paths may differ.
        pairs = []
        for sdt in sdts:
            ident = _sdt_id(sdt)
            matches = raw_by_id.get(ident, []) if ident is not None else []
            if len(matches) != 1:
                break
            raw_sdt = matches[0]
            state = _raw_state(raw_sdt)
            if state is None or state != _glyph_state(_sdt_glyph(sdt)) or _sdt_glyph(raw_sdt) != _sdt_glyph(sdt):
                break
            pairs.append((sdt, raw_sdt, state))
        if len(pairs) != len(sdts):
            continue
        raw_p = _nearest(pairs[0][1], w('p'))
        if raw_p is None or any(r.getparent() is not raw_p for _, r, _ in pairs):
            continue
        raw_start = None
        if displaced:
            raw_starts = _bookmark_starts(raw_current, name)
            if start is not None:
                if len(raw_starts) != 1 or not _displaced_start(raw_starts[0], raw_p):
                    continue
                raw_start = raw_starts[0]
            else:
                known = {m.get(w('id')) for m in raw_current.iter(w('bookmarkStart'))}
                if raw_starts or len([e for e in raw_p if e.tag == w('bookmarkEnd')
                                      and e.get(w('id')) not in known]) != 1:
                    continue
        # Rewrite: controls to glyph runs, then the bookmark start into the paragraph.
        for sdt, raw_sdt, state in pairs:
            glyph = CHECKED if state else UNCHECKED
            sdt.getparent().replace(sdt, _replacement_run(sdt, glyph, False))
            raw_sdt.getparent().replace(raw_sdt, _replacement_run(raw_sdt, glyph, True))
        if displaced:
            _restore_start(paragraph, start, name, view=True)
            _restore_start(raw_p, raw_start, name, view=False)
        done.append(name)
    return done


def _restore_start(paragraph, start, name, *, view):
    """Put the bookmark start first in the paragraph (after pPr), paired with its end."""
    if start is None:
        known = {m.get(w('id')) for m in paragraph.getroottree().getroot().iter(w('bookmarkStart'))}
        end = next(e for e in paragraph if e.tag == w('bookmarkEnd') and e.get(w('id')) not in known)
        start = ET.Element(w('bookmarkStart'), {w('id'): end.get(w('id')), w('name'): name})
    else:
        start.getparent().remove(start)
        start.tail = None
        end = _end_in(paragraph, start.get(w('id')))
    pos = 1 if len(paragraph) and paragraph[0].tag == w('pPr') else 0
    paragraph.insert(pos, start)
    if view and end is not None:
        # Views name a paragraph's own bookmark pair by the bookmark name.
        paragraph.remove(end)
        paragraph.append(end)
        start.set(w('id'), name)
        end.set(w('id'), name)


def checkbox_signature(root, names):
    """{anchor name: paragraph text with check-box controls shown as ☑/☐} for the named anchors."""
    out = {}
    for name in names:
        starts = _bookmark_starts(root, name)
        p = _nearest(starts[0], w('p')) if len(starts) == 1 else None
        if p is None:
            out[name] = None
            continue
        pieces = []
        for child in p:
            if is_checkbox_sdt(child):
                state = _glyph_state(_sdt_glyph(child))
                pieces.append('?' if state is None else (CHECKED if state else UNCHECKED))
            else:
                pieces.append(_text(child))
        out[name] = ''.join(pieces).replace('☒', CHECKED).replace('□', UNCHECKED)
    return out


def checkbox_gate(output_root, current_root, names):
    """Independent check: the forward conversion shows the same glyph and caption as the edited DOCX.

    `output_root` is the forward conversion of the written HWPX (`hp:checkBtn`
    → `☐`/`☑` + caption); `current_root` is the normalized edited document.
    Checked Word glyphs (`☒`) are equivalent to `☑`.
    """
    expected = checkbox_signature(current_root, names)
    actual = checkbox_signature(output_root, names)
    return [{'reason': 'CHECKBOX_NOT_CONSERVED', 'anchor': n, 'expected': expected[n], 'actual': actual[n]}
            for n in names if expected[n] is None or expected[n] != actual[n]]
