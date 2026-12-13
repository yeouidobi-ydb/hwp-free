"""Stage F3 helpers for fill-back: page, column and section breaks (Mode B only).

These helpers are standalone. They do not change the planner or the apply step;
the integration pass (F-I) calls them.

Word side (comparison views, w: namespace)
* `normalize_breaks(view_root)` rewrites Word's page and column breaks in a
  comparison view to the form the forward converter produces, and returns one
  `BreakMark` per break it rewrote. A break shape it does not recognize is left
  untouched, so the existing `PAGE_BREAK_NOT_APPLIED` report still fires.
  - an empty paragraph that holds only `w:br type="page"` is removed, and the
    next paragraph gets `w:pPr/w:pageBreakBefore`;
  - a page break inside a paragraph splits the paragraph; the second part gets
    `w:pageBreakBefore`;
  - a column break inside a paragraph splits the paragraph; the second part
    starts with `w:r/w:br type="column"` (the forward form of `columnBreak="1"`).
* `normalize_section_breaks(view_root)` removes `w:pPr/w:sectPr` from body
  paragraphs and returns one `SectionMark` per removed section break.
* `section_props_from_word(sectPr)` converts Word page settings to HWPX values
  with the unit rules of docx-to-hwpx (`hwpx_writer._Writer._section_properties`,
  copied here; that module is not imported).
* `section_change(baseline_sectPr, current_sectPr)` says whether a changed
  section can be applied by `apply_section_props` (only `pgSz`, `pgMar`,
  `cols` and `pgNumType` differ).
* `break_gate` and `section_gate` are independent checks: they compare the
  forward conversion of the output with the edited DOCX.

HWPX side (template sections, hp: namespace)
* `plan_page_break(anchor_name, split_offset, kind)` returns a `para_break` op.
* `apply_para_break(paragraph, offset, kind)` splits a template paragraph at a
  text offset and sets `pageBreak="1"` or `columnBreak="1"` on the second part.
* `apply_section_props(section_root, props)` edits the section's `hp:secPr`
  and `hp:colPr`.
* `split_section_roots(...)` moves the paragraphs from a split point to a new
  `hs:sec` and renumbers the following section parts.
  `apply_section_split(resources, ...)` hands the result to the F4 packager
  contract `resources.restructure_sections(order, roots)`, which owns the
  manifest, the spine and `secCnt`. Run it after every other op: anchor records
  address paragraphs by section part.

Pure Python and lxml.
"""
from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field

from lxml import etree as ET

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
HS = 'http://www.hancom.co.kr/hwpml/2011/section'

BREAK_KINDS = ('page', 'column')
_SECTION_PART = re.compile(r'Contents/section(\d+)\.xml')
# Word section settings that apply_section_props can write to a template section.
SECTION_PROP_TAGS = ('pgSz', 'pgMar', 'cols', 'pgNumType')
# Run children that carry no content in a comparison view.
_MARKS = ('bookmarkStart', 'bookmarkEnd')
_ON = ('1', 'true', 'on')


def w(name):
    return '{%s}%s' % (W, name)


def h(name):
    return '{%s}%s' % (HP, name)


def _local(tag):
    return tag.rsplit('}', 1)[-1] if isinstance(tag, str) else ''


class SectionRefused(ValueError):
    """A break or section change that cannot be written into the template.

    `reason` is a stable code for the unapplied list.
    """

    def __init__(self, reason, message=''):
        super().__init__(message or reason)
        self.reason = reason


@dataclass
class BreakMark:
    """One page or column break rewritten by `normalize_breaks`.

    `paragraph` is the view paragraph the break now precedes. `anchor` is the
    Db bookmark whose text the break splits (`offset` = characters of that
    anchor before the break), or the bookmark that starts `paragraph`
    (`offset` = 0), or None when the following paragraph has no anchor.

    `offset` counts w:t characters of the *edited* text. When the user also
    changed the anchor's text, the integration must map it onto the template
    text (the aligned path's text diff) before `split_paragraph`; unchanged
    text needs no mapping.
    """
    kind: str
    anchor: str | None
    offset: int | None
    paragraph: object
    shape: str


@dataclass
class SectionMark:
    """One section break removed by `normalize_section_breaks`.

    `index` counts body section breaks from 0. `last_paragraph` ends the
    section; `next_paragraph` (or None) starts the next one. `anchor`/`offset`
    work as in `BreakMark`. `sect_pr` is a copy of the removed `w:sectPr`.
    """
    index: int
    anchor: str | None
    offset: int | None
    last_paragraph: object
    next_paragraph: object
    sect_pr: object = field(repr=False, default=None)


# --------------------------------------------------------------------------- Word views

def _text(node):
    return ''.join(t.text or '' for t in node.iter(w('t')))


def _break_kind(run):
    """'page'/'column' if the run holds exactly one such break and nothing else."""
    if run.tag != w('r'):
        return None
    content = [c for c in run if isinstance(c.tag, str) and c.tag != w('rPr')]
    if len(content) != 1 or content[0].tag != w('br') or set(content[0].attrib.keys()) - {w('type'), w('clear')}:
        return None
    kind = content[0].get(w('type'))
    return kind if kind in BREAK_KINDS else None


def _has_page_break_before(p):
    ppr = p.find(w('pPr'))
    node = ppr.find(w('pageBreakBefore')) if ppr is not None else None
    return node is not None and str(node.get(w('val'), '1')).lower() in _ON


def _set_page_break_before(p):
    ppr = p.find(w('pPr'))
    if ppr is None:
        ppr = ET.Element(w('pPr'))
        p.insert(0, ppr)
    node = ppr.find(w('pageBreakBefore'))
    if node is None:
        # pageBreakBefore follows keepNext/keepLines and precedes the rest of pPr.
        after = [c for c in ppr if _local(c.tag) in ('pStyle', 'keepNext', 'keepLines')]
        node = ET.Element(w('pageBreakBefore'))
        if after:
            after[-1].addnext(node)
        else:
            ppr.insert(0, node)
    node.attrib.clear()


def _leading_column_break(p):
    """True if the paragraph's first content run is a lone column break (forward form)."""
    for c in p:
        if c.tag == w('pPr') or _local(c.tag) in _MARKS:
            continue
        return _break_kind(c) == 'column'
    return False


def _content_children(p):
    return [c for c in p if c.tag != w('pPr')]


def _is_blank(children):
    """No text-bearing or object child (bookmark marks only)."""
    return all(_local(c.tag) in _MARKS for c in children)


def _new_paragraph_like(p):
    new = ET.Element(p.tag, dict(p.attrib))
    ppr = p.find(w('pPr'))
    if ppr is not None:
        copied = copy.deepcopy(ppr)
        for c in list(copied):
            if c.tag in (w('sectPr'), w('pageBreakBefore')):
                copied.remove(c)
        if len(copied) or copied.attrib:
            new.append(copied)
    return new


def _bookmark_spans(root):
    """{name: (start_paragraph, end_paragraph)} of Db bookmarks, paired by w:id."""
    starts = {}
    for mark in root.iter(w('bookmarkStart')):
        name = mark.get(w('name'), '')
        if name.startswith('Db'):
            starts.setdefault(mark.get(w('id')), []).append((name, _nearest(mark, w('p'))))
    spans = {}
    for end in root.iter(w('bookmarkEnd')):
        found = starts.get(end.get(w('id')))
        if found and len(found) == 1 and found[0][1] is not None:
            spans[found[0][0]] = (found[0][1], _nearest(end, w('p')))
    return spans


def _nearest(node, tag):
    return next((a for a in node.iterancestors() if a.tag == tag), None)


def _first_anchor(p):
    for c in p:
        if c.tag == w('bookmarkStart') and c.get(w('name'), '').startswith('Db'):
            return c.get(w('name'))
        if c.tag not in (w('pPr'), w('bookmarkEnd'), w('bookmarkStart')):
            break
    return None


def _anchor_offset(body, spans, target):
    """(anchor, offset) of the bookmark that runs into `target` from an earlier paragraph."""
    paragraphs = [p for p in body if p.tag == w('p')]
    if target not in paragraphs:
        return None, None
    index = paragraphs.index(target)
    for name, (start, end) in spans.items():
        if start is None or end is None or start not in paragraphs or end not in paragraphs:
            continue
        i, j = paragraphs.index(start), paragraphs.index(end)
        if i < index <= j:
            offset = 0
            seen = False
            for c in start:
                if c.tag == w('bookmarkStart') and c.get(w('name')) == name:
                    seen = True
                elif seen:
                    offset += len(_text(c))
            offset += sum(len(_text(p)) for p in paragraphs[i + 1:index])
            return name, offset
    first = _first_anchor(target)
    return (first, 0) if first else (None, None)


def normalize_breaks(view_root):
    """Rewrite page and column breaks of body paragraphs to the forward form.

    Returns the rewritten breaks in document order. Only body-level paragraphs
    are rewritten (a page break inside a table cell has no HWPX equivalent).
    A break is left untouched (and so reported by the planner) when:
    - its run holds anything besides the break;
    - an empty break-only paragraph also holds a section break, or is the last
      body paragraph;
    - the following paragraph already starts a page or column.
    """
    body = view_root.find(w('body')) if view_root.tag != w('body') else view_root
    if body is None:
        return []
    pending = []   # (kind, target paragraph, shape)

    def mark(kind, target, shape):
        # Applied at once, so a later break sees that `target` already starts a page.
        if kind == 'page':
            _set_page_break_before(target)
        elif not _leading_column_break(target):
            run = ET.Element(w('r'))
            ET.SubElement(run, w('br'), {w('type'): 'column'})
            ppr = target.find(w('pPr'))
            lead = 0 if ppr is None else target.index(ppr) + 1
            while lead < len(target) and target[lead].tag == w('bookmarkStart'):
                lead += 1
            target.insert(lead, run)
        pending.append((kind, target, shape))

    def starts_break(p):
        return _has_page_break_before(p) or _leading_column_break(p)

    index = 0
    while index < len(body):
        p = body[index]
        index += 1
        if p.tag != w('p'):
            continue
        ppr = p.find(w('pPr'))
        if ppr is not None and ppr.find(w('sectPr')) is not None:
            continue
        children = _content_children(p)
        breaks = [i for i, c in enumerate(children) if _break_kind(c)]
        if (breaks and _break_kind(children[breaks[0]]) == 'column' and _is_blank(children[:breaks[0]])
                and not _is_blank(children[breaks[0] + 1:])):
            breaks = breaks[1:]   # a leading column break is already the forward form
        if not breaks:
            continue
        first = breaks[0]
        kind = _break_kind(children[first])
        before, after = children[:first], children[first + 1:]
        nxt = p.getnext()
        if _is_blank(before) and _is_blank(after):
            # A break-only paragraph: the break belongs to the next paragraph.
            if (before or after or starts_break(p) or nxt is None or nxt.tag != w('p') or starts_break(nxt)
                    or (nxt.find(w('pPr')) is not None and nxt.find(w('pPr')).find(w('sectPr')) is not None)):
                continue   # bookmarks, a second break or no next paragraph: left for the report
            body.remove(p)
            index -= 1
            mark(kind, nxt, 'empty_paragraph')
            continue
        if _is_blank(after):
            # A trailing break: it starts the next paragraph.
            if nxt is None or nxt.tag != w('p') or starts_break(nxt) or (
                    nxt.find(w('pPr')) is not None and nxt.find(w('pPr')).find(w('sectPr')) is not None):
                continue
            p.remove(children[first])
            mark(kind, nxt, 'trailing')
            index -= 1   # look at this paragraph again for an earlier break
            continue
        if _is_blank(before) and kind == 'page':
            # A leading page break: the paragraph itself starts a page.
            if starts_break(p):
                continue
            p.remove(children[first])
            mark(kind, p, 'leading')
            index -= 1
            continue
        # A break inside the paragraph: split it.
        new = _new_paragraph_like(p)
        for c in after:
            p.remove(c)
            new.append(c)
        p.remove(children[first])
        p.addnext(new)
        mark(kind, new, 'mid_paragraph')
        index -= 1   # the head may hold another break; the tail is visited next
    marks = []
    spans = _bookmark_spans(view_root)
    for kind, target, shape in pending:
        anchor, offset = _anchor_offset(body, spans, target)
        marks.append(BreakMark(kind, anchor, offset, target, shape))
    order = {id(p): i for i, p in enumerate(body)}
    marks.sort(key=lambda m: order.get(id(m.paragraph), -1))
    return marks


def normalize_section_breaks(view_root):
    """Remove body `w:pPr/w:sectPr` and return one `SectionMark` per removal.

    The integration must plan or report every returned mark: once removed from
    the view, the planner no longer sees the break. A `sectPr` inside a table
    cell or a text box is left untouched.
    """
    body = view_root.find(w('body')) if view_root.tag != w('body') else view_root
    if body is None:
        return []
    spans = _bookmark_spans(view_root)
    marks = []
    paragraphs = [p for p in body if p.tag == w('p')]
    for p in paragraphs:
        ppr = p.find(w('pPr'))
        sect = ppr.find(w('sectPr')) if ppr is not None else None
        if sect is None:
            continue
        nxt = p.getnext()
        while nxt is not None and nxt.tag != w('p') and nxt.tag != w('tbl'):
            nxt = nxt.getnext()
        anchor = offset = None
        if nxt is not None and nxt.tag == w('p'):
            anchor, offset = _anchor_offset(body, spans, nxt)
        marks.append(SectionMark(len(marks), anchor, offset, p, nxt, copy.deepcopy(sect)))
        ppr.remove(sect)
        if not len(ppr) and not ppr.attrib:
            p.remove(ppr)
    return marks


def body_section_properties(document_root):
    """Every `w:sectPr` of the body in section order (paragraph ones, then the body's own)."""
    body = document_root.find(w('body'))
    if body is None:
        return []
    found = [p.find(w('pPr')).find(w('sectPr')) for p in body
             if p.tag == w('p') and p.find(w('pPr')) is not None and p.find(w('pPr')).find(w('sectPr')) is not None]
    last = body.find(w('sectPr'))
    return found + ([last] if last is not None else [])


# --------------------------------------------------------------------------- Word page settings

def _attr(element, name, default=None):
    if element is None:
        return default
    return element.get(w(name), element.get(name, default))


def _int(element, name, default=0):
    value = _attr(element, name)
    return int(value) if value is not None else default


def section_props_from_word(sect_pr):
    """HWPX page settings of a Word `w:sectPr` (only the parts it states).

    Units follow docx-to-hwpx: twips x 5 = HWPUNIT; Word `header`/`footer`
    distances become HWPX `top`/`bottom`, and Word `top - header` becomes
    HWPX `header` (and likewise for the bottom). Returns a dict with any of
    `width`, `height`, `landscape`, `margin` (dict), `col` (dict) and
    `start_page`; raises `SectionRefused` on values docx-to-hwpx refuses.
    """
    props = {}
    if sect_pr is None:
        return props
    size = sect_pr.find(w('pgSz'))
    if size is not None:
        width = _int(size, 'w', 11906) * 5
        height = _int(size, 'h', 16838) * 5
        landscape = _attr(size, 'orient') == 'landscape'
        # The forward reader swaps portrait dimensions in NARROWLY mode.
        if landscape and width > height:
            width, height = height, width
        props.update(width=width, height=height, landscape='NARROWLY' if landscape else 'WIDELY')
    margins = sect_pr.find(w('pgMar'))
    if margins is not None:
        top = _int(margins, 'top', 1440)
        bottom = _int(margins, 'bottom', 1440)
        header = _int(margins, 'header', 720)
        footer = _int(margins, 'footer', 720)
        if min(top, bottom, header, footer, top - header, bottom - footer) < 0:
            raise SectionRefused('SECTION_PROPERTIES_UNSUPPORTED', 'Unsupported negative or overlapping page margins')
        props['margin'] = {key: value * 5 for key, value in {
            'top': header, 'header': top - header, 'bottom': footer, 'footer': bottom - footer,
            'left': _int(margins, 'left', 1440), 'right': _int(margins, 'right', 1440),
            'gutter': _int(margins, 'gutter', 0)}.items()}
    num = sect_pr.find(w('pgNumType'))
    if num is not None and _attr(num, 'start') is not None:
        props['start_page'] = _int(num, 'start')
    cols = sect_pr.find(w('cols'))
    if cols is not None:
        individual = cols.findall(w('col'))
        count = _int(cols, 'num', len(individual) or 1)
        if count < 1:
            raise SectionRefused('SECTION_PROPERTIES_UNSUPPORTED', 'Invalid section column count')
        equal = _attr(cols, 'equalWidth', '1') not in ('0', 'false', 'off')
        if not equal and len(individual) != count:
            raise SectionRefused('SECTION_PROPERTIES_UNSUPPORTED', 'Unequal section columns require explicit widths')
        props['col'] = {'colCount': count, 'sameSz': 1 if equal else 0,
                        'sameGap': _int(cols, 'space', 0) * 5,
                        'colSz': [(_int(c, 'w') * 5, _int(c, 'space') * 5) for c in individual]}
    return props


def _canonical(node):
    if node is None:
        return None
    return (node.tag, tuple(sorted((k, v) for k, v in node.attrib.items() if not _local(k).startswith('rsid'))),
            (node.text or '').strip(), tuple(_canonical(c) for c in node if isinstance(c.tag, str)))


def normalize_split_defaults(section):
    """Remove default spellings from a comparison view, never the saved DOCX."""
    if section is None:
        return
    for cols in section.findall(w('cols')):
        if cols.get(w('sep')) in ('0', 'false', 'off'):
            del cols.attrib[w('sep')]
    for num in section.findall(w('pgNumType')):
        if num.get(w('fmt')) == 'decimal':
            del num.attrib[w('fmt')]
        if not num.attrib and not len(num) and not (num.text or '').strip():
            section.remove(num)
    for rtl in section.findall(w('rtlGutter')):
        if (rtl.get(w('val')) in ('0', 'false', 'off') and len(rtl.attrib) == 1
                and not len(rtl) and not (rtl.text or '').strip()):
            section.remove(rtl)


def split_setting_changes(original, current):
    """Find changes the split writer cannot express, including sub-properties.

    Section starts, first-page mode and story inheritance have separate gates.
    Only the remaining values written by apply_section_props may differ.
    """
    written = {
        'pgSz': ('w', 'h', 'orient'),
        'pgMar': ('top', 'bottom', 'left', 'right', 'header', 'footer', 'gutter'),
        'pgNumType': ('start',),
        'cols': ('num', 'space', 'equalWidth'),
    }

    def residual(section):
        out = {}
        if section is None:
            return out
        section = copy.deepcopy(section)
        normalize_split_defaults(section)
        for node in section:
            if node.tag in (w('type'), w('titlePg'), w('headerReference'), w('footerReference')):
                continue
            name = _local(node.tag)
            if name in written and node.tag == w(name):
                for attr in written[name]:
                    node.attrib.pop(w(attr), None)
                if name == 'cols':
                    for col in node.findall(w('col')):
                        col.attrib.pop(w('w'), None)
                        col.attrib.pop(w('space'), None)
                        if not col.attrib and not len(col) and not (col.text or '').strip():
                            node.remove(col)
                if not node.attrib and not len(node) and not (node.text or '').strip():
                    continue
            out.setdefault(name, []).append(_canonical(node))
        return out

    before, after = residual(original), residual(current)
    return sorted(k for k in before.keys() | after.keys() if before.get(k) != after.get(k))


def section_change(baseline_sect_pr, current_sect_pr):
    """Classify a Word section difference.

    Returns ('same', {}) when nothing the template stores differs,
    ('props', props) when only `pgSz`/`pgMar`/`cols`/`pgNumType` differ (props
    are the current values of those settings), or ('refused', [tags]) naming
    the other children that differ (header/footer references, `titlePg`,
    `type`, ...). The integration keeps `SECTION_PROPERTIES_CHANGED` for the
    refused case.

    Header and footer references are compared by `w:type` only: Word
    renumbers relationship ids on every save, and `hwpx_rt_stories` pairs
    the story parts themselves. A reference type added or removed is still a
    refused difference here (`hwpx_rt_stories.section_reference_changes_only`
    decides whether stories explain it).
    """
    def children(node):
        out = {}
        for c in (node if node is not None else []):
            if not isinstance(c.tag, str):
                continue
            name = _local(c.tag)
            if name in ('headerReference', 'footerReference'):
                out.setdefault(name, []).append(c.get(w('type'), 'default'))
            else:
                out.setdefault(name, []).append(_canonical(c))
        for name in ('headerReference', 'footerReference'):
            if name in out:
                out[name].sort()
        return out
    a, b = children(baseline_sect_pr), children(current_sect_pr)
    if (baseline_sect_pr is None) != (current_sect_pr is None):
        return 'refused', ['sectPr']
    changed = sorted(k for k in a.keys() | b.keys() if a.get(k) != b.get(k))
    if baseline_sect_pr is not None and _canonical_attrs(baseline_sect_pr) != _canonical_attrs(current_sect_pr):
        changed.append('sectPr@')
    if not changed:
        return 'same', {}
    other = [k for k in changed if k not in SECTION_PROP_TAGS]
    if other:
        return 'refused', other
    holder = ET.Element(w('sectPr'))
    for tag in changed:
        node = current_sect_pr.find(w(tag))
        if node is None:
            return 'refused', [tag]   # a removed setting has no stated value to write
        holder.append(copy.deepcopy(node))
    return 'props', section_props_from_word(holder)


def _canonical_attrs(node):
    return tuple(sorted((k, v) for k, v in node.attrib.items() if not _local(k).startswith('rsid')))


# --------------------------------------------------------------------------- HWPX paragraphs

def plan_page_break(anchor_name, split_offset, kind):
    """The `para_break` op: split the anchor paragraph at `split_offset` (0 = no split)."""
    if kind not in BREAK_KINDS:
        raise SectionRefused('PAGE_BREAK_NOT_APPLIED', 'Unsupported break kind: %r' % (kind,))
    if not isinstance(split_offset, int) or isinstance(split_offset, bool) or split_offset < 0:
        raise SectionRefused('PAGE_BREAK_NOT_APPLIED', 'Invalid split offset: %r' % (split_offset,))
    if not anchor_name:
        raise SectionRefused('PAGE_BREAK_NOT_APPLIED', 'A break needs an anchored paragraph')
    return {'op': 'para_break', 'name': anchor_name, 'offset': split_offset, 'kind': kind}


def hwpx_text(p):
    """Characters of a paragraph's direct runs' hp:t (text and child tails)."""
    return ''.join((t.text or '') + ''.join(c.tail or '' for c in t)
                   for run in p.findall(h('run')) for t in run.findall(h('t')))


# Section-level elements that stay with the first paragraph of a section.
_PAGE_CTRLS = ('colPr', 'pageNum', 'pageHiding', 'newNum', 'header', 'footer', 'pageNumCtrl')


def _is_section_head(node):
    if node.tag == h('secPr'):
        return True
    return node.tag == h('ctrl') and any(_local(c.tag) in _PAGE_CTRLS for c in node)


def _trim(p, offset, total, head):
    """Keep the head ([0, offset)) or the tail ([offset, total)) of a paragraph's text.

    An object (control, picture, table, tab, line break) at text position `pos`
    belongs to the head when pos < offset, or when pos == offset == total (end
    of paragraph); otherwise to the tail. Section-head elements (hp:secPr and
    page-level controls) always stay in the head.
    """
    def in_head(pos):
        return pos < offset or pos == offset == total

    pos = 0
    for run in list(p.findall(h('run'))):
        for child in list(run):
            if child.tag != h('t'):
                keep = True if _is_section_head(child) and head else (
                    False if _is_section_head(child) else in_head(pos) == head)
                if not keep:
                    run.remove(child)
                continue
            text = child.text or ''
            start = pos
            pos += len(text)
            cut = min(max(offset - start, 0), len(text))
            child.text = (text[:cut] if head else text[cut:]) or None
            last = None   # the last kept node inside hp:t (None = hp:t text)
            for sub in list(child):
                at = pos
                tail = sub.tail or ''
                pos += len(tail)
                cut = min(max(offset - at, 0), len(tail))
                kept_tail = tail[:cut] if head else tail[cut:]
                if in_head(at) == head:
                    sub.tail = kept_tail or None
                    last = sub
                    continue
                child.remove(sub)
                if kept_tail:
                    if last is None:
                        child.text = (child.text or '') + kept_tail
                    else:
                        last.tail = (last.tail or '') + kept_tail
            if not (child.text or '') and not len(child) and len(run) > 1:
                run.remove(child)
    # Drop runs left without content (keeping one run for the paragraph style).
    for run in p.findall(h('run')):
        empty = all(c.tag == h('t') and not (c.text or '') and not len(c) for c in run)
        if empty and len(p.findall(h('run'))) > 1:
            p.remove(run)
    if not p.findall(h('run')):
        p.insert(0, ET.Element(h('run'), {'charPrIDRef': '0'}))


def _next_para_id(p):
    root = p.getroottree().getroot()
    best = -1
    for node in root.iter(h('p')):
        value = node.get('id', '')
        if value.isdigit() and int(value) < 2 ** 31:
            best = max(best, int(value))
    return best + 1


def split_paragraph(paragraph, offset, *, next_id=None):
    """Split a template paragraph after `offset` characters of hp:t text; return the second part.

    offset 0 returns `paragraph` itself (nothing to split). The second
    paragraph copies the attributes and run styles of the first; it takes the
    rest of the text and the objects at or after the split point, while
    `hp:secPr` and page-level controls stay in the first part. The layout
    caches (`hp:linesegarray`) of both parts are removed. `next_id` (callable)
    supplies the new paragraph id; by default the id follows the largest
    numeric paragraph id in the section.
    """
    if paragraph.tag != h('p') or paragraph.getparent() is None:
        raise SectionRefused('PARAGRAPH_SPLIT_NOT_APPLIED', 'Not a paragraph of a template section')
    original = hwpx_text(paragraph)
    total = len(original)
    if not isinstance(offset, int) or isinstance(offset, bool) or offset < 0 or offset > total:
        raise SectionRefused('PARAGRAPH_SPLIT_NOT_APPLIED', 'Split offset %r outside the paragraph text' % (offset,))
    if offset == 0:
        return paragraph
    if any(_local(x.tag) in ('subList', 'drawText') for x in paragraph.iter()):
        # Text of a table, text box or story inside the paragraph is not part
        # of the paragraph text, so the offset cannot place it.
        raise SectionRefused('PARAGRAPH_SPLIT_NOT_APPLIED', 'Paragraph holds an object with its own text')
    tail = copy.deepcopy(paragraph)
    for node in (paragraph, tail):
        for lines in node.findall(h('linesegarray')):
            node.remove(lines)
    _trim(paragraph, offset, total, True)
    _trim(tail, offset, total, False)
    for attr in ('pageBreak', 'columnBreak'):
        if tail.get(attr) is not None:
            tail.set(attr, '0')
    tail.set('id', str(next_id() if next_id is not None else _next_para_id(paragraph)))
    paragraph.addnext(tail)
    if hwpx_text(paragraph) != original[:offset] or hwpx_text(tail) != original[offset:]:
        raise SectionRefused('PARAGRAPH_SPLIT_NOT_APPLIED', 'Paragraph split did not keep the text')
    return tail


def apply_para_break(paragraph, offset, kind, *, next_id=None):
    """Write a `para_break` op into a template paragraph; return the paragraph after the break.

    offset 0 sets the flag on `paragraph` itself. Otherwise the paragraph is
    split (`split_paragraph`) and the second part gets `pageBreak="1"` or
    `columnBreak="1"`.
    """
    if kind not in BREAK_KINDS:
        raise SectionRefused('PAGE_BREAK_NOT_APPLIED', 'Unsupported break kind: %r' % (kind,))
    try:
        target = split_paragraph(paragraph, offset, next_id=next_id)
    except SectionRefused as exc:
        raise SectionRefused('PAGE_BREAK_NOT_APPLIED', str(exc)) from exc
    target.set('pageBreak' if kind == 'page' else 'columnBreak', '1')
    return target


# --------------------------------------------------------------------------- HWPX sections

def section_head(section_root):
    """(first paragraph, run holding hp:secPr, hp:secPr) of a template section."""
    first = section_root.find(h('p'))
    if first is None:
        raise SectionRefused('SECTION_PROPERTIES_CHANGED', 'Section has no paragraph')
    for run in first.findall(h('run')):
        sec = run.find(h('secPr'))
        if sec is not None:
            return first, run, sec
    raise SectionRefused('SECTION_PROPERTIES_CHANGED', 'Section has no secPr in its first paragraph')


def _col_pr(run):
    for ctrl in run.findall(h('ctrl')):
        col = ctrl.find(h('colPr'))
        if col is not None:
            return col
    return None


def apply_section_props(section_root, props):
    """Write `section_props_from_word` values to the section's secPr and colPr."""
    _, run, sec = section_head(section_root)
    page = sec.find(h('pagePr'))
    if any(k in props for k in ('width', 'height', 'landscape', 'margin')) and page is None:
        raise SectionRefused('SECTION_PROPERTIES_CHANGED', 'Section has no pagePr')
    for key in ('width', 'height', 'landscape'):
        if key in props:
            page.set(key, str(props[key]))
    if 'margin' in props:
        margin = page.find(h('margin'))
        if margin is None:
            margin = ET.SubElement(page, h('margin'))
        for key, value in props['margin'].items():
            margin.set(key, str(value))
    if 'start_page' in props:
        start = sec.find(h('startNum'))
        if start is None:
            raise SectionRefused('SECTION_PROPERTIES_CHANGED', 'Section has no startNum')
        start.set('page', str(props['start_page']))
    if 'col' in props:
        col = _col_pr(run)
        if col is None:
            ctrl = ET.Element(h('ctrl'))
            col = ET.SubElement(ctrl, h('colPr'), {'id': '', 'type': 'NEWSPAPER', 'layout': 'LEFT',
                                                   'colCount': '1', 'sameSz': '1', 'sameGap': '0'})
            sec.addnext(ctrl)
        values = props['col']
        for key in ('colCount', 'sameSz', 'sameGap'):
            col.set(key, str(values[key]))
        for old in col.findall(h('colSz')):
            col.remove(old)
        for width, gap in values.get('colSz', []):
            ET.SubElement(col, h('colSz'), {'width': str(width), 'gap': str(gap)})


def _section_number(name):
    match = _SECTION_PART.fullmatch(name or '')
    return int(match.group(1)) if match else None


def split_section_roots(order, roots, section_part, split_p, *, head_props=None, tail_props=None):
    """Move `split_p` and the paragraphs after it to a new section.

    `order` lists the section part names in spine order; they must be
    `Contents/section0.xml` .. `Contents/section{n-1}.xml`. `roots` maps those
    names to lxml `hs:sec` roots; `split_p` must be a top-level paragraph of
    `roots[section_part]` other than its first. The new section's first
    paragraph gets a deep copy of the original `hp:secPr` and `hp:colPr`
    control (header, footer and page-number controls are not copied).
    `head_props`/`tail_props` (from `section_props_from_word`) then override
    the settings of the two parts.

    Returns (new_order, new_roots, new_part). The input roots are modified in
    place; the sections after the split are renamed, so every later lookup must
    use the new names.
    """
    order = list(order)
    if section_part not in order or set(order) != set(roots):
        raise SectionRefused('SECTION_BREAK_NOT_APPLIED', 'Section order and roots disagree')
    if [_section_number(n) for n in order] != list(range(len(order))):
        raise SectionRefused('SECTION_BREAK_NOT_APPLIED', 'Section parts are not numbered 0..n-1 in spine order')
    root = roots[section_part]
    if split_p.getparent() is not root or split_p.tag != h('p'):
        raise SectionRefused('SECTION_BREAK_NOT_APPLIED', 'Split point is not a top-level paragraph of the section')
    paragraphs = root.findall(h('p'))
    if split_p is paragraphs[0]:
        raise SectionRefused('SECTION_BREAK_NOT_APPLIED', 'Cannot split before the first paragraph of a section')
    first, run, sec = section_head(root)
    col = _col_pr(run)
    new_root = ET.Element(root.tag, dict(root.attrib), nsmap=root.nsmap)
    moving = [split_p] + list(split_p.itersiblings())
    for node in moving:
        new_root.append(node)
    target_run = split_p.find(h('run'))
    if target_run is None:
        target_run = ET.Element(h('run'), {'charPrIDRef': run.get('charPrIDRef', '0')})
        split_p.insert(0, target_run)
    target_run.insert(0, copy.deepcopy(sec))
    if col is not None:
        ctrl = ET.Element(h('ctrl'))
        ctrl.append(copy.deepcopy(col))
        target_run.insert(1, ctrl)
    if split_p.get('pageBreak') == '1':
        split_p.set('pageBreak', '0')   # the new section already starts a page
    if head_props:
        apply_section_props(root, head_props)
    if tail_props:
        apply_section_props(new_root, tail_props)
    position = order.index(section_part)
    sequence = [roots[n] for n in order]
    sequence.insert(position + 1, new_root)
    new_order = ['Contents/section%d.xml' % i for i in range(len(sequence))]
    new_roots = dict(zip(new_order, sequence))
    return new_order, new_roots, new_order[position + 1]


def apply_section_split(resources, roots, section_part, split_p, *, head_props=None, tail_props=None, order=None):
    """Split a section and hand the package change to the F4 packager.

    `resources` must offer `restructure_sections(order, roots)` (F4 contract:
    renames section parts, updates the manifest, spine and `secCnt`). Returns
    the new section part name and the new roots mapping.
    """
    restructure = getattr(resources, 'restructure_sections', None)
    if restructure is None:
        raise SectionRefused('SECTION_BREAK_NOT_APPLIED', 'The packager cannot add a section part')
    if order is None:
        order = sorted(roots, key=lambda n: (_section_number(n) is None, _section_number(n) or 0, n))
    new_order, new_roots, new_part = split_section_roots(order, roots, section_part, split_p,
                                                         head_props=head_props, tail_props=tail_props)
    restructure(new_order, new_roots)
    return new_part, new_roots


# --------------------------------------------------------------------------- gates

def break_signature(document_root):
    """[(kind, paragraph text)] of every page/column break of the body, after normalization."""
    root = copy.deepcopy(document_root)
    normalize_breaks(root)
    body = root.find(w('body'))
    out = []
    for p in (body if body is not None else []):
        if p.tag != w('p'):
            continue
        if _has_page_break_before(p):
            out.append(('page', _text(p)))
        if _leading_column_break(p):
            out.append(('column', _text(p)))
        for run in _content_children(p):
            kind = _break_kind(run)
            if kind and not (kind == 'column' and _leading_column_break(p) and run is _first_content(p)):
                out.append((kind + '-unnormalized', _text(p)))
    return out


def _first_content(p):
    for c in p:
        if c.tag != w('pPr') and _local(c.tag) not in _MARKS:
            return c
    return None


def break_gate(output_root, current_root):
    """Independent check: page and column breaks of the output = the edited DOCX.

    Both roots are Word documents: `output_root` is the forward conversion of
    the written HWPX. Returns a list of mismatches (empty = conserved).
    """
    expected, actual = break_signature(current_root), break_signature(output_root)
    if expected == actual:
        return []
    return [{'reason': 'PAGE_BREAK_NOT_CONSERVED', 'expected': expected, 'actual': actual}]


def section_signature(document_root):
    """Page size, orientation, margins, columns and start page of every body section."""
    out = []
    for sect in body_section_properties(document_root):
        size = sect.find(w('pgSz'))
        margin = sect.find(w('pgMar'))
        cols = sect.find(w('cols'))
        num = sect.find(w('pgNumType'))
        out.append({
            'pgSz': None if size is None else (_int(size, 'w', 11906), _int(size, 'h', 16838),
                                               _attr(size, 'orient') == 'landscape'),
            'pgMar': None if margin is None else tuple(_int(margin, k, d) for k, d in (
                ('top', 1440), ('right', 1440), ('bottom', 1440), ('left', 1440),
                ('header', 720), ('footer', 720), ('gutter', 0))),
            'cols': None if cols is None else (_int(cols, 'num', len(cols.findall(w('col'))) or 1),
                                               _int(cols, 'space', 0),
                                               tuple((_int(c, 'w'), _int(c, 'space')) for c in cols.findall(w('col')))),
            'start': None if num is None or _attr(num, 'start') is None else _int(num, 'start'),
        })
    return out


def _close(a, b, tolerance):
    if a is None or b is None:
        return a == b
    if isinstance(a, (tuple, list)):
        return len(a) == len(b) and all(_close(x, y, tolerance) for x, y in zip(a, b))
    if isinstance(a, bool) or isinstance(b, bool):
        return a == b
    if isinstance(a, int) and isinstance(b, int):
        return abs(a - b) <= tolerance
    return a == b


def section_gate(output_root, current_root, *, tolerance=1):
    """Independent check: section count and page settings (±`tolerance` twips; ×5 rounding)."""
    expected, actual = section_signature(current_root), section_signature(output_root)
    problems = []
    if len(expected) != len(actual):
        return [{'reason': 'SECTION_NOT_CONSERVED', 'expected': len(expected), 'actual': len(actual)}]
    for index, (a, b) in enumerate(zip(expected, actual)):
        for key in ('pgSz', 'pgMar', 'cols', 'start'):
            if a[key] is None:
                continue   # unstated in Word: the template value applies
            if not _close(a[key], b[key], tolerance):
                problems.append({'reason': 'SECTION_NOT_CONSERVED', 'section': index, 'property': key,
                                 'expected': a[key], 'actual': b[key]})
    return problems
