"""Stage D/E of the alignment path: formatting, lists, links, pictures and tables.

The alignment planner decides *where* a change goes (a template paragraph
reached through its anchor, or a place between two known neighbours). This
module writes the change into the template section and appends the header
entries, manifest items and BinData parts it needs. Existing template entries
are never modified, removed or renumbered:

- `TemplateResources` (hwpx_rt_objects) owns one shared header, the manifest
  and new BinData parts;
- `TemplateHeaderAppender` (hwpx_rt_formatting) appends charPr/paraPr,
  bullets, numberings and fonts to the same header tree.

Nothing here decides whether the result is correct: the conservation gate of
the alignment path converts the output again and compares its content with the
edited DOCX.
"""
from __future__ import annotations

import copy
import hashlib

from lxml import etree as ET

if __package__:
    from .hwpx_rt_objects import (TemplateResources, InsertionRefused, build_inserted_picture_run,
                                  build_inserted_table_para, picture_from_word_drawing)
    from .hwpx_rt_formatting import (TemplateHeaderAppender, build_hyperlink_runs, next_field_id,
                                     char_overrides, para_overrides, _own_runs, heading_from_word)
else:
    from hwpx_rt_objects import (TemplateResources, InsertionRefused, build_inserted_picture_run,
                                 build_inserted_table_para, picture_from_word_drawing)
    from hwpx_rt_formatting import (TemplateHeaderAppender, build_hyperlink_runs, next_field_id,
                                    char_overrides, para_overrides, _own_runs, heading_from_word)

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def w(name):
    return '{%s}%s' % (W, name)


def h(name):
    return '{%s}%s' % (HP, name)


class Additions:
    """Lazily opened shared resources of one output package."""

    def __init__(self, raw_template):
        self.raw = raw_template
        self._res = None
        self._header = None
        self.used = False
        self._without_page_break = {}

    def clear_inherited_page_break(self, p):
        """Separate a plain clone from the prototype's page-start style."""
        ident = p.get('paraPrIDRef')
        if ident is None or p.get('pageBreak') == '1':
            return
        if ident not in self._without_page_break:
            try:
                base = self.header._find('paraProperties', 'paraPr', ident)
            except KeyError:
                return
            setting = base.find('{http://www.hancom.co.kr/hwpml/2011/head}breakSetting')
            target = ident
            if setting is not None and setting.get('pageBreakBefore') in ('1', 'true', 'on'):
                target = self.header.ensure_para_pr(ident, {'page_break_before': False})
                self.used = True
            self._without_page_break[ident] = target
        p.set('paraPrIDRef', self._without_page_break[ident])

    @property
    def res(self):
        if self._res is None:
            self._res = TemplateResources(self.raw)
            self._template_entries = TemplateHeaderAppender(self._res.header)._snapshot
        return self._res

    @property
    def header(self):
        # TemplateResources undoes a failed insertion by replacing the header's
        # children with copies: an appender made before that holds a detached
        # refList, so make a new one on the live tree.
        refs = self.res.header.find('{http://www.hancom.co.kr/hwpml/2011/head}refList')
        if self._header is None or self._header.refs is not refs:
            self._header = TemplateHeaderAppender(self.res.header)
        return self._header

    def template_entries_unchanged(self):
        if self._res is None:
            return True
        now = TemplateHeaderAppender(self._res.header)._snapshot
        return all(now.get(key, [])[:len(items)] == items for key, items in self._template_entries.items())

    def package(self, roots, changed_parts):
        """Output bytes: changed sections serialized as the alignment path does."""
        sections = {part: ET.tostring(roots[part], encoding='UTF-8', xml_declaration=True) for part in changed_parts}
        if not self.template_entries_unchanged():
            raise ValueError('Template header entries changed')
        return self.res.to_bytes(sections)


# --------------------------------------------------------------------------- text positions

def docx_text(p):
    """w:t text of a paragraph's own runs (the offsets detect_formatting_deltas uses)."""
    return ''.join(''.join(t.text or '' for t in r.findall(w('t'))) for r in _own_runs(p))


def _t_text(t):
    return (t.text or '') + ''.join(sub.tail or '' for sub in t)


def hwpx_text(p):
    return ''.join(_t_text(t) for run in p.findall(h('run')) for t in run.findall(h('t')))


def _run_items(run):
    """Flatten a run into ('t', attrib) / ('ch', c) / ('el', sub) / ('/t',) / ('obj', child)."""
    items = []
    for child in run:
        if child.tag == h('t'):
            items.append(('t', dict(child.attrib)))
            for ch in child.text or '':
                items.append(('ch', ch))
            for sub in child:
                items.append(('el', sub))
                for ch in sub.tail or '':
                    items.append(('ch', ch))
            items.append(('/t',))
        else:
            items.append(('obj', child))
    return items


def _build_run(run, items, open_t):
    """A copy of `run` holding `items`; `open_t` is the attrib of a hp:t the slice starts inside."""
    new = ET.Element(run.tag, dict(run.attrib))
    current = None
    if open_t is not None:
        current = ET.SubElement(new, h('t'), open_t)
    for item in items:
        kind = item[0]
        if kind == 't':
            current = ET.SubElement(new, h('t'), item[1])
        elif kind == '/t':
            current = None
        elif kind == 'ch':
            if current is None:
                current = ET.SubElement(new, h('t'))
            if len(current):
                current[-1].tail = (current[-1].tail or '') + item[1]
            else:
                current.text = (current.text or '') + item[1]
        elif kind == 'el':
            if current is None:
                current = ET.SubElement(new, h('t'))
            sub = copy.deepcopy(item[1]); sub.tail = None
            current.append(sub)
        else:
            sub = copy.deepcopy(item[1])
            new.append(sub)
    return new


def split_runs(p, cuts):
    """Split the paragraph's runs so every offset in `cuts` falls on a run boundary.

    Offsets count characters of hp:t text (not tabs or line breaks). Returns
    [(start, end, run)] for every run holding text, in order.
    """
    cuts = sorted(set(cuts))
    pos = 0
    for run in list(p.findall(h('run'))):
        items = _run_items(run)
        length = sum(1 for x in items if x[0] == 'ch')
        inner = [c - pos for c in cuts if pos < c < pos + length]
        if inner:
            pieces = []; start = 0; seen = 0; open_t = None; last_t = None
            bounds = []
            for k, item in enumerate(items):
                if item[0] == 't':
                    last_t = item[1]
                elif item[0] == '/t':
                    last_t = None
                if item[0] == 'ch':
                    if seen in inner and k > start:
                        if items[k - 1][0] == 't' and k - 1 > start:
                            # The cut is at the start of a hp:t: cut before it.
                            bounds.append((start, k - 1, open_t))
                            start = k - 1; open_t = None
                        elif items[k - 1][0] != 't':
                            bounds.append((start, k, open_t))
                            start = k; open_t = last_t
                    seen += 1
            bounds.append((start, len(items), open_t))
            for a, b, t_attrib in bounds:
                seg = items[a:b]
                # A slice that starts inside a hp:t reopens it; drop its own stray closing tag.
                pieces.append(_build_run(run, seg, t_attrib))
            for piece in pieces:
                run.addprevious(piece)
            p.remove(run)
        pos += length
    out = []; pos = 0
    for run in p.findall(h('run')):
        n = sum(len(_t_text(t)) for t in run.findall(h('t')))
        if run.find(h('t')) is not None:
            out.append((pos, pos + n, run))
        pos += n
    return out


# --------------------------------------------------------------------------- formatting

_BULLET_GLYPHS = {'': '•', '': '▪', '': '➢', '': '❖', '': '✓', '': '■',
                  '': '□', 'o': '○', '': '●', '': '◆'}


def _list_definition(numbering, num_id, level):
    """(numFmt, lvlText, start) of a Word list level, or None."""
    if numbering is None:
        return None
    num = next((n for n in numbering.findall(w('num')) if n.get(w('numId')) == str(num_id)), None)
    if num is None:
        return None
    ref = num.find(w('abstractNumId'))
    abstract = next((a for a in numbering.findall(w('abstractNum'))
                     if ref is not None and a.get(w('abstractNumId')) == ref.get(w('val'))), None)
    if abstract is None:
        return None
    lvl = next((x for x in abstract.findall(w('lvl')) if x.get(w('ilvl')) == str(level)), None)
    if lvl is None:
        return None
    fmt = lvl.find(w('numFmt')); text = lvl.find(w('lvlText')); start = lvl.find(w('start'))
    try:
        first = int(start.get(w('val'))) if start is not None else 1
    except (TypeError, ValueError):
        first = 1
    return (fmt.get(w('val')) if fmt is not None else 'decimal', text.get(w('val'), '') if text is not None else '', first)


def _heading(appender, change, numbering):
    """ensure_para_pr heading for a list change (Stage F1: any Word level, multi-level numbering)."""
    after = change.get('after')
    if not after:
        return {'type': 'NONE'}
    return heading_from_word(appender, numbering, after.get('numId'), after.get('ilvl', 0))


def apply_formatting(node, delta, additions, numbering):
    """Apply one paragraph's formatting delta to its template paragraph.

    Returns the kinds that could not be applied. On any failure the paragraph
    is left unchanged and every kind is returned (an entry already appended
    to the header stays unreferenced).
    """
    appender = additions.header
    unmapped = []
    work = copy.deepcopy(node)
    # No transaction here: on a failure the paragraph is left unchanged and any
    # entry already appended stays unreferenced (append-only, harmless).
    try:
        paragraph = dict(delta['paragraph'])
        overrides, missing = para_overrides({k: v for k, v in paragraph.items() if k != 'list'})
        unmapped.extend(k for k in missing if k != 'list')
        if 'list' in paragraph:
            heading = _heading(appender, paragraph['list'], numbering)
            if heading is None:
                unmapped.append('list')
            else:
                overrides['heading'] = heading
        if overrides:
            work.set('paraPrIDRef', appender.ensure_para_pr(work.get('paraPrIDRef'), overrides))
        spans = [s for s in delta['runs']]
        if spans:
            ctext = delta.get('_ctext', '')
            if hwpx_text(work) == ctext:
                runs = split_runs(work, [x for s in spans for x in (s['start'], s['end'])])
                for span in spans:
                    values, missing = char_overrides(span['changes'])
                    unmapped.extend(missing)
                    if not values:
                        continue
                    for start, end, run in runs:
                        if start >= span['start'] and end <= span['end'] and end > start:
                            run.set('charPrIDRef', appender.ensure_char_pr(run.get('charPrIDRef'), values))
            elif len({repr(sorted(s['changes'].items())) for s in spans}) == 1 and \
                    sum(s['end'] - s['start'] for s in spans) == len(ctext):
                values, missing = char_overrides(spans[0]['changes'])
                unmapped.extend(missing)
                if values:
                    for run in work.findall(h('run')):
                        if run.find(h('t')) is not None:
                            run.set('charPrIDRef', appender.ensure_char_pr(run.get('charPrIDRef'), values))
            else:
                unmapped.extend(k for s in spans for k in s['changes'])
        if not additions.template_entries_unchanged():
            raise ValueError('template header entries changed')
    except (ValueError, KeyError, TypeError, IndexError):
        return sorted(set(delta['kinds']))
    if ET.tostring(work) != ET.tostring(node):
        for lines in work.findall(h('linesegarray')):
            work.remove(lines)
        node.attrib.clear(); node.attrib.update(work.attrib)
        node[:] = list(work)
        additions.used = True
    return sorted(set(unmapped))


# --------------------------------------------------------------------------- links and pictures

def paragraph_inserts(p):
    """New-object candidates of a DOCX paragraph with their text offsets.

    Returns [('link', start, end, rid)] for w:hyperlink with r:id and
    [('picture', offset, drawing)] for w:drawing elements, in document order.
    """
    out = []; pos = [0]

    def walk(node):
        for child in node:
            if not isinstance(child.tag, str):
                continue
            if child.tag == w('p'):
                continue
            if child.tag == w('hyperlink'):
                start = pos[0]
                walk(child)
                out.append(('link', start, pos[0], child.get('{%s}id' % R), child.get(w('anchor'))))
            elif child.tag == w('r'):
                for x in child:
                    if x.tag == w('t'):
                        pos[0] += len(x.text or '')
                    elif x.tag == w('drawing'):
                        out.append(('picture', pos[0], x))
            else:
                walk(child)
    walk(p)
    return out


def _insert_at(p, offset, element):
    """Insert a run at a text offset (after any leading control-only runs)."""
    runs = split_runs(p, [offset])
    if not runs:
        anchor = p.findall(h('run'))
        if anchor:
            anchor[-1].addnext(element)
        else:
            lines = p.find(h('linesegarray'))
            lines.addprevious(element) if lines is not None else p.append(element)
        return
    for start, end, run in runs:
        if start >= offset:
            run.addprevious(element); return
    runs[-1][2].addnext(element)


def apply_links(node, links, additions, section_roots):
    """Replace the text range of each external link by Hancom HYPERLINK field runs."""
    work = copy.deepcopy(node)
    # One allocator for every field added to the output (memos and tables built
    # later draw from the same one), above the ids already in the live sections.
    res = additions.res
    res.observe_field_id(next_field_id(*section_roots) - 1)
    for start, end, url in sorted(links, reverse=True):
        field_id = res.next_field_id()
        runs = split_runs(work, [start, end])
        inside = [r for s, e, r in runs if s >= start and e <= end and e > s]
        if not inside:
            raise ValueError('link text not found')
        text = ''.join(_t_text(t) for r in inside for t in r.findall(h('t')))
        if any(len(t) for r in inside for t in r.findall(h('t'))):
            raise ValueError('link text holds tabs or breaks')
        new = build_hyperlink_runs(url, text, inside[0].get('charPrIDRef'), field_id=field_id)
        for r in new:
            inside[0].addprevious(r)
        for r in inside:
            work.remove(r)
    for lines in work.findall(h('linesegarray')):
        work.remove(lines)
    node.attrib.clear(); node.attrib.update(work.attrib)
    node[:] = list(work)
    additions.used = True


def apply_pictures(node, pictures, additions, docx_parts, in_table):
    """Insert Word pictures (bytes from the DOCX) at their text offsets. Returns media part names used."""
    res = additions.res
    work = copy.deepcopy(node)
    used = []
    char_pr = next((r.get('charPrIDRef') for r in work.findall(h('run')) if r.get('charPrIDRef')), None)
    if char_pr is None:
        raise InsertionRefused('PICTURE_FORMAT_UNSUPPORTED', 'no character format in the paragraph')
    for offset, drawing, target in sorted(pictures, key=lambda x: -x[0]):
        data, mime, holder = picture_from_word_drawing(drawing, docx_parts)
        run = build_inserted_picture_run(res, data, mime, char_pr_id=char_pr, holder=holder, in_table=in_table)
        _insert_at(work, offset, run)
        used.append((target, hashlib.sha256(bytes(data)).hexdigest()))
    for lines in work.findall(h('linesegarray')):
        work.remove(lines)
    node.attrib.clear(); node.attrib.update(work.attrib)
    node[:] = list(work)
    additions.used = True
    return used


def build_table(additions, table, docx_parts, neighbour, in_cell):
    """An hp:p holding the Word table, formatted like its neighbouring template paragraph."""
    para_pr = neighbour.get('paraPrIDRef') if neighbour is not None else None
    style = neighbour.get('styleIDRef') if neighbour is not None else None
    run = neighbour.find(h('run')) if neighbour is not None else None
    char_pr = run.get('charPrIDRef') if run is not None else None
    para = build_inserted_table_para(additions.res, table, docx_parts=docx_parts, para_pr_id=para_pr,
                                     char_pr_id=char_pr, style_id=style, in_cell=in_cell)
    additions.used = True
    return para
