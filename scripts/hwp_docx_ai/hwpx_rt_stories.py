"""Stage F3 helpers for fill-back: header and footer stories (Mode B only).

Header and footer paragraphs carry no anchors (`embed_anchors` marks body
paragraphs only), so a story is paired by position:

    template `hp:header`/`hp:footer` control (section, kind, applyPageType)
      <-> the prepared DOCX part the forward converter wrote for it
          (`Engine.header(kind, apply)`: BOTH/ODD_PAGE -> default, EVEN_PAGE -> even)
      <-> the edited DOCX part that the same section's `w:headerReference` /
          `w:footerReference` of the same `w:type` points to.

Parts are found through each package's own relationships. Word renames parts
on save (for example the prepared `header1.xml` default story is `header2.xml`
after the save), so part names and relationship ids are never compared.

* `map_stories(template_roots, baseline_parts, current_parts)` returns one
  `StoryPair` per (section, kind, type) seen on any side.
* `plan_story_edits(pair)` returns `story_set` ops or a `StoryRefusal`.
  The template paragraphs must show the same content as the prepared part
  (this proves the pairing); the prepared and edited parts must have the same
  number of paragraphs. A part Word added is ignored only if it shows nothing
  new: empty, equal to the default story, or not displayed (a `first` story
  without `w:titlePg`, an `even` story without `w:evenAndOddHeaders`).
* `apply_story_edits(template_roots, ops)` writes the ops. A new PAGE field
  becomes `hp:ctrl/hp:autoNum numType="PAGE"` (the docx-to-hwpx form).
* `story_gate(output_parts, current_parts, pairs)` is the independent check
  on the forward conversion of the output.
* `section_reference_changes_only(...)` and `explain_story_issues(...)` let
  the integration clear the package issues these stories explain.

Pure Python and lxml.
"""
from __future__ import annotations

import copy
import posixpath
from dataclasses import dataclass, field

from lxml import etree as ET

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PR = 'http://schemas.openxmlformats.org/package/2006/relationships'
MAIN = 'word/document.xml'
RELS = 'word/_rels/document.xml.rels'
SETTINGS = 'word/settings.xml'

KINDS = ('header', 'footer')
TYPES = ('default', 'even', 'first')
# Template applyPageType -> the Word reference type the forward converter writes.
APPLY_TO_TYPE = {'BOTH': 'default', 'ODD_PAGE': 'default', 'EVEN_PAGE': 'even'}
TYPE_TO_APPLY = {'default': 'BOTH', 'even': 'EVEN_PAGE'}
PAGE = ('page',)
_ON = ('1', 'true', 'on')
_IGNORED_RUN = {'rPr', 'lastRenderedPageBreak', 'proofErr', 'noProof'}
_IGNORED_PARA = {'pPr', 'bookmarkStart', 'bookmarkEnd', 'proofErr', 'permStart', 'permEnd'}
_COMPUTED = {'PAGE': PAGE, 'NUMPAGES': ('numpages',)}
_AUTO_NUM = {'PAGE': PAGE, 'TOTAL_PAGE': _COMPUTED['NUMPAGES']}
_NUM_TYPE = {token: kind for kind, token in _AUTO_NUM.items()}


def w(name):
    return '{%s}%s' % (W, name)


def h(name):
    return '{%s}%s' % (HP, name)


def _local(tag):
    return tag.rsplit('}', 1)[-1] if isinstance(tag, str) else ''


def _parse(data):
    parser = ET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, huge_tree=False)
    return ET.fromstring(data, parser)


class StoryRefusal(ValueError):
    """A story change that cannot be written into the template (`reason` = stable code)."""

    def __init__(self, reason, message='', **detail):
        super().__init__(message or reason)
        self.reason = reason
        self.detail = detail


@dataclass
class StoryPair:
    """One (section, kind, Word reference type) story on the three sides.

    `controls` are the template controls in document order (their subList
    paragraphs are concatenated, as the forward converter appends them to one
    part). `baseline`/`current` are lists of paragraph token tuples, or None
    when the side has no such story. `displayed` is False when Word would not
    show the edited story (see module doc). `note` names a forward-only
    source of the prepared part (`pageNum` or `hideFirst`).
    `sections_match` is False when the template, prepared and edited
    documents have different section counts: pairing by section index is
    then unproven, so every changed story is refused and no issue is cleared.
    """
    section_index: int
    section_part: str
    kind: str
    word_type: str
    controls: list = field(default_factory=list, repr=False)
    baseline_part: str | None = None
    current_part: str | None = None
    baseline: list | None = None
    current: list | None = None
    template: list | None = None
    displayed: bool = True
    default_current: list | None = None
    note: str | None = None
    sections_match: bool = True


# --------------------------------------------------------------------------- Word stories

def word_paragraph_tokens(p):
    """Content tokens of a Word story paragraph.

    Characters are strings; `'\\t'` and `'\\n'` stand for tabs and line breaks;
    `('page',)` and `('numpages',)` represent page fields (their results ignored). Any
    other content becomes `('other', tag)`, so such a paragraph can be
    compared but never rewritten.
    """
    tokens = []
    state = {'field': None}   # None | 'instr' | 'result'
    instr = []

    def run(r):
        for c in r:
            if not isinstance(c.tag, str):
                continue
            name = _local(c.tag)
            if name == 'fldChar':
                kind = c.get(w('fldCharType'))
                if kind == 'begin':
                    if state['field'] is not None:
                        tokens.append(('other', 'nestedField'))
                    state['field'] = 'instr'
                    instr.clear()
                elif kind == 'separate':
                    state['field'] = 'result'
                    _field(''.join(instr))
                elif kind == 'end':
                    if state['field'] == 'instr':
                        _field(''.join(instr))
                    state['field'] = None
                continue
            if state['field'] == 'instr':
                if name == 'instrText':
                    instr.append(c.text or '')
                continue
            if state['field'] == 'result':
                continue   # a field result is computed
            if c.tag == w('t'):
                tokens.extend(c.text or '')
            elif c.tag == w('tab'):
                tokens.append('\t')
            elif c.tag in (w('br'), w('cr')) and c.get(w('type')) in (None, 'textWrapping'):
                tokens.append('\n')
            elif name in _IGNORED_RUN:
                continue
            else:
                tokens.append(('other', name))

    def _field(text):
        words = text.split()
        if words and words[0].upper() in _COMPUTED and len(words) <= 3:
            tokens.append(_COMPUTED[words[0].upper()])
        else:
            tokens.append(('other', 'field:' + (words[0].upper() if words else '')))

    def walk(node):
        for c in node:
            if not isinstance(c.tag, str):
                continue
            name = _local(c.tag)
            if c.tag == w('r'):
                run(c)
            elif c.tag == w('fldSimple'):
                _field(c.get(w('instr')) or '')
            elif c.tag in (w('smartTag'), w('customXml')):
                walk(c)
            elif name in _IGNORED_PARA:
                continue
            else:
                tokens.append(('other', name))
    walk(p)
    return tuple(tokens)


def word_story_tokens(data):
    """[paragraph tokens] of a header/footer part; a non-paragraph block becomes ('other', tag)."""
    root = _parse(data) if isinstance(data, (bytes, bytearray)) else data
    out = []
    for c in root:
        if not isinstance(c.tag, str):
            continue
        if c.tag == w('p'):
            out.append(word_paragraph_tokens(c))
        elif _local(c.tag) in ('bookmarkStart', 'bookmarkEnd', 'proofErr'):
            continue
        else:
            out.append((('other', _local(c.tag)),))
    return out


def _rels(parts, name):
    folder, base = posixpath.split(name)
    path = posixpath.join(folder, '_rels', base + '.rels')
    if path not in parts:
        return {}
    out = {}
    for node in _parse(parts[path]):
        if node.tag == '{%s}Relationship' % PR and node.get('TargetMode', 'Internal') == 'Internal':
            target = posixpath.normpath(posixpath.join(folder, node.get('Target', '')))
            out[node.get('Id')] = target
    return out


def word_story_references(parts):
    """Per body section (in order): {(kind, type): part name} and the section's titlePg flag."""
    if MAIN not in parts:
        return []
    root = _parse(parts[MAIN])
    body = root.find(w('body'))
    if body is None:
        return []
    rels = _rels(parts, MAIN)
    sections = [p.find(w('pPr')).find(w('sectPr')) for p in body
                if p.tag == w('p') and p.find(w('pPr')) is not None and p.find(w('pPr')).find(w('sectPr')) is not None]
    last = body.find(w('sectPr'))
    if last is not None:
        sections.append(last)
    out = []
    for sect in sections:
        refs = {}
        for kind in KINDS:
            for node in sect.findall(w(kind + 'Reference')):
                typ = node.get(w('type'), 'default')
                target = rels.get(node.get('{%s}id' % R))
                if target is not None:
                    refs[(kind, typ)] = target
        title = sect.find(w('titlePg'))
        refs['titlePg'] = title is not None and str(title.get(w('val'), '1')).lower() in _ON
        out.append(refs)
    return out


def even_and_odd(parts):
    if SETTINGS not in parts:
        return False
    node = _parse(parts[SETTINGS]).find(w('evenAndOddHeaders'))
    return node is not None and str(node.get(w('val'), '1')).lower() in _ON


# --------------------------------------------------------------------------- template stories

def template_paragraph_tokens(p):
    """Content tokens of a template story paragraph (same token model as Word)."""
    tokens = []
    for run in p:
        if run.tag == h('linesegarray'):
            continue
        if run.tag != h('run'):
            tokens.append(('other', _local(run.tag)))
            continue
        for c in run:
            if c.tag == h('t'):
                tokens.extend(c.text or '')
                for sub in c:
                    if sub.tag == h('tab'):
                        tokens.append('\t')
                    elif sub.tag == h('lineBreak'):
                        tokens.append('\n')
                    else:
                        tokens.append(('other', _local(sub.tag)))
                    tokens.extend(sub.tail or '')
            elif c.tag == h('ctrl'):
                for x in c:
                    if x.tag == h('autoNum') and x.get('numType') in _AUTO_NUM:
                        tokens.append(_AUTO_NUM[x.get('numType')])
                    else:
                        tokens.append(('other', _local(x.tag)))
            else:
                tokens.append(('other', _local(c.tag)))
    return tuple(tokens)


def template_story_controls(section_root):
    """{(kind, Word type): [controls in document order]} of a template section."""
    out = {}
    for node in section_root.iter(h('header'), h('footer')):
        if any(a.tag in (h('header'), h('footer')) for a in node.iterancestors()):
            continue
        typ = APPLY_TO_TYPE.get(node.get('applyPageType', 'BOTH'), 'default')
        out.setdefault((_local(node.tag), typ), []).append(node)
    return out


def story_paragraphs(controls):
    """Template story paragraphs of the controls, in the order the forward converter writes them."""
    out = []
    for control in controls:
        sub = control.find(h('subList'))
        if sub is None:
            continue
        out.extend(p for p in sub if p.tag == h('p'))
    return out


def _forward_only_sources(section_root):
    """{(kind, type): note} for prepared parts the template has no story control for."""
    notes = {}
    for node in section_root.iter(h('pageNum')):
        pos = node.get('pos', 'BOTTOM_CENTER')
        if pos != 'NONE':
            notes[('header' if pos.startswith('TOP') else 'footer', 'default')] = 'pageNum'
    for vis in section_root.iter(h('visibility')):
        for kind in KINDS:
            if vis.get('hideFirst' + kind.capitalize(), '0') in ('1', 'true'):
                notes[(kind, 'first')] = 'hideFirst'
    return notes


# --------------------------------------------------------------------------- pairing

def _ordered(template_roots):
    if isinstance(template_roots, dict):
        return list(template_roots.items())
    return list(template_roots)


def map_stories(template_roots, baseline_parts, current_parts):
    """Pair template story controls with the prepared and the edited DOCX parts.

    `template_roots`: section part name -> `hs:sec` root, in section order (a
    dict or a list of pairs). `baseline_parts`/`current_parts`: part name ->
    bytes of the prepared and the edited DOCX (document, its relationships,
    settings and the story parts).
    """
    sections = _ordered(template_roots)
    base_refs = word_story_references(baseline_parts)
    cur_refs = word_story_references(current_parts)
    parity = even_and_odd(current_parts)
    # The forward converter can emit more Word sections than the template has
    # (continuous sections for column changes), and a user can add one: then
    # section index i is not proven to be the same section on all three sides.
    sections_match = len(sections) == len(base_refs) == len(cur_refs)
    pairs = []
    for index, (part, root) in enumerate(sections):
        controls = template_story_controls(root)
        notes = _forward_only_sources(root)
        b = base_refs[index] if index < len(base_refs) else {}
        c = cur_refs[index] if index < len(cur_refs) else {}
        keys = set(controls) | {k for k in b if isinstance(k, tuple)} | {k for k in c if isinstance(k, tuple)}
        default_current = {}
        for kind in KINDS:
            name = c.get((kind, 'default'))
            default_current[kind] = word_story_tokens(current_parts[name]) if name in current_parts else None
        for kind, typ in sorted(keys, key=lambda k: (KINDS.index(k[0]), TYPES.index(k[1]) if k[1] in TYPES else 9)):
            pair = StoryPair(index, part, kind, typ, list(controls.get((kind, typ), [])))
            pair.baseline_part = b.get((kind, typ))
            pair.current_part = c.get((kind, typ))
            if pair.baseline_part is not None and pair.baseline_part in baseline_parts:
                pair.baseline = word_story_tokens(baseline_parts[pair.baseline_part])
            if pair.current_part is not None and pair.current_part in current_parts:
                pair.current = word_story_tokens(current_parts[pair.current_part])
            if pair.controls:
                pair.template = [template_paragraph_tokens(p) for p in story_paragraphs(pair.controls)]
            pair.displayed = not ((typ == 'first' and not c.get('titlePg')) or (typ == 'even' and not parity))
            pair.default_current = default_current.get(kind)
            pair.note = notes.get((kind, typ))
            pair.sections_match = sections_match
            pairs.append(pair)
    return pairs


def modelled(pair):
    """True if every token of the pair's stories is text, a tab, a line break or a PAGE field.

    A table, drawing, hyperlink or other field is only a `('other', tag)`
    token without its content, so equal tokens do not prove equal content.
    """
    for story in (pair.baseline, pair.current, pair.template):
        for tokens in story or []:
            if any(isinstance(t, tuple) and t not in _NUM_TYPE for t in tokens):
                return False
    return True


def _blank(story):
    return story is None or all(not tokens for tokens in story)


def plan_story_edits(pair):
    """`story_set` ops for one pair, or a `StoryRefusal`.

    An op is {'op': 'story_set', 'section': part, 'kind', 'type', 'paragraph':
    index into `story_paragraphs(controls)`, 'tokens'}.
    """
    where = dict(section=pair.section_part, kind=pair.kind, type=pair.word_type)
    if pair.baseline == pair.current:
        # Nothing to write. (Equal tokens of content the model does not read
        # prove nothing; `explain_story_issues` keeps those parts' issues.)
        return []
    if not pair.sections_match:
        return StoryRefusal('STORY_SECTIONS_MISMATCHED', 'Section counts differ, so stories cannot be paired', **where)
    if pair.baseline is None:
        # Word added this story.
        if (not pair.displayed or _blank(pair.current) or
                (pair.word_type != 'default' and pair.current == pair.default_current)):
            return []
        if pair.controls:
            # The template has a story Word did not get: it was not prepared, so it cannot be paired.
            return StoryRefusal('STORY_MAPPING_UNVERIFIED', 'Template story was not in the prepared DOCX', **where)
        return StoryRefusal('STORY_ADDED_NOT_APPLIED', 'A new header or footer is not applied', **where)
    if pair.current is None:
        if _blank(pair.baseline):
            return []
        return StoryRefusal('STORY_REMOVED_NOT_APPLIED', 'A removed header or footer is not applied', **where)
    if not pair.controls:
        note = pair.note or 'no template control'
        return StoryRefusal('STORY_NOT_WRITABLE', 'The prepared story comes from %s' % note, **where)
    if pair.note == 'pageNum' or pair.template != pair.baseline:
        # The forward converter added content (page number) or wrote the
        # template differently: positions cannot be trusted.
        return StoryRefusal('STORY_MAPPING_UNVERIFIED', 'Template story does not match the prepared DOCX', **where)
    if len(pair.current) != len(pair.baseline):
        return StoryRefusal('STORY_STRUCTURE_CHANGED', 'Paragraphs were added to or removed from the story', **where)
    paragraphs = story_paragraphs(pair.controls)
    ops = []
    for index, (old, new) in enumerate(zip(pair.baseline, pair.current)):
        if old == new:
            continue
        if any(isinstance(t, tuple) and t not in _NUM_TYPE for t in old + new):
            return StoryRefusal('STORY_CHANGE_UNSUPPORTED', 'The paragraph holds content other than text, tabs, '
                                'line breaks and page numbers', paragraph=index, **where)
        if not rewritable(paragraphs[index]):
            return StoryRefusal('STORY_CHANGE_UNSUPPORTED', 'The template paragraph cannot be rewritten',
                                paragraph=index, **where)
        ops.append({'op': 'story_set', 'section': pair.section_part, 'kind': pair.kind,
                    'type': pair.word_type, 'paragraph': index, 'tokens': list(new)})
    return ops


def rewritable(p):
    """True if a template paragraph holds only runs of text, tabs, line breaks and PAGE numbers,
    all in one character style (the rewrite writes a single run, so mixed styles would be lost)."""
    styles = {r.get('charPrIDRef') for r in p.findall(h('run')) if len(r)}
    if len(styles) > 1:
        return False
    for run in p:
        if run.tag == h('linesegarray'):
            continue
        if run.tag != h('run'):
            return False
        for c in run:
            if c.tag == h('t'):
                if any(sub.tag not in (h('tab'), h('lineBreak')) for sub in c):
                    return False
            elif c.tag == h('ctrl'):
                if any(not (x.tag == h('autoNum') and x.get('numType') in _AUTO_NUM) for x in c):
                    return False
            else:
                return False
    return True


def _write_tokens(p, tokens):
    runs = p.findall(h('run'))
    style = next((r.get('charPrIDRef') for r in runs if r.find(h('t')) is not None), None)
    if style is None:
        style = runs[0].get('charPrIDRef', '0') if runs else '0'
    keep = {}   # an existing autoNum keeps its format children
    for ctrl in p.iter(h('ctrl')):
        for x in ctrl:
            if x.tag == h('autoNum'):
                keep.setdefault(x.get('numType'), x)
    for child in list(p):
        p.remove(child)   # runs and the layout cache
    run = ET.SubElement(p, h('run'), {'charPrIDRef': style})
    text = None
    for token in tokens:
        if token in _NUM_TYPE:
            kind = _NUM_TYPE[token]
            text = None
            ctrl = ET.SubElement(run, h('ctrl'))
            if kind in keep:
                ctrl.append(copy.deepcopy(keep[kind]))
            else:
                ET.SubElement(ctrl, h('autoNum'), {'numType': kind})
            continue
        if text is None:
            text = ET.SubElement(run, h('t'))
        if token in ('\t', '\n'):
            ET.SubElement(text, h('tab') if token == '\t' else h('lineBreak'))
        elif len(text):
            text[-1].tail = (text[-1].tail or '') + token
        else:
            text.text = (text.text or '') + token
    if not len(run):
        ET.SubElement(run, h('t'))


def apply_story_edits(template_roots, ops):
    """Write `story_set` ops into the template sections (in place). Returns the changed section parts."""
    roots = dict(_ordered(template_roots))
    changed = []
    for op in ops:
        if op.get('op') != 'story_set':
            raise StoryRefusal('STORY_CHANGE_UNSUPPORTED', 'Unknown story op')
        root = roots.get(op['section'])
        if root is None:
            raise StoryRefusal('STORY_MAPPING_UNVERIFIED', 'Unknown section part')
        controls = template_story_controls(root).get((op['kind'], op['type']), [])
        paragraphs = story_paragraphs(controls)
        index = op['paragraph']
        if not 0 <= index < len(paragraphs) or not rewritable(paragraphs[index]):
            raise StoryRefusal('STORY_CHANGE_UNSUPPORTED', 'Template paragraph cannot be rewritten')
        _write_tokens(paragraphs[index], [tuple(t) if isinstance(t, list) else t for t in op['tokens']])
        if template_paragraph_tokens(paragraphs[index]) != tuple(tuple(t) if isinstance(t, list) else t
                                                                 for t in op['tokens']):
            raise StoryRefusal('STORY_CHANGE_UNSUPPORTED', 'Story paragraph was not written as planned')
        if op['section'] not in changed:
            changed.append(op['section'])
    return changed


# --------------------------------------------------------------------------- gates and issues

def story_gate(output_parts, current_parts, pairs):
    """Independent check: every displayed, planned story of the output = the edited DOCX.

    `output_parts` are the parts of the forward conversion of the written
    HWPX. Stories are found through each package's own references, so part
    names may differ. PAGE field results are ignored on both sides.
    """
    out_refs = word_story_references(output_parts)
    problems = []
    for pair in pairs:
        if pair.current is None or not pair.displayed:
            continue
        refs = out_refs[pair.section_index] if pair.section_index < len(out_refs) else {}
        name = refs.get((pair.kind, pair.word_type))
        actual = word_story_tokens(output_parts[name]) if name in output_parts else None
        if actual is None and pair.word_type != 'default':
            actual = None if _blank(pair.current) else 'missing'
            if actual is None or pair.current == pair.default_current:
                continue
        if actual != pair.current and not (_blank(actual) and _blank(pair.current)):
            problems.append({'reason': 'STORY_NOT_CONSERVED', 'section': pair.section_part, 'kind': pair.kind,
                             'type': pair.word_type, 'expected': pair.current, 'actual': actual})
    return problems


def _plain(node):
    """Namespace-declaration-free form of an element (c14n keeps the in-scope declarations,
    which differ between the prepared DOCX and a Word-saved one)."""
    return (node.tag, tuple(sorted(node.attrib.items())), (node.text or '').strip(),
            tuple(_plain(c) for c in node if isinstance(c.tag, str)))


def section_reference_changes_only(baseline_sect_pr, current_sect_pr, *, allow_title_page=True):
    """True if two `w:sectPr` differ only in header/footer references (and an added titlePg)."""
    def strip(node):
        out = []
        for c in node if node is not None else []:
            if not isinstance(c.tag, str):
                continue
            name = _local(c.tag)
            if name in ('headerReference', 'footerReference'):
                continue
            if allow_title_page and name == 'titlePg':
                continue
            out.append(_plain(c))
        return out
    if (baseline_sect_pr is None) != (current_sect_pr is None):
        return False
    return strip(baseline_sect_pr) == strip(current_sect_pr)


def explain_story_issues(package_issues, pairs, plans):
    """(kept, cleared) package issues: clear header/footer part issues every pair explains.

    `plans` maps id(pair) to the result of `plan_story_edits(pair)`. An issue
    naming a story part is cleared when the pair holding that part planned
    ops or was found unchanged/ignorable (an empty list), its content is fully
    modelled (`modelled`), and the section counts match. Any other issue is
    kept for the existing checks (for example `resolve_story_issues`).
    """
    ok_parts, doubtful = set(), set()
    for pair in pairs:
        result = plans.get(id(pair))
        if not pair.current_part:
            continue
        if isinstance(result, list) and pair.sections_match and modelled(pair):
            ok_parts.add(pair.current_part)
        else:
            doubtful.add(pair.current_part)
    ok_parts -= doubtful   # a part shared by two pairs must be explained by both
    kept, cleared = [], []
    for issue in package_issues:
        part = issue.get('part') or ''
        if (issue.get('reason') in ('UNREPRESENTED_PART_ADDED', 'UNREPRESENTED_PART_CHANGE')
                and part in ok_parts):
            cleared.append(issue)
        else:
            kept.append(issue)
    return kept, cleared
