"""Content-alignment fill-back path (Mode B, v2).

Runs only after the strict XML-equality path has refused. It compares content
models (text, tabs, line breaks, checkbox glyphs, objects) of the prepared
baseline DOCX and the edited DOCX, maps the differences onto template HWPX
paragraphs and rows through the manifest anchors, and applies them to a fresh
copy of the template. The template keeps all formatting, geometry and objects.

An independent conservation gate then converts the OUTPUT HWPX again with the
forward converter and requires its content model to equal the edited DOCX,
except for items listed as not applied. The gate never reads planner state.
"""
from __future__ import annotations

import copy
import io
import re
from difflib import SequenceMatcher
from zipfile import ZipFile

from lxml import etree as ET

if __package__:
    from .docx_source import image_orientation
    from . import row_height_bindings
    from .hwpx_rt_tables import inserted_run_context, inherited_form_height, compacted_form_row, can_clone_row_paragraph, prepare_inserted_cell_paragraph
    from .roundtrip_opc import normalize, document_view, select_alternates, row_height_warnings, semantic
else:
    from docx_source import image_orientation
    import row_height_bindings
    from hwpx_rt_tables import inserted_run_context, inherited_form_height, compacted_form_row, can_clone_row_paragraph, prepare_inserted_cell_paragraph
    from roundtrip_opc import normalize, document_view, select_alternates, row_height_warnings, semantic

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
MATH = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
MAIN = 'word/document.xml'
PH_TAB = '﷐'   # Unicode noncharacters: never present in documents
PH_BR = '﷑'
_INLINE_SEPARATOR = re.compile(f'([{PH_TAB}{PH_BR}])')


def w(name):
    return '{%s}%s' % (W, name)


def h(name):
    return '{%s}%s' % (HP, name)


def _local(tag):
    return tag.rsplit('}', 1)[-1] if isinstance(tag, str) else ''


class AlignmentUnavailable(Exception):
    """The documents cannot be modelled.

    Without a reason the caller keeps its own (strict path) behaviour. With a
    reason (for example CONTENT_NOT_MODELLED) the caller refuses with `items`.
    """

    def __init__(self, message='', *, reason=None, items=()):
        super().__init__(message)
        self.reason = reason
        self.items = list(items)


# --------------------------------------------------------------------------- guidance

GUIDANCE = {
    'ANCHOR_DUPLICATED': 'The same original paragraph appears twice. Undo the copy, or use docx-to-hwpx (Mode A) to create a new HWPX.',
    'ANCHOR_MOVED': 'Text was moved from its original cell or place. Type it in its original place instead, or use docx-to-hwpx (Mode A).',
    'ANCHOR_MISSING_OR_AMBIGUOUS': 'Several original paragraphs were replaced in one place, so their positions cannot be told apart. Edit them one at a time inside the original paragraphs, or use docx-to-hwpx (Mode A).',
    'PARAGRAPHS_MERGED_AMBIGUOUS': 'Paragraphs that were not next to each other were joined. Keep them separate, or use docx-to-hwpx (Mode A).',
    'CONTENT_MOVED_NOT_APPLIED': 'Paragraphs or tables were reordered. Keep the original order, or use docx-to-hwpx (Mode A).',
    'UNANCHORED_PARAGRAPH_CHANGED': 'A paragraph that holds a picture, field or other object was changed or deleted. Leave it unchanged, or use docx-to-hwpx (Mode A).',
    'PARAGRAPH_INSERT_LOCATION_AMBIGUOUS': 'A new paragraph sits next to a paragraph whose place in the form is not known. Add it next to an ordinary text paragraph, or use docx-to-hwpx (Mode A).',
    'PARAGRAPH_INSERT_TEMPLATE_UNSAFE': 'There is no plain text paragraph in this place to copy the format from. Use docx-to-hwpx (Mode A) for this change.',
    'TEXT_NOT_REPRESENTABLE': 'This text change cannot be written into the original paragraph without changing its controls. Retype it without tabs or line breaks, or use docx-to-hwpx (Mode A).',
    'ANCHOR_SOURCE_MISSING': 'The link between this paragraph and the original form is broken. Prepare the DOCX again from the original HWPX.',
    'TABLE_ADDED_NOT_APPLIED': 'New tables are not copied into the original form. Use docx-to-hwpx (Mode A), or add the table in Hancom Office.',
    'TABLE_DELETED_NOT_APPLIED': 'Deleting a whole table is not applied to the original form. Delete it in Hancom Office, or use docx-to-hwpx (Mode A).',
    'OBJECT_ADDED_NOT_APPLIED': 'New objects are not copied into the original form. Add them in Hancom Office, or use docx-to-hwpx (Mode A).',
    'OBJECT_CHANGED_NOT_APPLIED': 'Changes to an existing object are not applied. Change it in Hancom Office, or use docx-to-hwpx (Mode A).',
    'CHART_REFERENCE_NOT_APPLIED': 'The form keeps the original chart here. Change the chart in Hancom Office.',
    'PICTURE_CONTENT_NOT_APPLIED': 'The form keeps the original picture here. Replace it in Hancom Office, or use docx-to-hwpx (Mode A).',
    'PICTURE_TRANSFORM_NOT_APPLIED': 'The form keeps the original picture orientation. Adjust rotation or flipping in Hancom Office.',
    'PICTURE_CROP_NOT_APPLIED': 'The form keeps the original picture crop. Adjust the crop in Hancom Office.',
    'PICTURE_SIZE_NOT_APPLIED': 'The form keeps the original picture size. Resize it in Hancom Office, or use docx-to-hwpx (Mode A).',
    'PICTURE_POSITION_NOT_APPLIED': 'The original form keeps the picture position. Move the picture in Hancom Office, or use docx-to-hwpx (Mode A).',
    'PICTURE_INSERT_NOT_APPLIED': 'Pictures added in Word are not copied into the original form yet. Add them in Hancom Office, or use docx-to-hwpx (Mode A).',
    'FIELD_NOT_APPLIED': 'Links and fields added in Word are not applied; their visible text is kept. Add the link in Hancom Office if needed.',
    'NOTE_REFERENCE_NOT_APPLIED': 'The original footnote and endnote references were kept. Check their IDs and positions in Hancom Office.',
    'MEMO_RANGE_NOT_APPLIED': 'The original memo references and ranges were kept. Check their IDs and ranges in Hancom Office.',
    'NOTE_NOT_APPLIED': 'Footnotes, endnotes and comments added in Word are not applied. Add them in Hancom Office.',
    'EQUATION_NOT_APPLIED': 'Equations added in Word are not applied. Add them in Hancom Office.',
    'SECTION_BREAK_NOT_APPLIED': 'Section breaks added in Word are not applied. Add them in Hancom Office.',
    'PAGE_BREAK_NOT_APPLIED': 'Page and column breaks added in Word are not applied. Add them in Hancom Office.',
    'CONTENT_CONTROL_NOT_APPLIED': 'Word content controls are not applied. Use the form\'s own check boxes and fields.',
    'SYMBOL_NOT_APPLIED': 'Symbols inserted with a symbol font are not applied. Type the character directly instead.',
    'TABLE_ROW_CHANGE_AMBIGUOUS': 'Rows were changed in a way that cannot be matched to the original rows. Add or delete whole rows only, or use docx-to-hwpx (Mode A).',
    'ROW_REPLACEMENT_AMBIGUOUS': 'Rows were replaced, so it is unclear which original rows remain. Add or delete rows separately, or use docx-to-hwpx (Mode A).',
    'ROW_ORDER_CHANGED': 'The new row order could not be matched safely. Keep every row bookmark and move vertically merged rows together.',
    'CELL_STRUCTURE_CHANGED': 'The edited cells could not be matched safely to the original grid. Check the columns and merges in Hancom Office.',
    'TABLE_ANCHOR_AMBIGUOUS': 'This table cannot be matched to one table in the original form. Use docx-to-hwpx (Mode A) for this change.',
    'VERTICAL_MERGE_ROW_UNSUPPORTED': 'The edited rows could not be matched safely across a vertical merge. Check these rows in Hancom Office.',
    'VERTICAL_MERGE_ORIGIN_DELETED': 'The next row could not be confirmed to retain the merged cell and its contents. Check the merge in Hancom Office.',
    'NESTED_TABLE_ROW_UNSUPPORTED': 'A row with a table inside a cell cannot be added or deleted next to a vertically merged cell. Change these rows in Hancom Office.',
    'VERTICAL_MERGE_STRUCTURE_MISMATCH': 'The merged cells of the result would not match your Word document, so nothing was written. Change the merged rows in Hancom Office.',
    'INSERTED_ROW_NOT_A_SAFE_CLONE': 'The new row does not match the row next to it in the original form. Insert rows with Word\'s Insert Row command next to a plain row.',
    'INSERTED_ROW_CONTENT_NOT_APPLIED': 'The new row holds an unsupported object. Use plain text, an inline PNG or JPEG, or a simple text table.',
    'ROW_DELETE_UNSAFE': 'This row cannot be deleted safely from the original form. Delete it in Hancom Office.',
    'TABLE_PROPERTIES_CHANGED': 'Table widths, borders or other table settings were changed. The original form keeps its own table settings; undo the change, or make it in Hancom Office.',
    'SECTION_REFERENCE_NOT_APPLIED': 'The split form inherits the original headers and footers. Change the references in Hancom Office.',
    'SECTION_TITLE_PAGE_NOT_APPLIED': 'The form keeps its original Different First Page setting for headers and footers. Change this setting in Hancom Office.',
    'SECTION_SETTING_NOT_APPLIED': 'This section setting cannot be preserved when splitting the form. Change it in Hancom Office.',
    'SECTION_START_NOT_APPLIED': 'This section start type cannot be preserved when splitting the form.',
    'SECTION_PROPERTIES_CHANGED': 'Page size, margins or columns were changed. The original form keeps its own page settings; undo the change, or make it in Hancom Office.',
    'TEXTBOX_VARIANTS_DIFFER': 'Word saved two different versions of the same text box. Edit the text box in Hancom Office, or use docx-to-hwpx (Mode A).',
    'TEXT_NOT_CONSERVED': 'The result was checked against your Word document and some content would be lost, so nothing was written. Please report this case.',
    'CONTENT_NOT_MODELLED': 'Text was found in a place of the Word document that the fill-back cannot read (for example inside a content control around a table row). Remove the wrapper or move the text into an ordinary paragraph or cell, or use docx-to-hwpx (Mode A).',
    'TEXTBOX_STRUCTURE_CHANGED': 'Paragraphs, tabs or line breaks inside a text box were added or removed. Change only the text of the existing text box lines, or edit the text box in Hancom Office.',
    'MERGED_CELL_TEXT_NOT_APPLIED': 'Text was typed into the lower part of a vertically merged cell, which the original form does not have. Type it in the top part of the merged cell instead.',
    'FIRST_PARAGRAPH_INSERT_NOT_APPLIED': 'A paragraph was added above the first paragraph, which holds the page settings of the form. Add it below the first paragraph, or use docx-to-hwpx (Mode A).',
    'BLANK_LINE_CHANGED': 'A blank line could not be matched to one blank line of the original form. Type in or delete one blank line at a time next to ordinary text, or use docx-to-hwpx (Mode A).',
    'ALIGNMENT_FAILED': 'The edited document could not be compared with the original form. Use docx-to-hwpx (Mode A) to create a new HWPX.',
    'DEFAULT': 'This change is not applied to the original form. Make it in Hancom Office, or use docx-to-hwpx (Mode A).',
}

EXTRA_REASON = {
    'picture': 'PICTURE_INSERT_NOT_APPLIED', 'object': 'OBJECT_CHANGED_NOT_APPLIED',
    'field': 'FIELD_NOT_APPLIED', 'note': 'NOTE_NOT_APPLIED', 'comment': 'NOTE_NOT_APPLIED',
    'equation': 'EQUATION_NOT_APPLIED', 'section': 'SECTION_BREAK_NOT_APPLIED',
    'break': 'PAGE_BREAK_NOT_APPLIED', 'control': 'CONTENT_CONTROL_NOT_APPLIED',
    'symbol': 'SYMBOL_NOT_APPLIED', 'deleted': 'OBJECT_CHANGED_NOT_APPLIED',
}
EXTRA_KIND = {'picture': 'picture', 'object': 'object', 'field': 'field', 'note': 'note', 'comment': 'note',
              'equation': 'object', 'section': 'object', 'break': 'object', 'control': 'object',
              'symbol': 'text', 'deleted': 'text'}


# --------------------------------------------------------------------------- DOCX content model

class Para:
    __slots__ = ('node', 'tokens', 'extras', 'anchors', 'ends', 'tables', 'container', 'boxes')

    def __init__(self, node, tokens, extras, anchors, ends):
        self.node, self.tokens, self.extras, self.anchors, self.ends = node, tokens, extras, anchors, ends
        self.tables = (); self.container = None
        self.boxes = ()   # text boxes in this paragraph: one list of Para per box

    def sig(self):
        return ('P', self.tokens, tuple(self.extras))

    def frame_sig(self):
        """Signature without the content of text boxes (only their number and place)."""
        return ('P', self.tokens, tuple((x[0], x[1], '') if x[1] == 'textbox' else x for x in self.extras))


class Table:
    __slots__ = ('node', 'ordinal', 'rows', 'tables', 'container')

    def __init__(self, node, ordinal, rows):
        self.node, self.ordinal, self.rows = node, ordinal, rows
        self.tables = (); self.container = None

    def sig(self):
        return ('T', tuple(r.sig() for r in self.rows))


class Row:
    __slots__ = ('node', 'cells')

    def __init__(self, node, cells):
        self.node, self.cells = node, cells

    def sig(self):
        return tuple(c.sig() for c in self.cells)

    def shape(self):
        return tuple((c.vcont, c.span) for c in self.cells)


class Cell:
    __slots__ = ('node', 'blocks', 'vcont', 'span')

    def __init__(self, node, blocks, vcont, span):
        self.node, self.blocks, self.vcont, self.span = node, blocks, vcont, span

    def sig(self):
        # Content only: column spans are geometry (Word re-derives grids).
        return (self.vcont, tuple(b.sig() for b in self.blocks))


class Other:
    __slots__ = ('node', 'signature', 'tables', 'container')

    def __init__(self, node):
        self.node = node
        self.signature = ('O', _local(node.tag), ''.join(node.itertext()))
        self.tables = (); self.container = None

    def sig(self):
        return self.signature


def _top_boxes(target):
    """Text boxes of a drawing that are not inside another of its text boxes."""
    out = []
    for box in target.iter(w('txbxContent')):
        a = box.getparent()
        while a is not None and a is not target and a.tag != w('txbxContent'):
            a = a.getparent()
        if a is None or a is target:
            out.append(box)
    return out


def _box_paragraphs(box):
    """Paragraphs of one text box, including those in its tables, not of nested boxes."""
    return [p for p in box.iter(w('p')) if next(p.iterancestors(w('txbxContent')), None) is box]


def _light_tokens(p):
    """Text, tabs and line breaks of a paragraph (all depths), for variant comparison."""
    out = []
    for x in p.iter(w('t'), w('tab'), w('br'), w('cr')):
        if x.tag == w('t'):
            out.append(x.text or '')
        elif x.getparent() is not None and x.getparent().tag == w('r'):
            out.append('\t' if x.tag == w('tab') else '\n')
    return ''.join(out)


def _box_para_key(para):
    return para.tokens + ''.join('\ufffc' + x[0][:1] + (x[2] or '') for x in para.extras)


def _box_models(target, consumed):
    models = []
    for box in _top_boxes(target):
        paras = []
        for p in _box_paragraphs(box):
            inner = []
            para = Para(p, *paragraph_content(p, {}, consumed, inner))
            para.boxes = inner
            paras.append(para)
        models.append(paras)
    return models


def _object_extra(node, consumed=None, boxes=None):
    """Kind and visible content of a drawing; formatting and geometry are ignored.

    Text boxes are modelled paragraph by paragraph (text, tabs, line breaks);
    the extra's text joins them with paragraph separators, and `boxes`
    receives the paragraph models of each text box.
    """
    target = node; variants = None
    if _local(node.tag) == 'AlternateContent':
        kids = [x for x in node if isinstance(x.tag, str)]
        if [_local(x.tag) for x in kids] != ['Choice', 'Fallback']:
            return ('object', 'unsupported_alternate', '')
        choice, fallback = kids
        target = choice

        def story(branch):
            return [(tuple(m.get(w('name'), '') for m in p.iter(w('bookmarkStart')) if m.get(w('name'), '').startswith('Db')),
                     _light_tokens(p)) for p in branch.iter(w('p'))]
        if story(choice) != story(fallback):
            # Word keeps both variants; a change in only one of them (text,
            # tabs, line breaks or anchors) cannot be told apart from the other.
            variants = ' | '.join(''.join(t.text or '' for t in b.iter(w('t'))) for b in kids)
    tags = {_local(x.tag) for x in target.iter() if isinstance(x.tag, str)}
    models = _box_models(target, consumed)
    if variants is not None:
        return ('object', 'variants_differ', variants)
    text = '\u2028'.join('\u2029'.join(_box_para_key(p) for p in paras) for paras in models)
    if 'chart' in tags:
        kind = 'chart'
    elif 'relIds' in tags:
        kind = 'smartart'
    elif 'txbxContent' in tags:
        kind = 'textbox'
    elif 'blip' in tags or 'imagedata' in tags:
        kind = 'picture'
    elif 'OLEObject' in tags or _local(target.tag) == 'object':
        kind = 'ole'
    else:
        kind = 'shape'
    if kind == 'ole':
        kind = 'picture'
    if kind == 'textbox' and boxes is not None:
        boxes.extend(models)
    return ('picture' if kind == 'picture' else 'object', kind, text)


_RUN_NOISE = {'rPr', 'lastRenderedPageBreak'}
_INLINE_NOISE = {'proofErr', 'permStart', 'permEnd', 'commentRangeStart', 'commentRangeEnd',
                 'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd',
                 'customXmlInsRangeStart', 'customXmlInsRangeEnd', 'customXmlDelRangeStart',
                 'customXmlDelRangeEnd', 'customXmlMoveFromRangeStart', 'customXmlMoveFromRangeEnd',
                 'customXmlMoveToRangeStart', 'customXmlMoveToRangeEnd'}


def paragraph_content(p, id2name, consumed=None, boxes=None, fields=None):
    """Closed-world tokenizer: every unknown child becomes an extra, never text.

    `consumed` (optional list) receives (w:t node, computed) for every text node
    the model reads; the coverage census checks it against the whole document.
    """
    tokens = []; extras = []; anchors = []; ends = []
    field = {'state': None, 'instr': [], 'result': [], 'stack': []}

    def take(node, is_computed=False):
        if consumed is not None:
            consumed.append((node, is_computed))

    def computed():
        # Inside the result of a page-number field: text is computed, not typed.
        # Every other field's result counts as content.
        words = ''.join(field['instr']).split()
        return field['state'] == 'result' and bool(words) and words[0].upper() in COMPUTED_FIELDS

    def run(r):
        for c in r:
            if not isinstance(c.tag, str):
                continue
            name = _local(c.tag)
            if field['state'] == 'result' and name == 't':
                field['result'].append(c.text or '')
            if computed() and name in ('t', 'tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen'):
                if name == 't':
                    take(c, True)
                continue
            if not c.tag.startswith('{%s}' % W):
                if name == 'AlternateContent':
                    extras.append(_object_extra(c, consumed, boxes))
                else:
                    extras.append(('object', name, ''))
            elif name == 't':
                tokens.append(c.text or ''); take(c)
            elif name == 'tab':
                tokens.append('\t')
            elif name == 'br':
                kind = c.get(w('type'))
                if kind in (None, 'textWrapping'):
                    tokens.append('\n')
                else:
                    extras.append(('break', kind, ''))
            elif name == 'cr':
                tokens.append('\n')
            elif name == 'noBreakHyphen':
                tokens.append('‑')
            elif name == 'softHyphen':
                tokens.append('­')
            elif name in _RUN_NOISE:
                continue
            elif name == 'fldChar':
                kind = c.get(w('fldCharType'))
                if kind == 'begin':
                    field['stack'].append((field['state'], field['instr'], field['result']))
                    field['state'] = 'instr'; field['instr'] = []; field['result'] = []
                elif kind == 'separate':
                    field['state'] = 'result'
                elif kind == 'end':
                    # EMBED, or INCLUDEPICTURE of Word's own stored preview, wraps an
                    # embedded object; the object itself is the picture inside it.
                    instr = ' '.join(''.join(field['instr']).split())
                    wrapper = (instr.upper().startswith('EMBED') or
                               (instr.upper().startswith('INCLUDEPICTURE') and 'ooxWord://' in instr))
                    result = ''.join(field['result'])
                    if not wrapper:   # Word's own wrapper of an object kept as a picture
                        # A page-number result is computed; anything else typed
                        # into it changes the field's mark (and is reported).
                        extras.append(('field', '', _computed_shape(result) if _computed_field(instr) else ''))
                    if fields is not None:
                        fields.append((instr, result))
                    field['state'], field['instr'], field['result'] = field['stack'].pop() if field['stack'] else (None, [], [])
            elif name == 'instrText':
                if field['state'] == 'instr':
                    field['instr'].append(c.text or '')
            elif name in ('drawing', 'pict', 'object'):
                extras.append(_object_extra(c, consumed, boxes))
            elif name in ('footnoteReference', 'endnoteReference', 'footnoteRef', 'endnoteRef'):
                extras.append(('note', name, ''))
            elif name in ('commentReference', 'annotationRef'):
                extras.append(('comment', '', ''))
            elif name == 'sym':
                extras.append(('symbol', c.get(w('char')) or '', ''))
            elif name in ('delText', 'delInstrText'):
                extras.append(('deleted', '', c.text or ''))
            else:
                extras.append(('object', name, ''))

    def walk(node):
        for c in node:
            if not isinstance(c.tag, str):
                continue
            name = _local(c.tag)
            if c.tag == w('r'):
                run(c)
            elif c.tag == w('pPr'):
                if c.find(w('sectPr')) is not None:
                    extras.append(('section', '', ''))
            elif c.tag == w('bookmarkStart'):
                value = c.get(w('name'), '')
                if value.startswith('Db'):
                    anchors.append(value)
            elif c.tag == w('bookmarkEnd'):
                value = id2name.get(c.get(w('id')))
                if value:
                    ends.append(value)
            elif c.tag.startswith('{%s}' % W) and name in _INLINE_NOISE:
                continue
            elif c.tag == w('hyperlink'):
                extras.append(('field', '', ''))
                walk(c)
            elif c.tag == w('fldSimple'):
                instr = ' '.join((c.get(w('instr')) or '').split())
                result = ''.join(t.text or '' for t in c.iter(w('t')))
                if fields is not None:
                    fields.append((instr, result))
                if not _computed_field(instr):
                    extras.append(('field', '', ''))
                    walk(c)
                else:
                    extras.append(('field', '', _computed_shape(result)))
                    for t in c.iter(w('t')):
                        take(t, True)
            elif c.tag == w('sdt'):
                props = c.find(w('sdtPr'))
                if props is not None and any(_local(x.tag) == 'checkbox' for x in props.iter() if isinstance(x.tag, str)):
                    extras.append(('control', 'checkbox', ''))
                content = c.find(w('sdtContent'))
                if content is not None:
                    walk(content)
            elif c.tag in (w('smartTag'), w('customXml'), w('dir'), w('bdo')):
                walk(c)
            elif c.tag.startswith('{%s}' % MATH):
                extras.append(('equation', '', ''.join(c.itertext())))
            elif name == 'AlternateContent':
                extras.append(_object_extra(c, consumed, boxes))
            else:
                extras.append(('object', name, ''))
    walk(p)
    return ''.join(tokens), extras, anchors, ends


COMPUTED_FIELDS = {'PAGE', 'NUMPAGES', 'SECTIONPAGES'}


def _computed_field(instr):
    words = (instr or '').split()
    return bool(words) and words[0].upper() in COMPUTED_FIELDS


def _computed_shape(result):
    """'' for a page-number result made only of digits (or empty); else its pattern."""
    import re
    shape = re.sub(r'\d+', '0', ' '.join((result or '').split()))
    return '' if shape in ('', '0') else shape


def _field_switches(instr):
    words = (instr or '').split()
    rest = ' '.join(words[1:]).upper()
    for noise in ('\\* MERGEFORMAT', '\\* CHARFORMAT'):
        rest = rest.replace(noise, '')
    return (words[0].upper() if words else '', ' '.join(rest.split()))

_BLOCK_NOISE = {'sectPr', 'tcPr', 'tblPr', 'tblGrid', 'trPr', 'tblPrEx', 'bookmarkStart', 'bookmarkEnd',
                'proofErr', 'permStart', 'permEnd'}


def docx_model(root, consumed=None):
    """Return (body blocks, list of all tables in document order, anchor index).

    `consumed` (optional list) collects every text node the model reads.
    """
    body = root.find(w('body'))
    if body is None:
        raise AlignmentUnavailable('DOCX body missing')
    id2name = {m.get(w('id')): m.get(w('name')) for m in root.iter(w('bookmarkStart'))
               if m.get(w('name'), '').startswith('Db')}
    ordinals = {t: i for i, t in enumerate(body.iter(w('tbl')))}
    tables = [None] * len(ordinals)
    paras = []

    def blocks(parent, outer):
        out = []
        for c in parent:
            if not isinstance(c.tag, str):
                continue
            name = _local(c.tag)
            if c.tag == w('p'):
                boxes = []
                para = Para(c, *paragraph_content(c, id2name, consumed, boxes))
                para.boxes = boxes
                para.tables = outer; para.container = out
                out.append(para); paras.append(para)
            elif c.tag == w('tbl'):
                table = Table(c, ordinals[c], [])
                table.tables = outer; table.container = out
                tables[table.ordinal] = table
                for tr in c.findall(w('tr')):
                    cells = []
                    for tc in tr.findall(w('tc')):
                        props = tc.find(w('tcPr'))
                        merge = props.find(w('vMerge')) if props is not None else None
                        span = props.find(w('gridSpan')) if props is not None else None
                        try:
                            width = int(span.get(w('val'))) if span is not None else 1
                        except (TypeError, ValueError):
                            raise AlignmentUnavailable('Invalid gridSpan')
                        cells.append(Cell(tc, blocks(tc, outer + (table,)), merge is not None and merge.get(w('val')) in (None, 'continue'), width))
                    if any(_local(x.tag) not in ('tc', 'trPr', 'tblPrEx') and _local(x.tag) not in _BLOCK_NOISE
                           and isinstance(x.tag, str) for x in tr):
                        raise AlignmentUnavailable('Unsupported table row content')
                    table.rows.append(Row(tr, cells))
                out.append(table)
            elif c.tag == w('sdt'):
                content = c.find(w('sdtContent'))
                if content is not None:
                    out.extend(blocks(content, outer))
            elif c.tag == w('customXml'):
                out.extend(blocks(c, outer))
            elif c.tag.startswith('{%s}' % W) and name in _BLOCK_NOISE:
                continue
            else:
                # Opaque block: its text is part of its signature, so any change
                # is reported as an object change.
                other = Other(c); other.tables = outer; other.container = out
                if consumed is not None:
                    consumed.extend((t, False) for t in c.iter(w('t')))
                out.append(other)
        return out
    body_blocks = blocks(body, ())
    anchors = {}
    for para in paras:
        for name in para.anchors:
            anchors.setdefault(name, []).append(para)
    return body_blocks, tables, anchors


# --------------------------------------------------------------------------- coverage census
#
# The planner and the conservation gate read the DOCX through the same content
# model, so text the model does not see would vanish from both without notice.
# The census does not go through the model: it walks the whole document tree
# and requires every visible text node to have been read exactly once.

_CENSUS_EXCLUDED = ('{%s}Fallback' % MC, w('del'), w('moveFrom'))
_WRAPPER_NAMES = {'sdt': 'content control', 'customXml': 'custom XML element', 'smartTag': 'smart tag',
                  'txbxContent': 'text box', 'ruby': 'phonetic guide', 'rubyBase': 'phonetic guide',
                  'rt': 'phonetic guide', 'fldSimple': 'field', 'hyperlink': 'link'}


def _census_excluded(node):
    return any(a.tag in _CENSUS_EXCLUDED for a in node.iterancestors())


def census_nodes(root):
    """Every w:t with text that a reader sees (not a fallback, deletion or move source)."""
    return [t for t in root.iter(w('t')) if t.text and not _census_excluded(t)]


def _census_where(root, node):
    tables = {x: i for i, x in enumerate(root.iter(w('tbl')))}
    table = next((a for a in node.iterancestors() if a.tag == w('tbl')), None)
    parts = []
    if table is None:
        parts.append('body')
    else:
        parts.append('table %d' % (tables[table] + 1))
        row = next((a for a in node.iterancestors() if a.tag == w('tr')), None)
        if row is not None:
            rows = [r for r in table.iter(w('tr')) if next(r.iterancestors(w('tbl')), None) is table]
            parts.append('row %d' % (rows.index(row) + 1))
    inside = next((_WRAPPER_NAMES.get(_local(a.tag), _local(a.tag)) for a in node.iterancestors()
                   if _local(a.tag) not in ('r', 'p', 'tc', 'tr', 'tbl', 'body', 'document', 'sdtContent')), None)
    where = ', '.join(parts)
    return where + (' (inside a %s)' % inside if inside else '')


def coverage_census(root, consumed, limit=20):
    """Refusal items for text nodes read zero or several times by the model."""
    seen = {}
    for node, _ in consumed:
        seen[node] = seen.get(node, 0) + 1
    items = []
    for t in census_nodes(root):
        count = seen.get(t, 0)
        if count != 1:
            items.append({'reason': 'CONTENT_NOT_MODELLED', 'kind': 'text', 'where': _census_where(root, t),
                          'excerpt': _excerpt(t.text), 'detail': 'not read' if count == 0 else 'read %d times' % count,
                          'guidance': GUIDANCE['CONTENT_NOT_MODELLED']})
            if len(items) >= limit:
                break
    return items


def _add_chars(counter, value):
    for ch in value or '':
        if not ch.isspace():
            counter[ch] = counter.get(ch, 0) + 1


def docx_chars(root, consumed=None):
    """Non-whitespace characters a reader sees in the document, by count.

    Page-number field results (recorded as computed in `consumed`) are left out;
    the template computes its own. Hyphen controls count as the characters the
    model writes for them.
    """
    computed = {node for node, flag in consumed or () if flag}
    counter = {}
    for t in census_nodes(root):
        if t not in computed:
            _add_chars(counter, t.text)
    for x in root.iter(w('noBreakHyphen'), w('softHyphen')):
        if not _census_excluded(x):
            _add_chars(counter, '‑' if x.tag == w('noBreakHyphen') else '­')
    return counter


_HP_SPECIAL = {'hyphen': '-'}   # other special characters (tab, spaces, line break) are whitespace


def hwpx_chars(nodes, direct=False):
    """Non-whitespace characters of raw HWPX text, by count (not via any model).

    With `direct`, only the paragraph's own runs are read (not nested tables or
    text boxes).
    """
    if __package__:
        from .hwpx_xml import button_label
    else:
        from hwpx_xml import button_label
    counter = {}
    for node in nodes:
        items = ([x for run in node.findall(h('run')) for x in run] if direct else
                 node.iter(h('t'), h('checkBtn'), h('radioBtn')))
        for x in items:
            if x.tag == h('t'):
                _add_chars(counter, x.text)
                for child in x:
                    _add_chars(counter, _HP_SPECIAL.get(_local(child.tag), ''))
                    _add_chars(counter, child.tail)
            elif x.tag in (h('checkBtn'), h('radioBtn')):
                _add_chars(counter, button_label(x))
    return counter


def _delta(a, b):
    """a - b as a signed character count."""
    out = dict(a)
    for k, v in b.items():
        out[k] = out.get(k, 0) - v
    return {k: v for k, v in out.items() if v}


def _gate_key(block):
    if isinstance(block, Para):
        marks = ''.join('￼' + kind[0] + (text or '') for kind, _, text in
                        ((x[0], x[1], x[2]) for x in block.extras))
        return ('P', block.tokens + marks)
    if isinstance(block, Table):
        return ('T',)
    return block.sig()


def _excerpt(value, limit=40):
    value = (value or '').replace('\t', ' ').replace('\n', ' ').replace('\u2029', ' ').replace('\u2028', ' ')
    return value if len(value) <= limit else value[:limit - 1] + '…'


def _where(loc):
    if not loc or loc[0] == 'body':
        return 'body'
    parts = []
    for i in range(0, len(loc), 2):
        key, value = loc[i], loc[i + 1]
        parts.append('%s %d' % ({'tbl': 'table', 'row': 'row', 'cell': 'cell'}.get(key, key), value + 1))
    return ', '.join(parts)


def _block_text(block):
    if isinstance(block, Para):
        return block.tokens
    if isinstance(block, Table):
        return ' / '.join(b.tokens for r in block.rows for c in r.cells for b in c.blocks if isinstance(b, Para) and b.tokens)
    return ''.join(block.node.itertext())


# --------------------------------------------------------------------------- planner

def _safe_text_paragraph(node):
    """Only text runs: safe to clone, empty or delete without losing an object."""
    for child in node:
        if child.tag == h('linesegarray'):
            continue
        if child.tag != h('run'):
            return False
        for item in child:
            if item.tag != h('t'):
                return False
            if any(x.tag not in (h('tab'), h('lineBreak'), h('fwSpace'), h('nbSpace'), h('hyphen')) for x in item):
                return False
    return True


_NOTE_MARKS = {w('footnoteReference'): 'footnote', w('endnoteReference'): 'endnote',
               w('commentReference'): 'memo', w('commentRangeStart'): 'memo', w('commentRangeEnd'): 'memo'}


def _note_marks(paragraph):
    if __package__:
        from .hwpx_rt_notes import _word_offsets
    else:
        from hwpx_rt_notes import _word_offsets
    marks = {}
    def hit(node, offset):
        kind = _NOTE_MARKS.get(node.tag)
        if kind:
            marks.setdefault(kind, {}).setdefault(_local(node.tag), []).append((node.get(w('id')), offset))
    _word_offsets(paragraph, hit)
    return marks


class Planner:
    def __init__(self, bmodel, cmodel, records, src, source_records):
        self.bbody, self.btables, self.banchors = bmodel
        self.cbody, self.ctables, self.canchors = cmodel
        self.records = records; self.src = src; self.source_records = source_records
        self.ops = []; self.unapplied = []; self.notes = []
        self.blank_nodes = {}   # id(baseline blank paragraph) -> template paragraph (located by position)
        # Stage D/E: resolvers for new objects (set by _run_aligned; None = not supported).
        self.link_url = None      # r:id of the current view -> external URL, or None
        self.media_target = None  # r:embed of the current view -> (part name, raw r:id), or None
        self.raw_table = None     # current view table -> the same w:tbl with its formatting
        self.docx = None          # Stage F4: edited DOCX parts, its raw document and relationship resolver
        self.raw_root = None
        # Stage C: tables whose rows change around vertical merges.
        self._tolerant = set()    # id(baseline w:tbl) whose vMerge marks are compared as a whole
        self._border_rows = {}    # id(baseline w:tbl) -> current rows next to an added or deleted row
        self.merge_checks = []    # (template hp:tbl, current Table) for the structure gate
        # Stage F2: column edits and table settings.
        self._regrid = {}         # id(baseline w:tbl) -> RegridPlan (or Refusal) for the table
        self.table_checks = []    # (template hp:tbl, current Table) for the table gate
        self.ignored_cell_widths = 0
        self.pair_nodes = {}      # id(current view w:p) -> (anchor, loc) of a paired anchored paragraph (F3)
        self.section_pairs = []   # (baseline, current) w:sectPr of section breaks paired by _plan_marks (F3)
        self.para_pairs = []      # (anchor, current view w:p) of every paired anchored paragraph
        self.row_heights = {}
        self.view_norm = {}       # id(current view w:p) -> (view w:p, current_norm w:p); set by _run_aligned
        self.current_norm = None
        self._raw_index = None
        self.bbody_root = self.bbody[0].node.getroottree().getroot().find(w('body')) if self.bbody else None
        self.cbody_root = self.cbody[0].node.getroottree().getroot().find(w('body')) if self.cbody else None

    # -- reporting
    def miss(self, reason, kind, loc, excerpt='', scope=None, **extra):
        item = {'reason': reason, 'kind': kind, 'where': _where(loc), 'locator': list(loc),
                'excerpt': _excerpt(excerpt), 'guidance': GUIDANCE.get(reason, GUIDANCE['DEFAULT'])}
        if scope is not None:
            # Planning of this whole container (and everything inside it) stopped here.
            item['_scope'] = list(scope)
        item.update(extra)
        self.unapplied.append(item)

    # -- helpers
    @staticmethod
    def anchored(block):
        if isinstance(block, Para):
            return bool(block.anchors)
        if isinstance(block, Table):
            return any(p.anchors for p in Planner.deep_paras(block))
        return False

    @staticmethod
    def deep_paras(block):
        if isinstance(block, Para):
            yield block
        elif isinstance(block, Table):
            for row in block.rows:
                for cell in row.cells:
                    for b in cell.blocks:
                        yield from Planner.deep_paras(b)

    @staticmethod
    def direct_anchors(row):
        return [n for c in row.cells for b in c.blocks if isinstance(b, Para) for n in b.anchors]

    def source_paragraph(self, name):
        return self.src.get(name)

    def norm_paragraph(self, node):
        """The current_norm w:p (with its formatting) of a current view paragraph, or None."""
        found = self.view_norm.get(id(node))
        return found[1] if found is not None and found[0] is node else None

    def raw_paragraph(self, node):
        """The saved (raw) w:p of a current view paragraph, located by position; None when unsure."""
        norm = self.norm_paragraph(node)
        if norm is None or self.raw_root is None or self.current_norm is None:
            return None
        if self._raw_index is None:
            norm_ps, raw_ps = list(self.current_norm.iter(w('p'))), list(self.raw_root.iter(w('p')))
            self._raw_index = ({id(p): k for k, p in enumerate(norm_ps)}, raw_ps, norm_ps) \
                if len(norm_ps) == len(raw_ps) else ({}, [], [])
        index, raw_ps, _ = self._raw_index
        k = index.get(id(norm))
        if k is None:
            return None
        text = lambda p: ''.join(t.text or '' for t in p.iter(w('t')))
        return raw_ps[k] if text(raw_ps[k]) == text(norm) else None

    def run(self):
        before = [_canon(x) for x in self.bbody_root.iter(w('sectPr'))] if self.bbody_root is not None else []
        after = [_canon(x) for x in self.cbody_root.iter(w('sectPr'))] if self.cbody_root is not None else []
        if before != after:
            self.miss('SECTION_PROPERTIES_CHANGED', 'object', ('body',))
        self.container(self.bbody, self.cbody, ('body',))
        return self

    # -- containers
    def container(self, B, C, loc):
        cpos = {id(b): j for j, b in enumerate(C)}
        pairs = {}; hints = {}
        for i, b in enumerate(B):
            if isinstance(b, Para) and b.anchors:
                found = {id(x): x for n in b.anchors for x in self.canchors.get(n, [])}
                if not found:
                    continue
                if len(found) > 1:
                    self.miss('ANCHOR_DUPLICATED', 'paragraph', loc, b.tokens, scope=loc); return
                j = cpos.get(next(iter(found)))
                if j is None:
                    self.miss('ANCHOR_MOVED', 'paragraph', loc, b.tokens, scope=loc); return
                # A bookmark spanning several paragraphs marks a split (Enter) or
                # paragraphs typed in front of it. Keep the original paragraph
                # matched when its text is unchanged at the end of the span.
                name = b.anchors[0]
                end = next((k for k in range(j + 1, len(C)) if isinstance(C[k], Para) and name in C[k].ends), None)
                if end is not None:
                    if C[end].tokens == b.tokens and C[j].tokens != b.tokens:
                        for k in range(j, end):
                            hints[id(C[k])] = name
                        j = end
                    else:
                        for k in range(j + 1, end + 1):
                            hints[id(C[k])] = name
                pairs[i] = j
            elif isinstance(b, Table):
                names = [n for p in self.deep_paras(b) for n in p.anchors]
                js = set(); outside = False
                for n in names:
                    for cp in self.canchors.get(n, []):
                        holder = next((t for t in cp.tables if id(t) in cpos), None)
                        if holder is None:
                            outside = True
                        else:
                            js.add(cpos[id(holder)])
                if outside or len(js) > 1:
                    self.miss('TABLE_ANCHOR_AMBIGUOUS' if js else 'ANCHOR_MOVED', 'table', loc, _block_text(b), scope=loc); return
                if js:
                    pairs[i] = js.pop()
        claimed = {}
        for i, j in pairs.items():
            claimed.setdefault(j, []).append(i)
        merged = []
        for j, owners in claimed.items():
            if len(owners) > 1:
                owners.sort()
                # A join (the paragraph mark deleted) takes both bookmarks
                # whole; a bookmark whose end stayed in another paragraph was
                # moved, not joined.
                moved = any(isinstance(x, Para) and x is not C[j] and isinstance(B[i], Para) and B[i].anchors
                            and B[i].anchors[0] in x.ends for i in owners for x in C)
                if (any(not isinstance(B[i], Para) for i in owners) or not isinstance(C[j], Para)
                        or owners != list(range(owners[0], owners[-1] + 1)) or moved):
                    self.miss('PARAGRAPHS_MERGED_AMBIGUOUS', 'paragraph', loc, C[j].tokens if isinstance(C[j], Para) else '', scope=loc); return
                for i in owners[1:]:
                    del pairs[i]; merged.append(B[i])
        ordered = sorted(pairs.items())
        if [j for _, j in ordered] != sorted(j for _, j in ordered):
            moved = _first_moved(ordered)
            self.miss('CONTENT_MOVED_NOT_APPLIED', 'paragraph', loc, _block_text(C[moved]), scope=loc); return
        entries = []; deletions = list(merged)
        bounds = [(-1, -1)] + ordered + [(len(B), len(C))]
        for (i0, j0), (i1, j1) in zip(bounds, bounds[1:]):
            # Paragraphs joined into their neighbour are already queued for
            # deletion; they must not take part in the gap a second time.
            Bg = [b for b in B[i0 + 1:i1] if not any(b is m for m in merged)]
            left = B[i0] if i0 >= 0 else None
            right = B[i1] if i1 < len(B) else None
            self.neighbours = [x for x in (C[j0] if j0 >= 0 else None, C[j1] if j1 < len(C) else None) if x is not None]
            if not self.gap(Bg, C[j0 + 1:j1], loc, entries, deletions, left, right):
                return
            if i1 < len(B):
                entries.append(['pair', C[j1], B[i1]])
        self.finish_container(B, entries, deletions, loc, hints)

    @staticmethod
    def blank(block):
        return isinstance(block, Para) and not block.anchors and not block.tokens and not block.extras

    def blank_node(self, node):
        """A template paragraph with no anchor, no text and nothing but text runs."""
        return (node not in self.source_records and _safe_text_paragraph(node)
                and not any(t.text or len(t) for t in node.iter(h('t'))))

    def template_node(self, block):
        if isinstance(block, Para) and block.anchors:
            return self.src.get(block.anchors[0])
        if isinstance(block, Table):
            st = self.source_table(block)
            return next((x for x in st.iterancestors() if x.tag == h('p')), None) if st is not None else None
        return None

    def template_gap(self, left, right):
        """Template paragraphs strictly between the template places of two neighbours."""
        ln = self.template_node(left) if left is not None else None
        rn = self.template_node(right) if right is not None else None
        if (left is not None and ln is None) or (right is not None and rn is None) or (ln is None and rn is None):
            return None
        parent = (ln if ln is not None else rn).getparent()
        if parent is None or (ln is not None and rn is not None and rn.getparent() is not parent):
            return None
        siblings = [x for x in parent if x.tag == h('p')]
        lo = siblings.index(ln) + 1 if ln is not None else 0
        hi = siblings.index(rn) if rn is not None else len(siblings)
        return siblings[lo:hi] if lo <= hi else None

    def blank_gap(self, Bg, Cg, loc, entries, left, right):
        """Blank lines between two known neighbours, located by position.

        Supported only when the whole gap is blank lines and the template has
        exactly as many blank, unanchored text paragraphs in the same place.
        """
        if not Bg or not all(self.blank(b) for b in Bg):
            return False
        nodes = self.template_gap(left, right)
        if nodes is None or len(nodes) != len(Bg) or not all(self.blank_node(n) for n in nodes):
            return False
        mapping = {id(b): n for b, n in zip(Bg, nodes)}
        ops = []; out = []
        sm = SequenceMatcher(None, [b.sig() for b in Bg], [c.sig() for c in Cg], autojunk=False)
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == 'equal':
                out.extend(['unknown_same', Cg[j1 + d], Bg[i1 + d]] for d in range(i2 - i1))
            elif tag == 'delete':
                ops.extend({'op': 'delete_node', 'node': mapping[id(b)], 'loc': loc} for b in Bg[i1:i2])
            elif tag == 'insert':
                out.extend(['insert', c, None] for c in Cg[j1:j2])
            else:
                if i2 - i1 != j2 - j1 or any(not isinstance(c, Para) or c.extras or c.anchors for c in Cg[j1:j2]):
                    return False
                for b, c in zip(Bg[i1:i2], Cg[j1:j2]):
                    if mapping[id(b)].find(h('run')) is None:
                        return False
                    ops.append({'op': 'set_node', 'node': mapping[id(b)], 'tokens': c.tokens, 'loc': loc})
                    out.append(['unknown_same', c, b])
        self.blank_nodes.update(mapping)
        self.ops.extend(ops); entries.extend(out)
        return True

    def unanchored_changed(self, b, typed, loc):
        """Report one unmatched block without an anchor; `typed` is the user's text nearby."""
        if isinstance(b, Table):
            shapes = [tuple(c.vcont for c in r.cells) for r in b.rows]
            merged = any(isinstance(n, Table) and _ends_with(n.rows, shapes) for n in getattr(self, 'neighbours', ()))
            if typed is None and merged:
                # Its rows are now part of the next table: Word joined the two
                # tables (and the join could not be undone around other edits).
                self.miss('TABLE_ANCHOR_AMBIGUOUS', 'table', loc, _block_text(b), detail='joined with the next table')
            elif typed is None:
                self.miss('TABLE_DELETED_NOT_APPLIED', 'table', loc, _block_text(b))
            else:
                self.miss('TABLE_ANCHOR_AMBIGUOUS', 'table', loc, typed or _block_text(b))
        elif self.blank(b):
            self.miss('BLANK_LINE_CHANGED', 'paragraph', loc, typed or '')
        else:
            self.miss('UNANCHORED_PARAGRAPH_CHANGED', 'paragraph' if isinstance(b, Para) else 'object', loc,
                      typed or _block_text(b))

    def plan_section_head_text(self, b, c, right, loc):
        """Map the first body's plain text through its immediately following anchor."""
        if (not all(isinstance(p, Para) for p in (b, c, right))
                or len(right.anchors) != 1 or not b.tokens or not c.tokens or b.tokens == c.tokens):
            return False
        name = right.anchors[0]
        owners = self.canchors.get(name, ())
        if (len(owners) != 1 or self.banchors.get(name) != [right]
                or right.ends.count(name) != 1 or owners[0].ends.count(name) != 1):
            return False
        current, current_right = self.norm_paragraph(c.node), self.norm_paragraph(owners[0].node)
        if (current is None or current_right is None or current.getparent().tag != w('body')
                or current.getprevious() is not None or current.getnext() is not current_right
                or b.node.getprevious() is not None or b.node.getnext() is not right.node):
            return False
        if _canon(b.node.find(w('pPr'))) != _canon(c.node.find(w('pPr'))):
            return False
        for paragraph in (b, c):
            if paragraph.anchors or paragraph.ends or paragraph.extras:
                return False
            if any(mark in paragraph.tokens for mark in ('\t', '\r', '\n', PH_TAB, PH_BR)):
                return False
            if len(paragraph.node.findall(w('pPr'))) > 1:
                return False
            for child in paragraph.node:
                if child.tag == w('pPr'):
                    continue
                if child.tag != w('r') or any(text.tag != w('t') or len(text) for text in child):
                    return False
        neighbour = self.src.get(name)
        node = neighbour.getprevious() if neighbour is not None else None
        if node is None or node.tag != h('p') or not _first_in_section(node) or node in self.source_records:
            return False
        runs = [x for x in node if x.tag != h('linesegarray')]
        if len(runs) < 2 or any(r.tag != h('run') for r in runs):
            return False
        head = runs[0]
        if (len(head) < 3 or head[0].tag != h('secPr') or head[1].tag != h('ctrl')
                or len(head[1]) != 1 or head[1][0].tag != h('colPr')
                or any(x.tag != h('ctrl') or len(x) != 1 or x[0].tag not in (h('header'), h('footer'))
                       for x in head[2:])
                or any(t.tag != h('t') or len(t) for r in runs[1:] for t in r)):
            return False
        # A matching caption in a header or footer leaves the old projection
        # ambiguous. Require the body text to have its own source match.
        if any(''.join(p.itertext(h('t'))) == b.tokens for p in head.iter(h('p'))):
            return False
        # Source text indices include nested story text. Record only the
        # direct body text slots.
        segments = []
        offset = 0
        for index, t in enumerate(node.iter(h('t'))):
            if t.getparent().getparent() is not node:
                continue
            value = t.text or ''
            segments.append({'text_index': index, 'text': value, 'start': offset, 'end': offset + len(value)})
            offset += len(value)
        if ''.join(s['text'] for s in segments) != b.tokens:
            return False
        rec = {'text': b.tokens, 'segments': segments}
        if not _writable(node, rec, c.tokens, fresh=False):
            return False
        self.ops.append({'op': 'set_section_head_text', 'node': node, 'record': rec, 'tokens': c.tokens, 'loc': loc})
        return True

    def gap(self, Bg, Cg, loc, entries, deletions, left=None, right=None):
        if not Bg and not Cg:
            return True
        U = [b for b in Bg if not self.anchored(b)]
        M = [b for b in Bg if self.anchored(b)]
        matched = {}; used = set()
        sm = SequenceMatcher(None, [b.sig() for b in U], [c.sig() for c in Cg], autojunk=False)
        for block in sm.get_matching_blocks():
            for d in range(block.size):
                matched[block.b + d] = U[block.a + d]; used.add(block.a + d)
        Uu = [U[k] for k in range(len(U)) if k not in used]
        N = [k for k in range(len(Cg)) if k not in matched]
        roles = {}
        if Uu and N:
            # Paragraphs that differ only inside their text boxes (which sit in
            # paragraphs without anchors): pair them by everything else.
            frame = lambda x: x.frame_sig() if isinstance(x, Para) else x.sig()
            sm = SequenceMatcher(None, [frame(b) for b in Uu], [frame(Cg[k]) for k in N], autojunk=False)
            boxed = []
            for block in sm.get_matching_blocks():
                for d in range(block.size):
                    b = Uu[block.a + d]; k = N[block.b + d]
                    if isinstance(b, Para) and b.boxes:
                        roles[k] = ['boxpair', Cg[k], b]; boxed.append(b)
            Uu = [b for b in Uu if not any(b is x for x in boxed)]
            N = [k for k in N if k not in roles]
        if Uu:
            if not M and self.blank_gap(Bg, Cg, loc, entries, left, right):
                return True
            if (loc == ('body',) and left is None and len(Bg) == len(Cg) == 1
                    and self.plan_section_head_text(Bg[0], Cg[0], right, loc)):
                entries.append(['unknown_same', Cg[0], Bg[0]])
                return True
            typed = _block_text(Cg[N[0]]) if N else None
            for b in Uu:
                self.unanchored_changed(b, typed, loc)
            if not N:
                # Everything missing here was deleted: anchored blocks are
                # deleted as usual (tables are reported).
                deletions.extend(M)
            else:
                for b in M:
                    if isinstance(b, Table):
                        self.miss('TABLE_ANCHOR_AMBIGUOUS', 'table', loc, _block_text(b))
                    else:
                        self.miss('ANCHOR_MISSING_OR_AMBIGUOUS', 'paragraph', loc, typed or b.tokens)
            for k in N:
                roles[k] = ['unknown', Cg[k], None]
        elif not M:
            for k in N:
                roles[k] = ['insert', Cg[k], None]
        elif not N:
            deletions.extend(M)
        elif len(M) == 1 and ((isinstance(M[0], Para) and isinstance(Cg[N[0]], Para)
                               and (self.records.get(M[0].anchors[0]) or {}).get('kind') != 'checkbox') or
                              (isinstance(M[0], Table) and isinstance(Cg[N[0]], Table))):
            before_b = sum(1 for b in Bg[:Bg.index(M[0])] if b in U and U.index(b) in used)
            before_c = sum(1 for k in range(N[0]) if k in matched)
            if before_b != before_c:
                self.miss('ANCHOR_MISSING_OR_AMBIGUOUS', 'paragraph', loc, _block_text(Cg[N[0]]))
                for k in N:
                    roles[k] = ['unknown', Cg[k], None]
            else:
                roles[N[0]] = ['pair', Cg[N[0]], M[0]]
                for k in N[1:]:
                    roles[k] = ['insert', Cg[k], None]
        elif self.bulk_replace(Bg, Cg, M, N, U, used, matched, deletions, roles, loc):
            pass   # several original paragraphs replaced as one selection
        else:
            first = Cg[N[0]]
            self.miss('ANCHOR_MISSING_OR_AMBIGUOUS', 'paragraph', loc, _block_text(first))
            for k in N:
                roles[k] = ['unknown', Cg[k], None]
        for k, c in enumerate(Cg):
            entries.append(roles.get(k) or ['unknown_same', c, matched.get(k)])
        return True

    def bulk_replace(self, Bg, Cg, M, N, U, used, matched, deletions, roles, loc):
        """Several anchored paragraphs selected and replaced by new paragraphs in Word.

        Word drops the bookmarks of a replaced selection, so which new paragraph
        took which old place cannot be told; the result is the same either way:
        the old paragraphs, in order, take the new text and the rest are inserted
        or deleted. Supported only when every replaced paragraph is plain text in
        the template, the new blocks are paragraphs, both runs are contiguous and
        start after the same unchanged blocks. A whole anchored table in the
        selection is deleted (stage F2 op) only when no table is left there.
        Returns False (the caller refuses as before) otherwise.
        """
        if len(M) < 2 or not N or not all(isinstance(Cg[k], Para) for k in N):
            return False
        paras = [b for b in M if isinstance(b, Para)]
        tables = [b for b in M if isinstance(b, Table)]
        if not paras or len(paras) + len(tables) != len(M):
            return False
        for b in paras:
            name = b.anchors[0] if b.anchors else None
            node = self.src.get(name)
            rec = self.records.get(name) or {}
            if node is None or rec.get('kind') == 'checkbox' or not _safe_text_paragraph(node):
                return False
        if tables and any(isinstance(Cg[k], Table) for k in range(len(Cg))):
            return False
        # Contiguity: no unchanged (matched) block between the selected ones.
        mpos = [Bg.index(b) for b in M]
        if mpos != list(range(mpos[0], mpos[-1] + 1)) or N != list(range(N[0], N[-1] + 1)):
            return False
        before_b = sum(1 for b in Bg[:mpos[0]] if b in U and U.index(b) in used)
        before_c = sum(1 for k in range(N[0]) if k in matched)
        if before_b != before_c:
            return False
        planned = len(self.ops)
        for b in tables:
            self.plan_delete_table(b, loc)
        if len(self.ops) != planned + len(tables):
            # plan_delete_table reported why; nothing of this selection is applied.
            del self.ops[planned:]
            for k in N:
                roles[k] = ['unknown', Cg[k], None]
            return True
        for k, b in zip(N, paras):
            roles[k] = ['pair', Cg[k], b]
        for k in N[len(paras):]:
            roles[k] = ['insert', Cg[k], None]
        deletions.extend(paras[len(N):])
        return True

    def finish_container(self, B, entries, deletions, loc, hints=None):
        hints = hints or {}
        # Known template nodes for placing new paragraphs.
        def known(entry):
            role, c, b = entry
            if b is not None and id(b) in self.blank_nodes:
                return self.blank_nodes[id(b)]
            if role == 'pair':
                if isinstance(b, Para):
                    return self.source_paragraph(b.anchors[0]) if b.anchors else None
                if isinstance(b, Table):
                    st = self.source_table(b)
                    if st is None:
                        return None
                    return next((x for x in st.iterancestors() if x.tag == h('p')), None)
            return None
        nodes = [known(e) for e in entries]
        anchored_b = [b for b in B if isinstance(b, Para) and b.anchors and b.anchors[0] in self.src]
        for k, entry in enumerate(entries):
            role, c, b = entry
            if ((role in ('pair', 'boxpair', 'unknown_same') and isinstance(b, Para) and isinstance(c, Para))
                    or (role == 'unknown_same' and isinstance(b, Table) and isinstance(c, Table))):
                self.check_note_marks(b, c, loc, k)
            if role == 'pair':
                self.pair(b, c, loc)
                continue
            if role == 'boxpair':
                self.textboxes(b, c, loc)
                continue
            if role != 'insert':
                continue
            if isinstance(c, Table):
                if not self.plan_table(entries, nodes, k, c, loc):
                    self.miss('TABLE_ADDED_NOT_APPLIED', 'table', loc, _block_text(c)); entry[0] = 'unknown'; nodes[k] = None
                continue
            if not isinstance(c, Para):
                self.miss('OBJECT_ADDED_NOT_APPLIED', 'object', loc, _block_text(c)); entry[0] = 'unknown'; continue
            added = None
            if c.extras:
                # Links and comments in a paragraph added in Word are written into
                # the placed clone (after it is placed); anything else is reported.
                added = self.inserted_objects(c, loc)
                if added is None:
                    kinds = sorted({x[0] for x in c.extras})
                    for kind in kinds:
                        self.miss(EXTRA_REASON.get(kind, 'OBJECT_ADDED_NOT_APPLIED'), EXTRA_KIND.get(kind, 'object'), loc, c.tokens)
                    if not c.tokens:
                        entry[0] = 'unknown'; continue
            ref = None; clone = None
            left = k - 1
            if left >= 0:
                le = entries[left]
                if le[0] == 'insert' and len(le) > 3:
                    ref = ('after', ('op', le[3])); clone = self.ops[le[3]].get('clone')
                elif nodes[left] is not None:
                    ref = ('after', nodes[left])
                    lb = le[2]
                    if isinstance(lb, Para) and lb.anchors and _safe_text_paragraph(nodes[left]):
                        clone = lb.anchors[0]
            if ref is None:
                right = next((r for r in range(k + 1, len(entries)) if entries[r][0] != 'insert'), None)
                if right is not None and nodes[right] is not None:
                    ref = ('before', nodes[right])
                    rb = entries[right][2]
                    if isinstance(rb, Para) and rb.anchors and _safe_text_paragraph(nodes[right]):
                        clone = rb.anchors[0]
            if ref is None:
                self.miss('PARAGRAPH_INSERT_LOCATION_AMBIGUOUS', 'paragraph', loc, c.tokens); entry[0] = 'unknown'; continue
            hint = hints.get(id(c))
            if hint in self.src and _safe_text_paragraph(self.src[hint]):
                clone = hint
            if clone is None:
                clone = next((p.anchors[0] for p in anchored_b if _safe_text_paragraph(self.src[p.anchors[0]])), None)
            if clone is None or not _safe_text_paragraph(self.src[clone]):
                self.miss('PARAGRAPH_INSERT_TEMPLATE_UNSAFE', 'paragraph', loc, c.tokens); entry[0] = 'unknown'; continue
            if not _writable(self.src[clone], self.records[clone], c.tokens, fresh=True):
                self.miss('TEXT_NOT_REPRESENTABLE', 'paragraph', loc, c.tokens); entry[0] = 'unknown'; continue
            first = ref[0] == 'before' and not isinstance(ref[1], tuple) and _first_in_section(ref[1])
            if first and _section_head(ref[1]) is None:
                self.miss('FIRST_PARAGRAPH_INSERT_NOT_APPLIED', 'paragraph', loc, c.tokens); entry[0] = 'unknown'; continue
            entry.append(len(self.ops))
            self.ops.append({'op': 'insert_para', 'ref': ref, 'clone': clone, 'tokens': c.tokens, 'loc': loc,
                             'first': first, 'cnode': c.node})
            if added is not None:
                added['_insert'] = entry[3]
                self.ops.append(added)
        for b in deletions:
            if isinstance(b, Table):
                self.plan_delete_table(b, loc); continue
            if not isinstance(b, Para) or not b.anchors or b.anchors[0] not in self.src:
                self.miss('UNANCHORED_PARAGRAPH_CHANGED', 'paragraph', loc, _block_text(b)); continue
            self.ops.append({'op': 'delete_para', 'name': b.anchors[0], 'loc': loc})

    def plan_delete_table(self, b, loc):
        """Stage F2: a whole anchored table deleted in Word."""
        st = self.source_table(b)
        run = st.getparent() if st is not None else None
        host = run.getparent() if run is not None else None
        if st is None or host is None or host.tag != h('p'):
            self.miss('TABLE_DELETED_NOT_APPLIED', 'table', loc, _block_text(b)); return
        if __package__:
            from .hwpx_rt_tables import plan_delete_table
        else:
            from hwpx_rt_tables import plan_delete_table
        op = plan_delete_table(host, st)
        if not isinstance(op, dict):
            self.miss('TABLE_DELETED_NOT_APPLIED', 'table', loc, _block_text(b), detail='%s: %s' % (op.reason, op.detail))
            return
        self.ops.append({'op': 'delete_table', 'plan': op, 'loc': loc})

    def plan_table(self, entries, nodes, k, c, loc):
        """Plan a table added in Word between known neighbours (stage D)."""
        if self.raw_table is None or self.anchored(c) or any(p.extras for p in self.deep_paras(c)):
            return False
        ref = None; neighbour = None
        if k > 0:
            le = entries[k - 1]
            if le[0] == 'insert' and len(le) > 3:
                ref = ('after', ('op', le[3]))
            elif nodes[k - 1] is not None:
                ref = ('after', nodes[k - 1]); neighbour = nodes[k - 1]
        if ref is None:
            right = next((r for r in range(k + 1, len(entries)) if entries[r][0] != 'insert'), None)
            if right is not None and nodes[right] is not None:
                ref = ('before', nodes[right]); neighbour = nodes[right]
                if _first_in_section(nodes[right]):
                    return False
        if ref is None:
            return False
        if neighbour is None:
            neighbour = next((x for x in (nodes[r] for r in range(k + 1, len(entries))) if x is not None), None)
        if neighbour is None or neighbour.tag != h('p'):
            return False
        entries[k].append(len(self.ops))
        self.ops.append({'op': 'insert_table', 'ref': ref, 'clone': None, 'table': self.raw_table(c),
                         'neighbour': neighbour, 'loc': loc, 'in_cell': loc[0] != 'body', 'first': False})
        return True

    def check_note_marks(self, b, c, loc, index):
        # Matched unanchored tables bypass pair(), including all their cells.
        # Use paragraph-local offsets so edits in neighbouring text don't move marks.
        if next(b.node.iter(*_NOTE_MARKS), None) is None:
            return
        for n, (old, new) in enumerate(zip(self.deep_paras(b), self.deep_paras(c))):
            before = _note_marks(old.node)
            if not before:
                continue
            after = _note_marks(new.node)
            for kind, marks in before.items():
                if marks == after.get(kind):
                    continue
                reason = 'MEMO_RANGE_NOT_APPLIED' if kind == 'memo' else 'NOTE_REFERENCE_NOT_APPLIED'
                where = _where(loc) + f', paragraph {index + 1}'
                if isinstance(c, Table):
                    cell = next(new.node.iterancestors(w('tc')))
                    row = cell.getparent()
                    table = row.getparent()
                    where = _where(('tbl', new.tables[-1].ordinal, 'row', table.findall(w('tr')).index(row),
                                    'cell', row.findall(w('tc')).index(cell)))
                edited = after.get(kind, {})
                def offsets(markers):
                    return {tag: [offset for _, offset in values] for tag, values in markers.items()}
                detail = ('Marker positions match, but the changed IDs could not be verified.'
                          if offsets(marks) == offsets(edited) else 'Marker positions or counts differ.')
                # An annotation mismatch must not excuse unrelated missing text.
                self.miss(reason, 'note', ('annotation', index, 'paragraph', n), where=where,
                          note_kind=kind, original=marks, edited=edited, detail=detail)

    def pair(self, b, c, loc):
        if isinstance(b, Table) and isinstance(c, Table):
            self.table(b, c); return
        if isinstance(b, Para) and isinstance(c, Para):
            if not b.anchors:
                if b.sig() != c.sig():
                    self.miss('UNANCHORED_PARAGRAPH_CHANGED', 'paragraph', loc, c.tokens)
                return
            name = b.anchors[0]
            rec = self.records.get(name); node = self.src.get(name)
            if rec is None or node is None:
                self.miss('ANCHOR_SOURCE_MISSING', 'paragraph', loc, c.tokens); return
            self.pair_nodes[id(c.node)] = (name, loc)
            self.para_pairs.append((name, c.node))
            objects = None
            if c.extras != b.extras and c.frame_sig()[2] == b.frame_sig()[2]:
                self.textboxes(b, c, loc)
            elif c.extras != b.extras and (objects := self.new_objects(b, c, loc)) is not None:
                pass   # pictures and links added to this paragraph (stage D/E)
            elif c.extras != b.extras and (objects := self.new_rich_objects(b, c, loc)) is not None:
                pass   # notes, memos, charts and text boxes added to this paragraph (stage F4)
            elif c.extras != b.extras:
                added = [x for x in c.extras if x not in b.extras] or [x for x in b.extras if x not in c.extras]
                for kind in sorted({x[0] for x in added}):
                    reason = EXTRA_REASON.get(kind, 'OBJECT_CHANGED_NOT_APPLIED')
                    if any(x[1] == 'variants_differ' for x in added):
                        reason = 'TEXTBOX_VARIANTS_DIFFER'
                    self.miss(reason, EXTRA_KIND.get(kind, 'object'), loc, c.tokens)
            if c.tokens != b.tokens:
                if _writable(node, rec, c.tokens, fresh=False):
                    self.ops.append({'op': 'set', 'name': name, 'tokens': c.tokens, 'loc': loc})
                else:
                    self.miss('TEXT_NOT_REPRESENTABLE', 'text', loc, c.tokens)
                    objects = None
            if objects:
                self.ops.append(objects)
            return
        if b.sig() != c.sig():
            self.miss('OBJECT_CHANGED_NOT_APPLIED', 'object', loc, _block_text(c))

    def inserted_objects(self, c, loc):
        """An 'objects' (links) or 'rich' (memos) op for a paragraph added in Word, or None.

        Planned like additions to an empty anchored paragraph; the op carries
        '_insert' (set by the caller) and is applied to the placed clone.
        Pictures, notes, charts and text boxes in added paragraphs stay reported.
        """
        empty = Para(ET.Element(w('p')), '', [], ['#inserted'], [])
        op = self.new_objects(empty, c, loc)
        if op is not None:
            return op if op['links'] and not op['pictures'] else None
        op = self.new_rich_objects(empty, c, loc)
        if op is not None and op['items'] and all(i['kind'] == 'memo' for i in op['items']):
            return op
        return None

    def new_objects(self, b, c, loc):
        """Plan pictures and external links added to an anchored paragraph.

        Returns an 'objects' op, or None when the change is anything else (the
        caller then reports it as before). Only additions are handled, in a
        paragraph that had no picture or link of its own; every added picture
        must be one embedded image and every link external.
        """
        from collections import Counter
        if self.link_url is None or self.media_target is None:
            return None
        gained = Counter(c.extras) - Counter(b.extras)
        if Counter(b.extras) - Counter(c.extras) or not gained:
            return None
        picture, link = ('picture', 'picture', ''), ('field', '', '')
        if set(gained) - {picture, link}:
            return None
        if __package__:
            from .hwpx_rt_apply import paragraph_inserts, docx_text
        else:
            from hwpx_rt_apply import paragraph_inserts, docx_text
        before, after = paragraph_inserts(b.node), paragraph_inserts(c.node)
        if before:
            return None
        links = [x for x in after if x[0] == 'link']
        pictures = [x for x in after if x[0] == 'picture']
        if len(links) != gained[link] or len(pictures) != gained[picture]:
            return None
        # Offsets count w:t text; the template paragraph will hold the same text.
        if docx_text(c.node) != c.tokens.replace('\t', '').replace('\n', ''):
            return None
        op = {'op': 'objects', 'name': b.anchors[0], 'links': [], 'pictures': [], 'loc': loc,
              'in_table': loc[0] != 'body'}
        for _, start, end, rid, anchor in links:
            url = self.link_url(rid) if rid and not anchor else None
            if not url or end <= start:
                return None
            op['links'].append((start, end, url))
        for _, offset, drawing in pictures:
            found = self.media_target(drawing)
            if found is None:
                return None
            target, raw_id, fixed = found
            op['pictures'].append((offset, fixed, target))
        if pictures:
            # This paragraph had no prior picture. Match its planned drawings
            # back to the actual XML nodes, never by media identity alone.
            raw = self.raw_paragraph(c.node)
            if raw is not None:
                added = [item[2] for item in paragraph_inserts(raw) if item[0] == 'picture']
                def embeds(drawing):
                    return [b.get('{%s}embed' % REL) for b in drawing.iter('{%s}blip' % DML)]
                if [embeds(d) for d in added] == [embeds(d) for _, d, _ in op['pictures']]:
                    op['added_drawings'] = added
        return op

    def new_rich_objects(self, b, c, loc):
        """Stage F4: footnotes, endnotes, memos, charts and text boxes added to an anchored paragraph.

        Returns a 'rich' op, or None (the change is then reported as before).
        Only additions to a paragraph whose text is unchanged are planned;
        every gained object must be found in the saved paragraph with the
        data its builder needs (note or comment element, chart part, holder).
        """
        from collections import Counter
        if self.docx is None or self.raw_root is None or not b.anchors:
            return None
        gained = Counter(c.extras) - Counter(b.extras)
        if Counter(b.extras) - Counter(c.extras) or not gained:
            return None
        want = Counter()
        for x, n in gained.items():
            if x[0] == 'note' and x[1] in ('footnoteReference', 'endnoteReference'):
                want['footnote' if x[1] == 'footnoteReference' else 'endnote'] += n
            elif x[0] == 'comment':
                want['memo'] += n
            elif x[0] == 'object' and x[1] in ('chart', 'textbox'):
                want[x[1]] += n
            else:
                return None
        found = _anchor_paragraphs(self.raw_root, {b.anchors[0]}).get(b.anchors[0], [])
        # Word drops the bookmark of a paragraph typed over (or replaced as part of
        # a selection): the saved paragraph is then located by position.
        raw_p = found[0] if len(found) == 1 else (self.raw_paragraph(c.node) if not found else None)
        if raw_p is None:
            return None
        if c.tokens != b.tokens:
            # The text is replaced too ('set' op, applied first): object offsets count
            # the saved paragraph's text, which must be exactly the text written.
            if __package__:
                from .hwpx_rt_apply import docx_text
            else:
                from hwpx_rt_apply import docx_text
            if '\t' in c.tokens or '\n' in c.tokens or docx_text(raw_p) != c.tokens:
                return None
        try:
            items = _rich_items(raw_p, self.docx)
        except (ValueError, KeyError, ET.XMLSyntaxError):
            return None
        if items is None or Counter(i['kind'] for i in items) != want:
            return None
        if any(i['kind'] in ('chart', 'textbox') for i in items) and ('\t' in c.tokens or '\n' in c.tokens):
            return None   # object offsets count w:t text only, like pictures
        return {'op': 'rich', 'name': b.anchors[0], 'items': items, 'loc': loc, 'in_table': loc[0] != 'body'}

    def textboxes(self, b, c, loc):
        """Apply text changes inside existing text box paragraphs; refuse the rest."""
        where = _where(loc) + ', text box'
        if len(b.boxes) != len(c.boxes):
            self.miss('TEXTBOX_STRUCTURE_CHANGED', 'object', loc, c.tokens, where=where); return
        for bb, cb in zip(b.boxes, c.boxes):
            bkeys = [_box_para_key(x) for x in bb]; ckeys = [_box_para_key(x) for x in cb]
            if bkeys == ckeys:
                continue
            if len(bb) != len(cb):
                first = next((x for k, x in enumerate(cb) if k >= len(bkeys) or bkeys[k] != ckeys[k]), None)
                self.miss('TEXTBOX_STRUCTURE_CHANGED', 'text', loc, first.tokens if first is not None else '', where=where)
                continue
            for bp, cp in zip(bb, cb):
                if _box_para_key(bp) == _box_para_key(cp):
                    continue
                name = bp.anchors[0] if bp.anchors else None
                if (bp.extras != cp.extras or bp.boxes or cp.boxes or name is None or cp.anchors[:1] != [name]
                        or name not in self.src or name not in self.records):
                    self.miss('TEXTBOX_STRUCTURE_CHANGED', 'text', loc, cp.tokens, where=where); continue
                if _writable(self.src[name], self.records[name], cp.tokens, fresh=False):
                    self.ops.append({'op': 'set', 'name': name, 'tokens': cp.tokens, 'loc': loc})
                else:
                    self.miss('TEXTBOX_STRUCTURE_CHANGED', 'text', loc, cp.tokens, where=where)

    # -- tables
    def source_table(self, bt):
        tables = set()
        for row in bt.rows:
            for name in self.direct_anchors(row):
                node = self.src.get(name)
                if node is not None:
                    tables.add(next((x for x in node.iterancestors() if x.tag == h('tbl')), None))
        return next(iter(tables)) if len(tables) == 1 and None not in tables else None

    def table(self, bt, ct):
        tloc = ('tbl', ct.ordinal)
        start = len(self.unapplied)
        st = self.source_table(bt)
        plan = self._plan_regrid(bt, ct, st)
        self._regrid[id(bt.node)] = plan
        outcome = self._table_rows(bt, ct)
        self._table_properties(bt, ct, st, outcome, tloc, start)

    def _plan_regrid(self, bt, ct, st):
        """Stage F2: a RegridPlan when Word moved column edges or changed cell structure.

        Compare both cell edges and individual column widths when the
        table width is fixed. A Refusal is kept so the
        row reports can name why; the rows are then reported as before.
        """
        if st is None or len(bt.rows) != len(ct.rows) or not bt.rows:
            return None
        if __package__:
            from .hwpx_rt_tables import fixed_width_shifts, plan_regrid, section_text_width
        else:
            from hwpx_rt_tables import fixed_width_shifts, plan_regrid, section_text_width
        if (all(_same_geometry(bt.node, a, ct.node, b) is True for a, b in zip(bt.rows, ct.rows))
                and not fixed_width_shifts(bt.node, ct.node)):
            return None
        try:
            width = section_text_width(st.getroottree().getroot())
        except (ValueError, TypeError, AttributeError):
            width = None
        plan = plan_regrid(st, bt.node, ct.node, text_width=width)
        if plan.ok and plan.kind == 'unchanged':
            return None
        return plan

    def _table_properties(self, bt, ct, st, outcome, tloc, start):
        """Stage F2: apply mapped cell, row and table settings; report only what is not mapped.

        `outcome` is None when planning of the table stopped, else (identity,
        plan): identity when every row was paired with its own position and
        none was added or deleted; plan the RegridPlan applied to the table.
        """
        if outcome is None or st is None:
            return
        identity, plan = outcome
        if identity and plan is None:
            if __package__:
                from .hwpx_rt_tables import preferred_width_changes
            else:
                from hwpx_rt_tables import preferred_width_changes
            self.ignored_cell_widths += preferred_width_changes(bt.node, ct.node)
        items = [u for u in self.unapplied[start:]
                 if u['reason'] == 'TABLE_PROPERTIES_CHANGED' and list(u['locator'][:2]) == list(tloc)]
        if plan is not None:
            self.table_checks.append((st, ct))
        if not identity or (not items and plan is None):
            return
        if plan is None and not all(_same_geometry(bt.node, a, ct.node, b) is True for a, b in zip(bt.rows, ct.rows)):
            return   # column edges moved and no regrid: the width change stays reported
        if __package__:
            from .hwpx_rt_tables import table_property_ops
        else:
            from hwpx_rt_tables import table_property_ops
        ops, unmapped = table_property_ops(bt.node, ct.node, st, plan=plan)
        if unmapped:
            detail = 'not applied: ' + ', '.join(sorted(set(unmapped)))
            for u in items:
                u['detail'] = detail
            if not items:
                self.miss('TABLE_PROPERTIES_CHANGED', 'table', tloc, _block_text(ct), detail=detail)
            return
        drop = {id(u) for u in items}
        self.unapplied = [u for u in self.unapplied if id(u) not in drop]
        if ops:
            self.ops.append({'op': 'table_props', 'ops': ops, 'table': st, 'loc': tloc})
            if plan is None:
                self.table_checks.append((st, ct))

    def row_pair_regrid(self, brow, crow, loc, cells):
        """Plan the text inside the cells of one regridded row, through the plan's cell pairs.

        New cells are written from the Word text by apply_regrid. A merged
        cell takes the paragraphs of the original cells that had content (as
        Word and apply_regrid do).
        """
        if __package__:
            from .hwpx_rt_tables import _cell_has_content
        else:
            from hwpx_rt_tables import _cell_has_content
        bcells = {id(c.node): c for c in brow.cells}; ccells = {id(c.node): c for c in crow.cells}
        for k, cell in enumerate(cells):
            if not cell['sources']:
                continue
            cc = ccells.get(id(cell['current']))
            bcs = [bcells.get(id(n)) for n in cell['baseline']]
            if cc is None or any(b is None for b in bcs):
                self.miss('TABLE_REGRID_AMBIGUOUS', 'table', loc, _row_text(crow), scope=loc); return
            chosen = [b for src, b in zip(cell['sources'], bcs) if _cell_has_content(src)] if len(bcs) > 1 else bcs
            blocks = [x for b in (chosen or bcs[:1]) for x in b.blocks]
            self.container(blocks, cc.blocks, loc + ('cell', k))

    def _table_rows(self, bt, ct):
        property_start = len(self.unapplied)
        tloc = ('tbl', ct.ordinal)
        if _canon(bt.node.find(w('tblPr'))) != _canon(ct.node.find(w('tblPr'))):
            # Table settings belong to the template; a change is reported, not dropped silently.
            self.miss('TABLE_PROPERTIES_CHANGED', 'table', tloc, _block_text(ct))
        st = self.source_table(bt)
        srows = st.findall(h('tr')) if st is not None else None
        bsrc = []
        for i, row in enumerate(bt.rows):
            found = {next((x for x in self.src[n].iterancestors() if x.tag == h('tr')), None)
                     for n in self.direct_anchors(row) if n in self.src}
            if len(found) == 1 and None not in found:
                bsrc.append(next(iter(found)))
            elif not found and srows is not None and len(srows) == len(bt.rows):
                bsrc.append(srows[i])
            else:
                bsrc.append(None)
        if srows is not None and len(srows) == len(bt.rows) and any(x is not None and x is not srows[i] for i, x in enumerate(bsrc)):
            srows = None  # anchor rows disagree with positions: no structural edits
        bt, promoted = self._promoted_origins(st, srows, bsrc, bt, ct)
        cmap = {}
        for j, row in enumerate(ct.rows):
            for n in self.direct_anchors(row):
                cmap.setdefault(n, set()).add(j)
        pairs = {}
        for i, row in enumerate(bt.rows):
            js = set(); outside = False
            for n in self.direct_anchors(row):
                if n in cmap:
                    js |= cmap[n]
                elif n in self.canchors:
                    outside = True
            if outside:
                self.miss('ANCHOR_MOVED', 'row', tloc, _row_text(row), scope=tloc); return
            if len(js) > 1:
                self.miss('TABLE_ROW_CHANGE_AMBIGUOUS', 'row', tloc + ('row', min(js)), _row_text(row), scope=tloc); return
            if js:
                pairs[i] = js.pop()
        claimed = {}
        for i, j in pairs.items():
            claimed.setdefault(j, []).append(i)
        for j, owners in claimed.items():
            if len(owners) > 1:
                # Anchors of several original rows in one row: text was moved
                # (cut and paste) or rows were merged. Neither is applied.
                self.miss('ANCHOR_MOVED', 'row', tloc + ('row', j), _row_text(ct.rows[j]), scope=tloc); return
        ordered = sorted(pairs.items())
        if [j for _, j in ordered] != sorted(j for _, j in ordered):
            if self._reorder_rows(bt, ct, st, srows, bsrc, pairs, tloc, property_start):
                return False, None
            self.miss('ROW_ORDER_CHANGED', 'row', tloc, _row_text(ct.rows[_first_moved(ordered)]), scope=tloc); return
        entries = []; deletes = []
        bounds = [(-1, -1)] + ordered + [(len(bt.rows), len(ct.rows))]
        for (i0, j0), (i1, j1) in zip(bounds, bounds[1:]):
            Bg = list(range(i0 + 1, i1)); Cg = list(range(j0 + 1, j1))
            if Bg or Cg:
                if not self.row_gap(bt, ct, Bg, Cg, tloc, entries, deletes):
                    return
            if i1 < len(bt.rows):
                entries.append(['pair', j1, i1])
        if deletes and len(bt.rows) == len(ct.rows):
            # A row moved across an anchored neighbour can lose its bookmarks
            # in Word. Recreating it from the neighbour would copy the wrong
            # cell formatting. Content alone cannot prove its identity.
            lost = {bt.rows[i].sig() for i in deletes if self.direct_anchors(bt.rows[i])}
            for role, j, *_ in entries:
                if role == 'insert' and ct.rows[j].sig() in lost:
                    self.miss('ROW_ORDER_CHANGED', 'row', tloc + ('row', j), _row_text(ct.rows[j]), scope=tloc)
                    return
        node_of = lambda e: bsrc[e[2]] if e[0] in ('pair', 'same') and e[2] is not None else None
        b2c = {e[2]: e[1] for e in entries if e[0] in ('pair', 'same') and e[2] is not None}
        if promoted and (set(deletes) != promoted.keys() or len(b2c) != len(ct.rows)
                         or any(i in promoted for i in b2c)):
            self.miss('VERTICAL_MERGE_ORIGIN_DELETED', 'row', tloc, _block_text(ct), scope=tloc)
            return
        # Stage C: rows added or deleted in a table with vertical merges. Word
        # rewrites vMerge marks of the rows around them (a merge that shrinks to
        # one row loses its mark); the resulting merge structure is checked as a
        # whole after the plan is applied (structure gate), not row by row.
        merge_table = (bool(deletes) or any(e[0] == 'insert' for e in entries)) and srows is not None and \
            any(_has_row_span(r) for r in srows)
        if merge_table:
            self._tolerant.add(id(bt.node))
            # Word rewrites the cell borders of the rows next to a row it adds
            # or deletes (the new row copies them); the template keeps its own.
            near = set()
            for k, e in enumerate(entries):
                if e[0] == 'insert':
                    near |= {e[1] - 1, e[1] + 1}
            for i in deletes:
                near |= {b2c.get(i - 1), b2c.get(i + 1)}
            self._border_rows[id(bt.node)] = {x for x in near if x is not None}
        misses = len(self.unapplied)
        identity = (not deletes and len(bt.rows) == len(ct.rows) and
                    all(e[0] in ('pair', 'same') and e[1] == e[2] for e in entries))
        plan = self._regrid.get(id(bt.node))
        if plan is not None and plan.ok and identity and st is not None:
            self.ops.append({'op': 'table_regrid', 'plan': plan, 'table': st, 'loc': tloc})
            for entry in entries:
                self.row_pair_regrid(bt.rows[entry[2]], ct.rows[entry[1]], tloc + ('row', entry[1]),
                                     plan.rows[entry[2]])
            return True, plan
        for k, entry in enumerate(entries):
            role, j, i = entry[:3]
            if role in ('pair', 'same'):
                self.row_pair(bt.rows[i], ct.rows[j], tloc + ('row', j), bt, ct)
        for k, entry in enumerate(entries):
            if entry[0] != 'insert':
                continue
            j = entry[1]
            options = []   # (ref, clone source): prefer the row above, then the row below
            chained = k > 0 and entries[k - 1][0] == 'insert'
            if chained and len(entries[k - 1]) > 3:
                options.append((('after', ('op', entries[k - 1][3])), entries[k - 1][4]))
            elif k > 0 and not chained and node_of(entries[k - 1]) is not None:
                options.append((('after', node_of(entries[k - 1])), entries[k - 1][2]))
            nxt = next((e for e in entries[k + 1:] if e[0] != 'insert'), None)
            if not chained and nxt is not None and node_of(nxt) is not None:
                options.append((('before', node_of(nxt)), nxt[2]))
            if not options or srows is None:
                self.miss('TABLE_ANCHOR_AMBIGUOUS', 'row', tloc + ('row', j), _row_text(ct.rows[j])); continue
            failure = None; op = None
            for ref, neighbour in options:
                op, failure = self.plan_insert_row(st, srows, bt, ct, neighbour, j, ref, tloc, b2c)
                if op is not None:
                    explicit = self.row_heights.get(ct.rows[j].node)
                    if explicit is not None and not inherited_form_height(
                            self.row_heights, bt.rows[neighbour].node, ct.rows[j].node, srows[neighbour]):
                        op['height'], op['exact_height'] = explicit
                        op['custom_minimum'] = compacted_form_row(
                            self.row_heights, bt.rows[neighbour].node, srows[neighbour])
                    if __package__:
                        from .hwpx_rt_tables import inserted_row_styles
                    else:
                        from hwpx_rt_tables import inserted_row_styles
                    styles = inserted_row_styles(bt.rows[neighbour].node, ct.node, j)
                    if styles is None:
                        op, failure = None, ('TABLE_PROPERTIES_CHANGED',)
                        continue
                    if styles:
                        op['cell_styles'] = styles
                        if not any(table is st for table, _ in self.table_checks):
                            self.table_checks.append((st, ct))
                    entry.extend([len(self.ops), neighbour])
                    self.ops.append(op)
                    for spec in op['cells']:
                        self.ops.extend(spec['additions'])
                    break
            if op is None:
                self.miss(failure[0], 'row', tloc + ('row', j), _row_text(ct.rows[j]))
        for i in deletes:
            self.plan_delete_row(st, srows, bsrc[i], bt, i, tloc, successor=promoted.get(i))
        if merge_table and not any(u.get('kind') in ('row', 'table') and _related(u.get('locator') or [], tloc)
                                   for u in self.unapplied[misses:]):
            self.merge_checks.append((st, ct))
        return identity, None

    def _reorder_rows(self, bt, ct, st, srows, bsrc, pairs, tloc, property_start):
        """Move whole template rows only for a complete permutation of anchored rows."""
        if srows is None or bsrc != srows or len(bt.rows) != len(ct.rows):
            return False
        if __package__:
            from .hwpx_rt_order import complete_continuations, project_order
        else:
            from hwpx_rt_order import complete_continuations, project_order
        grid = _grid(st, srows)
        if grid is None:
            return False
        bg, cg = bt.node.find(w('tblGrid')), ct.node.find(w('tblGrid'))
        if len(pairs) != len(bt.rows):
            if bg is None or cg is None or len(bg) <= len(cg):
                return False
            pairs = complete_continuations(pairs, bt, ct, grid)
            if pairs is None:
                return False
        order = sorted(pairs, key=pairs.get)
        split = any(pairs[c['row'] + k] != pairs[c['row']] + k
                    for c in grid for k in range(1, c['rs']))
        if split or _canon(bg) != _canon(cg):
            result = project_order(st, bt, ct, grid, pairs, order)
            if result is None:
                return False
            baseline, plan, resized, fresh = result
            self.ops.append({'op': 'table_regrid', 'table': st, 'plan': plan, 'order': order,
                             'resized': resized, 'fresh': fresh, 'loc': tloc})
            self.merge_checks.append((st, ct))
            for j, i in enumerate(order):
                self.row_pair_regrid(bt.rows[i], ct.rows[j], tloc + ('row', j), plan.rows[j])
            projected = copy.copy(bt)
            projected.node = baseline
            projected.rows = [bt.rows[i] for i in order]
            self._table_properties(projected, ct, st, (True, plan), tloc, property_start)
            return True
        # Pairing already excludes duplicate destinations. Require each row to
        # retain its own anchors in the same cells, even if their text changed.
        def cell_anchors(row):
            return [[n for p in c.blocks if isinstance(p, Para) for n in p.anchors] for c in row.cells]

        for j, i in enumerate(order):
            before, after = bt.rows[i], ct.rows[j]
            if (before.shape() != after.shape() or cell_anchors(before) != cell_anchors(after)
                    or _same_geometry(bt.node, before, ct.node, after) is not True):
                return False
        if __package__:
            from .hwpx_rt_tables import preferred_width_changes
        else:
            from hwpx_rt_tables import preferred_width_changes
        baseline = copy.deepcopy(bt.node)
        _permute_rows(baseline, w('tr'), order)
        self.ignored_cell_widths += preferred_width_changes(baseline, ct.node)
        self.ops.append({'op': 'reorder_rows', 'table': st, 'order': order, 'loc': tloc})
        self.merge_checks.append((st, ct))
        for j, i in enumerate(order):
            self.row_pair(bt.rows[i], ct.rows[j], tloc + ('row', j), bt, ct)
        return True

    def row_gap(self, bt, ct, Bg, Cg, tloc, entries, deletes):
        U = [i for i in Bg if not self.direct_anchors(bt.rows[i])]
        M = [i for i in Bg if self.direct_anchors(bt.rows[i])]
        matched = {}; used = set()
        sm = SequenceMatcher(None, [bt.rows[i].sig() for i in U], [ct.rows[j].sig() for j in Cg], autojunk=False)
        for block in sm.get_matching_blocks():
            for d in range(block.size):
                matched[Cg[block.b + d]] = U[block.a + d]; used.add(U[block.a + d])
        Uu = [i for i in U if i not in used]
        N = [j for j in Cg if j not in matched]
        roles = {}
        if not N:
            deletes.extend(sorted(M + Uu))
        elif not M and not Uu:
            for j in N:
                roles[j] = ['insert', j, None]
        elif len(Uu) + len(M) == 1 and len(N) == 1 and bt.rows[(Uu + M)[0]].shape() == ct.rows[N[0]].shape():
            roles[N[0]] = ['pair', N[0], (Uu + M)[0]]
        else:
            self.miss('ROW_REPLACEMENT_AMBIGUOUS', 'row', tloc + ('row', N[0]), _row_text(ct.rows[N[0]]))
            for j in N:
                roles[j] = ['unknown', j, None]
        for j in Cg:
            entries.append(roles.get(j) or ['same', j, matched.get(j)])
        return True

    def row_pair(self, brow, crow, loc, bt, ct):
        same = _same_geometry(bt.node, brow, ct.node, crow)
        if same is None:
            refusal = self._regrid.get(id(bt.node))
            extra = {'detail': '%s: %s' % (refusal.reason, refusal.detail)} if refusal is not None and not refusal.ok else {}
            self.miss('CELL_STRUCTURE_CHANGED', 'table', loc, _row_text(crow), scope=loc, **extra); return
        extra = ()
        if id(bt.node) in self._tolerant:
            extra = ('vMerge', 'tcBorders') if loc[-1] in self._border_rows.get(id(bt.node), ()) else ('vMerge',)
        if (not same or _canon(_geometry_free(brow.node.find(w('trPr')))) != _canon(_geometry_free(crow.node.find(w('trPr')))) or
                any(_canon(_geometry_free(a.node.find(w('tcPr')), extra)) != _canon(_geometry_free(b.node.find(w('tcPr')), extra))
                    for a, b in zip(brow.cells, crow.cells))):
            self.miss('TABLE_PROPERTIES_CHANGED', 'table', loc, _row_text(crow))
        k = 0
        for bc, cc in zip(brow.cells, crow.cells):
            if bc.vcont:
                # The lower part of a vertical merge has no place of its own in
                # the template: anything typed there is not applied.
                if [b.sig() for b in bc.blocks] != [b.sig() for b in cc.blocks]:
                    text = ' / '.join(_block_text(b) for b in cc.blocks if _block_text(b))
                    self.miss('MERGED_CELL_TEXT_NOT_APPLIED', 'text', loc, text)
                continue
            self.container(bc.blocks, cc.blocks, loc + ('cell', k))
            k += 1

    def plan_insert_row(self, st, srows, bt, ct, neighbour, j, ref, tloc, b2c):
        op, failure = self._plan_insert_simple(st, srows, bt, ct, neighbour, j, ref, tloc, b2c)
        if op is not None or failure[0] not in ('VERTICAL_MERGE_ROW_UNSUPPORTED', 'INSERTED_ROW_NOT_A_SAFE_CLONE',
                                                'TEXT_NOT_REPRESENTABLE'):
            return op, failure
        if srows is None or not any(_has_row_span(r) for r in srows):
            return op, failure   # stage C applies to tables with vertical merges only
        # Stage C: a row next to or inside vertical merges (only where the
        # plain-row path refused, so every result it gives stays the same).
        merged, why = self._plan_insert_merged(st, srows, bt, ct, neighbour, j, ref, tloc, b2c)
        return (merged, None) if merged is not None else (None, why)

    def _row_cell_content(self, cell, loc, neighbour):
        """Plan objects only in fresh paragraphs of an otherwise safe row clone."""
        values = []
        additions = []
        for block in cell.blocks:
            if isinstance(block, Para):
                if block.extras:
                    empty = Para(ET.Element(w('p')), '', [], ['#row'], [])
                    op = self.new_objects(empty, block, loc)
                    if (not op or op['links'] or len(op['pictures']) != 1 or not op.get('added_drawings')
                            or block.anchors or '\t' in block.tokens or '\n' in block.tokens):
                        return None
                    _, drawing, target = op['pictures'][0]
                    if drawing.find(_WP + 'inline') is None or not target.lower().endswith(('.png', '.jpg', '.jpeg')):
                        return None
                    op['row_paragraph'] = len(values)
                    additions.append(op)
                values.append(block.tokens)
            elif (isinstance(block, Table) and self.raw_table is not None and not self.anchored(block)
                  and block is not cell.blocks[-1] and not any(op['op'] == 'row_table' for op in additions)
                  and all(not c.vcont and c.span == 1 and all(isinstance(p, Para) and not p.extras for p in c.blocks)
                          for row in block.rows for c in row.cells)):
                additions.append({'op': 'row_table', 'table': self.raw_table(block), 'neighbour': neighbour,
                                  'in_cell': True, 'loc': loc, 'row_paragraph': len(values)})
            else:
                return None
        return {'values': values or [''], 'additions': additions,
                'word_paragraphs': [b.node for b in cell.blocks if isinstance(b, Para)] or [None]}

    def _plan_insert_merged(self, st, srows, bt, ct, neighbour, j, ref, tloc, b2c):
        loc = tloc + ('row', j)
        crow = ct.rows[j]
        if neighbour is None or srows is None or neighbour >= len(srows) or len(srows) != len(bt.rows):
            return None, ('TABLE_ANCHOR_AMBIGUOUS',)
        rowcnt = st.get('rowCnt', '')
        if not rowcnt.isdigit() or int(rowcnt) != len(srows):
            return None, ('TABLE_ANCHOR_AMBIGUOUS',)
        grid = _grid(st, srows)
        if grid is None:
            return None, ('VERTICAL_MERGE_ROW_UNSUPPORTED',)
        if isinstance(ref[1], tuple):
            boundary = self.ops[ref[1][1]].get('boundary')   # after a row this plan inserts
            if boundary is None:
                return None, ('INSERTED_ROW_NOT_A_SAFE_CLONE',)
        else:
            boundary = neighbour + 1 if ref[0] == 'after' else neighbour
        # Cells covering the neighbour row, left to right; merges that run
        # across the new row's place grow by one row and get no cell in it.
        owners = sorted((g for g in grid if g['row'] <= neighbour < g['row'] + g['rs']), key=lambda g: g['col'])
        crossing = [g for g in grid if g['row'] < boundary < g['row'] + g['rs']]
        crossing_ids = {id(g['tc']) for g in crossing}
        if not crossing_ids <= {id(g['tc']) for g in owners}:
            return None, ('VERTICAL_MERGE_ROW_UNSUPPORTED',)
        pattern = [id(g['tc']) in crossing_ids for g in owners]
        if [c.vcont for c in crow.cells] != pattern:
            return None, ('INSERTED_ROW_NOT_A_SAFE_CLONE',)
        cneighbour = b2c.get(neighbour)
        # Column edges only: the merge marks differ by design (checked by the structure gate).
        edges = lambda node: [x[:2] for x in _row_edges(ct.node, node) or []] or None
        if cneighbour is None or edges(crow.node) is None or edges(crow.node) != edges(ct.rows[cneighbour].node):
            return None, ('INSERTED_ROW_NOT_A_SAFE_CLONE',)
        height = _row_height(srows[neighbour])
        if height is None:
            return None, ('VERTICAL_MERGE_ROW_UNSUPPORTED',)
        cells = []
        for g, cc in zip(owners, crow.cells):
            if id(g['tc']) in crossing_ids:
                # The new row's part of a merged cell: nothing typed there has a place.
                if any(not isinstance(b, Para) or b.tokens or b.extras for b in cc.blocks):
                    return None, ('MERGED_CELL_TEXT_NOT_APPLIED',)
                continue
            tc = g['tc']
            if any(x.tag == h('tbl') for x in tc.iter()):
                return None, ('NESTED_TABLE_ROW_UNSUPPORTED',)
            if not _clonable_cell(tc, self.source_records):
                return None, ('INSERTED_ROW_NOT_A_SAFE_CLONE',)
            paras = tc.find(h('subList')).findall(h('p'))
            if not all(can_clone_row_paragraph(p) for p in paras):
                return None, ('INSERTED_ROW_NOT_A_SAFE_CLONE',)
            names = [self.source_records.get(p) for p in paras]
            spec = self._row_cell_content(cc, loc + ('cell', len(cells)), paras[0])
            if spec is None:
                return None, ('INSERTED_ROW_CONTENT_NOT_APPLIED',)
            values = spec['values']
            fresh = []
            for idx, value in enumerate(values):
                k = min(idx, len(names) - 1)
                name = names[k]
                if name is None:
                    # A text paragraph without an anchor: rewritten in its first run's format.
                    if not _fresh_writable(paras[k], value):
                        return None, ('TEXT_NOT_REPRESENTABLE',)
                    fresh.append(True)
                elif idx < len(names) and _writable(self.src[name], self.records[name], value, fresh=False):
                    fresh.append(False)
                elif _writable(self.src[name], self.records[name], value, fresh=True):
                    fresh.append(True)   # a new cell: its text is rewritten in its first run's format
                else:
                    return None, ('TEXT_NOT_REPRESENTABLE',)
            if len(values) > len(names) and not _safe_text_paragraph(paras[-1]):
                return None, ('PARAGRAPH_INSERT_TEMPLATE_UNSAFE',)
            cells.append({'source': tc, 'names': names, 'fresh': fresh, **spec})
        return {'op': 'insert_row', 'merged': True, 'table': st, 'clone_row': srows[neighbour], 'ref': ref,
                'cells': cells, 'grow': [g['tc'] for g in crossing], 'height': height, 'boundary': boundary,
                'loc': loc}, None

    def _plan_insert_simple(self, st, srows, bt, ct, neighbour, j, ref, tloc, b2c):
        loc = tloc + ('row', j)
        crow = ct.rows[j]
        if neighbour is None:
            return None, ('INSERTED_ROW_NOT_A_SAFE_CLONE',)
        template_row = srows[neighbour] if neighbour < len(srows) else None
        rowcnt = st.get('rowCnt', '')
        if template_row is None or not rowcnt.isdigit() or int(rowcnt) != len(srows) or len(srows) != len(bt.rows):
            return None, ('TABLE_ANCHOR_AMBIGUOUS',)
        # Inserting across a vertical merge changes the merged cell's meaning.
        boundary = neighbour + 1 if ref[0] == 'after' else neighbour
        for ri, row in enumerate(srows):
            for cell in row.findall(h('tc')):
                span = cell.find(h('cellSpan'))
                value = span.get('rowSpan', '1') if span is not None else '1'
                if not value.isdigit():
                    return None, ('VERTICAL_MERGE_ROW_UNSUPPORTED',)
                if ri < boundary < ri + int(value):
                    return None, ('VERTICAL_MERGE_ROW_UNSUPPORTED',)
        if not _simple_row(template_row, self.source_records):
            return None, ('VERTICAL_MERGE_ROW_UNSUPPORTED' if _has_row_span(template_row) else 'INSERTED_ROW_NOT_A_SAFE_CLONE',)
        cneighbour = b2c.get(neighbour)
        if (cneighbour is None or any(c.vcont for c in crow.cells) or
                [c.vcont for c in crow.cells] != [c.vcont for c in ct.rows[cneighbour].cells] or
                _row_edges(ct.node, crow.node) != _row_edges(ct.node, ct.rows[cneighbour].node)):
            return None, ('INSERTED_ROW_NOT_A_SAFE_CLONE',)
        tcells = template_row.findall(h('tc'))
        if len(tcells) != len(crow.cells):
            return None, ('INSERTED_ROW_NOT_A_SAFE_CLONE',)
        cells = []
        for tc, cc in zip(tcells, crow.cells):
            tparas = tc.find(h('subList')).findall(h('p'))
            if not all(can_clone_row_paragraph(p) for p in tparas):
                return None, ('INSERTED_ROW_NOT_A_SAFE_CLONE',)
            names = [self.source_records.get(p) for p in tparas]
            if not names or any(n is None for n in names):
                return None, ('INSERTED_ROW_NOT_A_SAFE_CLONE',)
            spec = self._row_cell_content(cc, loc + ('cell', len(cells)), tparas[0])
            if spec is None:
                return None, ('INSERTED_ROW_CONTENT_NOT_APPLIED',)
            values = spec['values']
            for idx, value in enumerate(values):
                name = names[min(idx, len(names) - 1)]
                if not _writable(self.src[name], self.records[name], value, fresh=idx >= len(names)):
                    return None, ('TEXT_NOT_REPRESENTABLE',)
            if len(values) > len(names) and not _safe_text_paragraph(self.src[names[-1]]):
                return None, ('PARAGRAPH_INSERT_TEMPLATE_UNSAFE',)
            cells.append({'names': names, **spec})
        return {'op': 'insert_row', 'table': st, 'clone_row': template_row, 'ref': ref, 'cells': cells, 'loc': loc,
                'boundary': boundary}, None

    def _promoted_origins(self, st, srows, bsrc, bt, ct):
        """Pair surviving rows with the merge origins they inherited.

        The other columns must independently identify the row below the deletion.
        Change only the comparison model. The actual template cells move at apply.
        """
        unchanged = bt, {}
        if (not srows or len(bt.rows) <= len(ct.rows) or bsrc != srows
                or not any(_has_row_span(r) for r in srows)):
            return unchanged
        # A promoted anchor is from an earlier row than the surviving row.
        # Confirm the latter independently in a non-promoted column below.
        owner = {n: i for i, row in enumerate(bt.rows) for n in self.direct_anchors(row)}
        kept = [max((owner[n] for n in self.direct_anchors(row) if n in owner), default=-1)
                for row in ct.rows]
        if -1 in kept and len(bt.rows) == len(ct.rows) + 1:
            # A single witnessed shift also determines unanchored rows.
            shift = next((j for j, i in enumerate(kept) if i == j + 1), None)
            if shift is not None:
                kept = [i if i >= 0 else j + (j >= shift) for j, i in enumerate(kept)]
        if not kept or kept[0] < 0 or any(a >= b for a, b in zip(kept, kept[1:])):
            return unchanged
        deleted = set(range(len(srows))).difference(kept)
        if not any(_has_row_span(srows[i]) for i in deleted):
            return unchanged
        grid = _grid(st, srows)
        heights = {i: _row_height(srows[i]) for i in deleted}
        if not grid or not all(heights.values()) or any(srows[i].find('.//' + h('tbl')) is not None for i in deleted):
            return unchanged
        # Word normalization can collapse a grid line unused by every row.
        # Match visible cells by their original HWPX slots, not normalized spans.
        columns = [[] for _ in srows]
        for g in grid:
            for i in range(g['row'], g['row'] + g['rs']):
                columns[i].append(g['col'])
        if any(len(cols) != len(row.cells) for cols, row in zip(columns, bt.rows)):
            return unchanged
        slots = [dict(zip(sorted(cols), row.cells)) for cols, row in zip(columns, bt.rows)]
        by_target = {}
        successors = dict.fromkeys(deleted)
        transferred = set()
        for g in grid:
            i, col = g['row'], g['col']
            if i not in deleted or g['rs'] == 1:
                continue
            covered = range(i, i + g['rs'])
            remaining = [r for r in covered if r not in deleted]
            if not remaining or not _clonable_cell(g['tc'], self.source_records):
                return unchanged
            height = g['tc'].find(h('cellSz')).get('height', '')
            if not height.isdigit() or int(height) <= sum(heights.get(r, 0) for r in covered):
                return unchanged
            target = remaining[0]
            successors[i] = srows[target]
            start = slots[i][col]
            transferred.add(start)
            by_target.setdefault(target, {})[col] = start, len(remaining)
        model = copy.copy(bt)
        model.rows = list(bt.rows)
        for i in deleted:
            row = bt.rows[i]
            model.rows[i] = Row(row.node, [c for c in row.cells if c not in transferred])
            if any(n in self.canchors for n in self.direct_anchors(model.rows[i])):
                return unchanged
        for j, i in enumerate(kept):
            if i not in by_target:
                continue
            current = ct.rows[j]
            if len(slots[i]) != len(current.cells):
                return unchanged
            cells = []
            identified = False
            for (col, lower), edited in zip(slots[i].items(), current.cells):
                if col in by_target[i]:
                    start, count = by_target[i][col]
                    cell = self._inherited_cell(start, lower, edited, count)
                    if cell is None:
                        return unchanged
                    cells.append(cell)
                else:
                    names = {n for b in lower.blocks if isinstance(b, Para) for n in b.anchors}
                    if any(names.intersection(b.anchors) for b in edited.blocks if isinstance(b, Para)):
                        identified = True
                    cells.append(lower)
            paired = Row(bt.rows[i].node, cells)
            if not identified or _same_geometry(bt.node, paired, ct.node, current) is not True:
                return unchanged
            model.rows[i] = paired
        return model, successors

    def _inherited_cell(self, start, lower, edited, count):
        if (not lower.vcont or start.vcont or edited.vcont or start.span != lower.span
                or edited.span != start.span or len(start.blocks) != len(edited.blocks)):
            return None
        merge = edited.node.find(w('tcPr') + '/' + w('vMerge'))
        if (merge is not None) != (count > 1) or (merge is not None and merge.get(w('val')) != 'restart'):
            return None
        for before, after in zip(start.blocks, edited.blocks):
            if not isinstance(before, Para) or not isinstance(after, Para) or before.extras or after.extras:
                return None
            if after.anchors != before.anchors and (after.anchors or any(n in self.canchors for n in before.anchors)):
                return None
            if before.tokens != after.tokens and (not after.tokens.strip() or not after.anchors):
                return None
        # An unchanged blank continuation is a placeholder, not a request
        # to reset the paragraph style of an empty merge origin.
        if (len(lower.blocks) == len(edited.blocks) == 1 and not edited.blocks[0].tokens
                and not edited.blocks[0].anchors and isinstance(lower.blocks[0], Para)
                and _canon(lower.blocks[0].node) == _canon(edited.blocks[0].node)):
            return Cell(start.node, lower.blocks, False, start.span)
        return start

    def plan_delete_row(self, st, srows, source_row, bt, i, tloc, *, successor=None):
        loc = tloc
        text = _row_text(bt.rows[i])
        if st is None or srows is None or source_row is None or len(srows) != len(bt.rows):
            self.miss('TABLE_ANCHOR_AMBIGUOUS', 'row', loc, text); return
        rowcnt = st.get('rowCnt', '')
        if not rowcnt.isdigit() or int(rowcnt) != len(srows):
            self.miss('TABLE_ANCHOR_AMBIGUOUS', 'row', loc, text); return
        index = srows.index(source_row)
        merged = False
        for ri, row in enumerate(srows):
            for cell in row.findall(h('tc')):
                span = cell.find(h('cellSpan'))
                value = span.get('rowSpan', '1') if span is not None else '1'
                if not value.isdigit():
                    self.miss('VERTICAL_MERGE_ROW_UNSUPPORTED', 'row', loc, text); return
                if ri <= index < ri + int(value) and int(value) > 1:
                    merged = True
        if sum(1 for op in self.ops if op['op'] == 'delete_row' and op['table'] is st) + 1 >= len(srows):
            self.miss('ROW_DELETE_UNSAFE', 'row', loc, text); return
        if not merged:
            self.ops.append({'op': 'delete_row', 'table': st, 'row': source_row, 'loc': loc})
            return
        # Stage C: the row lies in a vertical merge.
        grid = _grid(st, srows)
        if grid is None:
            self.miss('VERTICAL_MERGE_ROW_UNSUPPORTED', 'row', loc, text); return
        origins = [g['tc'] for g in grid if g['row'] == index and g['rs'] > 1]
        if origins and successor is None:
            # The merged cell (and its text) starts in this row but continues below.
            self.miss('VERTICAL_MERGE_ORIGIN_DELETED', 'row', loc, text); return
        if any(x.tag == h('tbl') for x in source_row.iter() if x is not source_row):
            self.miss('NESTED_TABLE_ROW_UNSUPPORTED', 'row', loc, text); return
        height = _row_height(source_row)
        if height is None:
            self.miss('VERTICAL_MERGE_ROW_UNSUPPORTED', 'row', loc, text); return
        shrink = [g['tc'] for g in grid if g['row'] < index < g['row'] + g['rs']]
        self.ops.append({'op': 'delete_row', 'merged': True, 'table': st, 'row': source_row, 'shrink': shrink + origins,
                         'promote': origins, 'successor': successor,
                         'height': height, 'loc': loc})


GRID_TOLERANCE = 30   # twips; Word re-derives table grids (rounding, collapsed tiny columns)
GEOMETRY_TAGS = {'tcW', 'gridSpan', 'gridBefore', 'gridAfter', 'wBefore', 'wAfter'}


def _geometry_free(props, extra=()):
    """Copy of tcPr/trPr without width and span entries (compared as edges instead).

    `extra` names further properties to leave out (vMerge in a table whose rows
    were added or deleted: its merge structure is checked separately).
    """
    if props is None:
        return None
    props = copy.deepcopy(props)
    for child in list(props):
        if isinstance(child.tag, str) and child.tag.startswith('{%s}' % W) and \
                (_local(child.tag) in GEOMETRY_TAGS or _local(child.tag) in extra):
            props.remove(child)
    return props if len(props) or props.attrib else None


def _same_geometry(btable, brow, ctable, crow):
    """None: different cell structure; False: edges moved; True: same within tolerance."""
    if len(brow.cells) != len(crow.cells) or [c.vcont for c in brow.cells] != [c.vcont for c in crow.cells]:
        return None
    a = _row_edges(btable, brow.node); b = _row_edges(ctable, crow.node)
    if a is None or b is None:
        return [c.span for c in brow.cells] == [c.span for c in crow.cells]
    return all(abs(x[0] - y[0]) <= GRID_TOLERANCE and abs(x[1] - y[1]) <= GRID_TOLERANCE for x, y in zip(a, b))


def _canon(node):
    if node is None:
        return None
    if __package__:
        from .hwpx_roundtrip import _canonical
    else:
        from hwpx_roundtrip import _canonical
    return _canonical(node)


def _ends_with(rows, shapes):
    """The table starts or ends with rows of these cell shapes (a joined table)."""
    have = [tuple(c.vcont for c in r.cells) for r in rows]   # spans differ: Word re-derives the grid
    n = len(shapes)
    return bool(shapes) and len(have) > n and (have[:n] == shapes or have[-n:] == shapes)


def _permute_rows(table, tag, order):
    rows = table.findall(tag)
    positions = iter(order)
    table[:] = [rows[next(positions)] if node.tag == tag else node for node in table]


def _first_moved(ordered):
    """Target index of the first pair that breaks the original order."""
    js = [j for _, j in ordered]
    return next((js[k] for k in range(len(js)) if any(js[k] > x for x in js[k + 1:])), js[0])


def _row_text(row):
    return ' / '.join(b.tokens for c in row.cells for b in c.blocks if isinstance(b, Para) and b.tokens)


def _has_row_span(row):
    return any((c.find(h('cellSpan')) is not None and c.find(h('cellSpan')).get('rowSpan', '1') != '1') for c in row.findall(h('tc')))


def _grid(table, rows):
    """Template grid model of a table: one entry per hp:tc, or None if the grid is not exact.

    Entries are {'tc', 'row' (index of its hp:tr), 'col', 'cs', 'rs'}. Every
    (row, column) slot of rowCnt x colCnt must be owned by exactly one cell,
    and each cell's address must match the row that holds it.
    """
    cols = table.get('colCnt', '')
    if not cols.isdigit() or int(cols) < 1:
        return None
    width, height = int(cols), len(rows)
    owner = {}
    out = []
    for ri, row in enumerate(rows):
        for tc in row.findall(h('tc')):
            addr, span = tc.find(h('cellAddr')), tc.find(h('cellSpan'))
            if addr is None or span is None:
                return None
            values = [addr.get('colAddr', ''), addr.get('rowAddr', ''), span.get('colSpan', '1'), span.get('rowSpan', '1')]
            if not all(v.isdigit() for v in values):
                return None
            col, rowaddr, cs, rs = (int(v) for v in values)
            if rowaddr != ri or cs < 1 or rs < 1 or col + cs > width or ri + rs > height:
                return None
            entry = {'tc': tc, 'row': ri, 'col': col, 'cs': cs, 'rs': rs}
            for r in range(ri, ri + rs):
                for c in range(col, col + cs):
                    if (r, c) in owner:
                        return None
                    owner[(r, c)] = entry
            out.append(entry)
    if len(owner) != width * height:
        return None
    return out


def _row_height(row):
    """Height of a template row: the largest cellSz height of its cells that span one row."""
    found = []
    for tc in row.findall(h('tc')):
        span, size = tc.find(h('cellSpan')), tc.find(h('cellSz'))
        if span is not None and span.get('rowSpan', '1') == '1' and size is not None and size.get('height', '').isdigit():
            found.append(int(size.get('height')))
    return max(found) if found else None


def _clonable_cell(tc, source_records):
    """A represented cell of text paragraphs only (a clone source for a new row's cell)."""
    subs = tc.findall(h('subList'))
    if len(subs) != 1 or tc.find(h('cellSz')) is None:
        return False
    paragraphs = list(subs[0])
    if not paragraphs:
        return False
    for p in paragraphs:
        if p.tag != h('p'):
            return False
        if p not in source_records and not _safe_text_paragraph(p):
            return False
        if any(x.tag in (h('tbl'), h('ctrl'), h('pic'), h('secPr')) for x in p.iter()):
            return False
    return True


def _fresh_writable(paragraph, value):
    trial = copy.deepcopy(paragraph)
    return _write_fresh(trial, value)


def _write_fresh(paragraph, value):
    """Rewrite a plain text paragraph without an anchor (a new row's cell) as one run."""
    if not _safe_text_paragraph(paragraph) or not _fresh_text(paragraph, value.replace('\t', PH_TAB).replace('\n', PH_BR)):
        return False
    _expand(paragraph)
    for lines in paragraph.findall(h('linesegarray')):
        paragraph.remove(lines)
    return True


def word_merge_shape(table):
    """For each Word row: the vertical length of each cell that starts there (continuations skipped)."""
    starts = []
    for row in table.rows:
        before = row.node.find('%s/%s' % (w('trPr'), w('gridBefore')))
        try:
            pos = int(before.get(w('val'))) if before is not None else 0
        except (TypeError, ValueError):
            pos = 0
        cells = []
        for c in row.cells:
            cells.append((pos, c.vcont)); pos += c.span
        starts.append(cells)
    shape = []
    for i, cells in enumerate(starts):
        lengths = []
        for pos, vcont in cells:
            if vcont:
                continue
            n = 1
            while i + n < len(starts) and (pos, True) in starts[i + n]:
                n += 1
            lengths.append(n)
        shape.append(lengths)
    return shape


def template_merge_shape(table):
    """For each template row: rowSpan of each cell it holds, left to right."""
    shape = []
    for row in table.findall(h('tr')):
        cells = []
        for tc in row.findall(h('tc')):
            addr, span = tc.find(h('cellAddr')), tc.find(h('cellSpan'))
            cells.append((int(addr.get('colAddr', '0')) if addr is not None and addr.get('colAddr', '').isdigit() else 0,
                          int(span.get('rowSpan', '1')) if span is not None and span.get('rowSpan', '').isdigit() else 1))
        shape.append([rs for _, rs in sorted(cells)])
    return shape


def _simple_row(row, source_records):
    """Represented cells without vertical merges or embedded objects."""
    for cell in row.findall(h('tc')):
        span = cell.find(h('cellSpan'))
        col = span.get('colSpan', '1') if span is not None else ''
        if span is None or span.get('rowSpan', '1') != '1' or not col.isdigit() or int(col) < 1:
            return False
        subs = cell.findall(h('subList'))
        if len(subs) != 1:
            return False
        for p in subs[0]:
            if p.tag != h('p') or p not in source_records:
                return False
            if any(x.tag in (h('tbl'), h('ctrl'), h('pic'), h('secPr')) for x in p.iter()):
                return False
    return True


# --------------------------------------------------------------------------- writing

def _replace(paragraph, rec, value):
    if __package__:
        from .hwpx_roundtrip import _replace_source_text
    else:
        from hwpx_roundtrip import _replace_source_text
    return _replace_source_text(paragraph, rec, value)


def _expand(paragraph):
    """Expand tabs and line breaks inside each editable text slot."""
    for text in paragraph.iter(h('t')):
        # Original inline controls separate editable slots. Inserting at the
        # selected slot leaves those controls and their ordering untouched.
        for index, node in reversed(list(enumerate((text, *text)))):
            attr = 'text' if index == 0 else 'tail'
            initial, *pieces = _INLINE_SEPARATOR.split(getattr(node, attr) or '')
            if not pieces:
                continue
            setattr(node, attr, initial or None)
            for marker, tail in zip(pieces[::2], pieces[1::2]):
                control = ET.Element(h('tab') if marker == PH_TAB else h('lineBreak'))
                control.tail = tail or None
                text.insert(index, control)
                index += 1


def _fresh_text(paragraph, value):
    """Rewrite a cloned plain-text paragraph as one run in its first run's style."""
    runs = paragraph.findall(h('run'))
    if not runs:
        return False
    for run in runs[1:]:
        paragraph.remove(run)
    first = runs[0]
    for child in list(first):
        first.remove(child)
    ET.SubElement(first, h('t')).text = value
    return True


def write_tokens(paragraph, rec, tokens, *, fresh=False):
    """Write text, tabs and line breaks; keep run styles where the text segments allow."""
    structured = '\t' in tokens or '\n' in tokens
    encoded = tokens.replace('\t', PH_TAB).replace('\n', PH_BR)
    original = rec.get('text', '')
    if structured and (rec.get('kind') not in (None, 'text', 'empty', 'inline_spaces')
                       or PH_TAB in original or PH_BR in original):
        if not fresh:
            return False
        if not _fresh_text(paragraph, encoded):
            return False
    elif not _replace(paragraph, rec, encoded):
        if not fresh or rec.get('kind') == 'checkbox' or not _fresh_text(paragraph, encoded):
            return False
    if structured:
        _expand(paragraph)
        for lines in paragraph.findall(h('linesegarray')):
            paragraph.remove(lines)
    return True


def _writable(node, rec, tokens, *, fresh):
    trial = copy.deepcopy(node)
    try:
        return write_tokens(trial, rec, tokens, fresh=fresh)
    except (ValueError, KeyError, TypeError, IndexError):
        return False


# Controls that act on the page or section where their paragraph starts. They
# move with hp:secPr when a paragraph is added above the first paragraph.
_PAGE_CONTROLS = {'colPr', 'pageNum', 'pageHiding', 'newNum', 'header', 'footer', 'pageNumCtrl'}


def _first_in_section(node):
    parent = node.getparent()
    return parent is not None and _local(parent.tag) == 'sec' and parent.find(h('p')) is node


def _section_head(paragraph):
    """(first run, elements to move) for a section's first paragraph, or None.

    hp:secPr must be in the first run; it moves with the page-level controls of
    the paragraph. Any other control stays where it is.
    """
    runs = paragraph.findall(h('run'))
    if not runs or runs[0].find(h('secPr')) is None:
        return None
    if any(x.tag == h('secPr') for run in runs[1:] for x in run.iter()):
        return None
    items = []
    for run in runs:
        for x in run:
            if x.tag == h('secPr') or (x.tag == h('ctrl') and len(x) and
                                       all(_local(c.tag) in _PAGE_CONTROLS for c in x if isinstance(c.tag, str))):
                items.append(x)
    return runs[0], items


def _move_section_head(old, new):
    """Make `new` (placed just before `old`) the section's first paragraph."""
    head = _section_head(old)
    if head is None or new.getparent() is not old.getparent() or not _first_in_section(new):
        raise ValueError('Section properties cannot be moved')
    first_run, items = head
    run = ET.Element(h('run'))
    for key, value in first_run.attrib.items():
        run.set(key, value)
    for x in items:
        x.getparent().remove(x)
        run.append(x)
    new.insert(0, run)
    runs = old.findall(h('run'))
    for r in runs:
        if not len(r) and len(old.findall(h('run'))) > 1:
            old.remove(r)


def _prepare_clone(clone):
    for lines in clone.findall(h('linesegarray')):
        clone.remove(lines)
    for attr in ('pageBreak', 'columnBreak'):
        if clone.get(attr) not in (None, '0'):
            clone.set(attr, '0')


def apply_ops(ops, roots, src, records, extra=None, additions=None, inserted_runs=None):
    """Apply a plan to freshly parsed template sections. Returns statistics.

    `extra` (stage D) builds new tables: {'build_table': op -> hp:p}.
    """
    if __package__:
        from .hwpx_roundtrip import _fresh_paragraph_ids, _remove_cloned_row_controls
        from .hwpx_rt_tables import reset_cloned_cell_identity
    else:
        from hwpx_roundtrip import _fresh_paragraph_ids, _remove_cloned_row_controls
        from hwpx_rt_tables import reset_cloned_cell_identity
    stats = {'text': 0, 'paragraphs_inserted': 0, 'paragraphs_deleted': 0, 'rows_inserted': 0,
             'rows_deleted': 0, 'paragraphs_kept_empty': 0}
    notes = []
    layout_kept = False
    clones = {}
    touched = set()

    def touch(node):
        touched.add(node.getroottree().getroot())
    for k, op in enumerate(ops):
        if op['op'] == 'insert_para':
            clone = copy.deepcopy(src[op['clone']])
            if not write_tokens(clone, records[op['clone']], op['tokens'], fresh=True):
                raise ValueError('Inserted paragraph could not be written')
            _prepare_clone(clone)
            if op.get('break'):
                clone.set('pageBreak' if op['break'] == 'page' else 'columnBreak', '1')
            if additions is not None and (op.get('cnode') is None or
                                          op['cnode'].find(w('pPr') + '/' + w('pageBreakBefore')) is None):
                additions.clear_inherited_page_break(clone)
            clones[k] = clone
            op['_placed'] = clone
        elif op['op'] == 'insert_table':
            clones[k] = extra['build_table'](op)
        elif op['op'] == 'insert_row' and op.get('merged'):
            row = ET.Element(op['clone_row'].tag, dict(op['clone_row'].attrib))
            for spec in op['cells']:
                tc = copy.deepcopy(spec['source'])
                reset_cloned_cell_identity(tc)
                tc.find(h('cellSpan')).set('rowSpan', '1')
                tc.find(h('cellSz')).set('height', str(op['height']))
                sub = tc.find(h('subList'))
                cloned = sub.findall(h('p'))
                names = spec['names']
                for idx, value in enumerate(spec['values']):
                    if idx < len(cloned):
                        target = cloned[idx]
                        if names[idx] is None:
                            written = _write_fresh(target, value)
                        else:
                            written = write_tokens(target, records[names[idx]], value, fresh=spec['fresh'][idx])
                        if not written:
                            raise ValueError('Inserted row cell could not be written')
                    else:
                        more = copy.deepcopy(cloned[-1] if cloned else spec['source'].find(h('subList'))[-1])
                        if not _write_fresh(more, value):
                            raise ValueError('Inserted row paragraph could not be written')
                        _prepare_clone(more)
                        sub.append(more)
                for target in cloned[len(spec['values']):]:
                    sub.remove(target)
                row.append(tc)
            clones[k] = row
        elif op['op'] == 'insert_row':
            base = op['clone_row']; row = copy.deepcopy(base)
            for tc, spec in zip(row.findall(h('tc')), op['cells']):
                reset_cloned_cell_identity(tc)
                if 'height' in op and tc.find(h('cellSz')) is not None:
                    tc.find(h('cellSz')).set('height', str(op['height']))
                sub = tc.find(h('subList'))
                originals = [src[n] for n in spec['names']]
                cloned = sub.findall(h('p'))
                for idx, value in enumerate(spec['values']):
                    if idx < len(cloned):
                        target = cloned[idx]
                        if not write_tokens(target, records[spec['names'][idx]], value, fresh=False):
                            raise ValueError('Inserted row cell could not be written')
                    else:
                        extra = copy.deepcopy(originals[-1])
                        if not write_tokens(extra, records[spec['names'][-1]], value, fresh=True):
                            raise ValueError('Inserted row paragraph could not be written')
                        _prepare_clone(extra)
                        sub.append(extra)
                for target in cloned[len(spec['values']):]:
                    sub.remove(target)
            clones[k] = row
        if op['op'] == 'insert_row':
            for tc, spec in zip(clones[k].findall(h('tc')), op['cells']):
                paragraphs = tc.find(h('subList')).findall(h('p'))
                pairs = zip(paragraphs, spec['values'], spec['word_paragraphs'], strict=True)
                for index, (paragraph, value, word_p) in enumerate(pairs):
                    _remove_cloned_row_controls(paragraph, value)
                    anchor = spec['names'][index] if index < len(spec['names']) else None
                    prepare_inserted_cell_paragraph(paragraph, word_p, additions, context=inserted_runs, anchor=anchor)
                if not spec.get('additions'):
                    continue
                # Bind before inserting table paragraphs so indexes refer to
                # the plain paragraphs, never to the original template cell.
                for addition in spec['additions']:
                    target = paragraphs[addition['row_paragraph']]
                    if addition['op'] == 'objects':
                        addition['_placed'] = target
                    elif addition['op'] == 'row_table':
                        target.addprevious(addition['built'])
                        stats['tables_inserted'] = stats.get('tables_inserted', 0) + 1
    for op in ops:
        if op['op'] in ('set', 'set_section_head_text'):
            if op['op'] == 'set':
                node, record = src[op['name']], records[op['name']]
            else:
                node, record = op['node'], op['record']
            if not write_tokens(node, record, op['tokens'], fresh=False):
                raise ValueError('Paragraph text could not be written')
            touch(node)
            if node.find(h('linesegarray')) is not None:
                layout_kept = True
            stats['text'] += 1
        elif op['op'] == 'picture_label':
            label = op['node']
            label.text = op['tokens']
            touch(label)
            layout_kept |= label.getparent().getparent().find(h('linesegarray')) is not None
            stats['text'] += 1
        elif op['op'] == 'para_break_before':
            # Stage F3: a page or column break Word put in front of an anchored paragraph.
            node = src[op['name']]
            node.set('pageBreak' if op['kind'] == 'page' else 'columnBreak', '1')
            touch(node)
        elif op['op'] == 'set_node':
            # A blank template line located by position: write as fresh text.
            node = op['node']
            if not _fresh_text(node, op['tokens'].replace('\t', PH_TAB).replace('\n', PH_BR)):
                raise ValueError('Blank line could not be written')
            _expand(node)
            for lines in node.findall(h('linesegarray')):
                node.remove(lines)
            touch(node)
            stats['text'] += 1
    tails = {}

    def place(k, op):
        where, ref = op['ref']
        node = clones[k]
        if isinstance(ref, tuple) and ref and ref[0] == 'op':
            anchor = clones[ref[1]]; where = 'after'
        else:
            anchor = ref
        if where == 'after':
            last = tails.get(id(anchor), anchor)
            last.addnext(node); tails[id(anchor)] = node
        else:
            anchor.addprevious(node)
        touch(node)
    for k, op in enumerate(ops):
        if op['op'] == 'insert_para':
            place(k, op); stats['paragraphs_inserted'] += 1
        elif op['op'] == 'insert_table':
            place(k, op); stats['tables_inserted'] = stats.get('tables_inserted', 0) + 1
    for k, op in enumerate(ops):
        if op['op'] == 'insert_para' and op.get('first'):
            _move_section_head(op['ref'][1], clones[k])
    touched_tables = {}
    # Stage C: in a table with merged-row operations the table height changes
    # by the heights of the rows added and deleted (row sums double-count merges).
    merged_tables = {op['table'] for op in ops if op['op'] in ('insert_row', 'delete_row') and op.get('merged')}
    height_delta = {}
    for k, op in enumerate(ops):
        if op['op'] in ('reorder_rows', 'table_regrid') and 'order' in op:
            moved = sum(i != j for j, i in enumerate(op['order']))
            stats['rows_reordered'] = stats.get('rows_reordered', 0) + moved
        if op['op'] == 'reorder_rows':
            table, order = op['table'], op['order']
            touch(table)
            touched_tables[table] = _table_height(table)
            _permute_rows(table, h('tr'), order)
        elif op['op'] == 'insert_row':
            table = op['table']
            touched_tables.setdefault(table, _table_height(table))
            if table in merged_tables:
                height_delta[table] = height_delta.get(table, 0) + (op.get('height') or _row_height(op['clone_row']) or 0)
            if op.get('cell_styles'):
                cells = clones[k].findall(h('tc'))
                for index, ref in op['style_refs'].items():
                    cells[index].set('borderFillIDRef', ref)
            place(k, op); stats['rows_inserted'] += 1
            if op.get('custom_minimum'):
                op['minimum_row'] = clones[k]
            for tc in op.get('grow', ()):
                span, size = tc.find(h('cellSpan')), tc.find(h('cellSz'))
                span.set('rowSpan', str(int(span.get('rowSpan')) + 1))
                if size is not None and size.get('height', '').isdigit():
                    size.set('height', str(int(size.get('height')) + op['height']))
    deleted_names = set()
    for op in ops:
        if op['op'] == 'delete_node':
            node = op['node']; parent = node.getparent(); touch(node)
            if sum(1 for x in parent if x.tag == h('p')) > 1:
                parent.remove(node); stats['paragraphs_deleted'] += 1
    for op in ops:
        if op['op'] == 'delete_row':
            table = op['table']
            touched_tables.setdefault(table, _table_height(table))
            if op.get('promote'):
                target = op['successor']
                column = lambda cell: int(cell.find(h('cellAddr')).get('colAddr'))
                for origin in op['promote']:
                    right = next((c for c in target.findall(h('tc')) if column(c) > column(origin)), None)
                    if right is None:
                        target.append(origin)
                    else:
                        right.addprevious(origin)
            if table in merged_tables:
                height_delta[table] = height_delta.get(table, 0) - (op.get('height') or _row_height(op['row']) or 0)
            for tc in op.get('shrink', ()):
                span, size = tc.find(h('cellSpan')), tc.find(h('cellSz'))
                span.set('rowSpan', str(int(span.get('rowSpan')) - 1))
                if size is not None and size.get('height', '').isdigit():
                    size.set('height', str(max(1, int(size.get('height')) - op['height'])))
            touch(table); table.remove(op['row']); stats['rows_deleted'] += 1
    for op in ops:
        if op['op'] == 'delete_para':
            if op['name'] in deleted_names:   # one deletion per paragraph, however it was planned
                continue
            deleted_names.add(op['name'])
            node = src[op['name']]; parent = node.getparent(); touch(node)
            remaining = sum(1 for x in parent if x.tag == h('p'))
            if _safe_text_paragraph(node) and remaining > 1:
                parent.remove(node); stats['paragraphs_deleted'] += 1
            else:
                if not write_tokens(node, records[op['name']], '', fresh=False) and not (_safe_text_paragraph(node) and _fresh_text(node, '')):
                    raise ValueError('Deleted paragraph could not be emptied')
                stats['paragraphs_kept_empty'] += 1
                notes.append({'code': 'PARAGRAPH_KEPT_EMPTY', 'locator': list(op['loc']), 'where': _where(op['loc']), '_node': node})
    for table, before in touched_tables.items():
        rows = table.findall(h('tr'))
        table.set('rowCnt', str(len(rows)))
        for index, row in enumerate(rows):
            for cell in row.findall(h('tc')):
                addr = cell.find(h('cellAddr'))
                if addr is not None:
                    addr.set('rowAddr', str(index))
        size = table.find(h('sz'))
        if size is not None and size.get('height', '').isdigit():
            delta = height_delta[table] if table in merged_tables else _table_height(table) - before
            size.set('height', str(max(0, int(size.get('height')) + delta)))
    ids = []
    for root in roots.values():
        for p in root.iter(h('p')):
            try:
                ids.append(int(p.get('id', '0')))
            except ValueError:
                pass
    next_id = [max(ids, default=0) + 1]
    for k in sorted(clones):
        _fresh_paragraph_ids(clones[k], next_id)
    return stats, notes, layout_kept, touched


def _table_height(table):
    return sum(max((int(sz.get('height', '0')) for sz in row.iter(h('cellSz')) if sz.get('height', '0').isdigit()), default=0)
               for row in table.findall(h('tr')))


# --------------------------------------------------------------------------- conservation gate

def reconvert_package(data, *, legacy_form_pagination=False, legacy_layout=False, legacy_float_spacing=False):
    """Forward-convert output HWPX bytes once; return every part of the DOCX as {name: bytes}.

    One conversion serves the content gate and the Stage F gates (formatting,
    tables, breaks, sections, stories, notes, charts).
    """
    if __package__:
        from .converter_hwpx import Engine
        from .hwpx_xml import Source
        from .resource_guard import guarded_conversion
        from .hwpx_roundtrip import _part_bytes
    else:
        from converter_hwpx import Engine
        from hwpx_xml import Source
        from resource_guard import guarded_conversion
        from hwpx_roundtrip import _part_bytes

    @guarded_conversion
    def run():
        with ZipFile(io.BytesIO(data)) as archive:
            engine = Engine(Source(archive), True, True, legacy_form_pagination=legacy_form_pagination)
            engine.legacy_layout = legacy_layout
            engine.legacy_float_spacing = legacy_float_spacing
            engine.convert()
            names = set(engine.pkg.trees) | set(engine.pkg.parts)
            return {name: _part_bytes(engine.pkg, name) for name in names}
    return run()


def convert_output(data, parse):
    """Forward-convert output HWPX bytes with the converter; return its document root."""
    if __package__:
        from .converter_hwpx import Engine
        from .hwpx_xml import Source
        from .resource_guard import guarded_conversion
        from .hwpx_roundtrip import _part_bytes
    else:
        from converter_hwpx import Engine
        from hwpx_xml import Source
        from resource_guard import guarded_conversion
        from hwpx_roundtrip import _part_bytes

    @guarded_conversion
    def run():
        with ZipFile(io.BytesIO(data)) as archive:
            engine = Engine(Source(archive), True, True)
            engine.convert()
            return parse(_part_bytes(engine.pkg, MAIN))
    return run()


def _block_chars(block, read):
    """Characters of a model block as counted by docx_chars (for the raw text check)."""
    counter = {}
    node = block.node
    for t in node.iter(w('t')):
        if read.get(t) is False:
            _add_chars(counter, t.text)
    for x in node.iter(w('noBreakHyphen'), w('softHyphen')):
        if not _census_excluded(x):
            _add_chars(counter, '‑' if x.tag == w('noBreakHyphen') else '\u00ad')
    return counter


def gate_compare(current_view, output_view):
    """Compare content models; return mismatches with current-DOCX locators.

    Each mismatch also carries the characters of both sides ('_expected_chars',
    '_actual_chars') so that the raw text check can account for it.
    """
    cread = []; oread = []
    cbody, ctables, _ = docx_model(current_view, cread)
    obody, otables, _ = docx_model(output_view, oread)
    cread = {node: flag for node, flag in cread}; oread = {node: flag for node, flag in oread}
    mismatches = []
    scopes = []   # enclosing containers of the current position (outermost first)

    def report(kind, loc, expected='', actual='', cblock=None, oblock=None):
        mismatches.append({'kind': kind, 'locator': list(loc), 'where': _where(loc),
                           'expected': _excerpt(expected), 'actual': _excerpt(actual),
                           '_scopes': [list(x) for x in scopes] + [list(loc)],
                           '_expected_full': expected or '',
                           '_expected_chars': _block_chars(cblock, cread) if cblock is not None else {},
                           '_actual_chars': _block_chars(oblock, oread) if oblock is not None else {}})

    def blocks(C, O, loc):
        scopes.append(loc)
        try:
            _blocks(C, O, loc)
        finally:
            scopes.pop()

    def _blocks(C, O, loc):
        ck = [_gate_key(b) for b in C]; ok = [_gate_key(b) for b in O]
        for tag, i1, i2, j1, j2 in SequenceMatcher(None, ck, ok, autojunk=False).get_opcodes():
            if tag == 'equal' or (tag == 'replace' and i2 - i1 == j2 - j1):
                for d in range(i2 - i1):
                    c, o = C[i1 + d], O[j1 + d]
                    if isinstance(c, Table) and isinstance(o, Table):
                        table(c, o)
                    elif tag != 'equal':
                        report('changed', loc, _block_text(c), _block_text(o), c, o)
            else:
                for c in C[i1:i2]:
                    report('missing', loc, _block_text(c), '', c)
                for o in O[j1:j2]:
                    report('extra', loc, '', _block_text(o), None, o)

    def table(c, o):
        tloc = ('tbl', c.ordinal)
        ck = [r.sig() for r in c.rows]; ok = [r.sig() for r in o.rows]
        if len(ck) == len(ok):
            ops = [('replace' if ck != ok else 'equal', 0, len(ck), 0, len(ok))]
        else:
            ops = SequenceMatcher(None, ck, ok, autojunk=False).get_opcodes()
        for tag, i1, i2, j1, j2 in ops:
            if tag == 'equal' or (tag == 'replace' and i2 - i1 == j2 - j1):
                for d in range(i2 - i1):
                    row(c.rows[i1 + d], o.rows[j1 + d], tloc + ('row', i1 + d))
            else:
                for r in range(i1, i2):
                    report('missing_row', tloc + ('row', r), _row_text(c.rows[r]), '', c.rows[r])
                for r in range(j1, j2):
                    report('extra_row', tloc + ('row', i1), '', _row_text(o.rows[r]), None, o.rows[r])

    def row(cr, orow, loc):
        cc = [x for x in cr.cells if not x.vcont]; oc = [x for x in orow.cells if not x.vcont]
        if len(cc) != len(oc):
            report('cells', loc, _row_text(cr), _row_text(orow), cr, orow); return
        for k, (a, b) in enumerate(zip(cc, oc)):
            blocks(a.blocks, b.blocks, loc + ('cell', k))
        # Continuation cells of a vertical merge are compared too: text typed
        # there must be in the output or be listed.
        cv = [x for x in cr.cells if x.vcont]; ov = [x for x in orow.cells if x.vcont]
        for a, b in zip(cv, ov):
            if [_gate_key(x) for x in a.blocks] != [_gate_key(x) for x in b.blocks]:
                report('changed', loc, ' / '.join(_block_text(x) for x in a.blocks), ' / '.join(_block_text(x) for x in b.blocks), a, b)
    blocks(cbody, obody, ('body',))
    return mismatches


def _related(a, b):
    n = min(len(a), len(b))
    return list(a[:n]) == list(b[:n])


def _explains(item, mismatch):
    """The unapplied item covers the mismatch: same place, or planning of an
    enclosing container stopped at the item."""
    loc = item.get('locator')
    if loc is not None and _related(mismatch['locator'], loc):
        return True
    scope = item.get('_scope')
    return scope is not None and any(_related(s, scope) and len(s) >= len(scope) for s in mismatch.get('_scopes', ()))


def itemize(mismatches, unapplied, notes):
    """Split gate mismatches into (unexplained, own not-applied entries).

    Every explained mismatch gets its own entry with the user's (DOCX-side)
    text, so that one refusal in a container never hides other lost edits.
    """
    unexplained = []; entries = []
    for m in mismatches:
        if m['kind'] == 'extra' and not m['actual'] and any(m['locator'] == n['locator'] for n in notes):
            continue
        item = next((u for u in unapplied if u.get('locator') == m['locator'] and _explains(u, m)), None) or \
            next((u for u in unapplied if _explains(u, m)), None)
        if item is None:
            unexplained.append(m); continue
        excerpt = m['expected'] or m['actual'] or '(blank line)'
        if any(u.get('locator') == m['locator'] and u.get('excerpt') == excerpt for u in unapplied):
            continue   # the planner's own item already names this text here
        entries.append({'reason': item['reason'],
                        'kind': {'missing_row': 'row', 'extra_row': 'row', 'cells': 'row'}.get(m['kind'], 'paragraph'),
                        'where': m['where'], 'locator': m['locator'], 'excerpt': excerpt, 'detail': m['kind'],
                        'guidance': item.get('guidance') or GUIDANCE['DEFAULT']})
    return unexplained, entries


def attribute(mismatches, unapplied, notes):
    """Return mismatches not explained by a listed unapplied item or note."""
    left = []
    for m in mismatches:
        if any(_related(m['locator'], u.get('locator') or []) for u in unapplied if u.get('locator') is not None):
            continue
        if m['kind'] == 'extra' and not m['actual'] and any(m['locator'] == n['locator'] for n in notes):
            continue
        left.append(m)
    return left


# --------------------------------------------------------------------------- orchestration

def story_content(data, parse):
    """Paragraph content of a header, footer or notes part (formatting ignored)."""
    root = document_view(normalize(parse(data)))
    return [(text, tuple(extras)) for text, extras, _, _ in
            (paragraph_content(p, {}) for p in root.iter(w('p')))]


def story_fields(data, parse):
    """(instruction, result) of every field of a story part, in order."""
    root = document_view(normalize(parse(data)))
    fields = []
    for p in root.iter(w('p')):
        paragraph_content(p, {}, None, None, fields)
    return fields


def fields_equivalent(before, after):
    """Same fields; a result may differ only for a page-number field whose new
    result is digits (or has the same pattern as before)."""
    if len(before) != len(after):
        return False
    for (ia, ra), (ib, rb) in zip(before, after):
        if _field_switches(ia) != _field_switches(ib):
            return False
        if ra == rb:
            continue
        if not _computed_field(ib) or _computed_shape(rb) != _computed_shape(ra):
            return False
    return True


def resolve_story_issues(package_issues, expected_parts, actual_parts, parse):
    """Keep a part issue only when the part's content really changed."""
    kept = []; cleared = []
    for issue in package_issues:
        part = issue.get('part') or ''
        if (issue.get('reason') == 'UNREPRESENTED_PART_CHANGE' and part.startswith(('word/header', 'word/footer'))
                and part in expected_parts and part in actual_parts):
            try:
                if (story_content(expected_parts[part], parse) == story_content(actual_parts[part], parse) and
                        fields_equivalent(story_fields(expected_parts[part], parse), story_fields(actual_parts[part], parse))):
                    cleared.append(part); continue
            except (ValueError, ET.XMLSyntaxError):
                pass
        kept.append(issue)
    return kept, cleared


def _direct_row_anchors(row):
    names = []
    for cell in row.findall(w('tc')):
        for p in cell.findall(w('p')):
            for mark in p.findall(w('bookmarkStart')):
                value = mark.get(w('name'), '')
                if value.startswith('Db'):
                    names.append(value)
    return names


def _row_edges(table, row):
    """Absolute horizontal cell edges (twips) and merge flags of a row, or None."""
    try:
        grid = [int(c.get(w('w'))) for c in table.find(w('tblGrid')).findall(w('gridCol'))]
        props = row.find(w('trPr'))
        before = props.find(w('gridBefore')) if props is not None else None
        cursor = int(before.get(w('val'))) if before is not None else 0
        edges = []
        for cell in row.findall(w('tc')):
            pr = cell.find(w('tcPr'))
            span = pr.find(w('gridSpan')) if pr is not None else None
            n = int(span.get(w('val'))) if span is not None else 1
            merge = pr.find(w('vMerge')) if pr is not None else None
            edges.append((sum(grid[:cursor]), sum(grid[:cursor + n]),
                          None if merge is None else (merge.get(w('val')) or 'continue')))
            cursor += n
        return edges
    except (AttributeError, TypeError, ValueError):
        return None


def split_coalesced_by_anchors(baseline, current, tolerance=120):
    """Undo Word's merge of directly adjacent body tables (comparison copy only).

    The merged table's rows must be exactly the rows of consecutive baseline
    tables, in order, with every anchored row at its own position. A row gets
    its baseline row and cell properties back only when its cell structure is
    the same and every cell edge is within `tolerance` twips (Word re-derives
    the grid of a merged table); otherwise it keeps Word's properties and any
    difference is reported by the planner.
    """
    bbody = baseline.find(w('body')); cbody = current.find(w('body'))
    if bbody is None or cbody is None:
        return 0
    bkids = list(bbody)
    btables = [t for t in bkids if t.tag == w('tbl')]
    owner = {}
    for i, table in enumerate(btables):
        for k, row in enumerate(table.findall(w('tr'))):
            for name in _direct_row_anchors(row):
                owner[name] = (i, k)
    count = 0
    for table in [t for t in cbody if t.tag == w('tbl')]:
        rows = table.findall(w('tr'))
        hits = sorted({owner[n][0] for r in rows for n in _direct_row_anchors(r) if n in owner})
        if not hits:
            continue
        lo, hi = hits[0], hits[-1]
        total = lambda a, b: sum(len(t.findall(w('tr'))) for t in btables[a:b + 1])
        # Word may also merge a directly adjacent table that has no anchors.
        # Include it only if the row count then fits exactly; its rows' text
        # is verified below.
        while total(lo, hi) < len(rows):
            if hi + 1 < len(btables) and not any(_direct_row_anchors(r) for r in btables[hi + 1].findall(w('tr'))):
                hi += 1
            elif lo > 0 and not any(_direct_row_anchors(r) for r in btables[lo - 1].findall(w('tr'))):
                lo -= 1
            else:
                break
        if hi == lo:
            continue
        hits = [lo, hi]
        seq = btables[lo:hi + 1]
        positions = [bkids.index(t) for t in seq]
        if positions != list(range(positions[0], positions[0] + len(seq))):
            continue
        expected = [(i, k) for i, t in zip(range(hits[0], hits[-1] + 1), seq) for k in range(len(t.findall(w('tr'))))]
        if len(expected) != len(rows):
            continue
        if any(n in owner and owner[n] != expected[r] for r, row in enumerate(rows) for n in _direct_row_anchors(row)):
            continue
        if any(n not in owner for row in rows for n in _direct_row_anchors(row)):
            continue
        anchored = {owner[n][0] for r in rows for n in _direct_row_anchors(r) if n in owner}
        def text(row):
            return [''.join(t.text or '' for t in cell.iter(w('t'))) for cell in row.findall(w('tc'))]
        if any(expected[r][0] not in anchored and text(row) != text(btables[expected[r][0]].findall(w('tr'))[expected[r][1]])
               for r, row in enumerate(rows)):
            continue
        shells = []
        for i, source in zip(range(hits[0], hits[-1] + 1), seq):
            shell = copy.deepcopy(source)
            for r in shell.findall(w('tr')):
                shell.remove(r)
            shells.append((i, source, shell))
        lookup = {i: (source, shell) for i, source, shell in shells}
        for r, row in enumerate(rows):
            i, k = expected[r]
            source, shell = lookup[i]
            brow = source.findall(w('tr'))[k]
            new = copy.deepcopy(row)
            a, b = _row_edges(table, row), _row_edges(source, brow)
            if (a is not None and b is not None and len(a) == len(b)
                    and all(x[2] == y[2] and abs(x[0] - y[0]) <= tolerance and abs(x[1] - y[1]) <= tolerance
                            for x, y in zip(a, b))):
                old = new.find(w('trPr'))
                if old is not None:
                    new.remove(old)
                if brow.find(w('trPr')) is not None:
                    new.insert(0, copy.deepcopy(brow.find(w('trPr'))))
                for cell, bcell in zip(new.findall(w('tc')), brow.findall(w('tc'))):
                    old = cell.find(w('tcPr'))
                    if old is not None:
                        cell.remove(old)
                    if bcell.find(w('tcPr')) is not None:
                        cell.insert(0, copy.deepcopy(bcell.find(w('tcPr'))))
            shell.append(new)
        position = cbody.index(table)
        cbody.remove(table)
        for _, _, shell in shells:
            cbody.insert(position, shell); position += 1
        count += 1
    return count


def resolve_ole_issues(package_issues, expected_parts, actual_parts, parse):
    """Word drops embedded OLE data and keeps a picture: keep the template object.

    Cleared only when the removed parts are embeddings and the document's
    relationships differ by exactly those oleObject links, with at most as many
    image links added (the previews). Anything else stays blocking.
    """
    rels = 'word/_rels/document.xml.rels'
    removed = [i for i in package_issues if i.get('reason') == 'UNREPRESENTED_PART_CHANGE'
               and (i.get('part') or '').startswith('word/embeddings/') and i.get('part') not in actual_parts.get('__names__', ())]
    if not removed or rels not in expected_parts or rels not in actual_parts or '__names__' not in actual_parts:
        return package_issues, 0
    try:
        def types(data):
            return [x.get('Type', '').rsplit('/', 1)[-1] for x in parse(data)]
        old, new = types(expected_parts[rels]), types(actual_parts[rels])
    except (ValueError, ET.XMLSyntaxError):
        return package_issues, 0
    from collections import Counter
    lost, gained = Counter(old) - Counter(new), Counter(new) - Counter(old)
    ignorable = {'customXml', 'settings', 'webSettings', 'fontTable', 'theme', 'footnotes', 'endnotes',
                 'stylesWithEffects', 'styles', 'numbering'}
    lost = Counter({k: v for k, v in lost.items() if k not in ignorable})
    gained = Counter({k: v for k, v in gained.items() if k not in ignorable})
    if set(lost) != {'oleObject'} or lost['oleObject'] != len(removed) or set(gained) - {'image'} or gained['image'] > len(removed):
        return package_issues, 0
    drop = {id(i) for i in removed}
    kept = [i for i in package_issues if id(i) not in drop and not (
        i.get('reason') == 'UNREPRESENTED_RELATIONSHIP_CHANGE' and i.get('part') == 'word/document.xml')]
    return kept, len(removed)


_UNWRAP_PARENTS = (w('body'), w('tbl'), w('tr'), w('tc'), w('txbxContent'))


def _is_checkbox_control(sdt):
    props = sdt.find(w('sdtPr'))
    return props is not None and any(_local(x.tag) == 'checkbox' for x in props.iter() if isinstance(x.tag, str))


def unwrap_block_wrappers(root):
    """Replace block-, row- and cell-level content controls, custom XML and smart
    tags by their content (comparison copy only; the template has no such wrappers).

    Word produces row-level and block-level content controls (repeating
    sections, rows selected before inserting a control). Check-box controls and
    run-level wrappers inside paragraphs are left for the paragraph tokenizer.
    """
    count = 0
    for parent in list(root.iter(*_UNWRAP_PARENTS)):
        i = 0
        while i < len(parent):
            child = parent[i]
            if child.tag == w('sdt') and not _is_checkbox_control(child):
                content = child.find(w('sdtContent'))
                kids = list(content) if content is not None else []
            elif child.tag in (w('customXml'), w('smartTag')):
                kids = [k for k in child if k.tag not in (w('customXmlPr'), w('smartTagPr'))]
            else:
                i += 1
                continue
            parent.remove(child)
            for offset, kid in enumerate(kids):
                parent.insert(i + offset, kid)
            count += 1   # stay at i: the content may hold another wrapper
    return count


def prepare_views(baseline_data, main_bytes, expected_parts, relmaps, records, parse, marks=None):
    """Rebuild the strict path's comparison views from fresh inputs.

    With a `marks` dict (Stage F3) the current view is also normalized for
    check-box controls, page and column breaks and section breaks, and the
    dict receives what was rewritten: 'checkbox' (anchor names), 'breaks'
    (BreakMark) and 'sections' (SectionMark). The caller must plan or report
    every mark; without `marks` the views are as before.
    """
    if __package__:
        from .hwpx_roundtrip import (_recover_unchanged_hyperlink_fields, _split_coalesced_tables,
                                     _remove_terminal_word_paragraph, _restore_phantom_grid,
                                     _recover_checkbox_bookmarks)
    else:
        from hwpx_roundtrip import (_recover_unchanged_hyperlink_fields, _split_coalesced_tables,
                                    _remove_terminal_word_paragraph, _restore_phantom_grid,
                                    _recover_checkbox_bookmarks)
    if __package__:
        from .hwpx_rt_tables import recover_deleted_column_marks
    else:
        from hwpx_rt_tables import recover_deleted_column_marks
    raw_baseline = parse(baseline_data)
    raw_current = select_alternates(parse(main_bytes))
    raw_current, _, _ = _recover_unchanged_hyperlink_fields(raw_baseline, raw_current, expected_parts)
    recover_deleted_column_marks(raw_baseline, raw_current, records)
    current_norm = normalize(raw_current, relmap=relmaps.get(MAIN, {}),
                             hyperlink_fragments=relmaps.get('__hyperlink_fragments__:' + MAIN))
    baseline_norm = normalize(raw_baseline, relmap=relmaps.get('__baseline__:' + MAIN, {}))
    current = document_view(current_norm, row_heights=marks.setdefault('row_heights', {}) if marks is not None else None)
    baseline = document_view(baseline_norm, row_heights=marks.get('row_heights') if marks is not None else None)
    if marks is not None:
        # The views have no run formatting. Keep each current view paragraph's
        # source paragraph in current_norm (same order before the views are
        # rearranged below) for paragraphs whose bookmark Word dropped; the
        # elements are held here so their ids stay valid.
        cview, cnorm = list(current.iter(w('p'))), list(current_norm.iter(w('p')))
        marks['view_norm'] = {id(v): (v, n) for v, n in zip(cview, cnorm)} if len(cview) == len(cnorm) else {}
        marks['current_norm'] = current_norm
        marks['inserted_runs'] = inserted_run_context(baseline_norm, current_norm, current)
    unwrap_block_wrappers(baseline)
    unwrap_block_wrappers(current)
    _split_coalesced_tables(baseline, current)
    split_coalesced_by_anchors(baseline, current)
    _remove_terminal_word_paragraph(baseline, current)
    _restore_phantom_grid(baseline, current)
    _recover_checkbox_bookmarks(baseline, current, raw_current, records)
    if marks is not None:
        if __package__:
            from .hwpx_rt_controls import normalize_checkbox_controls
            from .hwpx_rt_sections import normalize_breaks, normalize_section_breaks, normalize_split_defaults
        else:
            from hwpx_rt_controls import normalize_checkbox_controls
            from hwpx_rt_sections import normalize_breaks, normalize_section_breaks, normalize_split_defaults
        marks['checkbox'] = normalize_checkbox_controls(baseline, current, raw_current, records)
        marks['raw_current'] = raw_current   # check boxes and bookmarks repaired as in the view
        marks['breaks'] = normalize_breaks(current)
        # Both views: section breaks the forward converter already wrote (multi-section
        # forms) are paired with the edited ones; only new breaks are planned.
        marks['baseline_sections'] = normalize_section_breaks(baseline)
        marks['sections'] = normalize_section_breaks(current)
        if not marks['baseline_sections'] and len(marks['sections']) <= 1:
            # Word can spell out the default start of the final section.
            for view in (baseline, current):
                sect = view.find(w('body') + '/' + w('sectPr'))
                if marks['sections']:
                    normalize_split_defaults(sect)
                if sect is not None and _explicit_next_page(sect):
                    sect.remove(sect.find(w('type')))
    return baseline, current, baseline_norm, current_norm


if __package__:
    from .hwpx_rt_formatting import REPORTABLE_TAGS, RUN_SPACING_KIND, word_font_identity
else:
    from hwpx_rt_formatting import REPORTABLE_TAGS, RUN_SPACING_KIND, word_font_identity

# Word property tag -> reported kind (Stage F1: REPORTABLE_TAGS). Run-level
# w:spacing@w:val is read under the pseudo tag 'char_spacing'.
FORMAT_KINDS = dict(REPORTABLE_TAGS, char_spacing=RUN_SPACING_KIND)


def formatting_kinds(baseline_norm, current_norm, names):
    """Detect formatting differences of anchored paragraphs (detection only)."""
    def index(root):
        found = {}
        for p in root.iter(w('p')):
            for mark in p.iter(w('bookmarkStart')):
                n = mark.get(w('name'), '')
                if n in names and next((x for x in mark.iterancestors() if x.tag == w('p')), None) is p:
                    found.setdefault(n, []).append(p)
        return found

    def props(p):
        items = []
        for container in [p.find(w('pPr'))] + [r.find(w('rPr')) for r in p.iter(w('r'))]:
            if container is None:
                continue
            for child in container:
                if isinstance(child.tag, str) and _local(child.tag) in FORMAT_KINDS:
                    items.append((_local(child.tag), tuple(sorted((k, v) for k, v in child.attrib.items() if 'hint' not in k))))
        return items
    before, after = index(baseline_norm), index(current_norm)
    kinds = set()
    for name in names:
        if len(before.get(name, [])) != 1 or len(after.get(name, [])) != 1:
            continue
        a, b = props(before[name][0]), props(after[name][0])
        if sorted(set(a)) != sorted(set(b)):
            for tag, _ in set(a) ^ set(b):
                kinds.add(FORMAT_KINDS[tag])
    return sorted(kinds)


# --------------------------------------------------------------------------- formatting attributable to the user

_TOGGLES = {'b', 'bCs', 'i', 'iCs', 'strike', 'dstrike', 'keepNext', 'keepLines', 'pageBreakBefore', 'widowControl'}
_RUN_DEFAULTS = {('b', 'val'): 'off', ('bCs', 'val'): 'off', ('i', 'val'): 'off', ('iCs', 'val'): 'off',
                 ('strike', 'val'): 'off', ('dstrike', 'val'): 'off', ('u', 'val'): 'none', ('color', 'val'): 'auto',
                 ('highlight', 'val'): 'none', ('shd', 'fill'): 'auto',
                 ('vertAlign', 'val'): 'baseline', ('w', 'val'): '100', ('char_spacing', 'val'): '0',
                 ('position', 'val'): '0', ('bdr', 'val'): 'none'}
_PARA_DEFAULTS = {('jc', 'val'): 'left', ('spacing', 'before'): '0', ('spacing', 'after'): '0',
                  ('ind', 'left'): '0', ('ind', 'right'): '0', ('ind', 'firstLine'): '0',
                  ('keepNext', 'val'): 'off', ('keepLines', 'val'): 'off', ('pageBreakBefore', 'val'): 'off',
                  ('widowControl', 'val'): 'on'}
# Keyed per side or per stop: an absent key means none.
_ABSENT_IS_NONE = ('pBdr', 'tabs')
_FIT_MANAGED = ('char_spacing', 'w')   # Word recomputes these for fit-to-width text on every save


def _border_sig(el):
    attrs = {_local(k): v for k, v in el.attrib.items()}
    style = attrs.get('val', 'none')
    if style in ('nil', 'none', ''):
        return 'none'
    return '%s/%s/%s' % (style, attrs.get('sz', ''), (attrs.get('color') or 'auto').lower())


def _fmt_value(values, key):
    value = values.get(key)
    return 'none' if value is None and key[0] in _ABSENT_IS_NONE else value
_FONT_SLOTS = ('ascii', 'hAnsi', 'eastAsia', 'cs')


def _property_values(container, run_level):
    """Explicit values of the compared properties in one pPr/rPr, as {(tag, attr): value}."""
    out = {}
    if container is None:
        return out
    for child in container:
        if not isinstance(child.tag, str) or not child.tag.startswith('{%s}' % W):
            continue
        tag = _local(child.tag)
        if tag not in FORMAT_KINDS or tag in ('pStyle', 'rStyle'):
            continue
        attrs = {_local(k): v for k, v in child.attrib.items()}
        if tag in _TOGGLES:
            out[(tag, 'val')] = 'off' if attrs.get('val', 'true').lower() in ('0', 'false', 'off') else 'on'
        elif tag == 'rFonts':
            for slot in _FONT_SLOTS:
                if slot in attrs:
                    out[(tag, slot)] = attrs[slot]
        elif tag == 'jc':
            value = attrs.get('val', '')
            out[(tag, 'val')] = {'start': 'left', 'end': 'right'}.get(value, value)
        elif tag == 'ind':
            for key, value in attrs.items():
                key = {'start': 'left', 'end': 'right'}.get(key, key)
                if key == 'hanging':
                    out[('ind', 'firstLine')] = '-' + value if value not in ('0', '') else '0'
                elif key in ('left', 'right', 'firstLine'):
                    out[('ind', key)] = value
        elif tag == 'spacing':
            for key in ('before', 'after', 'line', 'lineRule', 'beforeAutospacing', 'afterAutospacing'):
                if key in attrs:
                    out[('spacing', key)] = attrs[key]
        elif tag == 'numPr':
            number = child.find(w('numId'))
            out[('numPr', 'numId')] = number.get(w('val'), '0') if number is not None else '0'
        elif tag == 'shd':
            out[('shd', 'fill')] = attrs.get('fill', 'auto').lower()
        elif tag == 'color':
            out[('color', 'val')] = attrs.get('val', 'auto').lower()
        elif tag in ('sz', 'szCs', 'u', 'highlight'):
            out[(tag, 'val')] = attrs.get('val', '')
        # Stage F1 kinds (silently dropped before).
        elif tag == 'vertAlign' and run_level:
            out[(tag, 'val')] = attrs.get('val', 'baseline')
        elif tag in ('w', 'position') and run_level:
            out[(tag, 'val')] = attrs.get('val', '100' if tag == 'w' else '0')
        elif tag == 'bdr' and run_level:
            out[(tag, 'val')] = _border_sig(child)
        elif tag == 'pBdr' and not run_level:
            for side in child:
                if isinstance(side.tag, str) and side.tag.startswith('{%s}' % W):
                    key = {'start': 'left', 'end': 'right'}.get(_local(side.tag), _local(side.tag))
                    out[('pBdr', key)] = _border_sig(side)
        elif tag == 'tabs' and not run_level:
            for tab in child.findall(w('tab')):
                kind = tab.get(w('val'), 'left'); pos = tab.get(w('pos'))
                if pos is None or kind == 'num':
                    continue
                out[('tabs', pos)] = 'none' if kind == 'clear' else '%s/%s' % (
                    {'start': 'left', 'end': 'right'}.get(kind, kind), tab.get(w('leader'), 'none'))
    if run_level:
        spacing = container.find(w('spacing'))
        if spacing is not None and spacing.get(w('val')) is not None:
            out[('char_spacing', 'val')] = spacing.get(w('val'))
        if container.find(w('fitText')) is not None:
            for tag in _FIT_MANAGED:
                out.pop((tag, 'val'), None)
            out[('fitText', 'val')] = 'on'
    return out


class StyleSheet:
    """Paragraph and character styles of one styles.xml, resolved through basedOn."""

    def __init__(self, root):
        self.styles = {}; self.default = {}; self.doc_ppr = {}; self.doc_rpr = {}
        if root is None:
            return
        defaults = root.find(w('docDefaults'))
        if defaults is not None:
            self.doc_ppr = _property_values(defaults.find('%s/%s' % (w('pPrDefault'), w('pPr'))), False)
            self.doc_rpr = _property_values(defaults.find('%s/%s' % (w('rPrDefault'), w('rPr'))), True)
        for style in root.findall(w('style')):
            ident = style.get(w('styleId')); kind = style.get(w('type'))
            name = style.find(w('name')); based = style.find(w('basedOn'))
            self.styles[ident] = {'kind': kind, 'name': (name.get(w('val')) if name is not None else ident) or ident,
                                  'based': based.get(w('val')) if based is not None else None,
                                  'ppr': _property_values(style.find(w('pPr')), False),
                                  'rpr': _property_values(style.find(w('rPr')), True)}
            if style.get(w('default')) in ('1', 'true', 'on'):
                self.default[kind] = ident

    def chain(self, ident, kind):
        ident = ident if ident in self.styles else self.default.get(kind)
        out = []; seen = set()
        while ident in self.styles and ident not in seen:
            seen.add(ident); out.append(self.styles[ident]); ident = self.styles[ident]['based']
        return list(reversed(out))

    def name(self, ident, kind):
        chain = self.chain(ident, kind)
        return ' '.join(chain[-1]['name'].split()).lower() if chain else ''   # Word trims names


def _effective_paragraph(p, sheet):
    props = p.find(w('pPr'))
    style = props.find(w('pStyle')) if props is not None else None
    ident = style.get(w('val')) if style is not None else None
    values = dict(_PARA_DEFAULTS); values.update(sheet.doc_ppr)
    for item in sheet.chain(ident, 'paragraph'):
        values.update(item['ppr'])
    values.update(_property_values(props, False))
    values[('pStyle', 'name')] = sheet.name(ident, 'paragraph')
    return values, ident


def _effective_runs(p, sheet, para_style):
    """[(character, {(tag, attr): value})] of a paragraph's own text."""
    base = dict(_RUN_DEFAULTS); base.update(sheet.doc_rpr)
    for item in sheet.chain(para_style, 'paragraph'):
        base.update(item['rpr'])
    out = []
    for r in p.iter(w('r')):
        if next(r.iterancestors(w('p')), None) is not p:
            continue
        text = ''.join(t.text or '' for t in r.findall(w('t')))
        if not text:
            continue
        props = r.find(w('rPr'))
        style = props.find(w('rStyle')) if props is not None else None
        values = dict(base)
        rstyle = style.get(w('val')) if style is not None else None
        if rstyle is not None:
            for item in sheet.chain(rstyle, 'character'):
                values.update(item['rpr'])
        values.update(_property_values(props, True))
        values[('rStyle', 'name')] = sheet.name(rstyle, 'character') if rstyle is not None else ''
        out.extend((ch, values) for ch in text)
    return out


def user_formatting_kinds(baseline_norm, current_norm, names, baseline_styles, current_styles):
    """Formatting differences of anchored paragraphs that the user made.

    Word rewrites raw properties on every save (style ids renamed from their
    names, zero values dropped, values moved into styles). Values are therefore
    compared as resolved through each document's own styles, and styles by
    name. Without both style sheets nothing can be told apart: report nothing.
    """
    if baseline_styles is None or current_styles is None:
        return []
    bsheet, csheet = StyleSheet(baseline_styles), StyleSheet(current_styles)

    def index(root):
        found = {}
        for p in root.iter(w('p')):
            for mark in p.iter(w('bookmarkStart')):
                n = mark.get(w('name'), '')
                if n in names and next((x for x in mark.iterancestors() if x.tag == w('p')), None) is p:
                    found.setdefault(n, []).append(p)
        return found
    before, after = index(baseline_norm), index(current_norm)
    kinds = set()
    for name in names:
        if len(before.get(name, [])) != 1 or len(after.get(name, [])) != 1:
            continue
        bp, cp = before[name][0], after[name][0]
        bvalues, bstyle = _effective_paragraph(bp, bsheet)
        cvalues, cstyle = _effective_paragraph(cp, csheet)
        # Word renumbers list definitions and moves a list's indents into the
        # numbering part: compare only whether the paragraph is in a list, and
        # leave indents to the numbering definitions wherever a list setting
        # (even one switching numbering off) is involved.
        involved = ('numPr', 'numId') in bvalues or ('numPr', 'numId') in cvalues
        for values in (bvalues, cvalues):
            values[('numPr', 'numId')] = 'list' if values.get(('numPr', 'numId'), '0') not in ('0', '') else ''
        if involved:
            for values in (bvalues, cvalues):
                for key in [k for k in values if k[0] == 'ind']:
                    del values[key]
                # The forward converter's suffix stop after a list number (left,
                # no leader) moves into Word's numbering part, like the indents.
                for key in [k for k in values if k[0] == 'tabs' and values[k] in ('left/none', 'none')]:
                    del values[key]
        for key in set(bvalues) | set(cvalues):
            if key[0] in FORMAT_KINDS and _fmt_value(bvalues, key) != _fmt_value(cvalues, key):
                kinds.add(FORMAT_KINDS[key[0]])
        bruns, cruns = _effective_runs(bp, bsheet, bstyle), _effective_runs(cp, csheet, cstyle)
        matcher = SequenceMatcher(None, [x[0] for x in bruns], [x[0] for x in cruns], autojunk=False)
        for block in matcher.get_matching_blocks():
            for d in range(block.size):
                a, b = bruns[block.a + d][1], cruns[block.b + d][1]
                if a is b:
                    continue
                fit = ('fitText', 'val') in a or ('fitText', 'val') in b
                for key in set(a) | set(b):
                    if fit and key[0] in _FIT_MANAGED:
                        continue
                    old_value, new_value = a.get(key), b.get(key)
                    if key[0] == 'rFonts':
                        old_value, new_value = word_font_identity(old_value), word_font_identity(new_value)
                    if key[0] in FORMAT_KINDS and old_value != new_value:
                        kinds.add(FORMAT_KINDS[key[0]])
    return sorted(kinds)


def _anchor_paragraphs(root, names):
    """{bookmark name: [w:p whose own bookmarkStart has that name]} of a normalized document."""
    found = {}
    for mark in root.iter(w('bookmarkStart')):
        n = mark.get(w('name'), '')
        if n in names:
            p = next((x for x in mark.iterancestors() if x.tag == w('p')), None)
            if p is not None:
                found.setdefault(n, []).append(p)
    return found


# Kinds compared for newly typed text. Size and font of typed or pasted text
# follow Word's own run styles (a pasted link takes the theme font and 11 pt)
# and are left to the template; colour is compared as the gate reads it back
# (automatic and black are the same).
_TYPED_KINDS = ('bold', 'italic', 'underline', 'strike', 'color', 'highlight')


def _typed_norm(kind, value):
    if kind in ('bold', 'italic', 'strike'):
        return bool(value)
    if kind == 'color':
        text = str(value or '').lstrip('#').upper()
        return '000000' if text in ('', 'AUTO', 'NONE') else text
    return None if value in (None, '', 'none', False) else value


def _typed_spans(cchars, ref_at):
    """Spans of current characters whose typed kinds differ from their reference values.

    `ref_at(k)` gives the reference values for current character k, or None to skip it.
    """
    spans = []
    for k, (ch, values) in enumerate(cchars):
        # Spaces count too: the format gate reads every character of an applied kind back.
        ref = ref_at(k)
        if ref is None:
            continue
        changes = {kind: {'before': ref.get(kind), 'after': values.get(kind)}
                   for kind in _TYPED_KINDS if _typed_norm(kind, ref.get(kind)) != _typed_norm(kind, values.get(kind))}
        if not changes:
            continue
        last = spans[-1] if spans else None
        if last and last['end'] == k and last['changes'] == changes:
            last['end'] = k + 1
        else:
            spans.append({'start': k, 'end': k + 1, 'changes': changes})
    text = ''.join(c for c, _ in cchars)
    for span in spans:
        span['text'] = text[span['start']:span['end']]
    return spans


def _typed_text_changes(bp, cp, bsheet, csheet):
    """Toggle formatting of text typed or pasted in Word, against the text it replaced or follows.

    detect_formatting_deltas compares only characters both paragraphs share;
    new text has no partner there. Spans use offsets of the current w:t text.
    """
    if __package__:
        from .hwpx_rt_formatting import _effective
    else:
        from hwpx_rt_formatting import _effective
    _, bchars = _effective(bp, bsheet)
    _, cchars = _effective(cp, csheet)
    btext = ''.join(c for c, _ in bchars); ctext = ''.join(c for c, _ in cchars)
    if not bchars:
        # A blank cell has no neighbouring character. The converter stores
        # the original typing style on the paragraph mark.
        mark = ET.Element(w('p'))
        props = bp.find(w('pPr'))
        if props is not None:
            mark.append(copy.deepcopy(props))
        run = ET.SubElement(mark, w('r'))
        rpr = bp.find(w('pPr') + '/' + w('rPr'))
        if rpr is not None:
            run.append(copy.deepcopy(rpr))
        ET.SubElement(run, w('t')).text = ' '
        _, reference = _effective(mark, bsheet)
        return _typed_spans(cchars, lambda k: reference[0][1])
    refs = {}
    for tag, i1, i2, j1, j2 in SequenceMatcher(None, btext, ctext, autojunk=False).get_opcodes():
        if tag not in ('insert', 'replace'):
            continue
        ref = bchars[i1][1] if tag == 'replace' else (bchars[i1 - 1][1] if i1 > 0 else (bchars[i1][1] if i1 < len(bchars) else None))
        if ref is None:
            continue
        for k in range(j1, j2):
            refs[k] = ref
    return _typed_spans(cchars, refs.get)


def _inserted_changes(bp, cp, bsheet, csheet):
    """Run formatting of a paragraph added in Word, against the template paragraph it is cloned from.

    The clone is written in the style of its first text run, so every typed
    character is compared with that run (or the paragraph's defaults when the
    clone has no text). Offsets count the current paragraph's w:t text.
    """
    if __package__:
        from .hwpx_rt_formatting import _effective
    else:
        from hwpx_rt_formatting import _effective
    _, bchars = _effective(bp, bsheet)
    _, cchars = _effective(cp, csheet)
    ref = bchars[0][1] if bchars else {}
    return _typed_spans(cchars, lambda k: ref)


def formatting_edits(baseline_norm, current_norm, names, baseline_styles, current_styles, pairs=None,
                     inserts=None):
    """Formatting the user changed on anchored paragraphs: {name: delta}.

    Uses hwpx_rt_formatting.detect_formatting_deltas with both style sheets, so
    values are resolved through docDefaults and style chains and styles are
    compared by name (Word rewrites raw properties on every save). Without both
    style sheets nothing can be told apart and nothing is reported.

    `pairs` ({name: current_norm w:p}) gives the edited paragraph of an anchor
    whose bookmark Word dropped (typed over, replaced as part of a selection,
    in nested tables) but that the alignment paired. `inserts` ({key: (op
    index, clone anchor, current_norm w:p)}) are paragraphs added in Word:
    their deltas are measured against the template paragraph they are cloned
    from and carry '_op' (the insert_para op) instead of an anchor.
    """
    if baseline_styles is None or current_styles is None:
        return {}
    if __package__:
        from .hwpx_rt_formatting import detect_formatting_deltas, _own_runs
    else:
        from hwpx_rt_formatting import detect_formatting_deltas, _own_runs
    if __package__:
        from .hwpx_rt_formatting import _Sheet
    else:
        from hwpx_rt_formatting import _Sheet
    before, after = _anchor_paragraphs(baseline_norm, names), _anchor_paragraphs(current_norm, names)
    for name, p in (pairs or {}).items():
        if name in names and not after.get(name):
            after[name] = [p]
    resolved = baseline_styles is not None and current_styles is not None
    sheets = (_Sheet(baseline_styles if resolved else None),
              _Sheet(current_styles if resolved else None))
    out = {}
    for key, (k, clone, cp) in sorted((inserts or {}).items()):
        if len(before.get(clone, [])) != 1:
            continue
        bp = before[clone][0]
        delta = detect_formatting_deltas(bp, cp, baseline_styles=baseline_styles, current_styles=current_styles, _sheets=sheets)
        # The text is all new: only the paragraph format and typed runs count.
        spans = _inserted_changes(bp, cp, *sheets)
        delta['runs'] = spans
        delta['kinds'] = sorted(set(delta['paragraph']) | {kind for span in spans for kind in span['changes']})
        delta['changed'] = bool(delta['kinds'])
        if delta['changed']:
            delta['_op'] = k
            delta['_ctext'] = ''.join(''.join(t.text or '' for t in r.findall(w('t'))) for r in _own_runs(cp))
            out[key] = delta
    for name in sorted(names):
        if len(before.get(name, [])) != 1 or len(after.get(name, [])) != 1:
            continue
        delta = detect_formatting_deltas(before[name][0], after[name][0],
                                         baseline_styles=baseline_styles, current_styles=current_styles, _sheets=sheets)
        if delta['text_changed'] and name in (pairs or {}) and after[name][0] is pairs[name]:
            # Bookmark dropped: the paragraph was typed over, so all its text is typed
            # text. Characters that happen to match the old text say nothing of the
            # style, size, font or spacing the user chose; only typed kinds count.
            spans = []
            for span in delta['runs']:
                changes = {k: v for k, v in span['changes'].items() if k in _TYPED_KINDS}
                if changes:
                    spans.append(dict(span, changes=changes))
            delta['runs'] = spans
            delta['kinds'] = sorted(set(delta['paragraph']) | {k for s in spans for k in s['changes']})
            delta['changed'] = bool(delta['kinds'])
        if delta['text_changed']:
            typed = _typed_text_changes(before[name][0], after[name][0], *sheets)
            if typed:
                delta['runs'] = sorted(delta['runs'] + typed, key=lambda s: s['start'])
                delta['kinds'] = sorted(set(delta['kinds']) | {k for s in typed for k in s['changes']})
                delta['changed'] = True
        if delta['changed']:
            # Offsets of run changes count the current paragraph's w:t text.
            delta['_ctext'] = ''.join(''.join(t.text or '' for t in r.findall(w('t'))) for r in _own_runs(after[name][0]))
            out[name] = delta
    return out


# --------------------------------------------------------------------------- stage D/E helpers

DML = 'http://schemas.openxmlformats.org/drawingml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
_IGNORABLE_RELS = {'customXml', 'settings', 'webSettings', 'fontTable', 'theme', 'footnotes', 'endnotes',
                   'stylesWithEffects', 'styles', 'numbering'}


_WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
_PIC = '{http://schemas.openxmlformats.org/drawingml/2006/picture}'


def _picture_axis(anchor, axis):
    """Compare positions at the HWPX unit boundary, including negative offsets."""
    if anchor.get('simplePos') in ('1', 'true', 'on'):
        return None  # the template always writes separate axis coordinates
    positions = anchor.findall(_WP + 'position' + axis)
    if len(positions) != 1 or len(positions[0]) != 1:
        return None
    position = positions[0]
    mode = position[0]
    value = (mode.text or '').strip()
    if mode.tag == _WP + 'posOffset':
        try:
            emu = int(value)
        except ValueError:
            return None
        value = ((abs(emu) + 63) // 127) * (-1 if emu < 0 else 1)
    elif mode.tag == _WP + 'align':
        if value == ('left' if axis == 'H' else 'top'):
            value = 0
    else:
        return None
    return position.get('relativeFrom'), value


def _picture_crop(fill):
    """Resolve omitted edges, thousandths of a percent and percent strings."""
    rects = fill.findall(f'{{{DML}}}srcRect') if fill is not None else []
    if not rects:
        return (0, 0, 0, 0)
    if __package__:
        from .hwpx_rt_objects import crop_edges
    else:
        from hwpx_rt_objects import crop_edges
    return crop_edges(rects[0]) if len(rects) == 1 else None


def _picture_orientation(pic):
    return image_orientation(pic.find(f'{_PIC}spPr/{{{DML}}}xfrm'))


def _orientation_issue(item, old, new):
    attributes = [key for key, a, b in zip(('rot', 'flipH', 'flipV'), old, new) if a != b]
    if attributes:
        reason = 'PICTURE_TRANSFORM_NOT_APPLIED'
        yield dict(item, reason=reason, attributes=attributes, guidance=GUIDANCE[reason])


def _picture_positions(root):
    """Group floating pictures by the relationship IDs normalized by compare()."""
    positions = {}
    path = f'{{{DML}}}graphic/{{{DML}}}graphicData/{_PIC}pic/{_PIC}blipFill/{{{DML}}}blip'
    for anchor in root.iter(_WP + 'anchor'):
        blip = anchor.find(path)
        if blip is None:
            continue
        rid = blip.get('{%s}embed' % REL)
        if rid:
            positions.setdefault(rid, []).append((_picture_axis(anchor, 'H'), _picture_axis(anchor, 'V'),
                                                  _picture_crop(blip.getparent()), _picture_orientation(blip.getparent().getparent())))
    return positions


def _picture_position_issues(baseline, current):
    before = _picture_positions(baseline)
    if not before:
        return
    after = _picture_positions(current)
    for rid, original in before.items():
        edited = after.get(rid, [])
        if len(edited) < len(original):
            continue  # object removal is handled by the planner
        if len(edited) > len(original):
            # Insertions may reuse the same image. All prior positions must
            # still occur in order, even when they share a relationship.
            remaining = iter(edited)
            if all(pos in remaining for pos in original):
                continue
        for index, (old, new) in enumerate(zip(original, edited), 1):
            axes = [axis for axis, a, b in zip('HV', old, new) if a != b]
            if axes:
                yield {'reason': 'PICTURE_POSITION_NOT_APPLIED', 'kind': 'picture',
                       'where': f'Picture {rid}, occurrence {index}', 'locator': ['picture', rid, index],
                       'excerpt': '', 'detail': 'Changed picture position: ' + ', '.join(axes),
                       'guidance': GUIDANCE['PICTURE_POSITION_NOT_APPLIED']}
            yield from _orientation_issue({'kind': 'picture', 'where': f'Picture {rid}, occurrence {index}',
                                           'locator': ['picture', rid, index], 'excerpt': ''}, old[3], new[3])
            if old[2] != new[2]:
                yield {'reason': 'PICTURE_CROP_NOT_APPLIED', 'kind': 'picture',
                       'where': f'Picture {rid}, occurrence {index}', 'locator': ['picture', rid, index],
                       'excerpt': '', 'guidance': GUIDANCE['PICTURE_CROP_NOT_APPLIED']}


def _document_rels(parts, parse):
    """{id: (type leaf, target, mode)} of word/document.xml; internal targets as part names."""
    import posixpath
    name = 'word/_rels/document.xml.rels'
    out = {}
    if parts is None or name not in parts:
        return out
    for x in parse(parts[name]):
        target, mode = x.get('Target', ''), x.get('TargetMode', 'Internal')
        if mode == 'Internal':
            target = target[1:] if target.startswith('/') else posixpath.normpath(posixpath.join('word', target))
        out[x.get('Id')] = (x.get('Type', '').rsplit('/', 1)[-1], target, mode)
    return out


def _picture_extent(node):
    if node is None:
        return None
    try:
        return tuple(int(node.get(axis, '')) for axis in ('cx', 'cy'))
    except ValueError:
        return None


def _same_picture_extent(a, b):
    if a is None or b is None:
        return a == b
    return all(abs(x - y) <= 1 or (x + 63) // 127 == (y + 63) // 127 for x, y in zip(a, b))


def _inline_pictures(root, parts, parse, added=()):
    """Read blips against their own package, before relationship IDs are remapped."""
    import hashlib
    rels = _document_rels(parts, parse)
    digests = {}
    cells = {}
    for table_index, table in enumerate(root.iter(w('tbl')), 1):
        for row_index, row in enumerate(table.findall(w('tr')), 1):
            for cell_index, cell in enumerate(row.findall(w('tc')), 1):
                cells[cell] = f'Table {table_index}, row {row_index}, cell {cell_index}'
    counts = {}
    for frame in root.iter(_WP + 'inline'):
        if frame.getparent() in added:
            continue
        pic = frame.find(f'{{{DML}}}graphic/{{{DML}}}graphicData/{_PIC}pic')
        if pic is None:
            continue
        blip = pic.find(f'{_PIC}blipFill/{{{DML}}}blip')
        rid = blip.get('{%s}embed' % REL) if blip is not None else None
        rel = rels.get(rid)
        digest = None
        if rel and rel[0] == 'image' and rel[2] == 'Internal':
            target = rel[1]
            if target not in digests:
                data = parts.get(target)
                digests[target] = hashlib.sha256(data).digest() if data is not None else None
            digest = digests[target]
        cell = next(frame.iterancestors(w('tc')), None)
        where = cells.get(cell, 'Body')
        counts[where] = counts.get(where, 0) + 1
        outer = _picture_extent(frame.find(_WP + 'extent'))
        inner = pic.find(f'{_PIC}spPr/{{{DML}}}xfrm/{{{DML}}}ext')
        yield (f'{where}, picture {counts[where]}', digest, outer,
               _picture_extent(inner) if inner is not None else outer, _picture_crop(pic.find(_PIC + 'blipFill')),
               _picture_orientation(pic))


def _plan_picture_label(roots, baseline, current, original, edited, expected_parts, docx, parse):
    """Identify one text-only edit after the template's sole inline cell image."""
    pics = [pic for root in roots.values() for pic in root.iter(h('pic'))]
    if len(pics) != 1:
        return None
    pos = pics[0].find(h('pos'))
    if pos is None or pos.get('treatAsChar') != '1':
        return None
    run = pics[0].getparent()
    p = run.getparent()
    if (run.tag != h('run') or len(run) != 1 or p.tag != h('p')
            or [x.tag for x in p] not in ([h('run'), h('run')], [h('run'), h('run'), h('linesegarray')])
            or p[0] is not run or len(p[1]) != 1 or p[1][0].tag != h('t') or len(p[1][0])):
        return None
    sub = p.getparent()
    if (sub.tag != h('subList') or len(sub) != 1 or sub.getparent().tag != h('tc')
            or len(list(sub.getparent().iter(h('p')))) != 1):
        return None
    label = p[1][0]

    def read_label(root, parts):
        drawings = list(root.iter(w('drawing')))
        if len(drawings) != 1 or drawings[0].find(_WP + 'inline') is None or 'word/styles.xml' not in parts:
            return None
        run = drawings[0].getparent()
        para = run.getparent()
        if (run.tag != w('r') or para is None or para.tag != w('p') or para.getparent().tag != w('tc')
                or len(list(para.getparent().iter(w('p')))) != 1):
            return None
        runs = list(para)
        if runs[0].tag == w('pPr'):
            runs.pop(0)
        if len(runs) < 2 or runs[0] is not run:
            return None
        # Word splits a typed digit into its own run and adds noProof on the image.
        for i, r in enumerate(runs):
            kind = w('t') if i else w('drawing')
            if r.tag != w('r') or [n.tag for n in r] not in ([kind], [w('rPr'), kind]):
                return None
            if i and len(r[-1]):
                return None
            if len(r) == 2 and any(n.tag != (w('rStyle') if i else w('noProof')) for n in r[0]):
                return None
        sheet = StyleSheet(parse(parts['word/styles.xml']))
        props, style = _effective_paragraph(para, sheet)
        chars = _effective_runs(para, sheet, style)
        if not chars or any(v != chars[0][1] for _, v in chars):
            return None
        return ''.join(ch for ch, _ in chars), props, chars[0][1]

    old = read_label(original, expected_parts)
    new = read_label(edited, docx)
    if not old or not new or old[0] != label.text or old[1:] != new[1:]:
        return None
    value = new[0]
    if value == label.text or not value.strip() or any(c in value for c in ('\r', '\n', '\t', PH_TAB, PH_BR)):
        return None
    before = list(_inline_pictures(original, expected_parts, parse))
    if len(before) != 1 or not before[0][1] or before != list(_inline_pictures(edited, docx, parse)):
        return None
    # Match the complete comparison view, including table geometry, bookmarks
    # and the drawing. Only the label in this disposable projection can differ.
    projected = copy.deepcopy(baseline)
    drawing = projected.find('.//' + w('drawing'))
    if drawing is None:
        return None
    texts = list(drawing.getparent().getparent().iter(w('t')))
    if len(texts) != 1 or texts[0].text != label.text:
        return None
    texts[0].text = value
    if semantic(projected) != semantic(current):
        return None
    return projected, {'op': 'picture_label', 'node': label, 'tokens': value}


def _inline_picture_issues(baseline, planner, expected_parts, parse):
    # Remove only insertions proven by the planner before pairing existing
    # pictures in document order. Added pictures also have their own gate.
    if planner.raw_root is None or baseline.find('.//' + _WP + 'inline') is None:
        return
    added = {drawing for op in planner.ops for drawing in op.get('added_drawings', ())}
    before = list(_inline_pictures(baseline, expected_parts, parse))
    after = list(_inline_pictures(planner.raw_root, planner.docx, parse, added))
    if len(before) != len(after):
        return
    for index, (old, new) in enumerate(zip(before, after), 1):
        # A separate locator prevents an image issue from excusing lost cell text.
        item = {'kind': 'picture', 'where': new[0], 'locator': ['inline_picture', index], 'excerpt': ''}
        if old[1] != new[1]:
            reason = 'PICTURE_CONTENT_NOT_APPLIED'
            yield dict(item, reason=reason, guidance=GUIDANCE[reason])
        yield from _orientation_issue(item, old[5], new[5])
        if old[4] != new[4]:
            reason = 'PICTURE_CROP_NOT_APPLIED'
            yield dict(item, reason=reason, guidance=GUIDANCE[reason])
        sizes = {key: {'before': a, 'edited': b}
                 for key, a, b in zip(('extent_emu', 'transform_extent_emu'), old[2:4], new[2:4])
                 if not _same_picture_extent(a, b)}
        if sizes:
            reason = 'PICTURE_SIZE_NOT_APPLIED'
            yield dict(item, reason=reason, guidance=GUIDANCE[reason], sizes=sizes)


def _editable_pictures(root, parts, parse):
    """Read standalone pictures against their own relationships, in document order."""
    import hashlib
    rels = _document_rels(parts, parse)
    digests = {}
    body = root.find(w('body'))
    cells = {c: (i, j, k) for i, t in enumerate(body.iter(w('tbl')))
             for j, row in enumerate(t.findall(w('tr'))) for k, c in enumerate(row.findall(w('tc')))}
    result = []
    for i, para in enumerate(body.iter(w('p'))):
        offset = occurrence = 0
        for node in para.iter():
            if node.tag == w('t'):
                offset += len(node.text or '')
            elif node.tag == w('drawing'):
                frame = next(iter(node), None)
                if len(node) != 1 or frame.tag not in (_WP + 'inline', _WP + 'anchor'):
                    return None
                pic = frame.find(f'{{{DML}}}graphic/{{{DML}}}graphicData/{_PIC}pic')
                if pic is None:
                    continue
                fill = pic.find(_PIC + 'blipFill')
                blip = pic.find(f'{_PIC}blipFill/{{{DML}}}blip')
                if (blip is None or len(list(node.iter('{%s}blip' % DML))) != 1
                        or blip.get('{%s}link' % REL) or len(pic.findall(_PIC + 'blipFill')) != 1
                        or len(pic.findall(f'{_PIC}spPr/{{{DML}}}xfrm')) != 1):
                    return None
                rel = rels.get(blip.get('{%s}embed' % REL))
                if not rel or rel[0] != 'image' or rel[2] != 'Internal' or rel[1] not in parts:
                    return None
                if rel[1] not in digests:
                    digests[rel[1]] = hashlib.sha256(parts[rel[1]]).digest()
                parent = next(para.iterancestors(w('tc')), None)
                where = cells.get(parent), i, offset, occurrence, frame.tag
                extent = _picture_extent(frame.find(_WP + 'extent'))
                inner = pic.find(f'{_PIC}spPr/{{{DML}}}xfrm/{{{DML}}}ext')
                position = tuple(_picture_axis(frame, axis) for axis in 'HV') if frame.tag == _WP + 'anchor' else ()
                identity = (where, digests[rel[1]], extent, _picture_extent(inner) if inner is not None else extent, position)
                result.append((identity, _picture_crop(fill), _picture_orientation(pic)))
                occurrence += 1
    return result


def _edited_picture(pic, extent, old, new):
    """Produce a detached candidate; never change the template's image bytes."""
    if __package__:
        from .hwpx_rt_objects import apply_picture_crop
    else:
        from hwpx_rt_objects import apply_picture_crop
    candidate = copy.deepcopy(pic)
    crop, orientation = new
    if old[1] != orientation:
        angle, horizontal, vertical = orientation
        rotation, flip = candidate.find(h('rotationInfo')), candidate.find(h('flip'))
        if (not isinstance(angle, int) or angle % 60000 or not isinstance(horizontal, bool)
                or not isinstance(vertical, bool) or rotation is None or flip is None):
            return None
        if __package__:
            from .picture_matrix import source_extent, set_geometry
        else:
            from picture_matrix import source_extent, set_geometry
        size = source_extent(candidate)
        pos = candidate.find(h('pos'))
        if pos is None:
            return None
        if pos.get('treatAsChar') == '1':
            if not size:
                return None
            set_geometry(candidate, size, angle // 60000, horizontal, vertical)
        elif size and any(old[1]):
            # A native floating transform also depends on the anchor's
            # rendered-box coordinates. Template edits cannot move the anchor.
            return None
        rotation.set('angle', str(angle // 60000))
        flip.set('horizontal', str(int(horizontal)))
        flip.set('vertical', str(int(vertical)))
    if old[0] != crop:
        if not extent:
            return None
        width, height = (round(v / 127) for v in extent)
        try:
            crop = apply_picture_crop(candidate, crop, width, height)
        except ValueError:
            return None
    return candidate, crop


def _plan_picture_edits(roots, planner, expected_parts, parse, issues):
    """Require the entire old-to-new picture mapping to be unambiguous."""
    if (not issues or not planner.docx or any(op['op'] != 'set' for op in planner.ops)
            or any(i['reason'] not in ('PICTURE_CROP_NOT_APPLIED', 'PICTURE_TRANSFORM_NOT_APPLIED') for i in issues)):
        return None
    original = parse(expected_parts[MAIN])
    before = _editable_pictures(original, expected_parts, parse)
    current = _editable_pictures(planner.raw_root, planner.docx, parse)
    sources = [pic for root in roots.values() for pic in root.iter(h('pic'))]
    names = [p.get('name') for p in original.iter(_PIC + 'cNvPr')]
    if not before or not current or len(sources) != len(names) or len(sources) != len(before) or len(before) != len(current):
        return None
    if __package__:
        from .hwpx_rt_objects import crop_rounding
    else:
        from hwpx_rt_objects import crop_rounding
    edits, rounded = [], []
    for i, (pic, old, new) in enumerate(zip(sources, before, current)):
        image = pic.find('{*}img')
        if (old[0] != new[0] or image is None or not names[i] or image.get('binaryItemIDRef') != names[i]
                or pic.get('groupLevel', '0') != '0'):
            return None
        if old == new:
            continue
        result = _edited_picture(pic, old[0][2], old[1:], new[1:])
        if not result:
            return None
        candidate, crop = result
        edits.append((pic, candidate))
        if crop != new[1]:
            rounded.append(crop_rounding(i + 1, new[1], crop))
        current[i] = new[0], crop, new[2]
    return (edits, current, rounded) if edits else None


def _object_resolvers(planner, docx, relmap, main_bytes, parse, *, hyperlink_fragments=None):
    """Give the planner what it needs to place new pictures, links and tables."""
    rels = _document_rels(docx, parse)

    def raw(rid):
        # The comparison view carries baseline ids for relationships Word kept.
        found = [k for k, v in relmap.items() if v == rid]
        if rid in rels and rid not in relmap:
            found.append(rid)
        return found[0] if len(found) == 1 else None

    def link_url(rid):
        ident = raw(rid)
        rel = rels.get(ident) if ident else None
        if not rel or rel[0] != 'hyperlink' or rel[2] != 'External':
            return None
        fragment = (hyperlink_fragments or {}).get(ident)
        return rel[1] + '#' + fragment if fragment is not None else rel[1]

    def media_target(drawing):
        blips = list(drawing.iter('{%s}blip' % DML))
        if len(blips) != 1:
            return None
        ident = raw(blips[0].get('{%s}embed' % REL))
        rel = rels.get(ident) if ident else None
        if not rel or rel[0] != 'image' or rel[2] != 'Internal' or rel[1] not in docx:
            return None
        fixed = copy.deepcopy(drawing)
        for blip in fixed.iter('{%s}blip' % DML):
            blip.set('{%s}embed' % REL, ident)
        return rel[1], ident, fixed
    raw_root = select_alternates(parse(main_bytes))
    body = raw_root.find(w('body'))
    raw_tables = list(body.iter(w('tbl'))) if body is not None else []

    def raw_table(c):
        # The view has no run or paragraph formatting; take the saved table when it is the same.
        if c.ordinal < len(raw_tables):
            found = raw_tables[c.ordinal]
            if ''.join(t.text or '' for t in found.iter(w('t'))) == ''.join(t.text or '' for t in c.node.iter(w('t'))):
                return found
        return c.node
    planner.link_url, planner.media_target, planner.raw_table = link_url, media_target, raw_table
    planner.docx, planner.raw_root = docx, raw_root   # Stage F4


def _rich_rel_leaves(ops):
    """Relationship types of word/document.xml that planned notes, memos and charts account for."""
    items = [i for op in ops if op['op'] == 'rich' for i in op['items']]
    leaves = set()
    if any(i['kind'] in _NOTE_PARTS or i['kind'] == 'memo' for i in items):
        leaves |= {'comments', 'commentsExtended', 'commentsIds', 'commentsExtensible', 'people', 'footnotes',
                   'endnotes'}
    if any(i['kind'] == 'chart' for i in items):
        leaves.add('chart')
    return leaves


def resolve_object_issues(package_issues, ops, expected_parts, docx, parse, explained=()):
    """Drop the package issues that planned pictures and links explain.

    A media part is cleared only when a planned picture uses it; the document's
    relationship change only when every gained relationship is a planned
    picture (by image bytes) or link (by URL) and none was lost. Relationship
    types in `explained` (those of planned notes, memos and charts, which
    _explain_rich_issues accounts for) are left out of the comparison, so a
    paragraph gaining a link and a memo together is cleared too.
    """
    import hashlib
    from collections import Counter
    media = [t for op in ops if op['op'] == 'objects' for _, _, t in op['pictures']]
    urls = [u for op in ops if op['op'] == 'objects' for _, _, u in op['links']]
    if docx is None or not (media or urls):
        return package_issues
    kept = [i for i in package_issues if not (i.get('reason') == 'UNREPRESENTED_PART_ADDED' and i.get('part') in media)]

    def digest(parts, name):
        return hashlib.sha256(parts[name]).hexdigest() if name in parts else name

    def signatures(parts):
        out = []
        for leaf, target, mode in _document_rels(parts, parse).values():
            if leaf in _IGNORABLE_RELS or leaf in explained:
                continue
            out.append((leaf, digest(parts, target) if leaf == 'image' and mode == 'Internal' else target, mode))
        return Counter(out)
    try:
        old, new = signatures(expected_parts), signatures(docx)
    except (ValueError, ET.XMLSyntaxError, KeyError):
        return kept
    allowed = Counter([('image', digest(docx, t), 'Internal') for t in media] + [('hyperlink', u, 'External') for u in urls])
    if not (old - new) and not ((new - old) - allowed):
        kept = [i for i in kept if not (i.get('reason') == 'UNREPRESENTED_RELATIONSHIP_CHANGE' and i.get('part') == 'word/document.xml')]
    return kept


def _object_failure(reason, kind, op, exc):
    return {'reason': reason, 'kind': kind, 'where': _where(op['loc']), 'locator': list(op['loc']), 'excerpt': '',
            'detail': str(exc)[:200], 'guidance': GUIDANCE.get(reason, GUIDANCE['DEFAULT'])}


def _prebuild_tables(planner, additions, docx):
    """Build the HWPX paragraphs of planned new tables; failures become not-applied items."""
    if __package__:
        from .hwpx_rt_apply import build_table
    else:
        from hwpx_rt_apply import build_table
    failed = []
    for op in planner.ops:
        if op['op'] not in ('insert_table', 'row_table'):
            continue
        try:
            op['built'] = build_table(additions, op['table'], docx, op['neighbour'], op['in_cell'])
        except (ValueError, KeyError, TypeError) as exc:   # InsertionRefused is a ValueError
            op['op'] = 'table_not_built'
            failed.append(_object_failure('TABLE_ADDED_NOT_APPLIED', 'table', op, exc))
    return failed


def _op_node(op, ops, src):
    """The template paragraph an object op writes into: the placed clone of an added paragraph, or its anchor's."""
    if 'row_paragraph' in op:
        return op.get('_placed')
    if '_insert' in op:
        placed = ops[op['_insert']].get('_placed')
        return placed if placed is not None and placed.getparent() is not None else None
    return src[op['name']]


def _apply_objects(ops, src, roots, additions, docx, touched):
    """Write planned pictures and links into their template paragraphs."""
    if __package__:
        from .hwpx_rt_apply import apply_pictures, apply_links
    else:
        from hwpx_rt_apply import apply_pictures, apply_links
    failed = []
    for op in ops:
        if op['op'] != 'objects':
            continue
        node = _op_node(op, ops, src)
        if node is None:
            failed.append(_object_failure('FIELD_NOT_APPLIED', 'field', op, ValueError('inserted paragraph not placed')))
            continue
        try:
            with additions.res.transaction():
                before = copy.deepcopy(node)
                try:
                    if op['pictures']:
                        apply_pictures(node, op['pictures'], additions, docx, op['in_table'])
                    if op['links']:
                        apply_links(node, op['links'], additions, list(roots.values()))
                except Exception:
                    node.attrib.clear(); node.attrib.update(before.attrib); node[:] = list(before)
                    raise
            touched.add(node.getroottree().getroot())
        except (ValueError, KeyError, TypeError) as exc:
            if op['pictures']:
                failed.append(_object_failure('PICTURE_INSERT_NOT_APPLIED', 'picture', op, exc))
            if op['links']:
                failed.append(_object_failure('FIELD_NOT_APPLIED', 'field', op, exc))
    return failed


def _apply_formatting(fedits, ops, src, additions, docx, parse, touched, per_anchor=None):
    """Apply formatting deltas; return (kinds not applied, kinds applied) in FORMAT_KINDS words.

    `per_anchor` (a dict) receives {anchor: [kinds applied]} for the format gate.
    """
    if __package__:
        from .hwpx_rt_apply import apply_formatting
    else:
        from hwpx_rt_apply import apply_formatting
    deleted = {op['name'] for op in ops if op['op'] == 'delete_para'}
    # Text the user changed but that is not applied: the paragraph keeps the
    # template text, so formatting measured on the edited text has no place.
    written = {op['name'] for op in ops if op['op'] in ('set', 'objects')}
    numbering = None
    if docx is not None and 'word/numbering.xml' in docx:
        try:
            numbering = parse(docx['word/numbering.xml'])
        except (ValueError, ET.XMLSyntaxError):
            numbering = None
    missing, done = set(), set()
    for name, delta in sorted(fedits.items()):
        if '_op' in delta:
            # A paragraph added in Word: the clone placed by its insert_para op.
            op = ops[delta['_op']] if delta['_op'] < len(ops) else {}
            node = op.get('_placed') if op.get('op') == 'insert_para' else None
            if node is None or node.getparent() is None:
                missing |= set(delta['kinds']); continue
        else:
            node = src.get(name)
            if node is None or name in deleted or (delta.get('text_changed') and name not in written):
                missing |= set(delta['kinds']); continue
        left = set(apply_formatting(node, delta, additions, numbering))
        missing |= left
        if set(delta['kinds']) - left:
            done |= set(delta['kinds']) - left
            touched.add(node.getroottree().getroot())
            if per_anchor is not None:
                per_anchor[name] = sorted(set(delta['kinds']) - left)
    word = lambda kinds: sorted({'colour' if k == 'color' else k for k in kinds})
    return word(missing), word(done - missing)


def _merge_structure_gate(checks):
    """Stage C: after the plan is applied, each table whose rows changed around
    vertical merges must have the merge structure of the edited Word table
    (same rows; each row's cells, left to right, spanning the same number of rows)."""
    out = []
    for table, word in checks:
        expected, actual = word_merge_shape(word), template_merge_shape(table)
        if expected != actual:
            row = next((k for k in range(max(len(expected), len(actual)))
                        if k >= len(expected) or k >= len(actual) or expected[k] != actual[k]), 0)
            loc = ('tbl', word.ordinal, 'row', row)
            out.append({'reason': 'VERTICAL_MERGE_STRUCTURE_MISMATCH', 'kind': 'table', 'where': _where(loc),
                        'locator': list(loc), 'excerpt': '', 'detail': 'expected %s, got %s' % (
                            expected[row] if row < len(expected) else None, actual[row] if row < len(actual) else None),
                        'guidance': GUIDANCE['VERTICAL_MERGE_STRUCTURE_MISMATCH']})
    return out


W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
W15 = 'http://schemas.microsoft.com/office/word/2012/wordml'
CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
_NOTE_PARTS = {'footnote': 'word/footnotes.xml', 'endnote': 'word/endnotes.xml'}


def _xml(data):
    return ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True, huge_tree=True))


def _comment_flags(docx):
    """Index Word-only memo metadata by the comment's last paragraph ID."""
    out = {}
    if 'word/commentsExtended.xml' in docx:
        for ex in _xml(docx['word/commentsExtended.xml']).iter('{%s}commentEx' % W15):
            pid = ex.get('{%s}paraId' % W15, '').upper()
            if pid:
                out[pid] = {'done': ex.get('{%s}done' % W15) in ('1', 'true', 'on'),
                            'reply': bool(ex.get('{%s}paraIdParent' % W15))}
    return out


def _chart_targets(parts, parse):
    """Resolve internal chart references in the ID space of their own document."""
    if __package__:
        from .roundtrip_opc import _target
    else:
        from roundtrip_opc import _target
    name = 'word/_rels/document.xml.rels'
    if name not in parts:
        return {}
    return {rel.get('Id'): _target(MAIN, rel.get('Target')) for rel in parse(parts[name])
            if rel.get('Type') == REL + '/chart' and rel.get('TargetMode', 'Internal') == 'Internal'}


def _chart_reference_issues(baseline, planner, expected_parts, parse):
    tag = '{%s}chart' % CHART_NS
    if planner.raw_root is None or baseline.find('.//' + tag) is None:
        return
    # Planned insertions can precede existing charts or reuse their part.
    # Skip those exact XML nodes only, never all references to a target.
    added = {i['chart_node'] for op in planner.ops if op['op'] == 'rich'
             for i in op['items'] if i['kind'] == 'chart'}
    before = list(baseline.iter(tag))
    after = [c for c in planner.raw_root.iter(tag) if c not in added]
    if len(before) != len(after):
        return  # structural changes have their own planner diagnostics
    original = _chart_targets(expected_parts, parse)
    edited = _chart_targets(planner.docx, parse)
    rid = '{%s}id' % REL
    for index, (a, b) in enumerate(zip(before, after), 1):
        if original.get(a.get(rid)) != edited.get(b.get(rid)):
            reason = 'CHART_REFERENCE_NOT_APPLIED'
            yield {'reason': reason, 'kind': 'object', 'where': f'Chart {index}',
                   'locator': ['chart', index], 'excerpt': '', 'guidance': GUIDANCE[reason]}


def _rich_items(p, docx):
    """Notes, memos, charts and text boxes of a saved Word paragraph, with what their builders need.

    Note and memo offsets count w:t characters and tabs/breaks as 1 (the
    insert_ctrl_at rule); chart and text box offsets count w:t characters
    (the picture rule). Returns None when an object cannot be resolved.
    """
    if __package__:
        from .hwpx_rt_notes import note_items, memo_ranges
    else:
        from hwpx_rt_notes import note_items, memo_ranges
    items = []
    notes = {k: _xml(docx[part]) for k, part in _NOTE_PARTS.items() if part in docx}
    for offset, kind, note in note_items(p, notes):
        if isinstance(note, str):
            return None
        items.append({'kind': kind, 'offset': offset, 'element': note, 'id': note.get(w('id'))})
    ranges = memo_ranges(p)
    if ranges:
        if 'word/comments.xml' not in docx:
            return None
        comments = _xml(docx['word/comments.xml']); flags = _comment_flags(docx)
        for ident, (start, end) in ranges.items():
            el = next((x for x in comments.findall(w('comment')) if x.get(w('id')) == ident), None)
            if start is None or end is None or el is None:
                return None
            paras = el.findall(w('p'))
            pid = paras[-1].get('{%s}paraId' % W14, '').upper() if paras else None
            items.append({'kind': 'memo', 'start': start, 'end': end, 'element': el, 'id': ident,
                          'author': el.get(w('author')) or '', 'date': el.get(w('date')) or '',
                          **flags.get(pid, {'done': False, 'reply': False})})
    targets = _chart_targets(docx, _xml)
    pos = [0]

    def walk(node):
        for ch in node:
            if not isinstance(ch.tag, str):
                continue
            if ch.tag == w('t'):
                pos[0] += len(ch.text or '')
            elif ch.tag == w('drawing'):
                holder = next((x for x in ch if isinstance(x.tag, str)), None)
                chart = next(ch.iter('{%s}chart' % CHART_NS), None)
                if chart is not None:
                    part = targets.get(chart.get('{%s}id' % REL))
                    if not part or part not in docx:
                        items.append({'kind': 'unresolved'}); continue
                    items.append({'kind': 'chart', 'offset': pos[0], 'holder': holder, 'part': part,
                                  'chart_node': chart})
                elif next(ch.iter('{%s}txbx' % WPS_NS), None) is not None:
                    if holder is None or _local(holder.tag) != 'inline':
                        # The forward converter writes a floating shape as a paragraph of its own,
                        # so the content gate cannot confirm its place: left to the report.
                        items.append({'kind': 'unresolved'}); continue
                    items.append({'kind': 'textbox', 'offset': pos[0], 'holder': holder})
            elif ch.tag in (w('txbxContent'), w('p'), w('pPr'), w('rPr'), w('del'), w('instrText')):
                continue
            else:
                walk(ch)
    walk(p)
    if any(i['kind'] == 'unresolved' for i in items):
        return None
    return items


def _body_chars(element):
    """Typed characters of a note or comment element (the reference marks carry no text)."""
    counter = {}
    for t in element.iter(w('t')):
        _add_chars(counter, t.text)
    return counter


def _apply_rich(ops, src, additions, docx, touched):
    """Stage F4: write planned notes, memos, charts and text boxes. Returns (failed items, chars added)."""
    failed = []; chars = {}
    plans = [op for op in ops if op['op'] == 'rich']
    if not plans:
        return failed, chars
    if __package__:
        from .hwpx_rt_notes import build_note_ctrl, build_memo_runs, insert_ctrl_at
        from .hwpx_rt_charts import build_chart
        from .hwpx_rt_shapes import build_textbox_run
        from .hwpx_rt_apply import _insert_at
    else:
        from hwpx_rt_notes import build_note_ctrl, build_memo_runs, insert_ctrl_at
        from hwpx_rt_charts import build_chart
        from hwpx_rt_shapes import build_textbox_run
        from hwpx_rt_apply import _insert_at
    reasons = {'footnote': 'NOTE_NOT_APPLIED', 'endnote': 'NOTE_NOT_APPLIED', 'memo': 'NOTE_NOT_APPLIED',
               'chart': 'OBJECT_ADDED_NOT_APPLIED', 'textbox': 'OBJECT_ADDED_NOT_APPLIED'}
    for op in plans:
        node = _op_node(op, ops, src)
        if node is None:
            failed.append(_object_failure('NOTE_NOT_APPLIED', 'memo', op, ValueError('inserted paragraph not placed')))
            continue
        res = additions.res
        before = copy.deepcopy(node)
        done = {}
        try:
            with res.transaction():
                char_pr = next((r.get('charPrIDRef') for r in node.findall(h('run')) if r.get('charPrIDRef')), None)
                for item in sorted(op['items'], key=lambda i: -(i.get('offset', i.get('start')) or 0)):
                    kind = item['kind']
                    if kind in ('footnote', 'endnote'):
                        number = int(item['id']) if (item['id'] or '').isdigit() else 0
                        ctrl = build_note_ctrl(res, kind, item['element'], number, docx_parts=docx,
                                               in_table=op['in_table'])
                        insert_ctrl_at(node, item['offset'], ctrl, char_pr_id=char_pr)
                        done = _delta(done, {k: -v for k, v in _body_chars(item['element']).items()})
                    elif kind == 'memo':
                        build_memo_runs(res, item['author'], item['element'], item['start'], item['end'], para=node,
                                        created=item['date'] or None, done=item['done'], docx_parts=docx,
                                        in_table=op['in_table'])
                        done = _delta(done, {k: -v for k, v in _body_chars(item['element']).items()})
                    elif kind == 'chart':
                        run, _ = build_chart(res, docx[item['part']], docx.get('word/theme/theme1.xml'),
                                             char_pr_id=char_pr, holder=item['holder'], in_table=op['in_table'])
                        _insert_at(node, item['offset'], run)
                    elif kind == 'textbox':
                        run = build_textbox_run(res, item['holder'], None, op['in_table'], char_pr_id=char_pr,
                                                docx_parts=docx)
                        _insert_at(node, item['offset'], run)
        except (ValueError, KeyError, TypeError) as exc:   # InsertionRefused is a ValueError
            node.attrib.clear(); node.attrib.update(before.attrib); node[:] = list(before)
            kinds = sorted({i['kind'] for i in op['items']})
            reason = getattr(exc, 'reason', None) or reasons.get(kinds[0], 'OBJECT_ADDED_NOT_APPLIED')
            failed.append(_object_failure(reason, '/'.join(kinds), op, exc))
            continue
        for lines in node.findall(h('linesegarray')):
            node.remove(lines)
        op['applied'] = True
        additions.used = True
        touched.add(node.getroottree().getroot())
        chars = _delta(chars, {k: -v for k, v in done.items()})
    return failed, chars


def _overlapping_comments(root):
    active = set()
    for marker in root.iter(w('commentRangeStart'), w('commentRangeEnd')):
        ident = marker.get(w('id'))
        if marker.tag == w('commentRangeStart'):
            if active:
                return True
            active.add(ident)
        else:
            active.discard(ident)
    return False


def _note_texts(data, tag, document, *, list_order=False):
    """Join a story's references to normal note bodies, preserving whitespace."""
    if data is None:
        return None
    notes = {}
    controls = {w('tab'): '\t', w('br'): '\n', w('cr'): '\n', w('noBreakHyphen'): '‑', w('softHyphen'): '\u00ad'}
    for note in _xml(data).findall(w(tag)):
        if note.get(w('type')) not in (None, 'normal'):
            continue
        ident = note.get(w('id'))
        if not ident or ident in notes:
            return None
        paragraphs = []
        for child in note.iter(w('p'), w('t'), *controls):
            if child.tag == w('p') or not paragraphs:
                paragraphs.append([])
            if child.tag != w('p'):
                paragraphs[-1].append(controls.get(child.tag, child.text or ''))
        notes[ident] = tuple(''.join(p) for p in paragraphs)
    ids = [ref.get(w('id')) for ref in document.iter(w(tag + 'Reference'))]
    if len(ids) != len(notes) or set(ids) != notes.keys():
        return None
    return list(notes.values()) if list_order else [notes[ident] for ident in ids]


def _rich_gate(ops, out_parts, docx, raw_root):
    """Stage F4: note and memo bodies and chart series read back from the re-converted output."""
    applied = [i for op in ops if op['op'] == 'rich' and op.get('applied') for i in op['items']]
    if not applied:
        return []
    found = []
    output = _xml(out_parts[MAIN])
    for kind, tag, part in (('footnote', 'footnote', 'word/footnotes.xml'), ('endnote', 'endnote', 'word/endnotes.xml'),
                            ('memo', 'comment', 'word/comments.xml')):
        if any(i['kind'] == kind for i in applied):
            # Nested ranges can close in reverse order. Retain the existing
            # list-order check for those ambiguous memo placements.
            nested = tag == 'comment' and (_overlapping_comments(raw_root) or _overlapping_comments(output))
            expected = _note_texts(docx.get(part), tag, raw_root, list_order=nested)
            actual = _note_texts(out_parts.get(part), tag, output, list_order=nested)
            if expected is None or actual is None:
                found.append(('NOTE_NOT_CONSERVED', '%s: missing, duplicate or unreferenced note' % kind))
            elif expected != actual:
                found.append(('NOTE_NOT_CONSERVED', '%s: expected %r, got %r' % (kind, expected[:3], actual[:3])))
    charts = [i for i in applied if i['kind'] == 'chart']
    if charts:
        if __package__:
            from .hwpx_rt_charts import chart_gate
        else:
            from hwpx_rt_charts import chart_gate
        # Part names have no document order. Pair each applied insertion with
        # the corresponding drawing after re-opening, including older charts
        # when counting positions. Failed insertions occupy no output slot.
        tag = '{%s}chart' % CHART_NS
        failed = {i['chart_node'] for op in ops if op['op'] == 'rich' and not op.get('applied')
                  for i in op['items'] if i['kind'] == 'chart'}
        positions = {node: n for n, node in enumerate(c for c in raw_root.iter(tag) if c not in failed)}
        outs = list(output.iter(tag))
        targets = _chart_targets(out_parts, _xml)
        if len(outs) != len(positions):
            found.append(('CHART_NOT_CONSERVED', 'output has %d chart references, expected %d' % (len(outs), len(positions))))
        else:
            for item in charts:
                index = positions.get(item['chart_node'])
                name = targets.get(outs[index].get('{%s}id' % REL)) if index is not None else None
                if not name or name not in out_parts:
                    found.append(('CHART_NOT_CONSERVED', 'missing output chart reference'))
                    continue
                for issue in chart_gate(docx[item['part']], out_parts[name]):
                    found.append(('CHART_NOT_CONSERVED', str(issue)[:200]))
    return [{'reason': reason, 'kind': 'object', 'where': 'document', 'locator': ['document'], 'excerpt': '',
             'detail': detail[:300], 'guidance': GUIDANCE.get(reason, GUIDANCE['DEFAULT'])} for reason, detail in found]


def _only_note_additions(part, items, expected_parts, docx, parse):
    """A shared note part may change solely by the planned new entries."""
    if part not in expected_parts or part not in docx:
        return False
    tag = part.removeprefix('word/').removesuffix('s.xml')
    kind = 'memo' if tag == 'comment' else tag
    added = [item['id'] for item in items if item['kind'] == kind]
    pending = set(added)
    if not added or len(pending) != len(added) or not all(pending):
        return False
    # A changed relationship must not be hidden by a same-named part.
    for parts in (expected_parts, docx):
        targets = [(target, mode) for leaf, target, mode in _document_rels(parts, parse).values()
                   if leaf == tag + 's']
        if targets != [(part, 'Internal')]:
            return False
    original, edited = parse(expected_parts[part]), parse(docx[part])
    if any(node.get(w('id')) in pending for node in original):
        return False
    for node in edited.findall(w(tag)):
        ident = node.get(w('id'))
        if ident in pending:
            if node.get(w('type')) not in (None, 'normal') or (node.tail or '').strip():
                return False
            pending.remove(ident)
            edited.remove(node)
    # Keep all original entries, separators, attributes, styles and text.
    return not pending and semantic(original) == semantic(edited)


def _explain_rich_issues(package_issues, ops, expected_parts, docx, parse):
    """Stage F4: drop the package issues that planned notes, memos and charts explain."""
    items = [i for op in ops if op['op'] == 'rich' for i in op['items']]
    if not items or docx is None:
        return package_issues
    if __package__:
        from .hwpx_rt_notes import explain_note_parts
    else:
        from hwpx_rt_notes import explain_note_parts
    import posixpath
    like = [{'op': 'note', 'kind': i['kind']} for i in items if i['kind'] in _NOTE_PARTS]
    if any(i['kind'] == 'memo' for i in items):
        like.append({'op': 'memo'})
    kept = explain_note_parts(package_issues, like)
    note_parts = set(_NOTE_PARTS.values()) | {'word/comments.xml'}
    kept = [issue for issue in kept if not (
        issue.get('reason') == 'UNREPRESENTED_PART_CHANGE' and issue.get('part') in note_parts
        and _only_note_additions(issue['part'], items, expected_parts, docx, parse))]
    charts = {i['part'] for i in items if i['kind'] == 'chart'}
    owned = set(charts)
    for part in charts:
        folder, leaf = posixpath.split(part)
        rels = posixpath.join(folder, '_rels', leaf + '.rels')
        if rels in docx:
            for x in _xml(docx[rels]):
                if x.get('TargetMode', 'Internal') == 'Internal':
                    owned.add(posixpath.normpath(posixpath.join(folder, x.get('Target', ''))))
    # Adding another reference cannot explain edits to an existing chart
    # or its existing dependencies. Only added parts belong to the insertion.
    owned.difference_update(expected_parts)
    kept = [i for i in kept if (i.get('part') or '') not in owned and not (
        i.get('reason') == 'OBJECT_ADDED_NOT_APPLIED' and i.get('target') in charts)]
    leaves = {'comments', 'commentsExtended', 'commentsIds', 'commentsExtensible', 'people', 'footnotes',
              'endnotes'} if like else set()
    if charts:
        leaves.add('chart')
    return _resolve_document_rels(kept, expected_parts, docx, parse, leaves)


def _story_chars(tokens):
    counter = {}
    for t in tokens or ():
        if isinstance(t, str):
            _add_chars(counter, t)
    return counter


def _plan_stories(planner, roots, baseline_data, expected_parts, docx, package_issues, parse):
    """Stage F3: header and footer text edits.

    Pairs template story controls with the prepared and edited DOCX stories,
    plans `story_set` ops and clears the part issues the plans explain. A
    section-properties report that only reflects changed header or footer
    references is withdrawn when every story was planned or found unchanged.
    Returns {'issues', 'ops', 'pairs', 'chars'}; 'chars' is the character
    change the ops make (for the raw text check).
    """
    result = {'issues': package_issues, 'ops': [], 'pairs': [], 'chars': {}}
    story_issue = lambda i: (i.get('part') or '').startswith(('word/header', 'word/footer'))
    has_section_report = any(u['reason'] == 'SECTION_PROPERTIES_CHANGED' for u in planner.unapplied)
    if docx is None or not (any(story_issue(i) for i in package_issues) or has_section_report):
        return result
    if __package__:
        from .hwpx_rt_stories import (map_stories, plan_story_edits, explain_story_issues,
                                      section_reference_changes_only, StoryRefusal)
    else:
        from hwpx_rt_stories import (map_stories, plan_story_edits, explain_story_issues,
                                     section_reference_changes_only, StoryRefusal)
    baseline_parts = dict(expected_parts or {})
    baseline_parts['word/document.xml'] = baseline_data
    try:
        pairs = map_stories(roots, baseline_parts, docx)
    except (ValueError, KeyError, ET.XMLSyntaxError):
        return result
    plans = {id(p): plan_story_edits(p) for p in pairs}
    refused = [(p, plans[id(p)]) for p in pairs if isinstance(plans[id(p)], StoryRefusal)]
    reported = {i.get('part') for i in package_issues if story_issue(i)}
    for pair, refusal in refused:
        if pair.current_part in reported or pair.baseline_part in reported:
            planner.miss(refusal.reason if hasattr(refusal, 'reason') else 'STORY_CHANGE_UNSUPPORTED', 'object',
                         ('body',), '', where='%s %s (%s)' % (pair.kind, pair.word_type, pair.section_part),
                         detail=str(refusal)[:200])
    kept, cleared = explain_story_issues(package_issues, pairs, plans)
    ops = [op for p in pairs if isinstance(plans[id(p)], list) for op in plans[id(p)]]
    chars = {}
    for p in pairs:
        plan = plans[id(p)]
        if isinstance(plan, list) and plan:
            for op in plan:
                # + the written text, - the text it replaces (_delta(a, b) is a - b)
                chars = _delta(chars, {k: -v for k, v in _story_chars(op['tokens']).items()})
                chars = _delta(chars, _story_chars(p.baseline[op['paragraph']]))
    if not refused:
        before = [x for x in planner.bbody_root.iter(w('sectPr'))] if planner.bbody_root is not None else []
        after = [x for x in planner.cbody_root.iter(w('sectPr'))] if planner.cbody_root is not None else []
        before = [b for b, _ in planner.section_pairs] + before
        after = [c for _, c in planner.section_pairs] + after
        if len(before) == len(after) and all(section_reference_changes_only(a, b) for a, b in zip(before, after)):
            planner.unapplied = [u for u in planner.unapplied if u['reason'] != 'SECTION_PROPERTIES_CHANGED']
        if cleared:
            kept = _resolve_document_rels(kept, expected_parts, docx, parse, {'header', 'footer'})
    result.update(issues=kept, ops=ops, pairs=[p for p in pairs if isinstance(plans[id(p)], list) and plans[id(p)]],
                  chars=chars)
    return result


def _resolve_document_rels(package_issues, expected_parts, docx, parse, leaves):
    """Clear word/document.xml's relationship issue when every gained or lost relationship is of `leaves`."""
    from collections import Counter

    def signature(parts):
        return Counter((leaf, target if leaf not in leaves else leaf, mode)
                       for leaf, target, mode in _document_rels(parts, parse).values() if leaf not in _IGNORABLE_RELS)
    try:
        old, new = signature(expected_parts), signature(docx)
    except (ValueError, ET.XMLSyntaxError, KeyError):
        return package_issues
    diff = (old - new) + (new - old)
    if all(leaf in leaves for leaf, _, _ in diff):
        return [i for i in package_issues if not (i.get('reason') == 'UNREPRESENTED_RELATIONSHIP_CHANGE'
                                                   and i.get('part') == 'word/document.xml')]
    return package_issues


def _story_gate(story, out_parts, docx):
    """Stage F3: every planned header or footer reads back as the edited DOCX."""
    if not story['ops']:
        return []
    if __package__:
        from .hwpx_rt_stories import story_gate
    else:
        from hwpx_rt_stories import story_gate
    out = []
    for item in story_gate(out_parts, docx, story['pairs'])[:10]:
        out.append({'reason': 'STORY_NOT_CONSERVED', 'kind': 'object', 'where': '%s %s' % (item.get('kind'), item.get('type')),
                    'locator': ['document'], 'excerpt': '', 'detail': 'expected %r, got %r' % (item.get('expected'), item.get('actual')),
                    'guidance': GUIDANCE.get('STORY_NOT_CONSERVED', GUIDANCE['DEFAULT'])})
    return out


def _explicit_next_page(sect):
    types = sect.findall(w('type'))
    return (len(types) == 1 and types[0].attrib == {w('val'): 'nextPage'}
            and not len(types[0]) and not (types[0].text or '').strip())


def _check_title_page(planner, original, current, index):
    # Planning story text or references cannot apply the Different First Page switch.
    def enabled(section):
        title = section.find(w('titlePg'))
        return title is not None and title.get(w('val'), '1') not in ('0', 'false', 'off')

    if original is not None and current is not None and enabled(original) != enabled(current):
        planner.miss('SECTION_TITLE_PAGE_NOT_APPLIED', 'object', ('body',), where=f'Section {index}')


def _check_split_settings(planner, head):
    if __package__:
        from .hwpx_rt_sections import split_setting_changes
    else:
        from hwpx_rt_sections import split_setting_changes
    # The first section keeps the template controls. The second inherits them.
    # These view nodes already carry the normalized relationship IDs.
    original = planner.bbody_root.find(w('sectPr'))
    tail = planner.cbody_root.find(w('sectPr'))
    _check_title_page(planner, original, head, 1)
    if head.find(w('type')) is not None and not _explicit_next_page(head):
        planner.miss('SECTION_START_NOT_APPLIED', 'object', ('body',), where='Section 1',
                     detail='The start type of the first section changed.')

    def references(sect):
        refs = {}
        for ref in sect if sect is not None else ():
            if ref.tag not in (w('headerReference'), w('footerReference')):
                continue
            key = (ref.tag, ref.get(w('type'), 'default'))
            refs.setdefault(key, []).append(ref.get('{%s}id' % REL))
        return refs

    expected = references(original)
    effective = references(head)
    for index, section in enumerate((head, tail), 1):
        changed = split_setting_changes(original, section)
        if changed:
            planner.miss('SECTION_SETTING_NOT_APPLIED', 'object', ('body',), where=f'Section {index}',
                         detail=', '.join(changed))
        if index == 2:
            effective.update(references(section))
        if effective != expected:
            planner.miss('SECTION_REFERENCE_NOT_APPLIED', 'object', ('body',), where=f'Section {index}')


def _plan_marks(planner, marks, main_bytes, roots, parse):
    """Stage F3: turn every normalized break into an op, or report it.

    A break sits in front of a view paragraph: one the planner inserts (the
    new paragraph starts the page) or an anchored paragraph it paired (the
    template paragraph gets the break). A section break additionally needs a
    one-section template and a body paragraph of it; the split is the last
    change applied. Anything else is reported, never dropped.
    """
    def target(view_p):
        op = next((o for o in planner.ops if o['op'] == 'insert_para' and o.get('cnode') is view_p), None)
        if op is not None:
            return op, None
        return None, planner.pair_nodes.get(id(view_p))
    for m in marks.get('breaks', ()):
        op, paired = target(m.paragraph)
        if op is not None:
            op['break'] = m.kind
        elif paired is not None:
            planner.ops.append({'op': 'para_break_before', 'name': paired[0], 'kind': m.kind, 'loc': paired[1]})
        else:
            planner.miss('PAGE_BREAK_NOT_APPLIED', 'paragraph', ('body',), _text_of(m.paragraph),
                         detail='%s break: no place in the template' % m.kind)
    # Cloning clears direct HWPX breaks. When both the prototype and the
    # user's insert start a page, their Word formatting delta is empty.
    # Restore the explicit break and subject it to the usual break gate.
    # document_view has already removed disabled pageBreakBefore flags.
    for op in planner.ops:
        if op['op'] != 'insert_para' or op.get('break'):
            continue
        p = op.get('cnode')
        prototype = planner.src.get(op.get('clone'))
        if (p is not None and p.getparent() is planner.cbody_root and
                prototype is not None and prototype.get('pageBreak') == '1' and
                p.find(w('pPr') + '/' + w('pageBreakBefore')) is not None):
            op['break'] = 'page'
    sections = list(marks.get('sections', ()))
    previous = list(marks.get('baseline_sections', ()))
    if planner.bbody_root is not None and planner.cbody_root is not None:
        _check_title_page(planner, planner.bbody_root.find(w('sectPr')),
                          planner.cbody_root.find(w('sectPr')), len(sections) + 1)
    key = lambda m: (m.anchor, m.offset)
    matcher = SequenceMatcher(None, [key(m) for m in previous], [key(m) for m in sections], autojunk=False)
    new = []; matched = set()
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == 'equal':
            for b, c in zip(previous[i1:i2], sections[j1:j2]):
                matched.add(id(b))
                planner.section_pairs.append((b.sect_pr, c.sect_pr))
                _check_title_page(planner, b.sect_pr, c.sect_pr, c.index + 1)
                if _canon(b.sect_pr) != _canon(c.sect_pr):
                    planner.miss('SECTION_PROPERTIES_CHANGED', 'object', ('body',), _text_of(c.next_paragraph),
                                 detail='section %d' % c.index)
        else:
            new.extend(sections[j1:j2])
    for b in previous:
        if id(b) not in matched:
            planner.miss('SECTION_BREAK_NOT_APPLIED', 'object', ('body',), _text_of(b.next_paragraph),
                         detail='a section break of the form was removed or moved in Word')
    sections = new
    if not sections:
        return
    if __package__:
        from .hwpx_rt_sections import section_props_from_word, body_section_properties
    else:
        from hwpx_rt_sections import section_props_from_word, body_section_properties
    word = body_section_properties(select_alternates(parse(main_bytes)))
    for m in sections:
        op, paired = target(m.next_paragraph) if m.next_paragraph is not None else (None, None)
        reason = None
        if len(sections) != 1 or len(roots) != 1 or len(word) != 2:
            reason = 'only one section break in a one-section form is applied'
        elif op is None and paired is None:
            reason = 'no place in the template'
        elif op is not None and op['loc'] != ('body',) or paired is not None and paired[1] != ('body',):
            reason = 'the section break is not between body paragraphs'
        if reason is not None:
            planner.miss('SECTION_BREAK_NOT_APPLIED', 'object', ('body',), _text_of(m.next_paragraph)
                         if m.next_paragraph is not None else '', detail=reason)
            continue
        _check_split_settings(planner, m.sect_pr)
        planner.ops.append({'op': 'section_split', 'insert': op, 'name': paired[0] if paired else None,
                            'head': section_props_from_word(word[0]), 'tail': section_props_from_word(word[1]),
                            'loc': ('body',)})


def _checkbox_gate(output, current, names):
    """Each rewritten check box's paragraph (☑/☐ shown) must appear in the output.

    The forward re-conversion carries no anchor bookmarks, so the output side
    is found by paragraph text (checkbox_signature on the edited side).
    """
    if __package__:
        from .hwpx_rt_controls import checkbox_signature
    else:
        from hwpx_rt_controls import checkbox_signature
    from collections import Counter
    expected = checkbox_signature(current, names)
    fold = lambda s: s.replace('☒', '☑').replace('□', '☐')
    have = Counter(fold(''.join(t.text or '' for t in p.iter(w('t')))) for p in output.iter(w('p')))
    out = []
    for name, value in expected.items():
        if value is None or have[fold(value)] < 1:
            out.append({'anchor': name, 'expected': value})
        else:
            have[fold(value)] -= 1
    return out


def _text_of(view_p):
    return ''.join(t.text or '' for t in view_p.iter(w('t'))) if view_p is not None else ''


def _apply_section_splits(ops, src, roots, additions, touched):
    """Stage F3: split the template section (last change). Returns the new roots, or None."""
    splits = [op for op in ops if op['op'] == 'section_split']
    if not splits:
        return None
    if __package__:
        from .hwpx_rt_sections import apply_section_split
    else:
        from hwpx_rt_sections import apply_section_split
    op = splits[0]
    node = op['insert'].get('_placed') if op['insert'] is not None else src.get(op['name'])
    if node is None:
        raise ValueError('section split point was not placed')
    part = next(p for p, root in roots.items() if node.getroottree().getroot() is root)
    _, new_roots = apply_section_split(additions.res, dict(roots), part, node,
                                       head_props=op['head'], tail_props=op['tail'])
    additions.used = True
    touched.update(new_roots.values())
    return new_roots


def _mark_gates(planner, marks, out_parts, main_bytes, parse):
    """Stage F3 independent checks of breaks, sections and check boxes against the edited DOCX."""
    kinds = {op['op'] for op in planner.ops}
    planned_breaks = any(op['op'] == 'insert_para' and op.get('break') for op in planner.ops) or \
        'para_break_before' in kinds
    if not (planned_breaks or 'section_split' in kinds or marks.get('checkbox')):
        return []
    if __package__:
        from .hwpx_rt_sections import break_gate, section_gate
        from .hwpx_rt_controls import checkbox_gate
    else:
        from hwpx_rt_sections import break_gate, section_gate
        from hwpx_rt_controls import checkbox_gate
    output = parse(out_parts[MAIN])
    current = marks.get('raw_current')
    if current is None:
        current = select_alternates(parse(main_bytes))
    found = []
    if planned_breaks and not any(u['reason'] == 'PAGE_BREAK_NOT_APPLIED' for u in planner.unapplied):
        found += [('PAGE_BREAK_NOT_CONSERVED', x) for x in break_gate(output, current)]
    if 'section_split' in kinds:
        found += [('SECTION_NOT_CONSERVED', x) for x in section_gate(output, current)]
    if marks.get('checkbox'):
        found += [('CHECKBOX_NOT_CONSERVED', x) for x in _checkbox_gate(output, current, marks['checkbox'])]
    out = []
    for reason, item in found[:10]:
        detail = ', '.join('%s=%s' % (k, v) for k, v in item.items() if k != 'reason')
        out.append({'reason': reason, 'kind': 'object', 'where': 'document', 'locator': ['document'], 'excerpt': '',
                    'detail': detail[:300], 'guidance': GUIDANCE.get(reason, GUIDANCE['DEFAULT'])})
    return out


class _ParagraphIds:
    """Fresh paragraph ids above every id of the template sections."""

    def __init__(self, roots):
        ids = [0]
        for root in roots.values():
            for p in root.iter(h('p')):
                try:
                    ids.append(int(p.get('id', '0')))
                except ValueError:
                    pass
        self.next = max(ids) + 1

    def next_paragraph_id(self):
        self.next += 1
        return self.next - 1


def _apply_table_structure(ops, roots, additions):
    """Stage F2: column edits, then table settings (before any text op). Returns touched roots."""
    plans = [op for op in ops if op['op'] in ('table_regrid', 'table_props') or op.get('cell_styles')]
    if not plans:
        return set()
    if __package__:
        from .hwpx_rt_tables import apply_regrid, apply_table_property_ops
    else:
        from hwpx_rt_tables import apply_regrid, apply_table_property_ops
    touched = set(); ids = _ParagraphIds(roots); pool = None
    for op in plans:
        if op['op'] == 'table_regrid':
            if 'order' in op:
                if __package__:
                    from .hwpx_rt_order import apply_order
                else:
                    from hwpx_rt_order import apply_order
                apply_order(op, ids)
            apply_regrid(op['table'], op['plan'], ids, additions=additions)
            touched.add(op['table'].getroottree().getroot())
    for op in plans:
        if pool is None and (op.get('cell_styles') or any(x.get('kind') == 'borderFill' for x in op.get('ops', ()))):
            if __package__:
                from .hwpx_rt_objects import _InsertWriter, _document
            else:
                from hwpx_rt_objects import _InsertWriter, _document
            res = additions.res
            pool = _InsertWriter(_document(), res, res.default_style_id(), False).pool
            additions.used = True
        if op.get('cell_styles'):
            op['style_refs'] = {i: str(pool.border_id(v['borders'], v['shading']))
                                for i, v in op['cell_styles'].items()}
        if op['op'] == 'table_props':
            apply_table_property_ops(op['ops'], pool)
            touched.add(op['table'].getroottree().getroot())
    return touched


def _apply_table_deletions(ops, touched, stats):
    """Stage F2: whole tables deleted in Word (after every other op). Returns notes."""
    notes = []
    if not any(op['op'] == 'delete_table' for op in ops):
        return notes
    if __package__:
        from .hwpx_rt_tables import apply_delete_table
    else:
        from hwpx_rt_tables import apply_delete_table
    for op in ops:
        if op['op'] != 'delete_table':
            continue
        para = op['plan']['paragraph']
        touched.add(para.getroottree().getroot())
        for warning in apply_delete_table(op['plan']):
            notes.append({'code': 'PARAGRAPH_KEPT_EMPTY', 'locator': list(op['loc']), 'where': _where(op['loc']),
                          '_node': para, 'detail': warning.get('detail', '')})
        stats['tables_deleted'] = stats.get('tables_deleted', 0) + 1
    return notes


def _table_gate(checks, output_view):
    """Stage F2: each regridded or re-set table must read back as the edited Word table."""
    if not checks:
        return []
    if __package__:
        from .hwpx_rt_tables import table_gate
    else:
        from hwpx_rt_tables import table_gate
    _, otables, _ = docx_model(output_view, [])
    out = []
    for _, ct in checks:
        loc = ('tbl', ct.ordinal)
        found = otables[ct.ordinal] if ct.ordinal < len(otables) and otables[ct.ordinal] is not None else None
        issues = table_gate(found.node, ct.node) if found is not None else [{'feature': 'table missing'}]
        for issue in issues[:5]:
            detail = ', '.join('%s=%s' % (k, v) for k, v in issue.items() if k != 'reason')
            out.append({'reason': 'TABLE_NOT_CONSERVED', 'kind': 'table', 'where': _where(loc), 'locator': list(loc),
                        'excerpt': _excerpt(_block_text(ct)), 'detail': detail,
                        'guidance': GUIDANCE.get('TABLE_NOT_CONSERVED', GUIDANCE['DEFAULT'])})
    return out


def _format_gate(docx, out_parts, per_anchor, located=None):
    """Stage F1: every applied formatting kind must read back from the re-converted output.

    `located` gives the edited paragraph of keys without a surviving bookmark
    (dropped bookmarks, inserted paragraphs).
    """
    if not per_anchor or docx is None:
        return []
    if __package__:
        from .hwpx_rt_fmtgate import format_gate
    else:
        from hwpx_rt_fmtgate import format_gate
    items = format_gate(docx, out_parts, per_anchor, located=located)
    for item in items:
        item.setdefault('guidance', GUIDANCE.get(item.get('reason'), GUIDANCE['DEFAULT']))
        item.setdefault('kind', 'format')
    return items


def _row_picture_gate(ops, output, parts, docx, parse):
    """Check the image relationship at each inserted row's actual text offset."""
    pending = {op['loc'] + (op['row_paragraph'],): op for op in ops
               if op['op'] == 'objects' and 'row_paragraph' in op}
    if not pending:
        return []
    if __package__:
        from .hwpx_rt_apply import paragraph_inserts
    else:
        from hwpx_rt_apply import paragraph_inserts
    rels = _document_rels(parts, parse)
    tables = {key[1] for key in pending}
    for t, table in enumerate(output.find(w('body')).iter(w('tbl'))):
        if t not in tables:
            continue
        for i, row in enumerate(table.findall(w('tr'))):
            k = 0
            for cell in row.findall(w('tc')):
                merge = cell.find(w('tcPr') + '/' + w('vMerge'))
                if merge is not None and merge.get(w('val')) in (None, 'continue'):
                    continue
                for j, p in enumerate(cell.findall(w('p'))):
                    key = ('tbl', t, 'row', i, 'cell', k, j)
                    if key not in pending:
                        continue
                    offset, _, source = pending[key]['pictures'][0]
                    items = paragraph_inserts(p)
                    if len(items) != 1 or items[0][:2] != ('picture', offset):
                        continue
                    blips = list(items[0][2].iter('{%s}blip' % DML))
                    if len(blips) != 1:
                        continue
                    rel = rels.get(blips[0].get('{%s}embed' % REL))
                    if rel and rel[0] == 'image' and rel[2] == 'Internal' and parts.get(rel[1]) == docx[source]:
                        del pending[key]
                k += 1
    return [_object_failure('PICTURE_INSERT_NOT_APPLIED', 'picture', op,
                            ValueError('Inserted row image or text offset did not round-trip')) for op in pending.values()]


def _picture_gate(ops, data, docx):
    """Each inserted PNG/JPEG picture's bytes must be a BinData part of the output."""
    import hashlib
    targets = [t for op in ops if op['op'] == 'objects' for _, _, t in op['pictures']]
    if not targets:
        return []
    with ZipFile(io.BytesIO(data)) as archive:
        have = {hashlib.sha256(archive.read(n)).hexdigest() for n in archive.namelist() if n.startswith('BinData/')}
    out = []
    for t in targets:
        if t.lower().endswith(('.png', '.jpg', '.jpeg')) and hashlib.sha256(docx[t]).hexdigest() not in have:
            out.append({'reason': 'TEXT_NOT_CONSERVED', 'kind': 'picture', 'where': 'document', 'locator': ['document'],
                        'excerpt': t, 'detail': 'picture bytes missing from the output',
                        'guidance': GUIDANCE['TEXT_NOT_CONSERVED']})
    return out


def run_aligned(**kwargs):
    """Plan, apply and verify. Returns a dict with status publish|refuse|unavailable."""
    result = _run_aligned(**kwargs)
    skipped = result.get('_format_refused')
    if skipped:
        # Stage F1: formatting that did not read back from the output is not applied
        # (and reported); everything else is planned and checked again.
        result = _run_aligned(**kwargs, skip_format=skipped)
    result.pop('_format_refused', None)
    # Internal bookkeeping (keys starting with '_') never reaches the report.
    for key in ('unapplied', 'notes'):
        if key in result:
            result[key] = [{k: v for k, v in item.items() if not k.startswith('_')} for item in result[key]]
    return result


def _run_aligned(*, raw_template, baseline_data, main_bytes, expected_parts, relmaps, records,
                 package_issues, allow_partial, parse, story_parts=None, skip_format=None, apply_picture_edits=False,
                 legacy_form_pagination=False, legacy_layout=False, legacy_float_spacing=False):
    if __package__:
        from .hwpx_xml import Source
    else:
        from hwpx_xml import Source
    marks = {}
    baseline, current, baseline_norm, current_norm = prepare_views(baseline_data, main_bytes, expected_parts, relmaps,
                                                                   records, parse, marks)
    if any(x.tag in (w('ins'), w('del'), w('moveFrom'), w('moveTo')) for x in current.iter()):
        raise AlignmentUnavailable('Tracked changes present')
    # The comparison views are transformed copies; they must keep every
    # character of the saved document before the census can rely on them.
    raw_view = parse(main_bytes)
    raw_chars, view_chars = docx_chars(raw_view), docx_chars(current)
    if marks.get('checkbox'):
        # Check-box controls became their template glyphs; Word's checked glyph counts as the template's.
        for counter in (raw_chars, view_chars):
            if counter.get('☒'):
                counter['☑'] = counter.get('☑', 0) + counter.pop('☒')
    lost = _delta(raw_chars, view_chars)
    if lost:
        raise AlignmentUnavailable('Comparison view lost text', reason='CONTENT_NOT_MODELLED', items=[
            {'reason': 'CONTENT_NOT_MODELLED', 'kind': 'text', 'where': 'document', 'excerpt': _excerpt(_chars_text(lost)),
             'detail': 'comparison view differs from the saved document', 'guidance': GUIDANCE['CONTENT_NOT_MODELLED']}])
    bread = []; cread = []
    bmodel = docx_model(baseline, bread)
    cmodel = docx_model(current, cread)
    missing = coverage_census(current, cread)
    if missing:
        raise AlignmentUnavailable('Content not modelled', reason='CONTENT_NOT_MODELLED', items=missing)
    with ZipFile(io.BytesIO(raw_template)) as archive:
        sections = list(Source(archive).sections)
        roots = {part: parse(archive.read(part)) for part in sections}
        minima = row_height_bindings.existing(archive, roots)
    by_name = {r['name']: r for r in records}
    if __package__:
        from .hwpx_anchor_index import source_paragraphs
    else:
        from hwpx_anchor_index import source_paragraphs
    src = source_paragraphs(roots, records)
    source_records = {p: n for n, p in src.items()}
    template_chars = hwpx_chars(roots.values())
    docx = (story_parts or {}).get('__docx__')
    label = None
    if apply_picture_edits and docx and not package_issues and raw_view.find('.//' + _WP + 'inline') is not None:
        label = _plan_picture_label(roots, baseline, current, parse(baseline_data), raw_view,
                                    expected_parts, docx, parse)
        if label:
            bmodel = docx_model(label[0])
    planner = Planner(bmodel, cmodel, by_name, src, source_records)
    if label:
        planner.ops.append(label[1])
    planner.row_heights = marks.get('row_heights', {})
    planner.view_norm = marks.get('view_norm') or {}
    planner.current_norm = marks.get('current_norm')
    if docx is not None:
        _object_resolvers(planner, docx, relmaps.get(MAIN, {}), main_bytes, parse,
                          hyperlink_fragments=relmaps.get('__hyperlink_fragments__:' + MAIN))
    planner.run()
    _plan_marks(planner, marks, main_bytes, roots, parse)
    story = _plan_stories(planner, roots, baseline_data, expected_parts, docx, package_issues, parse)
    package_issues = story['issues']
    package_issues = _explain_rich_issues(package_issues, planner.ops, expected_parts, docx, parse)
    unapplied = []
    package_issues, cleared_stories = resolve_story_issues(package_issues, expected_parts, story_parts or {}, parse)
    package_issues, ole_kept = resolve_ole_issues(package_issues, expected_parts, story_parts or {}, parse)
    package_issues = resolve_object_issues(package_issues, planner.ops, expected_parts, docx, parse,
                                           explained=_rich_rel_leaves(planner.ops))
    for issue in package_issues:
        item = dict(issue)
        item.setdefault('kind', 'object')
        item.setdefault('where', issue.get('part') or 'package')
        item.setdefault('excerpt', '')
        item.setdefault('guidance', GUIDANCE['DEFAULT'])
        unapplied.append(item)
    unapplied.extend(planner.unapplied)
    picture_issues = list(_picture_position_issues(baseline_norm, current_norm))
    picture_issues.extend(_inline_picture_issues(baseline_norm, planner, expected_parts, parse))
    picture_plan = _plan_picture_edits(roots, planner, expected_parts, parse, picture_issues) if apply_picture_edits else None
    if not picture_plan:
        unapplied.extend(picture_issues)
    unapplied.extend(_chart_reference_issues(baseline_norm, planner, expected_parts, parse))
    names = set(by_name)

    def styles(parts):
        data = (parts or {}).get('word/styles.xml')
        try:
            return parse(data) if data else None
        except (ValueError, ET.XMLSyntaxError):
            return None
    fmt = user_formatting_kinds(baseline_norm, current_norm, names, styles(expected_parts), styles(story_parts))
    # Stage E: formatting of anchored paragraphs that the user changed, applied
    # through append-only header entries. Without the edited DOCX parts nothing
    # is applied and the formatting is reported as before.
    located = {}       # key -> current_norm w:p, for the format gate
    fpairs, finserts = {}, {}
    anchored_now = _anchor_paragraphs(current_norm, names)
    for name, cnode in planner.para_pairs:
        if not anchored_now.get(name):
            p = planner.norm_paragraph(cnode)
            if p is not None:
                fpairs[name] = located[name] = p
    for k, op in enumerate(planner.ops):
        if op['op'] == 'insert_para' and op.get('cnode') is not None and op.get('clone') in names:
            p = planner.norm_paragraph(op['cnode'])
            if p is not None:
                key = '#insert%d' % k
                finserts[key] = (k, op['clone'], p)
                located[key] = p
    try:
        fedits = formatting_edits(baseline_norm, current_norm, names, styles(expected_parts), styles(story_parts),
                                  pairs=fpairs, inserts=finserts) if docx is not None else {}
    except Exception:   # detection only: report formatting as before
        fedits = {}
    skipped_kinds = set()
    for name, kinds in (skip_format or {}).items():
        delta = fedits.get(name)
        if delta is None:
            continue
        drop = set(delta['kinds']) if kinds is None else {('color' if k == 'colour' else k) for k in kinds}
        skipped_kinds |= {'colour' if k == 'color' else k for k in drop & set(delta['kinds'])}
        delta['paragraph'] = {k: v for k, v in delta['paragraph'].items() if k not in drop}
        spans = []
        for span in delta['runs']:
            changes = {k: v for k, v in span['changes'].items() if k not in drop}
            if changes:
                spans.append(dict(span, changes=changes))
        delta['runs'] = spans
        delta['kinds'] = sorted(set(delta['kinds']) - drop)
        if not delta['kinds']:
            del fedits[name]
    fmt = sorted(set(fmt) | skipped_kinds)
    warnings = []
    if 'list' in fmt and not fedits:
        warnings.append({'code': 'LIST_FORMAT_NOT_APPLIED', 'message': 'Bullets or numbering added in Word are not applied; the text is applied with the form\'s own paragraph format.'})
    if unapplied and not allow_partial:
        return {'status': 'refuse', 'unapplied': unapplied, 'formatting_not_applied': fmt, 'warnings': warnings}
    formatting_applied = []
    try:
        if __package__:
            from .hwpx_rt_apply import Additions
        else:
            from hwpx_rt_apply import Additions
        additions = Additions(raw_template)
        failed = _prebuild_tables(planner, additions, docx)
        table_touched = _apply_table_structure(planner.ops, roots, additions)
        stats, notes, layout_kept, touched = apply_ops(planner.ops, roots, src, by_name,
                                                       {'build_table': lambda op: op['built']}, additions=additions,
                                                       inserted_runs=marks.get('inserted_runs'))
        touched |= table_touched
        if picture_plan:
            for pic, candidate in picture_plan[0]:
                touched.add(pic.getroottree().getroot())
                pic.getparent().replace(pic, candidate)
            stats['pictures_edited'] = len(picture_plan[0])
            warnings.append({'code': 'PICTURE_EDITS_DISPLAY_UNVERIFIED', 'count': len(picture_plan[0]),
                             'message': 'Picture settings were updated. Display in Hancom Office has not been verified.'})
            if picture_plan[2]:
                warnings.append({'code': 'PICTURE_CROP_ROUNDED', 'unit': '0.001%', 'items': picture_plan[2],
                                 'message': 'Crop edges were rounded to integer HWPX coordinates.'})
        failed += _apply_objects(planner.ops, src, roots, additions, docx, touched)
        rich_failed, rich_chars = _apply_rich(planner.ops, src, additions, docx, touched)
        failed += rich_failed
        per_anchor = {}
        if fedits:
            fmt, applied_kinds = _apply_formatting(fedits, planner.ops, src, additions, docx, parse, touched,
                                                   per_anchor)
            fmt = sorted(set(fmt) | skipped_kinds)
            formatting_applied = applied_kinds
        notes += _apply_table_deletions(planner.ops, touched, stats)
        kept = [n.pop('_node') for n in notes if '_node' in n]
        if story['ops']:
            if __package__:
                from .hwpx_rt_stories import apply_story_edits
            else:
                from hwpx_rt_stories import apply_story_edits
            for part in apply_story_edits(roots, story['ops']):
                touched.add(roots[part])
        split = _apply_section_splits(planner.ops, src, roots, additions, touched)
        if split is not None:
            roots = split
        if failed and not allow_partial:
            return {'status': 'refuse', 'unapplied': failed + unapplied, 'formatting_not_applied': fmt, 'warnings': warnings}
        unapplied = unapplied + failed
        if additions.used:
            changed_parts = {part for part, root in roots.items() if root in touched}
            data = additions.package(roots, changed_parts)
        elif planner.ops or touched:
            changed_parts = {part for part, root in roots.items() if root in touched}
            buffer = io.BytesIO()
            with ZipFile(io.BytesIO(raw_template)) as source, ZipFile(buffer, 'w') as dest:
                for info in source.infolist():
                    payload = (ET.tostring(roots[info.filename], encoding='UTF-8', xml_declaration=True)
                               if info.filename in changed_parts else source.read(info.filename))
                    dest.writestr(info, payload)
            data = buffer.getvalue()
        else:
            data = raw_template
        if data is not raw_template:
            minima.update(op['minimum_row'] for op in planner.ops if 'minimum_row' in op)
            data = row_height_bindings.save(data, roots, minima)
        # Match the fully validated baseline generator, including whether it
        # adds a final paragraph after a full-page attachment table.
        options = {}
        if legacy_form_pagination:
            options["legacy_form_pagination"] = True
        if legacy_layout:
            options["legacy_layout"] = True
        if legacy_float_spacing:
            options["legacy_float_spacing"] = True
        out_parts = reconvert_package(data, **options)
        output_view = document_view(normalize(parse(out_parts[MAIN])))
        if marks.get('sections'):
            # The current view has its section breaks taken out (F3); compare like with like.
            if __package__:
                from .hwpx_rt_sections import normalize_section_breaks
            else:
                from hwpx_rt_sections import normalize_section_breaks
            normalize_section_breaks(output_view)
        mismatches = gate_compare(current, output_view)
        picture_mismatches = _picture_gate(planner.ops, data, docx) + _merge_structure_gate(planner.merge_checks)
        if picture_plan and _editable_pictures(output_view, out_parts, parse) != picture_plan[1]:
            picture_mismatches.append(_object_failure('TEXT_NOT_CONSERVED', 'picture', {'loc': ('body',)},
                                                      ValueError('Edited picture did not round-trip')))
        picture_mismatches += _row_picture_gate(planner.ops, output_view, out_parts, docx, parse)
        picture_mismatches += _format_gate(docx, out_parts, per_anchor, located)
        picture_mismatches += _table_gate(planner.table_checks, output_view)
        picture_mismatches += _mark_gates(planner, marks, out_parts, main_bytes, parse)
        picture_mismatches += _story_gate(story, out_parts, docx)
        picture_mismatches += _rich_gate(planner.ops, out_parts, docx, planner.raw_root)
    except Exception as exc:   # never a raw error: refuse with a clean item
        return {'status': 'refuse', 'unapplied': [failure_item(exc)] + unapplied, 'formatting_not_applied': fmt,
                'warnings': warnings}
    format_refused = {}
    for m in picture_mismatches:
        if m.get('reason') == 'FORMAT_NOT_CONSERVED' and len(m.get('locator') or []) == 2:
            name, kind = m['locator'][1], m.get('format_kind') or ''
            if 'not found' in (m.get('detail') or '') or ',' in kind or not kind:
                format_refused[name] = None          # the whole paragraph's formatting
            elif format_refused.get(name, set()) is not None:
                format_refused.setdefault(name, set()).add(kind)
    if picture_mismatches and not skip_format and format_refused and \
            all(m.get('reason') == 'FORMAT_NOT_CONSERVED' for m in picture_mismatches):
        return {'status': 'refuse', 'unapplied': picture_mismatches + unapplied, 'formatting_not_applied': fmt,
                'warnings': warnings, '_format_refused': format_refused}
    if picture_mismatches:
        return {'status': 'refuse', 'unapplied': picture_mismatches + unapplied, 'formatting_not_applied': fmt,
                'warnings': warnings, 'gate': {'mismatches': len(picture_mismatches), 'unexplained': len(picture_mismatches)}}
    unexplained, entries = itemize(mismatches, unapplied, notes)
    unapplied = unapplied + entries
    if not unexplained:
        # Independent raw text check (multiset of non-whitespace characters, not
        # an ordered comparison): the change of the template's own text must
        # equal the change the user made to the DOCX, less what the gate lists
        # as not applied and the text left in paragraphs kept empty. Placement
        # is checked by the gate; this check does not use the content model of
        # the output, so text both models miss is still caught.
        expected = _delta(docx_chars(current, cread), docx_chars(baseline, bread))
        for m in mismatches:
            expected = _delta(expected, _delta(m['_expected_chars'], m['_actual_chars']))
        expected = _delta(expected, {k: -v for k, v in hwpx_chars(kept, direct=True).items()})
        # Header and footer text (F3) sits in the template sections but not in document.xml.
        expected = _delta(expected, {k: -v for k, v in story['chars'].items()})
        expected = _delta(expected, {k: -v for k, v in rich_chars.items()})
        actual = _delta(hwpx_chars(roots.values()), template_chars)
        difference = _delta(actual, expected)
        if difference:
            missing_chars = {k: -v for k, v in difference.items() if v < 0}
            extra_chars = {k: v for k, v in difference.items() if v > 0}
            where, text = _locate_chars(current, missing_chars or extra_chars)
            unexplained = [{'kind': 'raw_text', 'locator': ['document'], 'where': where,
                            'expected': _excerpt(text or _chars_text(missing_chars)),
                            'actual': _excerpt(_chars_text(extra_chars))}]
    if unexplained:
        refusal = [{'reason': 'TEXT_NOT_CONSERVED', 'kind': 'text', 'where': m['where'], 'locator': m['locator'],
                    'excerpt': m['expected'] or m['actual'], 'detail': m['kind'],
                    'guidance': GUIDANCE['TEXT_NOT_CONSERVED']} for m in unexplained[:20]]
        return {'status': 'refuse', 'unapplied': refusal + unapplied, 'formatting_not_applied': fmt,
                'warnings': warnings, 'gate': {'mismatches': len(mismatches), 'unexplained': len(unexplained)}}
    if additions.used:
        for diagnostic in additions.res.diagnostics:
            if diagnostic.get('reason') == 'IMAGE_TRANSFORM_NOT_APPLIED':
                warnings.append({'code': diagnostic['reason'], 'message': diagnostic['detail'],
                                 'attributes': diagnostic['attributes']})
    warnings.extend(row_height_warnings(sum(1 for op in planner.ops if op.get('exact_height'))))
    if layout_kept:
        warnings.append({'code': 'LAYOUT_CACHE_UNVERIFIED', 'message': 'Edited paragraphs retain source layout caches; rendering has not been verified.'})
    if notes:
        warnings.append({'code': 'PARAGRAPH_KEPT_EMPTY', 'message': 'A deleted paragraph holds form controls or is the last one in its place; it was emptied instead of removed.', 'count': len(notes)})
    if ole_kept:
        warnings.append({'code': 'OBJECT_REMOVED_IN_WORD_KEPT_FROM_TEMPLATE', 'message': 'Word replaced embedded objects with their preview pictures when saving; the original objects are kept from the template.', 'count': ole_kept})
    if cleared_stories:
        warnings.append({'code': 'HEADER_FOOTER_FORMAT_NOT_APPLIED', 'message': 'Word changed only the representation of header or footer content (for example a page-number field); the template keeps its own.', 'parts': cleared_stories})
    if fedits and 'list' in fmt:
        warnings.append({'code': 'LIST_FORMAT_NOT_APPLIED', 'message': 'Bullets or numbering added in Word could not be applied; the text is applied with the form\'s own paragraph format.'})
    if planner.ignored_cell_widths:
        warnings.append({'code': 'CELL_PREFERRED_WIDTH_NOT_APPLIED', 'count': planner.ignored_cell_widths,
                         'message': 'The Word table grid was unchanged. Changed preferred cell widths were not applied.'})
    if fmt:
        warnings.append({'code': 'FORMATTING_CHANGE_NOT_APPLIED', 'message': 'Formatting changes are not applied to the template.', 'kinds': fmt})
    rich = [i for op in planner.ops if op['op'] == 'rich' and op.get('applied') for i in op['items']]
    if any(i['kind'] == 'memo' and i.get('done') for i in rich):
        warnings.append({'code': 'MEMO_DONE_STATE_NOT_APPLIED', 'message': 'Word marked a comment as done; Hancom memos have no such state.'})
    if any(i['kind'] == 'memo' and i.get('reply') for i in rich):
        warnings.append({'code': 'MEMO_REPLY_THREAD_NOT_APPLIED',
                         'message': 'Word replies were written as separate memos without their parent links.'})
    if any(i['kind'] == 'chart' for i in rich):
        warnings.append({'code': 'CHART_WORKBOOK_NOT_COPIED', 'message': 'A chart added in Word is copied with its cached data; its embedded workbook is not copied and Hancom display has not been verified.'})
    if any(i['kind'] in ('footnote', 'endnote', 'memo', 'textbox') for i in rich):
        warnings.append({'code': 'NEW_OBJECT_DISPLAY_UNVERIFIED', 'message': 'Footnotes, memos or text boxes added in Word were written and checked by re-conversion; their display in Hancom Office has not been verified.'})
    result = {'status': 'publish', 'data': data, 'stats': stats, 'unapplied': unapplied, 'notes': notes,
              'formatting_not_applied': fmt, 'warnings': warnings,
              'gate': {'mismatches': len(mismatches), 'unexplained': 0}}
    if formatting_applied:
        result['formatting_applied'] = formatting_applied
    return result


def _chars_text(counter):
    return ''.join(ch * n for ch, n in sorted(counter.items()) if n > 0)


def _locate_chars(root, chars):
    """Where and text of the paragraph of `root` that best explains `chars` (for messages only)."""
    best = (0, 'document', '')
    for p in root.iter(w('p')):
        text = ''.join(t.text or '' for t in p.iter(w('t')) if next(t.iterancestors(w('p')), None) is p)
        score = sum(1 for ch in set(text) if ch in chars)
        if score > best[0]:
            first = next((t for t in p.iter(w('t')) if t.text), None)
            best = (score, _census_where(root, first) if first is not None else 'document', text)
    return best[1], best[2]


def failure_item(exc):
    return {'reason': 'ALIGNMENT_FAILED', 'kind': 'document', 'where': 'document', 'excerpt': '',
            'detail': type(exc).__name__, 'guidance': GUIDANCE['ALIGNMENT_FAILED']}


def audit_output(docx_path, output_bytes, parse):
    """Log-only conservation check of a published output against its edited DOCX.

    Used by the regression harness for strict-path results. Relationship maps
    are not needed: the content model never compares relationship IDs.
    """
    import base64
    import json
    import zlib
    if __package__:
        from .roundtrip_opc import custom_roots
    else:
        from roundtrip_opc import custom_roots
    with ZipFile(docx_path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist() if not name.endswith('/')}
    items = custom_roots(parts, '{urn:hwp-free:hwpx-roundtrip:1}roundtrip')
    if len(items) != 1:
        raise AlignmentUnavailable('Manifest missing')
    manifest = json.loads(base64.b64decode(parse(parts[items[0]]).text or ''))
    baseline_data = zlib.decompress(base64.b64decode(manifest['baseline']))
    _, current, _, _ = prepare_views(baseline_data, parts[MAIN], {}, {}, manifest['anchors'], parse)
    output_view = document_view(normalize(convert_output(output_bytes, parse)))
    return gate_compare(current, output_view)
