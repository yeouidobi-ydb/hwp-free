"""Conservative guards for Word bookmark loss around checkboxes and links."""
from copy import deepcopy
from contextlib import redirect_stdout
from io import StringIO
import base64
import json
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile

from lxml import etree as ET
from test_docx_to_hwpx import W, R, P, w, main, template_hwpx, SECTION, MAIN, ITEM
from hwp_docx_ai.hwpx_roundtrip import (
    _recover_checkbox_bookmarks, _recover_unchanged_hyperlink_fields, _projection_canonical,
    _restore_phantom_grid, _split_coalesced_tables, _masked,
)
from hwp_docx_ai.roundtrip_opc import document_view, merge_text_runs, normalize_fields, semantic


def paragraph(parent, text, name=None, ident='1'):
    p = ET.SubElement(parent, w('p'))
    if name:
        ET.SubElement(p, w('bookmarkStart'), {w('id'): ident, w('name'): name})
    ET.SubElement(ET.SubElement(p, w('r')), w('t')).text = text
    if name:
        ET.SubElement(p, w('bookmarkEnd'), {w('id'): ident})
    return p


def checkbox_case():
    root = ET.Element(w('document'))
    tbl = ET.SubElement(ET.SubElement(root, w('body')), w('tbl'))
    ET.SubElement(tbl, w('tblPr'))
    grid = ET.SubElement(tbl, w('tblGrid'))
    for width in ('100', '100'):
        ET.SubElement(grid, w('gridCol'), {w('w'): width})
    row = ET.SubElement(tbl, w('tr'))
    for name, text, ident in [('DbCheck', '☐', '1'), ('DbOther', 'other', '2')]:
        cell = ET.SubElement(row, w('tc'))
        ET.SubElement(cell, w('tcPr'))
        paragraph(cell, text, name, ident)
    edited = deepcopy(root)
    p = next(edited.iter(w('p')))
    for child in list(p):
        if child.tag in (w('bookmarkStart'), w('bookmarkEnd')):
            p.remove(child)
    next(p.iter(w('t'))).text = '☑'
    return root, edited, [{'name': 'DbCheck', 'kind': 'checkbox', 'check_positions': [0], 'text': '☐'}]


def hyperlink_case():
    baseline = ET.Element(w('document'))
    body = ET.SubElement(baseline, w('body'))
    p = ET.SubElement(body, w('p'))
    ET.SubElement(p, w('bookmarkStart'), {w('id'): '1', w('name'): 'DbLink'})
    link = ET.SubElement(p, w('hyperlink'), {'{%s}id' % R: 'rIdLink'})
    ET.SubElement(ET.SubElement(link, w('r')), w('t')).text = 'Contact'
    ET.SubElement(p, w('bookmarkEnd'), {w('id'): '1'})
    current = ET.Element(w('document'))
    b = ET.SubElement(current, w('body'))
    p = ET.SubElement(b, w('p'))
    for tag, typ, text in [('fldChar', 'begin', None), ('instrText', None, ' HYPERLINK "mailto:office@example.com" '),
                           ('fldChar', 'separate', None), ('t', None, 'Contact'), ('fldChar', 'end', None)]:
        run = ET.SubElement(p, w('r'))
        node = ET.SubElement(run, w(tag), {w('fldCharType'): typ} if typ else {})
        node.text = text
    ET.SubElement(p, w('bookmarkEnd'), {w('id'): '11'})
    rel = ET.Element('{%s}Relationships' % P)
    ET.SubElement(rel, '{%s}Relationship' % P, Id='rIdLink', Type=R + '/hyperlink',
                  Target='mailto:office@example.com', TargetMode='External')
    return baseline, current, {'word/_rels/document.xml.rels': ET.tostring(rel)}


class WordAnchorRecovery(unittest.TestCase):
    def test_unknown_text_markup_is_not_erased_by_comparison_views(self):
        def document(kind):
            root = ET.Element(w('document'))
            p = paragraph(ET.SubElement(root, w('body')), 'value', 'DbText')
            text = next(p.iter(w('t')))
            if kind == 'attribute': text.set('{urn:extra}flag', 'x')
            elif kind == 'child': ET.SubElement(text, '{urn:extra}child')
            return root
        base = document('plain')
        for kind in ('attribute', 'child'):
            with self.subTest(kind=kind):
                modified = document(kind)
                self.assertNotEqual(semantic(document_view(base)), semantic(document_view(modified)))
                self.assertNotEqual(_masked(base, {'DbText'}), _masked(modified, {'DbText'}))
                self.assertNotEqual(semantic(merge_text_runs(deepcopy(base))),
                                    semantic(merge_text_runs(deepcopy(modified))))

    def test_unknown_complex_field_attributes_not_normalized(self):
        _, current, _ = hyperlink_case()
        normal = normalize_fields(deepcopy(current))
        self.assertTrue(list(normal.iter(w('fldSimple'))))
        for tag in ('fldChar', 'instrText'):
            with self.subTest(tag=tag):
                modified = deepcopy(current)
                next(modified.iter(w(tag))).set('{urn:extra}flag', 'x')
                self.assertFalse(list(normalize_fields(modified).iter(w('fldSimple'))))

    def test_projection_processing_instruction_target_matters(self):
        one = ET.fromstring(b'<root><?first same?></root>')
        two = ET.fromstring(b'<root><?second same?></root>')
        self.assertNotEqual(_projection_canonical(one), _projection_canonical(two))

    def test_phantom_grid_and_coalesced_tables_preserve_unknown_markup(self):
        def table(widths, name, span=1):
            table = ET.Element(w('tbl'))
            ET.SubElement(table, w('tblPr'))
            grid = ET.SubElement(table, w('tblGrid'))
            for width in widths: ET.SubElement(grid, w('gridCol'), {w('w'): str(width)})
            row = ET.SubElement(table, w('tr'))
            cell = ET.SubElement(row, w('tc'))
            props = ET.SubElement(cell, w('tcPr'))
            ET.SubElement(props, w('tcW'), {w('w'): str(sum(widths)), w('type'): 'dxa'})
            if span > 1: ET.SubElement(props, w('gridSpan'), {w('val'): str(span)})
            paragraph(cell, name, name)
            return table
        def document(*tables):
            root = ET.Element(w('document'))
            body = ET.SubElement(root, w('body'))
            for t in tables: body.append(t)
            return root
        phantom_old = document(table([100, 1], 'DbA', 2))
        phantom_new = document(table([101], 'DbA'))
        self.assertTrue(_restore_phantom_grid(phantom_old, deepcopy(phantom_new)))
        coalesced_old = document(table([50, 50], 'DbA', 2), table([50, 50], 'DbB', 2))
        merged = table([100], 'DbA')
        merged.append(deepcopy(list(coalesced_old.iter(w('tr')))[1]))
        merged_row = list(merged.iter(w('tr')))[1]
        merged_row.find('.//' + w('gridSpan')).getparent().remove(merged_row.find('.//' + w('gridSpan')))
        coalesced_new = document(merged)
        positive = deepcopy(coalesced_new)
        _split_coalesced_tables(coalesced_old, positive)
        self.assertEqual(len(list(positive.iter(w('tbl')))), 2)
        for scenario in ('grid_attribute', 'span_attribute', 'span_child'):
            with self.subTest(scenario=scenario):
                old, new = deepcopy(phantom_old), deepcopy(phantom_new)
                target = next(new.iter(w('tblGrid'))) if scenario == 'grid_attribute' else next(old.iter(w('gridSpan')))
                if scenario.endswith('attribute'): target.set('{urn:extra}flag', 'x')
                else: ET.SubElement(target, '{urn:extra}child')
                self.assertFalse(_restore_phantom_grid(old, new))
                old, new = deepcopy(coalesced_old), deepcopy(coalesced_new)
                target = next(new.iter(w('tblGrid'))) if scenario == 'grid_attribute' else next(old.iter(w('gridSpan')))
                if scenario.endswith('attribute'): target.set('{urn:extra}flag', 'x')
                else: ET.SubElement(target, '{urn:extra}child')
                _split_coalesced_tables(old, new)
                self.assertEqual(len(list(new.iter(w('tbl')))), 1)

    def test_projection_namespace_and_qname_identity(self):
        mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
        xsi = 'http://www.w3.org/2001/XMLSchema-instance'
        def doc(prefix='a', uri='urn:shape', *, ignorable=None, requires=None, typ=None,
                tag_uri='urn:main', text='text', attr='value'):
            return ET.fromstring((f'<m:root xmlns:m="{tag_uri}" xmlns:mc="{mc}" xmlns:xsi="{xsi}" '
                                  f'xmlns:{prefix}="{uri}" mc:Ignorable="{ignorable or prefix}" '
                                  f'xsi:type="{typ or prefix+":Thing"}" ordinary="{attr}">'
                                  f'<mc:Choice Requires="{requires or prefix}"><m:child>{text}</m:child>'
                                  '</mc:Choice></m:root>').encode())
        baseline = _projection_canonical(doc())
        self.assertEqual(baseline, _projection_canonical(doc(prefix='renamed')))
        for altered in (doc(uri='urn:other'), doc(tag_uri='urn:changed'), doc(text='changed'), doc(attr='changed')):
            self.assertNotEqual(baseline, _projection_canonical(altered))
        for field in ('Ignorable', 'Requires', 'type'):
            element, attribute, value = (('mc:Choice', 'Requires', 'a') if field == 'Requires' else
                ('root', 'mc:Ignorable', 'a') if field == 'Ignorable' else ('root', 'xsi:type', 'a:Thing'))
            def isolated(uri):
                return ET.fromstring((f'<{element} xmlns:mc="{mc}" xmlns:xsi="{xsi}" '
                                      f'xmlns:a="{uri}" {attribute}="{value}"/>').encode())
            self.assertNotEqual(_projection_canonical(isolated('urn:shape')),
                                _projection_canonical(isolated('urn:other')), field)
        self.assertNotEqual(_projection_canonical(ET.fromstring(('<w:instrText xmlns:w="%s"> </w:instrText>' % W).encode())),
                            _projection_canonical(ET.fromstring(('<w:instrText xmlns:w="%s">  </w:instrText>' % W).encode())))
        self.assertNotEqual(_projection_canonical(ET.fromstring(b'<root><!--first--></root>')),
                            _projection_canonical(ET.fromstring(b'<root><!--second--></root>')))
        self.assertNotEqual(_projection_canonical(ET.fromstring(b'<root><child/> </root>')),
                            _projection_canonical(ET.fromstring(b'<root><child/>  </root>')))


    def test_checkbox_same_cell_recovered_with_narrow_guards(self):
        baseline, edited, records = checkbox_case()
        raw = deepcopy(edited)
        self.assertEqual(_recover_checkbox_bookmarks(baseline, edited, raw, records), {'DbCheck'})
        self.assertEqual(next(edited.iter(w('bookmarkStart'))).get(w('name')), 'DbCheck')

    def test_checkbox_context_changes_cannot_be_recovered(self):
        for kind in ('extra_text', 'wrong_cell', 'moved_anchor', 'duplicate_anchor', 'grid_width', 'row_anchor'):
            with self.subTest(kind=kind):
                baseline, edited, records = checkbox_case()
                paras = list(edited.iter(w('p')))
                if kind == 'extra_text':
                    next(paras[0].iter(w('t'))).text += 'x'
                elif kind == 'wrong_cell':
                    next(paras[0].iter(w('t'))).text = '☐'
                    next(paras[1].iter(w('t'))).text = '☑'
                elif kind in ('moved_anchor', 'duplicate_anchor'):
                    ET.SubElement(paras[1], w('bookmarkStart'), {w('id'): '1', w('name'): 'DbCheck'})
                    if kind == 'duplicate_anchor':
                        ET.SubElement(paras[0], w('bookmarkStart'), {w('id'): '1', w('name'): 'DbCheck'})
                elif kind == 'grid_width':
                    next(edited.iter(w('gridCol'))).set(w('w'), '101')
                else:
                    next(paras[1].iter(w('bookmarkStart'))).set(w('name'), 'DbChanged')
                raw = deepcopy(edited)
                self.assertFalse(_recover_checkbox_bookmarks(baseline, edited, raw, records))

    def test_unchanged_unique_hyperlink_field_recovered(self):
        baseline, current, rels = hyperlink_case()
        _, recovered, _ = _recover_unchanged_hyperlink_fields(baseline, current, rels)
        self.assertEqual(recovered, {'DbLink'})

    def test_hyperlink_changed_or_ambiguous_field_not_recovered(self):
        for kind in ('target', 'text', 'location', 'missing_end', 'duplicate_candidate'):
            with self.subTest(kind=kind):
                baseline, current, rels = hyperlink_case()
                p = next(current.iter(w('p')))
                if kind == 'target':
                    next(p.iter(w('instrText'))).text = ' HYPERLINK "mailto:changed@example.com" '
                elif kind == 'text':
                    next(p.iter(w('t'))).text = 'Changed'
                elif kind == 'location':
                    p.addprevious(ET.Element(w('p')))
                elif kind == 'missing_end':
                    p.remove(p.find(w('bookmarkEnd')))
                else:
                    p.addnext(deepcopy(p))
                _, recovered, _ = _recover_unchanged_hyperlink_fields(baseline, current, rels)
                self.assertFalse(recovered)


if __name__ == '__main__':
    unittest.main()
