"""Content-alignment fill-back path (roundtrip v2): operations, refusals and the gate."""
from __future__ import annotations

from contextlib import redirect_stdout
from copy import deepcopy
from io import StringIO
import json
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile

from lxml import etree as ET
from test_docx_to_hwpx import template_hwpx, main, rewrite, MAIN, W, w

from hwp_docx_ai import hwpx_align
from hwp_docx_ai.hwpx_roundtrip import _parse

HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
SECTION = 'Contents/section0.xml'


def h(name):
    return '{%s}%s' % (HP, name)


def text_of(p):
    return ''.join(t.text or '' for t in p.iter(w('t')))


def para(root, value):
    return next(p for p in root.iter(w('p')) if text_of(p) == value)


def set_runs(p, *items):
    for r in p.findall(w('r')):
        p.remove(r)
    end = p.find(w('bookmarkEnd'))
    for item in items:
        r = ET.Element(w('r'))
        if item == '\t':
            ET.SubElement(r, w('tab'))
        elif item == '\n':
            ET.SubElement(r, w('br'))
        else:
            ET.SubElement(r, w('t')).text = item
        if end is not None:
            end.addprevious(r)
        else:
            p.append(r)


def new_para(value):
    p = ET.Element(w('p'))
    ET.SubElement(ET.SubElement(p, w('r')), w('t')).text = value
    return p


def hwpx_tokens(p):
    out = []
    for t in p.iter(h('t')):
        out.append(t.text or '')
        for child in t:
            out.append({'tab': '\t', 'lineBreak': '\n', 'fwSpace': ' '}.get(ET.QName(child).localname, ''))
            out.append(child.tail or '')
    return ''.join(out)


class RoundtripV2(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory(prefix='roundtrip_v2_')
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.template = self.folder / 'template.hwpx'
        self.docx = self.folder / 'anchored.docx'
        template_hwpx(self.template)
        self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx)
        with ZipFile(self.docx) as z:
            self.parts = {i.filename: z.read(i) for i in z.infolist()}

    def invoke(self, *args):
        stdout = StringIO()
        with redirect_stdout(stdout):
            code = main([str(x) for x in args] + ['--json'])
        return code, json.loads(stdout.getvalue())

    def edit(self, callback, *, partial=False):
        root = ET.fromstring(self.parts[MAIN])
        callback(root)
        edited = self.folder / 'edited.docx'
        with ZipFile(edited, 'w') as z:
            for name, data in self.parts.items():
                z.writestr(name, ET.tostring(root, encoding='UTF-8', xml_declaration=True) if name == MAIN else data)
        out = self.folder / 'out.hwpx'
        args = ['roundtrip', edited, '--template', self.template, '-o', out, '--overwrite']
        if partial:
            args.append('--allow-partial')
        code, result = self.invoke(*args)
        self.edited, self.out = edited, out
        return code, result

    def section(self):
        with ZipFile(self.out) as z:
            return ET.fromstring(z.read(SECTION))

    def cells(self):
        table = next(self.section().iter(h('tbl')))
        return [[[hwpx_tokens(p) for p in tc.find(h('subList')).findall(h('p'))] for tc in tr.findall(h('tc'))]
                for tr in table.findall(h('tr'))], table

    def body(self):
        return [hwpx_tokens(p) for p in self.section().findall(h('p'))]

    def assertAligned(self, result):
        self.assertTrue(result.get('ok'), result)
        self.assertEqual(result.get('path'), 'aligned', result)
        self.assertEqual(result.get('unapplied'), [], result)
        self.assertTrue(result['verification']['ok'])

    def assertRefused(self, result, reason):
        self.assertFalse(result.get('ok'), result)
        self.assertEqual(result.get('error_code'), 'PARTIAL_APPLY_BLOCKED')
        reasons = [x.get('reason') for x in result.get('unapplied', [])]
        self.assertIn(reason, reasons, result)
        self.assertTrue(all(x.get('guidance') for x in result['unapplied']), result)
        self.assertFalse(self.out.exists())

    def prepare_section_head(self, header=None):
        from docx import Document
        source = self.folder / 'source.docx'
        doc = Document()
        if header is not None:
            doc.sections[0].header.paragraphs[0].text = header
        doc.add_paragraph('제목100')
        doc.add_paragraph('이후200')
        doc.save(source)
        self.template = self.folder / 'section.hwpx'
        self.docx = self.folder / 'section.docx'
        for command in [('docx-to-hwpx', source, '-o', self.template, '--verify'),
                        ('convert', self.template, '--roundtrip-anchors', '-o', self.docx)]:
            code, report = self.invoke(*command)
            self.assertEqual(code, 0, report)
        with ZipFile(self.docx) as z:
            self.parts = {name: z.read(name) for name in z.namelist()}
        with ZipFile(self.template) as z:
            return ET.fromstring(z.read(SECTION)).find(h('p'))

    def test_first_paragraph_ignores_only_empty_story_placeholders(self):
        original = self.prepare_section_head()
        for replace in (False, True):
            with self.subTest(replace=replace):
                def edit(root):
                    p = para(root, '제목100')
                    self.assertIsNotNone(p.find(w('bookmarkStart')))
                    if replace:
                        p.getparent().replace(p, new_para('수정300'))
                    else:
                        for t in p.iter(w('t')):
                            t.text = t.text.replace('제목', '수정').replace('100', '300')
                code, report = self.edit(edit)
                self.assertEqual(code, 0, report)
                self.assertEqual(report['path'], 'aligned' if replace else 'strict')
                self.assertTrue(report['verification']['ok'])
                self.assertEqual(self.body(), ['수정300', '이후200'])
                first = self.section().find(h('p'))
                self.assertEqual(ET.tostring(first[0]), ET.tostring(original[0]))
                self.assertEqual(''.join(t.text or '' for t in first.findall(h('run') + '/' + h('t'))), '수정300')

    def test_previous_section_head_manifest_and_forged_story_index(self):
        import base64
        from unittest.mock import patch
        from hwp_docx_ai.hwpx_roundtrip import ITEM

        with patch('hwp_docx_ai.hwpx_roundtrip._empty_story_prefix', return_value=0):
            self.prepare_section_head()
        self.assertIsNone(para(ET.fromstring(self.parts[MAIN]), '제목100').find(w('bookmarkStart')))
        code, report = self.edit(lambda root: set_runs(para(root, '이후200'), '변경'))
        self.assertEqual(code, 0, report)
        self.assertEqual(self.body(), ['제목100', '변경'])
        self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx, '--overwrite')
        with ZipFile(self.docx) as z:
            self.parts = {name: z.read(name) for name in z.namelist()}
        root = ET.fromstring(self.parts[ITEM])
        manifest = json.loads(base64.b64decode(root.text))
        record = next(r for r in manifest['anchors'] if r['text'] == '제목100')
        self.assertEqual(record['segments'][0]['text_index'], 2)
        record['segments'][0]['text_index'] = 0
        root.text = base64.b64encode(json.dumps(manifest).encode()).decode()
        self.parts[ITEM] = ET.tostring(root)
        before = self.out.read_bytes()
        code, report = self.edit(lambda root: set_runs(para(root, '제목100'), '변경'))
        self.assertNotEqual(code, 0, report)
        self.assertEqual(report['error_code'], 'ANCHORS_LOST')
        self.assertEqual(self.out.read_bytes(), before)

    def test_section_head_formatting_leaves_the_control_run_intact(self):
        original = self.prepare_section_head()
        def edit(root):
            p = para(root, '제목100')
            r = p.findall(w('r'))[-1]
            self.assertEqual(r.find(w('t')).text, '100')
            r.find(w('t')).text = '300'
            ET.SubElement(r.find(w('rPr')), w('b'))
            p.find(w('pPr') + '/' + w('jc')).set(w('val'), 'center')
        code, report = self.edit(edit)
        self.assertEqual(code, 0, report)
        self.assertTrue(report['verification']['ok'])
        self.assertEqual(report.get('formatting_not_applied', []), [])
        self.assertEqual(set(report['formatting_applied']), {'alignment', 'bold'})
        self.assertEqual(self.body(), ['제목300', '이후200'])
        self.assertEqual(ET.tostring(self.section().find(h('p'))[0]), ET.tostring(original[0]))

    def test_section_head_with_nested_control_is_not_plain_text(self):
        from hwp_docx_ai.hwpx_roundtrip import _empty_story_prefix
        paragraph = self.prepare_section_head()
        self.assertEqual(_empty_story_prefix(paragraph), 2)
        for kind in ('pic', 'rect', 'ctrl', 'checkBtn'):
            with self.subTest(kind=kind):
                story_run = paragraph.find('.//' + h('header') + '//' + h('run'))
                control = ET.SubElement(story_run, h(kind))
                self.assertEqual(_empty_story_prefix(paragraph), 0)
                story_run.remove(control)

    def test_matching_header_text_still_prevents_first_paragraph_mapping(self):
        self.prepare_section_head('제목100')
        self.assertIsNone(para(ET.fromstring(self.parts[MAIN]), '제목100').find(w('bookmarkStart')))
        _, result = self.edit(lambda root: set_runs(para(root, '제목100'), '변경'))
        self.assertRefused(result, 'UNANCHORED_PARAGRAPH_CHANGED')

    # ----------------------------------------------------------------- operations
    def test_untouched_document_stays_on_strict_path(self):
        code, result = self.edit(lambda root: None)
        self.assertEqual(code, 0)
        self.assertEqual(result['path'], 'strict')
        self.assertEqual(self.out.read_bytes(), self.template.read_bytes())

    def test_tab_and_line_break_in_cell(self):
        code, result = self.edit(lambda root: set_runs(para(root, '원래 행'), 'A', '\t', 'B', '\n', 'C'))
        self.assertAligned(result)
        rows, _ = self.cells()
        self.assertEqual(rows[1][0], ['A\tB\nC'])
        cell_p = next(self.section().iter(h('tbl'))).findall(h('tr'))[1].find('.//' + h('p'))
        self.assertIsNotNone(cell_p.find('.//' + h('tab')))
        self.assertIsNotNone(cell_p.find('.//' + h('lineBreak')))
        self.assertIsNone(cell_p.find(h('linesegarray')))

    def test_tabs_and_breaks_preserve_a_fixed_space_inside_a_cell(self):
        def protected_space(section):
            cell = next(t for t in section.iter(h('t')) if t.text == '원래 행')
            cell.text = '원래'
            ET.SubElement(cell, h('fwSpace')).tail = '행'

        original = self.template
        self.template = self.folder / 'protected-space.hwpx'
        rewrite(original, self.template, protected_space, part=SECTION)
        code, result = self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx, '--overwrite')
        self.assertEqual(code, 0, result)
        with ZipFile(self.docx) as z:
            self.parts = {entry.filename: z.read(entry) for entry in z.infolist()}
        code, result = self.edit(lambda root: set_runs(
            para(root, '원래 행'), '원래', '\n', '항목', '\t', '값 행', '\n', '추가', '\t', '끝'))
        self.assertEqual(code, 0, result)
        self.assertAligned(result)
        rows, table = self.cells()
        self.assertEqual(rows, [[['항목']], [['원래\n항목\t값 행\n추가\t끝']]])
        text = table.findall(h('tr'))[1].find('.//' + h('t'))
        self.assertEqual([ET.QName(child).localname for child in text],
                         ['lineBreak', 'tab', 'fwSpace', 'lineBreak', 'tab'])

    def test_enter_in_cell_splits_paragraph(self):
        def split(root):
            p = para(root, '원래 행')
            end = p.find(w('bookmarkEnd'))
            set_runs(p, 'first')
            second = new_para('second')
            p.remove(end); second.append(end)   # Word keeps the end in the last part
            p.addnext(second)
        code, result = self.edit(split)
        self.assertAligned(result)
        self.assertEqual(result['applied']['paragraphs_inserted'], 1)
        rows, _ = self.cells()
        self.assertEqual(rows[1][0], ['first', 'second'])

    def test_deleting_all_cell_text_with_bookmark(self):
        def clear(root):
            p = para(root, '원래 행')
            for child in list(p):
                if child.tag != w('pPr'):
                    p.remove(child)
        code, result = self.edit(clear)
        self.assertAligned(result)
        rows, _ = self.cells()
        self.assertEqual(rows[1][0], [''])

    def test_body_paragraph_insert_and_delete(self):
        def change(root):
            para(root, '☐ 승인').addnext(new_para('새 문단'))
            last = para(root, '마지막 문단')
            last.getparent().remove(last)
        code, result = self.edit(change)
        self.assertAligned(result)
        body = self.body()
        self.assertIn('새 문단', body)
        self.assertLess(body.index('☐ 승인'), body.index('새 문단'))
        self.assertNotIn('마지막 문단', body)
        self.assertEqual(result['applied']['paragraphs_deleted'], 1)

    def test_row_insert_and_delete_in_simple_table(self):
        def add(root):
            table = next(root.iter(w('tbl')))
            row = deepcopy(table.findall(w('tr'))[-1])
            for mark in list(row.iter(w('bookmarkStart'), w('bookmarkEnd'))):
                mark.getparent().remove(mark)
            set_runs(next(row.iter(w('p'))), '새 행')
            table.append(row)
        code, result = self.edit(add)
        self.assertEqual(result['path'], 'strict')   # a plain row insert stays on the strict path

        def add_with_tab(root):
            add(root)
            set_runs(para(root, '항목'), '항', '\t', '목')
        code, result = self.edit(add_with_tab)
        self.assertAligned(result)
        self.assertEqual(result['applied']['rows_inserted'], 1)
        rows, table = self.cells()
        self.assertEqual([r[0] for r in rows], [['항\t목'], ['원래 행'], ['새 행']])
        self.assertEqual(table.get('rowCnt'), '3')
        self.assertEqual([tr.find('.//' + h('cellAddr')).get('rowAddr') for tr in table.findall(h('tr'))], ['0', '1', '2'])

        def delete(root):
            table = next(root.iter(w('tbl')))
            table.remove(table.findall(w('tr'))[0])
            set_runs(para(root, '원래 행'), '원래', '\n', '행')
        code, result = self.edit(delete)
        self.assertAligned(result)
        rows, table = self.cells()
        self.assertEqual([r[0] for r in rows], [['원래\n행']])
        self.assertEqual(table.get('rowCnt'), '1')

    # ----------------------------------------------------------------- refusals
    def test_column_added_is_applied(self):
        # Stage F2: a column added in Word is applied by regridding the template table.
        def add_column(root):
            table = next(root.iter(w('tbl')))
            ET.SubElement(table.find(w('tblGrid')), w('gridCol'), {w('w'): '1000'})
            for tr in table.findall(w('tr')):
                cell = ET.SubElement(tr, w('tc'))
                cell.append(new_para('열'))
        self.edit(lambda root: None)   # untouched: the template's own table
        before, _ = self.cells()
        code, result = self.edit(add_column)
        self.assertAligned(result)
        rows, table = self.cells()
        self.assertEqual(table.get('colCnt'), str(len(before[0]) + 1))
        self.assertEqual([r[-1] for r in rows], [['열']] * len(before))
        self.assertEqual([r[:-1] for r in rows], before)

    def test_column_added_next_to_a_vertical_merge_is_refused(self):
        # A regrid needs rowSpan 1 everywhere; otherwise the cell change stays reported.
        def add_column(root):
            table = next(root.iter(w('tbl')))
            ET.SubElement(table.find(w('tblGrid')), w('gridCol'), {w('w'): '1000'})
            rows = table.findall(w('tr'))
            for k, tr in enumerate(rows):
                cell = ET.SubElement(tr, w('tc'))
                props = ET.SubElement(cell, w('tcPr'))
                ET.SubElement(props, w('vMerge'), {w('val'): 'restart'} if k == 0 else {})
                cell.append(new_para('열' if k == 0 else ''))
        code, result = self.edit(add_column)
        self.assertRefused(result, 'CELL_STRUCTURE_CHANGED')
        item = next(x for x in result['unapplied'] if x['reason'] == 'CELL_STRUCTURE_CHANGED')
        self.assertIn('TABLE_REGRID_UNSUPPORTED', item.get('detail', ''))

    def test_duplicate_bookmark_is_refused(self):
        def duplicate(root):
            last = para(root, '마지막 문단')
            last.addnext(deepcopy(last))
        code, result = self.edit(duplicate)
        self.assertRefused(result, 'ANCHOR_DUPLICATED')

    def test_bookmark_moved_to_other_cell_is_refused(self):
        def move(root):
            rows = next(root.iter(w('tbl'))).findall(w('tr'))
            moved = para(root, '원래 행')
            cell = moved.getparent()
            cell.remove(moved); cell.append(new_para(''))
            rows[0].find(w('tc')).append(moved)
        code, result = self.edit(move)
        self.assertRefused(result, 'ANCHOR_MOVED')

    def test_table_deleted_is_applied(self):
        # Stage F2: a whole anchored table deleted in Word is removed from the template.
        def drop(root):
            table = next(root.iter(w('tbl')))
            table.getparent().remove(table)
        self.edit(lambda root: None)
        body = [x for x in self.body() if x]
        self.assertTrue(list(self.section().iter(h('tbl'))))
        code, result = self.edit(drop)
        self.assertAligned(result)
        self.assertEqual(list(self.section().iter(h('tbl'))), [])
        # The table's host paragraph held only the table: it goes with it (its text was the table's).
        self.assertEqual([x for x in self.body() if x], [x for x in body if x != '항목원래 행'])

    def test_deleted_picture_paragraph_is_refused(self):
        def document(with_picture):
            root = ET.Element(w('document'))
            body = ET.SubElement(root, w('body'))
            if with_picture:
                p = new_para('')
                ET.SubElement(ET.SubElement(p, w('r')), w('drawing'))
                body.append(p)
            body.append(new_para('다음 문단'))
            return root
        planner = hwpx_align.Planner(hwpx_align.docx_model(document(True)), hwpx_align.docx_model(document(False)),
                                     {}, {}, {}).run()
        self.assertEqual([x['reason'] for x in planner.unapplied], ['UNANCHORED_PARAGRAPH_CHANGED'])
        self.assertEqual(planner.ops, [])

    def test_text_box_fallback_only_change_is_reported(self):
        mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
        node = ET.Element('{%s}AlternateContent' % mc)
        for branch, value in (('Choice', 'same'), ('Fallback', 'changed')):
            part = ET.SubElement(node, '{%s}%s' % (mc, branch))
            box = ET.SubElement(ET.SubElement(part, w('pict')), w('txbxContent'))
            box.append(new_para(value))
        self.assertEqual(hwpx_align._object_extra(node)[1], 'variants_differ')

    def list_edit(self, level):
        def bullet(root):
            p = para(root, '마지막 문단')
            props = p.find(w('pPr'))
            if props is None:
                props = ET.Element(w('pPr')); p.insert(0, props)
            numbering = ET.SubElement(props, w('numPr'))
            ET.SubElement(numbering, w('ilvl'), {w('val'): level})
            ET.SubElement(numbering, w('numId'), {w('val'): '1'})
            set_runs(p, '마지막 문단 수정')
        return self.edit(bullet)

    def test_list_added_in_word_is_applied(self):
        code, result = self.list_edit('0')
        self.assertTrue(result['ok'], result)
        self.assertIn('list', result.get('formatting_applied', []))
        self.assertNotIn('LIST_FORMAT_NOT_APPLIED', [x['code'] for x in result['warnings']])
        with ZipFile(self.out) as z:
            header = ET.fromstring(z.read('Contents/header.xml'))
            section = ET.fromstring(z.read(SECTION))
        target = next(p for p in section.iter(h('p')) if hwpx_tokens(p) == '마지막 문단 수정')
        props = next(x for x in header.iter('{http://www.hancom.co.kr/hwpml/2011/head}paraPr')
                     if x.get('id') == target.get('paraPrIDRef'))
        heading = next(props.iter('{http://www.hancom.co.kr/hwpml/2011/head}heading'))
        self.assertIn(heading.get('type'), ('BULLET', 'NUMBER'))

    def test_list_level_not_applied_is_reported(self):
        code, result = self.list_edit('1')
        self.assertTrue(result['ok'], result)
        self.assertIn('LIST_FORMAT_NOT_APPLIED', [x['code'] for x in result['warnings']])
        self.assertIn('list', result['formatting_not_applied'])

    # ----------------------------------------------------------------- gate
    def gate_mismatches(self, mutate):
        """Run the gate on a mutated copy of the last output."""
        with ZipFile(self.out) as z:
            parts = {i.filename: z.read(i) for i in z.infolist()}
        root = ET.fromstring(parts[SECTION])
        mutate(root)
        parts[SECTION] = ET.tostring(root, encoding='UTF-8', xml_declaration=True)
        mutated = self.folder / 'mutated.hwpx'
        with ZipFile(mutated, 'w') as z:
            for name, data in parts.items():
                z.writestr(name, data)
        with ZipFile(self.edited) as z:
            current = hwpx_align.document_view(hwpx_align.normalize(_parse(z.read(MAIN))))
        view = hwpx_align.document_view(hwpx_align.normalize(hwpx_align.convert_output(mutated.read_bytes(), _parse)))
        return hwpx_align.gate_compare(current, view)

    def test_gate_refuses_mutated_outputs(self):
        def add(root):
            table = next(root.iter(w('tbl')))
            row = deepcopy(table.findall(w('tr'))[-1])
            for mark in list(row.iter(w('bookmarkStart'), w('bookmarkEnd'))):
                mark.getparent().remove(mark)
            set_runs(next(row.iter(w('p'))), '새 행')
            table.append(row)
            set_runs(para(root, '항목'), '항목', '\t', 'MARKER')
        code, result = self.edit(add)
        self.assertAligned(result)
        self.assertEqual(self.gate_mismatches(lambda root: None), [])

        def drop_marker(root):
            # The marker may follow a tab inside a hp:t or sit in its own run.
            for t in root.iter(h('t')):
                if t.text and 'MARKER' in t.text:
                    t.text = t.text.replace('MARKER', '')
                for child in t:
                    if child.tail and 'MARKER' in child.tail:
                        child.tail = None
        self.assertTrue(self.gate_mismatches(drop_marker))

        def swap(root):
            texts = [tr.find('.//' + h('t')) for tr in next(root.iter(h('tbl'))).findall(h('tr'))]
            texts[0].text, texts[1].text = texts[1].text, texts[0].text
        self.assertTrue(self.gate_mismatches(swap))

        def drop_row(root):
            table = next(root.iter(h('tbl')))
            table.remove(table.findall(h('tr'))[-1])
            table.set('rowCnt', '2')
        self.assertTrue(self.gate_mismatches(drop_row))

    def test_gate_attribution_requires_matching_location(self):
        mismatches = [{'kind': 'missing', 'locator': ['tbl', 0, 'row', 1, 'cell', 0], 'expected': 'x', 'actual': ''}]
        self.assertEqual(hwpx_align.attribute(mismatches, [{'locator': ['tbl', 0, 'row', 1]}], []), [])
        self.assertEqual(len(hwpx_align.attribute(mismatches, [{'locator': ['tbl', 1]}], [])), 1)
        self.assertEqual(len(hwpx_align.attribute(mismatches, [{'reason': 'UNREPRESENTED_PART_CHANGE'}], [])), 1)


def _table(rows, grid=(1000, 1000), before=0):
    tbl = ET.Element(w('tbl'))
    ET.SubElement(tbl, w('tblPr'))
    g = ET.SubElement(tbl, w('tblGrid'))
    for width in grid:
        ET.SubElement(g, w('gridCol'), {w('w'): str(width)})
    for cells in rows:
        tr = ET.SubElement(tbl, w('tr'))
        if before:
            ET.SubElement(ET.SubElement(tr, w('trPr')), w('gridBefore'), {w('val'): str(before)})
        for value, anchor in cells:
            tc = ET.SubElement(tr, w('tc'))
            ET.SubElement(ET.SubElement(tc, w('tcPr')), w('tcW'), {w('w'): '1000', w('type'): 'dxa'})
            p = new_para(value)
            if anchor:
                p.insert(0, ET.Element(w('bookmarkStart'), {w('id'): '1', w('name'): anchor}))
            tc.append(p)
    return tbl


class WordRewrites(unittest.TestCase):
    """Stage B: representation changes made by Word itself."""

    def documents(self, second_text='b'):
        baseline = ET.Element(w('document')); body = ET.SubElement(baseline, w('body'))
        body.append(_table([[('a', 'DbA'), ('x', None)]]))
        body.append(_table([[(second_text, None), ('y', None)]]))
        current = ET.Element(w('document')); cbody = ET.SubElement(current, w('body'))
        merged = _table([[('a', 'DbA'), ('x', None)], [('b', None), ('y', None)]], grid=(5, 995, 1000), before=0)
        for tc in merged.iter(w('tc')):   # Word re-derives the grid: each cell spans its own columns
            pass
        cbody.append(merged)
        return baseline, current

    def test_merged_adjacent_tables_are_split_back(self):
        baseline, current = self.documents()
        self.assertEqual(hwpx_align.split_coalesced_by_anchors(baseline, current), 1)
        tables = current.find(w('body')).findall(w('tbl'))
        self.assertEqual([len(t.findall(w('tr'))) for t in tables], [1, 1])

    def test_merge_with_different_unanchored_text_is_not_split(self):
        baseline, current = self.documents(second_text='other')
        self.assertEqual(hwpx_align.split_coalesced_by_anchors(baseline, current), 0)

    def test_page_field_result_is_not_typed_text(self):
        simple = ET.fromstring('<w:ftr xmlns:w="%s"><w:p><w:r><w:t>- </w:t></w:r><w:fldSimple w:instr=" PAGE "/>'
                               '<w:r><w:t xml:space="preserve"> -</w:t></w:r></w:p></w:ftr>' % W)
        complex_ = ET.fromstring('<w:ftr xmlns:w="%s"><w:p><w:r><w:t>- </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                                 '<w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                                 '<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
                                 '<w:r><w:t xml:space="preserve"> -</w:t></w:r></w:p></w:ftr>' % W)
        self.assertEqual(hwpx_align.story_content(ET.tostring(simple), _parse),
                         hwpx_align.story_content(ET.tostring(complex_), _parse))
        typed = ET.fromstring(ET.tostring(complex_))
        next(typed.iter(w('p'))).append(ET.fromstring('<w:r xmlns:w="%s"><w:t>edit</w:t></w:r>' % W))
        self.assertNotEqual(hwpx_align.story_content(ET.tostring(simple), _parse),
                            hwpx_align.story_content(ET.tostring(typed), _parse))

    def test_only_page_number_results_are_computed(self):
        def para(instr):
            return ET.fromstring('<w:p xmlns:w="%s"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>%s</w:instrText></w:r>'
                                 '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>typed</w:t></w:r>'
                                 '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' % (W, instr))
        self.assertEqual(hwpx_align.paragraph_content(para(' PAGE '), {})[0], '')
        self.assertEqual(hwpx_align.paragraph_content(para(' MACROBUTTON NoMacro click here '), {})[0], 'typed')

    def test_word_object_wrapper_is_not_a_field(self):
        def para(instr):
            return ET.fromstring('<w:p xmlns:w="%s"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>%s</w:instrText></w:r>'
                                 '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/></w:drawing></w:r>'
                                 '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' % (W, instr))
        wrapped = hwpx_align.paragraph_content(para('INCLUDEPICTURE \\d "ooxWord://word/media/a.png"'), {})[1]
        linked = hwpx_align.paragraph_content(para('INCLUDEPICTURE "https://example.com/a.png"'), {})[1]
        self.assertEqual([x[0] for x in wrapped], ['picture'])
        self.assertEqual(sorted(x[0] for x in linked), ['field', 'picture'])

    def test_ole_rule_requires_exact_relationship_change(self):
        rel = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'
        item = '<Relationship Id="r%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/%s" Target="t%d"/>'
        old = rel % (item % (1, 'image', 1) + item % (2, 'oleObject', 2))
        new = rel % (item % (1, 'image', 1) + item % (3, 'image', 3))
        issues = [{'reason': 'UNREPRESENTED_PART_CHANGE', 'part': 'word/embeddings/oleObject1.bin'},
                  {'reason': 'UNREPRESENTED_RELATIONSHIP_CHANGE', 'part': 'word/document.xml'}]
        expected = {'word/_rels/document.xml.rels': old.encode()}
        actual = {'word/_rels/document.xml.rels': new.encode(), '__names__': frozenset()}
        kept, count = hwpx_align.resolve_ole_issues(issues, expected, actual, _parse)
        self.assertEqual((kept, count), ([], 1))
        extra = rel % (item % (1, 'image', 1) + item % (3, 'image', 3) + item % (4, 'hyperlink', 4))
        actual['word/_rels/document.xml.rels'] = extra.encode()
        kept, count = hwpx_align.resolve_ole_issues(issues, expected, actual, _parse)
        self.assertEqual(count, 0); self.assertEqual(len(kept), 2)
        actual['word/_rels/document.xml.rels'] = new.encode(); actual['__names__'] = frozenset({'word/embeddings/oleObject1.bin'})
        self.assertEqual(hwpx_align.resolve_ole_issues(issues, expected, actual, _parse)[1], 0)

    def test_unsupported_alternate_content_is_an_object_change(self):
        mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
        node = ET.Element('{%s}AlternateContent' % mc)
        ET.SubElement(node, '{%s}Choice' % mc); ET.SubElement(node, '{%s}Choice' % mc); ET.SubElement(node, '{%s}Fallback' % mc)
        self.assertEqual(hwpx_align._object_extra(node)[1], 'unsupported_alternate')


if __name__ == '__main__':
    unittest.main()
