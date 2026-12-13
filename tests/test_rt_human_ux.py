"""Edits people make in Microsoft Word inside form cells, applied back to the HWPX form.

Template (one table, label | content):

    라벨 | 기관명                                  (Enter + bold text: inserted paragraph)
    개요 | 안내 첫째 / 안내 둘째 / 안내 셋째          (selected and replaced at once)
    범위 | 예시 하나 / [nested table: 안쪽 하나 | 안쪽 둘] / 예시 셋
    보호 | 보호 하나 / 표 위 글 + [nested table: 보호 안쪽] / 보호 셋
    컨트롤 | 컨트롤 하나 / 컨트롤 둘 (+ a bookmark control) / 컨트롤 셋

Word drops the bookmarks of text it replaces, so each test removes them the way
Word does and runs the real roundtrip command (strict unless stated).
"""
from __future__ import annotations

from contextlib import redirect_stdout
from copy import deepcopy
from io import StringIO
import json
from pathlib import Path
import sys
import tempfile
import unittest
from xml.etree import ElementTree as STD
from zipfile import ZipFile

from lxml import etree as ET

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.cli import main
from hwp_docx_ai.hwpx_package import HWPXPackage, minimal_section, qn
from hwp_docx_ai.verify_hwpx import verify_hwpx

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PR = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
HH = 'http://www.hancom.co.kr/hwpml/2011/head'
MAIN = 'word/document.xml'
SECTION = 'Contents/section0.xml'


def w(name):
    return '{%s}%s' % (W, name)


def hp(name):
    return '{%s}%s' % (HP, name)


ROWS = [
    ('라벨', ['기관명']),
    ('개요', ['안내 첫째', '안내 둘째', '안내 셋째']),
    ('범위', ['예시 하나', ('nested', None, ['안쪽 하나', '안쪽 둘']), '예시 셋']),
    ('보호', ['보호 하나', ('nested', '표 위 글', ['보호 안쪽']), '보호 셋']),
    ('컨트롤', ['컨트롤 하나', ('ctrl', '컨트롤 둘'), '컨트롤 셋']),
]


def form_template(path):
    section = STD.fromstring(minimal_section())
    section.find('.//{%s}t' % HP).text = '신청서'
    ident = [10]

    def paragraph(parent, value):
        p = STD.SubElement(parent, qn('hp', 'p'), id=str(ident[0]), paraPrIDRef='0', styleIDRef='0')
        ident[0] += 1
        r = STD.SubElement(p, qn('hp', 'run'), charPrIDRef='0')
        if value is not None:
            STD.SubElement(r, qn('hp', 't')).text = value
        return p, r

    def cell(row, col, items, width):
        tc = STD.SubElement(row, qn('hp', 'tc'), borderFillIDRef='1')
        sub = STD.SubElement(tc, qn('hp', 'subList'))
        for item in items:
            if isinstance(item, str):
                paragraph(sub, item)
                continue
            if item[0] == 'ctrl':
                # A text paragraph that also holds a control (here a bookmark).
                p, _ = paragraph(sub, item[1])
                ctrl = STD.SubElement(STD.SubElement(p, qn('hp', 'run'), charPrIDRef='0'), qn('hp', 'ctrl'))
                STD.SubElement(ctrl, qn('hp', 'bookmark'), name='mark')
                continue
            _, text, inner = item
            p, run = paragraph(sub, text)
            if text is not None:
                run = STD.SubElement(p, qn('hp', 'run'), charPrIDRef='0')
            tbl = STD.SubElement(run, qn('hp', 'tbl'), rowCnt='1', colCnt=str(len(inner)), borderFillIDRef='1')
            STD.SubElement(tbl, qn('hp', 'sz'), width=str(2000 * len(inner)), height='800')
            tr = STD.SubElement(tbl, qn('hp', 'tr'))
            for k, value in enumerate(inner):
                itc = STD.SubElement(tr, qn('hp', 'tc'), borderFillIDRef='1')
                paragraph(STD.SubElement(itc, qn('hp', 'subList')), value)
                STD.SubElement(itc, qn('hp', 'cellAddr'), colAddr=str(k), rowAddr='0')
                STD.SubElement(itc, qn('hp', 'cellSpan'), colSpan='1', rowSpan='1')
                STD.SubElement(itc, qn('hp', 'cellSz'), width='2000', height='800')
        STD.SubElement(tc, qn('hp', 'cellAddr'), colAddr=str(col), rowAddr=str(row_index[0]))
        STD.SubElement(tc, qn('hp', 'cellSpan'), colSpan='1', rowSpan='1')
        STD.SubElement(tc, qn('hp', 'cellSz'), width=str(width), height='3000')
    _, host = paragraph(section, None)
    tbl = STD.SubElement(host, qn('hp', 'tbl'), rowCnt=str(len(ROWS)), colCnt='2', borderFillIDRef='1')
    STD.SubElement(tbl, qn('hp', 'sz'), width='12000', height=str(3000 * len(ROWS)))
    row_index = [0]
    for label, items in ROWS:
        row = STD.SubElement(tbl, qn('hp', 'tr'))
        cell(row, 0, [label], 3000)
        cell(row, 1, items, 9000)
        row_index[0] += 1
    paragraph(section, '끝')
    pkg = HWPXPackage()
    pkg.register_section(section, index=0)
    pkg.publish(path, verify=verify_hwpx)


def text_of(node):
    return ''.join(t.text or '' for t in node.iter(w('t')))


def own_text(p):
    return ''.join(t.text or '' for t in p.iter(w('t')) if next(t.iterancestors(w('p'))) is p)


class HumanWordEdits(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory(prefix='human_ux_')
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.template = self.folder / 'template.hwpx'
        self.docx = self.folder / 'anchored.docx'
        form_template(self.template)
        code, result = self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx)
        self.assertEqual(code, 0, result)
        with ZipFile(self.docx) as z:
            self.parts = {i.filename: z.read(i) for i in z.infolist()}
        self.root = ET.fromstring(self.parts[MAIN])

    def invoke(self, *args):
        stdout = StringIO()
        with redirect_stdout(stdout):
            code = main([str(x) for x in args] + ['--json'])
        return code, json.loads(stdout.getvalue())

    # -- editing the prepared DOCX the way Word saves it
    def content_cell(self, label):
        outer = next(self.root.iter(w('tbl')))
        for tr in outer.findall(w('tr')):
            cells = tr.findall(w('tc'))
            if text_of(cells[0]) == label:
                return cells[1]
        raise AssertionError(label)

    def new_paragraph(self, like, runs):
        """A paragraph Word writes for typed text: the pPr of `like`, no bookmark."""
        p = ET.Element(w('p'))
        props = like.find(w('pPr'))
        if props is not None:
            p.append(deepcopy(props))
        style = next((r.find(w('rPr')) for r in like.iter(w('r')) if r.find(w('t')) is not None), None)
        for text, extra in runs:
            r = ET.SubElement(p, w('r'))
            rpr = deepcopy(style) if style is not None else ET.Element(w('rPr'))
            for tag, value in extra:
                el = ET.SubElement(rpr, w(tag))
                if value is not None:
                    el.set(w('val'), value)
            if len(rpr):
                r.append(rpr)
            t = ET.SubElement(r, w('t'))
            t.text = text
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        return p

    def replace_cell(self, label, paragraphs, keep_tables=False):
        """Select everything in the cell and type `paragraphs` [(runs)] over it."""
        tc = self.content_cell(label)
        first = tc.find(w('p'))
        made = [self.new_paragraph(first, runs) for runs in paragraphs]
        for child in list(tc):
            if child.tag == w('p') or (child.tag == w('tbl') and not keep_tables):
                tc.remove(child)
        for p in made:
            tc.append(p)
        return made

    def add_part(self, name, xml, content_type, rel_type, target, external=False):
        if name:
            self.parts[name] = xml.encode('utf-8')
            types = ET.fromstring(self.parts['[Content_Types].xml'])
            ET.SubElement(types, '{%s}Override' % CT, PartName='/' + name, ContentType=content_type)
            self.parts['[Content_Types].xml'] = ET.tostring(types, encoding='UTF-8', xml_declaration=True)
        rels = ET.fromstring(self.parts['word/_rels/document.xml.rels'])
        ident = 'rIdUx%d' % len(rels)
        attrs = {'Id': ident, 'Type': rel_type, 'Target': target}
        if external:
            attrs['TargetMode'] = 'External'
        ET.SubElement(rels, '{%s}Relationship' % PR, attrs)
        self.parts['word/_rels/document.xml.rels'] = ET.tostring(rels, encoding='UTF-8', xml_declaration=True)
        return ident

    def roundtrip(self, partial=False):
        edited = self.folder / 'edited.docx'
        with ZipFile(edited, 'w') as z:
            for name, data in self.parts.items():
                z.writestr(name, ET.tostring(self.root, encoding='UTF-8', xml_declaration=True) if name == MAIN else data)
        self.out = self.folder / 'out.hwpx'
        args = ['roundtrip', edited, '--template', self.template, '-o', self.out, '--overwrite']
        if partial:
            args.append('--allow-partial')
        return self.invoke(*args)

    def published(self):
        code, result = self.roundtrip()
        self.assertEqual(code, 0, json.dumps(result, ensure_ascii=False)[:3000])
        self.assertTrue(result['ok'] and result['published'], result)
        self.assertEqual(result['unapplied'], [])
        self.assertEqual(result['formatting_not_applied'], [])
        self.assertTrue(result['verification']['ok'], result['verification'])
        self.assertEqual(result['verification']['issues'], [])
        self.assertEqual(result['conservation'], {'mismatches': 0, 'unexplained': 0})
        return result

    # -- reading the output HWPX
    def output(self):
        with ZipFile(self.out) as z:
            section = ET.fromstring(z.read(SECTION))
            header = ET.fromstring(z.read('Contents/header.xml'))
        return section, {c.get('id'): c for c in header.iter('{%s}charPr' % HH)}

    def output_cell(self, label):
        section, _ = self.output()
        outer = next(section.iter(hp('tbl')))
        for tr in outer.findall(hp('tr')):
            cells = tr.findall(hp('tc'))
            if ''.join(t.text or '' for t in cells[0].iter(hp('t'))) == label:
                return cells[1]
        raise AssertionError(label)

    @staticmethod
    def hwpx_own_text(p):
        return ''.join(t.text or '' for r in p.findall(hp('run')) for t in r.findall(hp('t')))

    def cell_paragraphs(self, label):
        sub = self.output_cell(label).find(hp('subList'))
        return [self.hwpx_own_text(p) for p in sub.findall(hp('p'))]

    def run_format(self, text):
        """charPr facts (resolved through header.xml) shared by every run of the paragraph holding `text`.

        Applied formatting splits runs, so a paragraph's text is spread over
        several runs: each one with text must carry the same facts.
        """
        section, chars = self.output()
        for p in section.iter(hp('p')):
            if text not in self.hwpx_own_text(p):
                continue
            facts = []
            for r in p.findall(hp('run')):
                if not ''.join(t.text or '' for t in r.findall(hp('t'))):
                    continue
                c = chars[r.get('charPrIDRef')]
                u = c.find('{%s}underline' % HH)
                facts.append({'bold': c.find('{%s}bold' % HH) is not None,
                              'italic': c.find('{%s}italic' % HH) is not None,
                              'color': c.get('textColor'), 'shade': c.get('shadeColor'),
                              'underline': u.get('type') if u is not None else None})
            self.assertTrue(facts and all(f == facts[0] for f in facts), (text, facts))
            return facts[0]
        raise AssertionError(text)

    # ------------------------------------------------------------------ Fix 1
    def test_bulk_replace_three_paragraphs_with_two(self):
        self.replace_cell('개요', [[('새 내용 하나', [])], [('새 내용 둘', [])]])
        result = self.published()
        self.assertEqual(self.cell_paragraphs('개요'), ['새 내용 하나', '새 내용 둘'])
        self.assertEqual(result['path'], 'aligned')

    def test_bulk_replace_with_more_paragraphs_inserts_the_rest(self):
        self.replace_cell('개요', [[('가',  [])], [('나', [])], [('다', [])], [('라', [])]])
        self.published()
        self.assertEqual(self.cell_paragraphs('개요'), ['가', '나', '다', '라'])

    def test_bulk_replace_deletes_a_nested_table_removed_with_the_selection(self):
        self.replace_cell('범위', [[('범위 새 글 하나', [])], [('범위 새 글 둘', [])]])
        self.published()
        self.assertEqual(self.cell_paragraphs('범위'), ['범위 새 글 하나', '범위 새 글 둘'])
        self.assertIsNone(next(self.output_cell('범위').iter(hp('tbl')), None))

    def test_bulk_replace_refuses_when_a_replaced_paragraph_holds_a_control(self):
        # The second paragraph holds a control in the template: writing plain text
        # over it would drop the control, so the selection is not applied.
        self.replace_cell('컨트롤', [[('새 하나', [])], [('새 둘', [])]])
        code, result = self.roundtrip()
        self.assertNotEqual(code, 0, result)
        self.assertFalse(result.get('published'), result)
        self.assertIn('ANCHOR_MISSING_OR_AMBIGUOUS', {u['reason'] for u in result['unapplied']})

    def test_bulk_replace_keeps_refusing_when_a_paragraph_holds_an_object(self):
        # The second paragraph holds text and a nested table in the template:
        # replacing it with plain text would drop the table, so nothing is applied.
        tc = self.content_cell('보호')
        anchored = [p for p in tc.findall(w('p'))]
        first = anchored[0]
        for p in anchored:
            tc.remove(p)
        tables = tc.findall(w('tbl'))
        for k, value in enumerate(('보호 새 하나', '보호 새 둘')):
            p = self.new_paragraph(first, [(value, [])])
            if k == 0:
                tc.insert(list(tc).index(tables[0]), p) if tables else tc.append(p)
            else:
                tc.append(p)
        code, result = self.roundtrip()
        self.assertNotEqual(code, 0, result)
        self.assertFalse(result.get('published'), result)
        self.assertIn('ANCHOR_MISSING_OR_AMBIGUOUS', json.dumps(result))

    # ------------------------------------------------------------------ Fix 2
    def test_typed_colour_over_anchored_text_is_applied(self):
        tc = self.content_cell('라벨')
        p = tc.find(w('p'))
        run = next(r for r in p.iter(w('r')) if r.find(w('t')) is not None)
        run.find(w('t')).text = '기관명 (주)예시'
        for extra in p.findall(w('r'))[1:]:
            if extra is not run:
                p.remove(extra)
        rpr = run.find(w('rPr'))
        if rpr is None:
            rpr = ET.SubElement(run, w('rPr')); run.insert(0, rpr)
        ET.SubElement(rpr, w('color')).set(w('val'), 'C00000')
        result = self.published()
        self.assertIn('colour', result['formatting_applied'])
        self.assertEqual(self.run_format('예시')['color'], '#C00000')

    def test_formatting_in_nested_cells_whose_bookmarks_word_dropped(self):
        tc = self.content_cell('범위')
        inner = tc.find(w('tbl'))
        cells = inner.findall('.//' + w('tc'))
        for cell, (value, extra) in zip(cells, (('중첩 빨강 굵게', [('b', None), ('color', 'C00000')]),
                                                ('중첩 형광', [('highlight', 'yellow')]))):
            old = cell.find(w('p'))
            cell.replace(old, self.new_paragraph(old, [(value, extra)]))
        result = self.published()
        self.assertEqual({'bold', 'colour', 'highlight'} - set(result['formatting_applied']), set())
        red = self.run_format('중첩 빨강 굵게')
        self.assertTrue(red['bold'])
        self.assertEqual(red['color'], '#C00000')
        self.assertEqual(self.run_format('중첩 형광')['shade'], '#FFFF00')

    def test_inserted_paragraph_keeps_its_bold(self):
        tc = self.content_cell('라벨')
        first = tc.find(w('p'))
        first.addnext(self.new_paragraph(first, [('(주)가나다', [('b', None)])]))
        result = self.published()
        self.assertIn('bold', result['formatting_applied'])
        self.assertEqual(self.cell_paragraphs('라벨'), ['기관명', '(주)가나다'])
        self.assertTrue(self.run_format('(주)가나다')['bold'])
        self.assertFalse(self.run_format('기관명')['bold'])

    def test_bulk_replaced_paragraphs_keep_typed_formatting(self):
        self.replace_cell('개요', [[('굵은 빨강', [('b', None), ('color', 'C00000')])],
                                   [('보통 글', [])],
                                   [('형광 추가', [('highlight', 'yellow')])]])
        self.published()
        self.assertTrue(self.run_format('굵은 빨강')['bold'])
        self.assertEqual(self.run_format('굵은 빨강')['color'], '#C00000')
        self.assertFalse(self.run_format('보통 글')['bold'])
        self.assertEqual(self.run_format('형광 추가')['shade'], '#FFFF00')

    def test_untouched_save_reports_no_formatting(self):
        code, result = self.roundtrip()
        self.assertEqual(code, 0, result)
        self.assertTrue(result['ok'], result)
        self.assertEqual(result.get('formatting_not_applied', []), [])
        self.assertNotIn('formatting_applied', result)
        self.assertNotIn('FORMATTING_CHANGE_NOT_APPLIED', json.dumps(result))

    # ------------------------------------------------------------------ Fix 3
    def test_comment_and_link_in_bulk_replaced_cell(self):
        comments = ('<w:comments xmlns:w="%s"><w:comment w:id="7" w:author="검토자" w:date="2026-01-02T03:04:00Z" '
                    'w:initials="R"><w:p><w:r><w:t>검토 의견: 확인 필요</w:t></w:r></w:p></w:comment></w:comments>' % W)
        self.add_part('word/comments.xml', comments,
                      'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
                      R + '/comments', 'comments.xml')
        link = self.add_part(None, '', '', R + '/hyperlink', 'https://example.com/spec', external=True)
        first, second = self.replace_cell('개요', [[('설비 보유 현황', [])], [('규격서: ', [])]])
        # The comment covers the first paragraph's text.
        first.insert(1 if first.find(w('pPr')) is not None else 0, ET.Element(w('commentRangeStart'), {w('id'): '7'}))
        first.append(ET.Element(w('commentRangeEnd'), {w('id'): '7'}))
        ref = ET.SubElement(first, w('r'))
        ET.SubElement(ref, w('commentReference'), {w('id'): '7'})
        # The link follows the typed text of the second paragraph.
        hyperlink = ET.SubElement(second, w('hyperlink'), {'{%s}id' % R: link})
        r = ET.SubElement(hyperlink, w('r'))
        ET.SubElement(r, w('t')).text = 'https://example.com/spec'
        self.published()
        cell = self.output_cell('개요')
        begins = {b.get('type'): b for b in cell.iter(hp('fieldBegin'))}
        self.assertIn('MEMO', begins)
        self.assertIn('HYPERLINK', begins)
        self.assertIn('검토 의견', ''.join(t.text or '' for t in begins['MEMO'].iter(hp('t'))))
        path = next(x for x in begins['HYPERLINK'].iter(hp('stringParam')) if x.get('name') == 'Path')
        self.assertEqual(path.text, 'https://example.com/spec')
        # Every field has its own id, and every end names its begin.
        section, _ = self.output()
        ids = [b.get('id') for b in section.iter(hp('fieldBegin'))]
        self.assertEqual(len(ids), len(set(ids)))
        self.assertEqual(sorted(e.get('beginIDRef') for e in section.iter(hp('fieldEnd'))), sorted(ids))
        self.assertEqual(self.cell_paragraphs('개요'), ['설비 보유 현황', '규격서: https://example.com/spec'])

    def add_comment(self, p, ident='7', body='의견 하나'):
        if 'word/comments.xml' not in self.parts:
            self.add_part('word/comments.xml',
                          '<w:comments xmlns:w="%s"><w:comment w:id="%s" w:author="A" w:date="2026-01-02T03:04:00Z">'
                          '<w:p><w:r><w:t>%s</w:t></w:r></w:p></w:comment></w:comments>' % (W, ident, body),
                          'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
                          R + '/comments', 'comments.xml')
        p.insert(1 if p.find(w('pPr')) is not None else 0, ET.Element(w('commentRangeStart'), {w('id'): ident}))
        p.append(ET.Element(w('commentRangeEnd'), {w('id'): ident}))
        ET.SubElement(ET.SubElement(p, w('r')), w('commentReference'), {w('id'): ident})

    def test_comment_reply_and_done_warnings_when_restoring_memos(self):
        first, second = self.replace_cell('개요', [[('항목 하나', [])], [('항목 둘', [])]])
        self.add_comment(first, '7')
        self.add_comment(second, '8')
        comments = ET.fromstring(self.parts['word/comments.xml'])
        comments.append(deepcopy(comments[0]))
        comments[1].set(w('id'), '8')
        comments[1].find('.//' + w('t')).text = '의견 둘'
        for comment, pid in zip(comments, ('00000001', '00000002')):
            comment.find(w('p')).set('{http://schemas.microsoft.com/office/word/2010/wordml}paraId', pid)
        self.parts['word/comments.xml'] = ET.tostring(comments)
        part = 'word/commentsExtended.xml'
        self.add_part(part, '', 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml',
                      'http://schemas.microsoft.com/office/2011/relationships/commentsExtended', 'commentsExtended.xml')
        for done, reply in (('0', False), ('1', False), ('on', False), ('0', True), ('true', True)):
            with self.subTest(done=done, reply=reply):
                parent = ' w15:paraIdParent="00000001"' if reply else ''
                self.parts[part] = (
                    '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">'
                    f'<w15:commentEx w15:paraId="00000001" w15:done="{done}"/>'
                    f'<w15:commentEx w15:paraId="00000002"{parent}/></w15:commentsEx>').encode()
                result = self.published()
                codes = [warning['code'] for warning in result['warnings']]
                self.assertEqual(codes.count('MEMO_DONE_STATE_NOT_APPLIED'), int(done != '0'))
                self.assertEqual(codes.count('MEMO_REPLY_THREAD_NOT_APPLIED'), int(reply))
                self.assertEqual(self.cell_paragraphs('개요'), ['항목 하나', '항목 둘'])
                memos = [b for b in self.output_cell('개요').iter(hp('fieldBegin')) if b.get('type') == 'MEMO']
                self.assertEqual([''.join(t.text or '' for t in b.iter(hp('t'))) for b in memos], ['의견 하나', '의견 둘'])

    def test_link_in_an_inserted_paragraph(self):
        link = self.add_part(None, '', '', R + '/hyperlink', 'https://example.com/spec', external=True)
        made = self.replace_cell('개요', [[('가', [])], [('나', [])], [('다', [])], [('규격: ', [])]])
        hyperlink = ET.SubElement(made[3], w('hyperlink'), {'{%s}id' % R: link})
        ET.SubElement(ET.SubElement(hyperlink, w('r')), w('t')).text = 'https://example.com/spec'
        self.published()
        self.assertEqual(self.cell_paragraphs('개요'), ['가', '나', '다', '규격: https://example.com/spec'])
        begin = next(b for b in self.output_cell('개요').iter(hp('fieldBegin')) if b.get('type') == 'HYPERLINK')
        path = next(x for x in begin.iter(hp('stringParam')) if x.get('name') == 'Path')
        self.assertEqual(path.text, 'https://example.com/spec')

    def test_comment_on_an_inserted_paragraph(self):
        tc = self.content_cell('라벨')
        first = tc.find(w('p'))
        added = self.new_paragraph(first, [('새 글', [])])
        first.addnext(added)
        self.add_comment(added)
        self.published()
        self.assertEqual(self.cell_paragraphs('라벨'), ['기관명', '새 글'])
        memo = next(b for b in self.output_cell('라벨').iter(hp('fieldBegin')) if b.get('type') == 'MEMO')
        self.assertIn('의견 하나', ''.join(t.text or '' for t in memo.iter(hp('t'))))

    def test_link_and_comment_in_one_paragraph_are_refused_not_dropped(self):
        link = self.add_part(None, '', '', R + '/hyperlink', 'https://example.com/spec', external=True)
        made = self.replace_cell('개요', [[('설비 ', [])], [('둘', [])]])
        hyperlink = ET.SubElement(made[0], w('hyperlink'), {'{%s}id' % R: link})
        ET.SubElement(ET.SubElement(hyperlink, w('r')), w('t')).text = 'https://example.com/spec'
        self.add_comment(made[0])
        code, result = self.roundtrip()
        self.assertNotEqual(code, 0, result)
        self.assertFalse(result.get('published'), result)
        reasons = {u['reason'] for u in result['unapplied']}
        self.assertTrue({'NOTE_NOT_APPLIED', 'FIELD_NOT_APPLIED'} <= reasons, reasons)


if __name__ == '__main__':
    unittest.main()
