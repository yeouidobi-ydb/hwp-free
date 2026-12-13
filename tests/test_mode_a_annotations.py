"""Reopen and mutate section-local annotation fields produced from Word."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree as ET

from test_mode_a_objects import COMMENTS_EX, forward, hp, synthetic_docx, text, w
from hwp_docx_ai.hwpx_writer import docx_to_hwpx
from hwp_docx_ai.verify_hwpx import verify_hwpx


def _run(value):
    return f'<w:r><w:t>{value}</w:t></w:r>'


def _begin(ident=0):
    return f'<w:commentRangeStart w:id="{ident}"/>'


def _end(ident=0):
    return f'<w:commentRangeEnd w:id="{ident}"/><w:r><w:commentReference w:id="{ident}"/></w:r>'


def _paragraph(content, section_break=False):
    ppr = '<w:pPr><w:sectPr/></w:pPr>' if section_break else ''
    return '<w:p>' + ppr + content + '</w:p>'


def _selected_comment_text(document):
    """Read the selected text from re-exported Word markers."""
    result, active = {}, set()
    for node in document.iter():
        ident = node.get(w('id'))
        if node.tag == w('commentRangeStart'):
            result[ident] = []
            active.add(ident)
        elif node.tag == w('commentRangeEnd'):
            active.remove(ident)
        elif node.tag == w('t'):
            for key in active:
                result[key].append(node.text or '')
    if active:
        raise AssertionError(f'Unclosed Word comment ranges: {active}')
    return [''.join(parts) for parts in result.values()]


class AnnotationTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.source = Path(folder.name) / 'source.docx'
        self.target = Path(folder.name) / 'output.hwpx'
        self.changed = Path(folder.name) / 'mutated.hwpx'

    def convert(self, body):
        synthetic_docx(self.source, body)
        report = docx_to_hwpx(self.source, self.target, overwrite=True)
        self.assertTrue(report['published'], report)
        self.assertTrue(report['verification']['ok'], report)
        return report

    def mutate(self, changes):
        """Edit section XML, leaving the ZIP package and its first entry valid."""
        with ZipFile(self.target) as current, ZipFile(self.changed, 'w') as mutated:
            roots = [ET.fromstring(current.read(filename)) for filename in sorted(current.namelist())
                     if filename.startswith('Contents/section') and filename.endswith('.xml')]
            changes(roots)
            for entry in current.infolist():
                if entry.filename.startswith('Contents/section') and entry.filename.endswith('.xml'):
                    index = int(entry.filename.removeprefix('Contents/section').removesuffix('.xml'))
                    data = ET.tostring(roots[index])
                else:
                    data = current.read(entry)
                mutated.writestr(entry, data)

    def check_reopened_memos(self, source, selected, authors, dates, bodies):
        parts = forward(source.read_bytes())
        main = parts['word/document.xml']
        self.assertEqual(_selected_comment_text(main), selected)
        refs = [ref.get(w('id')) for ref in main.iter(w('commentReference'))]
        comments = parts['word/comments.xml'].findall(w('comment'))
        self.assertEqual(refs, [c.get(w('id')) for c in comments])
        self.assertEqual([c.get(w('author')) for c in comments], authors)
        self.assertEqual([c.get(w('date')) for c in comments], dates)
        self.assertEqual([text(c) for c in comments], bodies)

    def test_reply_thread_warning_is_independent_of_anchor_and_done_state(self):
        extended = COMMENTS_EX.replace('w15:done="1"', 'w15:done="0"')
        for reply, anchored in ((False, True), (True, True), (True, False)):
            with self.subTest(reply=reply, anchored=anchored):
                body = _paragraph(_begin() + (_begin(1) if anchored else '') + _run('선택')
                                  + _end() + (_end(1) if anchored else ''))
                metadata = extended.replace('w15:paraId="00000002"',
                                            'w15:paraId="00000002" w15:paraIdParent="00000001"') if reply else extended
                with patch('test_mode_a_objects.COMMENTS_EX', metadata):
                    report = self.convert(body)
                warnings = report['warnings']
                threads = [(w['id'], w['reason']) for w in warnings if w.get('feature') == 'comment_reply']
                self.assertEqual(threads, [('1', 'MEMO_REPLY_THREAD_NOT_APPLIED')] if reply else [])
                self.assertEqual([w['id'] for w in warnings if w.get('feature') == 'comment'],
                                 [] if anchored else ['1'])
                self.assertNotIn('comment_done_state', [w.get('feature') for w in warnings])
                count = 2 if anchored else 1
                self.check_reopened_memos(self.target, ['선택'] * count, ['검토자', '다른 사람'][:count],
                                          ['2026-03-04T05:06:07Z', None][:count], ['첫 의견', '끝난 의견'][:count])

    def test_cross_section_comment_keeps_selected_text_and_metadata(self):
        for middle in ('가운데 구역', ''):
            with self.subTest(middle=middle):
                body = (_paragraph(_run('앞에 ') + _begin() + _run('첫 구역'), True)
                        + _paragraph(_run(middle) if middle else '', True)
                        + _paragraph(_run('마지막 구역') + _end() + _run(' 뒤에')))
                report = self.convert(body)
                wanted_text = ['첫 구역'] + ([middle] if middle else []) + ['마지막 구역']
                split = [w for w in report['warnings'] if w.get('feature') == 'comment_range_split']
                self.assertEqual([(w['id'], w['segments']) for w in split], [('0', len(wanted_text))])
                self.check_reopened_memos(self.target, wanted_text, ['검토자'] * len(wanted_text),
                                          ['2026-03-04T05:06:07Z'] * len(wanted_text), ['첫 의견'] * len(wanted_text))
                reopened = forward(self.target.read_bytes())['word/document.xml']
                self.assertEqual(text(reopened), '앞에 첫 구역' + middle + '마지막 구역 뒤에')
                with ZipFile(self.target) as archive:
                    expected_counts = [1, int(bool(middle)), 1]
                    for i, count in enumerate(expected_counts):
                        section = ET.fromstring(archive.read(f'Contents/section{i}.xml'))
                        self.assertEqual(len(list(section.iter(hp('fieldBegin')))), count)
                        self.assertEqual(len(list(section.iter(hp('fieldEnd')))), count)

    def test_independent_memos_can_reuse_a_field_id_in_the_next_section(self):
        body = (_paragraph(_begin() + _run('첫 선택') + _end(), True)
                + _paragraph(_begin(1) + _run('두 번째 선택') + _end(1)))
        report = self.convert(body)
        self.assertNotIn('comment_range_split', [w.get('feature') for w in report['warnings']])

        def reuse_field_id(roots):
            first = next(roots[0].iter(hp('fieldBegin'))).get('id')
            next(roots[1].iter(hp('fieldBegin'))).set('id', first)
            next(roots[1].iter(hp('fieldEnd'))).set('beginIDRef', first)

        self.mutate(reuse_field_id)
        check = verify_hwpx(self.changed, source_docx=self.source)
        self.assertTrue(check['ok'], check)
        self.check_reopened_memos(self.changed, ['첫 선택', '두 번째 선택'],
                                  ['검토자', '다른 사람'], ['2026-03-04T05:06:07Z', None],
                                  ['첫 의견', '끝난 의견'])

    def test_verification_rejects_end_reference_crossing_sections(self):
        body = (_paragraph(_begin() + _run('첫 선택') + _end(), True)
                + _paragraph(_run('다음 구역')))
        self.convert(body)

        def move_end(roots):
            end = next(roots[0].iter(hp('fieldEnd')))
            control = end.getparent()
            control.getparent().remove(control)
            list(roots[1].iter(hp('run')))[-1].append(control)

        self.mutate(move_end)
        check = verify_hwpx(self.changed, source_docx=self.source)
        self.assertFalse(check['checks']['source_docx_semantics'], check)
        self.assertIn('Unclosed HWPX annotation field in section', str(check['issues']))

    def test_unclosed_range_is_reopened_as_a_point_memo(self):
        report = self.convert(_paragraph(_begin() + _run('이후 글은 선택하지 않음')))
        self.assertIn('comment_range_point', [warning.get('feature') for warning in report['warnings']])
        self.check_reopened_memos(self.target, [''], ['검토자'], ['2026-03-04T05:06:07Z'], ['첫 의견'])

        self.convert(_paragraph(_begin() + _run('선택') + _end()))

        def drop_end(roots):
            end = next(roots[0].iter(hp('fieldEnd'))).getparent()
            end.getparent().remove(end)

        self.mutate(drop_end)
        check = verify_hwpx(self.changed, source_docx=self.source)
        self.assertFalse(check['checks']['source_docx_semantics'], check)
        self.check_reopened_memos(self.changed, [''], ['검토자'], ['2026-03-04T05:06:07Z'], ['첫 의견'])

    def test_verification_rejects_malformed_annotation_parameters(self):
        body = (_paragraph(_begin() + _run('검토 문구') + _end())
                + _paragraph('<w:hyperlink r:id="rLink">' + _run('링크') + '</w:hyperlink>'))
        self.convert(body)
        cases = (
            ('MEMO', 'Command', 'text', 'MEMO/bogus', 'memo command'),
            ('MEMO', 'MemoShapeIDRef', 'text', '65534', 'MemoShapeIDRef'),
            ('MEMO', 'Number', 'text', '-9', 'memo metadata'),
            ('HYPERLINK', 'Category', 'text', 'bogus', 'hyperlink destination'),
            ('HYPERLINK', 'Command', 'text', r'https\://example.com/a?b=1;extra;1;0;0;', 'hyperlink destination'),
            ('HYPERLINK', 'DocOpenType', 'name', 'Path', 'duplicate'),
            ('HYPERLINK', 'Prop', 'tag', hp('stringParam'), 'HYPERLINK parameter'),
            ('HYPERLINK', 'Prop', 'text', 'bogus', 'Prop parameter'),
        )
        for kind, name, key, value, message in cases:
            with self.subTest(field=kind, param=name, mutation=key):
                def alter(roots):
                    field = next(node for node in roots[0].iter(hp('fieldBegin')) if node.get('type') == kind)
                    param = next(node for node in field.find(hp('parameters')) if node.get('name') == name)
                    if key == 'name':
                        param.set(key, value)
                    else:
                        setattr(param, key, value)

                self.mutate(alter)
                check = verify_hwpx(self.changed, source_docx=self.source)
                self.assertFalse(check['checks']['source_docx_semantics'], check)
                self.assertIn(message, str(check['issues']))


def test_verify_hwpx_source_binds_links_and_memos_to_cell_ranges(tmp_path):
    from docx import Document
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from hwp_docx_ai.converter_hwpx import convert_to_docx
    from hwp_docx_ai.verifier import verify

    src, hwpx, baseline = (tmp_path / name for name in ('input.docx', 'template.hwpx', 'baseline.docx'))
    doc = Document()
    rid = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    for i, cell in enumerate(doc.add_table(1, 2).rows[0].cells):
        p = cell.paragraphs[0]
        doc.add_comment(p.add_run('대상'), text=('검토', '승인')[i], author=f'작성자{i}', initials=None)
        p.add_run('대상')
        url = 'https://example.org/한글?q=%2F#' + str(i)
        link = ET.SubElement(p._p, w('hyperlink'), {rid: p.part.relate_to(url, RT.HYPERLINK, is_external=True)})
        ET.SubElement(ET.SubElement(link, w('r')), w('t')).text = '주소'
    doc.save(src)
    assert docx_to_hwpx(src, hwpx)['published']
    convert_to_docx(hwpx, baseline)
    assert verify(baseline, hwpx)['ok']
    main, rels, comments = 'word/document.xml', 'word/_rels/document.xml.rels', 'word/comments.xml'
    with ZipFile(baseline) as z:
        parts = {name: z.read(name) for name in z.namelist()}
    for case in ('target', 'reserved', 'range', 'author', 'date', 'body', 'swap', 'reference', 'resave'):
        root, rel, notes = (ET.fromstring(parts[name]) for name in (main, rels, comments))
        a, b = [x for x in rel if x.get('Type') == RT.HYPERLINK]
        x, y = notes.findall(w('comment'))
        p = next(root.iter(w('tc'))).find(w('p'))
        if case == 'target':
            a.set('Target', b.get('Target'))
        elif case == 'reserved':
            a.set('Target', a.get('Target').replace('%2F', '/'))
        elif case == 'range':
            p.find(w('commentRangeEnd')).addnext(p.find(w('commentRangeStart')))
        elif case == 'reference':
            ref = next(p.iter(w('commentReference')))
            ref.set(w('id'), y.get(w('id')))
        elif case == 'author':
            x.set(w('author'), '다른 사람')
        elif case == 'date':
            x.set(w('date'), '2001-01-01T00:00:00Z')
        elif case == 'body':
            xtext, ytext = [next(c.iter(w('t'))) for c in (x, y)]
            assert xtext.text != ytext.text
            xtext.text, ytext.text = ytext.text, xtext.text
        elif case == 'swap':
            x.set(w('id'), y.get(w('id')))
            y.set(w('id'), p.find(w('commentRangeStart')).get(w('id')))
        else:
            notes.append(x)
            x.set(w('date'), x.get(w('date')).replace('Z', '+00:00'))
            old_id = x.get(w('id'))
            x.set(w('id'), '901')
            for node in root.iter(w('commentRangeStart'), w('commentRangeEnd'), w('commentReference')):
                if node.get(w('id')) == old_id:
                    node.set(w('id'), '901')
            link = p.find(w('hyperlink'))
            link.set(rid, 'renumbered')
            a.set('Id', 'renumbered')
            a.set('Target', a.get('Target').replace('%2F', '%2f'))
            next(link.iter(w('t'))).text = '주'
            tail = ET.Element(w('hyperlink'), {rid: 'renumbered'})
            ET.SubElement(ET.SubElement(tail, w('r')), w('t')).text = '소'
            link.addnext(tail)
        changed = tmp_path / (case + '.docx')
        with ZipFile(changed, 'w') as z:
            for key, value in parts.items():
                node = {main: root, rels: rel, comments: notes}.get(key)
                z.writestr(key, ET.tostring(node) if node is not None else value)
        report = verify(changed, hwpx)
        assert report['ok'] == (case == 'resave'), (case, report)
        if case != 'resave':
            check = 'hyperlink_ranges' if case in ('target', 'reserved') else 'memo_ranges_and_contents'
            assert not report['checks'][check] and any(i.get('check') == check for i in report['issues'])
