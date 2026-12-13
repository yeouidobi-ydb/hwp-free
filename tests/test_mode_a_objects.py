"""Stage F4, Mode A (docx-to-hwpx): links, memos, text boxes and charts behind rich_objects.

`read_docx(path)` keeps today's items (Mode A publication compares them); with
`rich_objects=True` the new items are written by `hwpx_writer._Writer`. Each
output is checked by `verify_hwpx` (package rules, no source comparison) and by
converting it forward to DOCX again.
"""
from __future__ import annotations

import sys
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as LX

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from hwp_docx_ai import hwpx_writer as HW  # noqa: E402
from hwp_docx_ai.docx_source import read_docx  # noqa: E402
from hwp_docx_ai.hwpx_rt_charts import chart_gate, verify_chart_references  # noqa: E402
from hwp_docx_ai.verify_hwpx import verify_hwpx  # noqa: E402

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
W15 = 'http://schemas.microsoft.com/office/word/2012/wordml'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
RICH_KINDS = {'link_start', 'link_end', 'memo_start', 'memo_end', 'textbox', 'chart'}


def w(name): return '{%s}%s' % (W, name)
def hp(name): return '{%s}%s' % (HP, name)


THEME = ('<a:theme xmlns:a="%s" name="t"><a:themeElements><a:clrScheme name="c">'
         '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
         '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
         '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
         '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
         '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
         '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
         '</a:clrScheme></a:themeElements></a:theme>' % A)
CHART = ('<c:chartSpace xmlns:c="%s" xmlns:a="%s" xmlns:r="%s"><c:chart><c:plotArea><c:layout/><c:lineChart>'
         '<c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>지표</c:v></c:tx>'
         '<c:spPr><a:ln><a:solidFill><a:schemeClr val="accent2"><a:lumMod val="60000"/><a:lumOff val="40000"/>'
         '</a:schemeClr></a:solidFill></a:ln></c:spPr><c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1분기</c:v>'
         '</c:pt><c:pt idx="1"><c:v>2분기</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="2"/>'
         '<c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser>'
         '<c:axId val="1"/><c:axId val="2"/></c:lineChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/>'
         '</c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/>'
         '<c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/>'
         '</c:valAx></c:plotArea></c:chart><c:externalData r:id="rId1"/></c:chartSpace>' % (C, A, R))
BODY = (
    # An external link over two differently formatted runs, and an internal one.
    '<w:p><w:r><w:t xml:space="preserve">앞 </w:t></w:r><w:hyperlink r:id="rLink"><w:r><w:rPr><w:b/></w:rPr>'
    '<w:t>굵은</w:t></w:r><w:r><w:t xml:space="preserve"> 링크</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> 뒤</w:t>'
    '</w:r><w:hyperlink w:anchor="target"><w:r><w:t>내부</w:t></w:r></w:hyperlink></w:p>'
    # A ranged comment and a comment with only a reference mark.
    '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>검토 대상</w:t></w:r><w:commentRangeEnd w:id="0"/>'
    '<w:r><w:commentReference w:id="0"/></w:r><w:r><w:t>점</w:t><w:commentReference w:id="1"/></w:r></w:p>'
    # A floating text box and an inline chart.
    '<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="3" '
    'behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
    '<wp:positionH relativeFrom="column"><wp:posOffset>-85090</wp:posOffset></wp:positionH>'
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>127000</wp:posOffset></wp:positionV>'
    '<wp:extent cx="1905000" cy="635000"/><wp:effectExtent l="0" t="0" r="19050" b="12700"/><wp:wrapNone/>'
    '<wp:docPr id="1" name="Text Box 1"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="%s"><wps:wsp>'
    '<wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="635000"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="6350"><a:solidFill><a:prstClr val="black"/>'
    '</a:solidFill></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>상자 안</w:t></w:r></w:p></w:txbxContent>'
    '</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
    '<w:r><w:drawing><wp:inline><wp:extent cx="3048000" cy="1524000"/><wp:docPr id="2" name="Chart 2"/>'
    '<a:graphic><a:graphicData uri="%s"><c:chart r:id="rChart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
    % (WPS, C))
COMMENTS = ('<w:comments xmlns:w="%s" xmlns:w14="%s"><w:comment w:id="0" w:author="검토자" w:date="2026-03-04T05:06:07Z">'
            '<w:p w14:paraId="00000001"><w:r><w:annotationRef/></w:r><w:r><w:t>첫 의견</w:t></w:r></w:p></w:comment>'
            '<w:comment w:id="1" w:author="다른 사람"><w:p w14:paraId="00000002"><w:r><w:t>끝난 의견</w:t></w:r></w:p>'
            '</w:comment></w:comments>' % (W, W14))
COMMENTS_EX = ('<w15:commentsEx xmlns:w15="%s"><w15:commentEx w15:paraId="00000001" w15:done="0"/>'
               '<w15:commentEx w15:paraId="00000002" w15:done="1"/></w15:commentsEx>' % W15)


def synthetic_docx(path, body=BODY):
    rels = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rLink" Type="%shyperlink" Target="https://example.com/a?b=1" TargetMode="External"/>'
            '<Relationship Id="rChart" Type="%schart" Target="charts/chart1.xml"/>'
            '<Relationship Id="rTheme" Type="%stheme" Target="theme/theme1.xml"/>'
            '<Relationship Id="rCom" Type="%scomments" Target="comments.xml"/>'
            '<Relationship Id="rComEx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" '
            'Target="commentsExtended.xml"/></Relationships>' % (REL, REL, REL, REL))
    document = ('<w:document xmlns:w="%s" xmlns:r="%s" xmlns:wp="%s" xmlns:a="%s" xmlns:c="%s" xmlns:wps="%s">'
                '<w:body>%s<w:sectPr/></w:body></w:document>' % (W, R, WP, A, C, WPS, body))
    with ZipFile(path, 'w') as z:
        z.writestr('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="r1" Type="%sofficeDocument" Target="word/document.xml"/></Relationships>' % REL)
        z.writestr('word/document.xml', document)
        z.writestr('word/_rels/document.xml.rels', rels)
        z.writestr('word/charts/chart1.xml', CHART)
        z.writestr('word/theme/theme1.xml', THEME)
        z.writestr('word/comments.xml', COMMENTS)
        z.writestr('word/commentsExtended.xml', COMMENTS_EX)


def kinds(document):
    found = []

    def blocks(items):
        for block in items:
            if block.get('kind') == 'p':
                for run in block.get('runs', []):
                    for item in run.get('items', []):
                        found.append(item.get('kind'))
                        if item.get('kind') == 'textbox':
                            blocks(item.get('blocks', []))
            elif block.get('kind') == 'tbl':
                for row in block.get('rows', []):
                    for cell in row.get('cells', []):
                        blocks(cell.get('blocks', []))
    for section in document['sections']:
        blocks(section['blocks'])
    return found


def forward(data):
    """{part: lxml root} of the DOCX the forward converter makes from HWPX bytes."""
    from hwp_docx_ai.converter_hwpx import Engine
    from hwp_docx_ai.hwpx_roundtrip import _part_bytes
    from hwp_docx_ai.hwpx_xml import Source
    from hwp_docx_ai.resource_guard import guarded_conversion

    @guarded_conversion
    def run():
        with ZipFile(BytesIO(data)) as archive:
            engine = Engine(Source(archive), True, True)
            engine.convert()
            names = set(engine.pkg.parts) | set(engine.pkg.trees)
            return {n: LX.fromstring(_part_bytes(engine.pkg, n)) for n in names
                    if n.endswith('.xml') or n.endswith('.rels')}
    return run()


def text(root):
    return ''.join(t.text or '' for t in root.iter(w('t')))


def build(path):
    writer = HW._Writer(read_docx(path, rich_objects=True))
    data = writer.build()
    with tempfile.TemporaryDirectory() as folder:
        out = Path(folder) / 'out.hwpx'
        out.write_bytes(data)
        report = verify_hwpx(out, allow_legacy_fixtures=False)
    return data, report, writer.warnings


class SyntheticTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.folder = tempfile.TemporaryDirectory()
        cls.path = Path(cls.folder.name) / 'objects.docx'
        synthetic_docx(cls.path)
        cls.data, cls.report, cls.warnings = build(cls.path)
        cls.parts = forward(cls.data)

    @classmethod
    def tearDownClass(cls):
        cls.folder.cleanup()

    def test_linked_textbox_notice_requires_a_continuation(self):
        drawing = '<w:drawing>' + BODY.split('<w:drawing>', 1)[1].split('</w:drawing>', 1)[0] + '</w:drawing>'
        first = drawing.replace('<wps:txbx>', '<wps:txbx id="1">')
        second = drawing.replace('id="1" name="Text Box 1"', 'id="2" name="Text Box 2"')
        before, rest = second.split('<wps:txbx>')
        after = rest.split('</wps:txbx>')[1]
        for linked in (True, False):
            with self.subTest(linked=linked):
                continuation = (before + '<wps:linkedTxbx id="1" seq="1"/>' + after
                                if linked else second.replace('상자 안', ''))
                body = '<w:p><w:r>' + first + continuation + '<w:t>x</w:t></w:r></w:p>'
                path = Path(self.folder.name) / 'boxes.docx'
                synthetic_docx(path, body)
                for rich in (True, False):
                    warnings = read_docx(path, rich_objects=rich, annotations=True)['diagnostics']
                    notices = [d for d in warnings if d.get('reason') == 'TEXTBOX_LINK_NOT_APPLIED']
                    self.assertEqual(len(notices), int(linked))
                    if linked:
                        self.assertEqual(notices[0]['feature'], 'linked_textbox')
                        self.assertTrue(any(d['kind'] == 'unsupported_word_object_skipped' for d in warnings))

    def test_default_reader_is_unchanged(self):
        plain = read_docx(self.path)
        self.assertFalse(RICH_KINDS & set(kinds(plain)))
        self.assertFalse({'comments', 'charts', 'theme', 'color_mapping'} & set(plain))
        features = [d.get('feature') for d in plain['diagnostics']]
        self.assertEqual(features.count('hyperlink'), 2)
        self.assertIn('commentRangeStart', features)
        self.assertIn('textbox_text_preserved', set().union(*plain['diagnostics']))
        rich = read_docx(self.path, rich_objects=True)
        found = kinds(rich)
        self.assertEqual([k for k in found if k in RICH_KINDS],
                         ['link_start', 'link_end', 'memo_start', 'memo_end', 'memo_start', 'memo_end',
                          'textbox', 'chart'])
        self.assertEqual(rich['comments']['1']['done'], True)
        self.assertEqual(rich['comments']['0']['author'], '검토자')
        self.assertIn('word/charts/chart1.xml', rich['charts'])
        # The internal anchor link stays a diagnostic.
        self.assertEqual([d.get('anchor') for d in rich['diagnostics'] if d.get('feature') == 'hyperlink'], ['target'])

    def test_package_verifies(self):
        self.assertTrue(self.report['ok'], self.report['issues'])
        with ZipFile(BytesIO(self.data)) as z:
            self.assertIn('Chart/chart1.xml', z.namelist())
            self.assertNotIn(b'Chart/', z.read('Contents/content.hpf'))
            self.assertEqual(verify_chart_references(z), [])
            section = LX.fromstring(z.read('Contents/section0.xml'))
        begins = list(section.iter(hp('fieldBegin')))
        self.assertEqual([b.get('type') for b in begins], ['HYPERLINK', 'MEMO', 'MEMO'])
        self.assertEqual(len({b.get('id') for b in begins}), 3)
        ends = [e.get('beginIDRef') for e in section.iter(hp('fieldEnd'))]
        self.assertEqual(sorted(ends), sorted(b.get('id') for b in begins))

    def test_link_converts_back_with_its_url_and_text(self):
        main = self.parts['word/document.xml']
        links = list(main.iter(w('hyperlink')))
        self.assertEqual([text(x) for x in links], ['굵은 링크'])
        self.assertGreaterEqual(len(links[0].findall(w('r'))), 2)
        rels = self.parts['word/_rels/document.xml.rels']
        targets = {next(r.get('Target') for r in rels if r.get('Id') == x.get('{%s}id' % R)) for x in links}
        self.assertEqual(targets, {'https://example.com/a?b=1'})
        self.assertIn('앞 굵은 링크 뒤내부', text(main))

    def test_adjacent_fields_with_same_url_keep_separate_mixed_script_links(self):
        path = Path(self.folder.name) / 'adjacent.docx'
        link = '<w:hyperlink r:id="rLink"><w:r><w:t>%s</w:t></w:r></w:hyperlink>'
        synthetic_docx(path, '<w:p>' + link % '시험 A1' + link % '시험 A1' + '</w:p>')
        data, _, _ = build(path)
        main = forward(data)['word/document.xml']
        links = list(main.iter(w('hyperlink')))
        self.assertEqual([text(x) for x in links], ['시험 A1', '시험 A1'])
        self.assertTrue(all(len(x.findall(w('r'))) > 1 for x in links))

    def test_memo_boundary_inside_a_link_is_not_moved_past_text(self):
        path = Path(self.folder.name) / 'marked.docx'
        synthetic_docx(path, '<w:p><w:hyperlink r:id="rLink">'
                       '<w:r><w:t>앞</w:t></w:r><w:commentRangeStart w:id="0"/>'
                       '<w:r><w:t>시험 A1</w:t></w:r><w:commentRangeEnd w:id="0"/>'
                       '<w:r><w:t>뒤</w:t></w:r></w:hyperlink>'
                       '<w:r><w:commentReference w:id="0"/></w:r></w:p>')
        data, _, _ = build(path)
        main = forward(data)['word/document.xml']
        tags = [w(name) for name in ('hyperlink', 'commentRangeStart', 'commentRangeEnd')]
        self.assertEqual([(LX.QName(x).localname, text(x)) for x in main.iter(*tags)],
                         [('hyperlink', '앞'), ('commentRangeStart', ''), ('hyperlink', '시험 A1'),
                          ('commentRangeEnd', ''), ('hyperlink', '뒤')])

    def test_older_split_link_anchors_still_require_an_exact_projection(self):
        from hwp_docx_ai.converter_hwpx import Engine
        from hwp_docx_ai.hwpx_roundtrip import _hash, embed_anchors, roundtrip
        from hwp_docx_ai.hwpx_xml import Source
        from hwp_docx_ai.source_fonts import add_to_package

        folder = Path(self.folder.name)
        template = folder / 'prior.hwpx'
        template.write_bytes(self.data)
        for legacy in (False, True):
            with self.subTest(legacy=legacy):
                docx, out = (folder / ('prior-%s.%s' % (legacy, ext)) for ext in ('docx', 'hwpx'))
                with ZipFile(template) as archive:
                    engine = Engine(Source(archive), True, True, legacy_split_links=legacy)
                    engine.convert()
                    self.assertEqual(engine.grouped_hyperlinks, not legacy)
                    add_to_package(engine)
                    embed_anchors(engine, _hash(self.data))
                    engine.pkg.save(docx)
                result = roundtrip(docx, template, out)
                self.assertTrue(result['ok'], result)
                self.assertEqual(out.read_bytes(), self.data)

    def test_memos_convert_back_and_done_is_reported(self):
        main = self.parts['word/document.xml']
        self.assertEqual(len(list(main.iter(w('commentRangeStart')))), 2)
        self.assertEqual(len(list(main.iter(w('commentReference')))), 2)
        comments = self.parts['word/comments.xml']
        self.assertEqual([c.get(w('author')) for c in comments.findall(w('comment'))], ['검토자', '다른 사람'])
        self.assertEqual([text(c) for c in comments.findall(w('comment'))], ['첫 의견', '끝난 의견'])
        done = [x for x in self.warnings if x.get('reason') == 'MEMO_DONE_STATE_NOT_APPLIED']
        self.assertEqual([x['id'] for x in done], ['1'])

    def test_textbox_and_chart_convert_back(self):
        main = self.parts['word/document.xml']
        boxes = list(main.iter(w('txbxContent')))
        self.assertEqual([text(b) for b in boxes], ['상자 안'])
        self.assertEqual(len(list(main.iter('{%s}chart' % C))), 1)
        with ZipFile(BytesIO(self.data)) as z:
            chart = z.read('Chart/chart1.xml')
        self.assertNotIn(b'schemeClr', chart)
        self.assertNotIn(b'externalData', chart)
        self.assertEqual(chart_gate(CHART.encode(), chart), [])
        self.assertFalse([x for x in self.warnings if x.get('feature') in ('textbox', 'chart', 'floating_textbox_layout')])

    def test_failures_degrade_with_diagnostics(self):
        broken = BODY.replace('rChart', 'rMissing').replace('https://example.com', 'javascript:alert(1)')
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'broken.docx'
            synthetic_docx(path, broken)
            rels = (ZipFile(path).read('word/_rels/document.xml.rels').decode()
                    .replace('https://example.com/a?b=1', 'javascript:alert(1)'))
            parts = {n: ZipFile(path).read(n) for n in ZipFile(path).namelist()}
            parts['word/_rels/document.xml.rels'] = rels.encode()
            with ZipFile(path, 'w') as z:
                for name, data in parts.items():
                    z.writestr(name, data)
            data, report, warnings = build(path)
        self.assertTrue(report['ok'], report['issues'])
        features = {x.get('feature') for x in warnings}
        self.assertIn('hyperlink', features)
        with ZipFile(BytesIO(data)) as z:
            self.assertNotIn('Chart/chart1.xml', z.namelist())
            section = z.read('Contents/section0.xml').decode('utf-8')
        self.assertIn('굵은', section)


class PublishedAnnotationTests(unittest.TestCase):
    def test_publication_and_semantic_verification(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'objects.docx'
            target = path.with_suffix('.hwpx')
            synthetic_docx(path)
            report = HW.docx_to_hwpx(path, target)
            self.assertTrue(report['published'], report)
            annotations = [w for w in report['warnings'] if w['feature'].startswith(('comment', 'hyperlink'))]
            self.assertEqual([w['feature'] for w in annotations], ['hyperlink', 'comment_done_state'])
            self.assertEqual(annotations[0]['anchor'], 'target')
            parts = forward(target.read_bytes())
            self.assertEqual(''.join(text(x) for x in parts['word/document.xml'].iter(w('hyperlink'))), '굵은 링크')
            self.assertEqual([text(x) for x in parts['word/comments.xml']], ['첫 의견', '끝난 의견'])

            with ZipFile(target) as z:
                original = z.read('Contents/section0.xml')
                for mutation in ('link', 'memo body', 'memo end'):
                    with self.subTest(mutation=mutation):
                        section = LX.fromstring(original)
                        field = next(e for e in section.iter(hp('fieldBegin')) if e.get('type') == 'MEMO')
                        if mutation == 'link':
                            for p in section.iter(hp('stringParam')):
                                if p.get('name') in ('Command', 'Path') and 'example.com' in (p.text or ''):
                                    p.text = p.text.replace('example.com', 'example.org')
                        elif mutation == 'memo body':
                            next(t for t in field.iter(hp('t')) if t.text).text = '다른 의견'
                        else:
                            end = next(e for e in section.iter(hp('fieldEnd')) if e.get('beginIDRef') == field.get('id'))
                            ctrl = end.getparent()
                            run = ctrl.getparent()
                            para = run.getparent()
                            run.remove(ctrl)
                            para[-1].append(ctrl)
                        altered = target.with_name('altered.hwpx')
                        with ZipFile(altered, 'w') as out:
                            for entry in z.infolist():
                                data = LX.tostring(section) if entry.filename == 'Contents/section0.xml' else z.read(entry)
                                out.writestr(entry, data)
                        verification = verify_hwpx(altered, source_docx=path)
                        self.assertFalse(verification['checks']['source_docx_semantics'], verification)

    def test_malformed_comment_falls_back_with_diagnostic(self):
        body = ('<w:p><w:commentRangeStart w:id="99"/><w:r><w:t>기존 문장</w:t></w:r>'
                '<w:commentRangeEnd w:id="99"/><w:r><w:commentReference w:id="99"/></w:r></w:p>')
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'objects.docx'
            target = path.with_suffix('.hwpx')
            synthetic_docx(path, body)
            report = HW.docx_to_hwpx(path, target)
            self.assertTrue(report['published'], report)
            self.assertIn('99', [d.get('id') for d in report['warnings'] if d.get('feature') == 'comment'])
            self.assertEqual(text(forward(target.read_bytes())['word/document.xml']), '기존 문장')

    def test_word_hyperlink_field_encodings_keep_targets_and_displays(self):
        body = (
            '<w:p><w:r><w:t>앞</w:t></w:r>'
            '<w:fldSimple w:instr=\' HYPERLINK "https://example.com/목 록" \\l "요약" \\o "설명" \'> '
            '<w:r><w:t>목록</w:t></w:r></w:fldSimple>'
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText> HYPER</w:instrText></w:r>'
            '<w:r><w:instrText>LINK "https://example.com/complex?q=1;2"</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            '<w:r><w:rPr><w:b/></w:rPr><w:t>복합</w:t></w:r>'
            '<w:r><w:t> 링크</w:t><w:fldChar w:fldCharType="end"/><w:t>뒤</w:t></w:r>'
            '<w:hyperlink r:id="rLink" w:anchor="section"><w:r><w:t>웹 주소 조각</w:t></w:r></w:hyperlink></w:p>'
        )
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'encoded.docx'
            target = path.with_suffix('.hwpx')
            synthetic_docx(path, body)
            report = HW.docx_to_hwpx(path, target)
            self.assertTrue(report['published'], report)
            document = forward(target.read_bytes())['word/document.xml']
            self.assertEqual(text(document), '앞목록복합 링크뒤웹 주소 조각')
            self.assertEqual(''.join(text(link) for link in document.iter(w('hyperlink'))), '목록복합 링크웹 주소 조각')
            with ZipFile(target) as archive:
                section = LX.fromstring(archive.read('Contents/section0.xml'))
            self.assertEqual([p.text for p in section.iter(hp('stringParam')) if p.get('name') == 'Path'], [
                'https://example.com/%EB%AA%A9%20%EB%A1%9D#%EC%9A%94%EC%95%BD',
                'https://example.com/complex?q=1;2', 'https://example.com/a?b=1#section',
            ])

    def test_unsupported_nested_and_unfinished_hyperlink_fields_keep_only_visible_text(self):
        begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        sep = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        body = (
            '<w:p><w:fldSimple w:instr=\'HYPERLINK \\l "topic"\'><w:r><w:t>문서 내부</w:t></w:r></w:fldSimple>'
            '<w:fldSimple w:instr=\'HYPERLINK "javascript:unsafe"\'><w:r><w:t>지원하지 않는 주소</w:t></w:r></w:fldSimple>'
            '<w:fldSimple w:instr=\'HYPERLINK "https://[bad"\'><w:r><w:t>잘못된 주소</w:t></w:r></w:fldSimple></w:p>'
            f'<w:p>{begin}<w:r><w:instrText>HYPERLINK "https://example.com/outer"</w:instrText></w:r>{sep}'
            f'<w:r><w:t>바깥</w:t></w:r>{begin}'
            f'<w:r><w:instrText>HYPERLINK "https://example.com/nested"</w:instrText></w:r>{sep}'
            f'<w:r><w:t>안쪽</w:t></w:r>{end}<w:r><w:t>끝</w:t></w:r>{end}</w:p>'
            f'<w:p>{begin}<w:r><w:instrText>HYPERLINK "https://example.com/unfinished"</w:instrText></w:r>{sep}'
            '<w:r><w:t>끝나지 않은 링크 표시</w:t></w:r></w:p>'
        )
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'unsupported.docx'
            target = path.with_suffix('.hwpx')
            synthetic_docx(path, body)
            report = HW.docx_to_hwpx(path, target)
            self.assertTrue(report['published'], report)
            features = [w['feature'] for w in report['warnings']]
            self.assertEqual(features.count('field'), 4)
            self.assertIn('unclosed_field', features)
            document = forward(target.read_bytes())['word/document.xml']
            self.assertEqual(text(document), '문서 내부지원하지 않는 주소잘못된 주소바깥안쪽끝끝나지 않은 링크 표시')
            self.assertEqual(''.join(text(link) for link in document.iter(w('hyperlink'))), '바깥안쪽끝')
            with ZipFile(target) as archive:
                section = LX.fromstring(archive.read('Contents/section0.xml'))
            self.assertEqual([p.text for p in section.iter(hp('stringParam')) if p.get('name') == 'Path'],
                             ['https://example.com/outer'])

    def test_equation_fallback_keeps_grouping_and_operator_text(self):
        ns = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
        body = (
            f'<w:p xmlns:m="{ns}"><w:r><w:t>점수=</w:t></w:r><m:oMath>'
            '<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e>'
            '<m:r><m:t>2×</m:t></m:r>'
            '<m:f><m:num><m:r><m:t>사업예산-입찰가격</m:t></m:r></m:num>'
            '<m:den><m:r><m:t>사업예산-60%</m:t></m:r></m:den></m:f>'
            '</m:e></m:d></m:oMath></w:p>'
            f'<w:p xmlns:m="{ns}"><m:oMath><m:nary><m:naryPr><m:chr m:val="∑"/>'
            '</m:naryPr><m:sub/><m:sup/><m:e/></m:nary></m:oMath></w:p>'
        )
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'equation.docx'
            target = path.with_suffix('.hwpx')
            synthetic_docx(path, body)
            report = HW.docx_to_hwpx(path, target)
            self.assertTrue(report['published'], report)
            self.assertEqual([x['fallback'] for x in report['warnings'] if x['feature'] == 'oMath'],
                             ['linear_equation_text'] * 2)
            main = forward(target.read_bytes())['word/document.xml']
            self.assertEqual([text(p) for p in main.iter(w('p'))], ['점수=[2×(사업예산-입찰가격)/(사업예산-60%)]', '∑'])


if __name__ == '__main__':
    unittest.main()
