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
        # The forward converter wraps each run of one field in its own w:hyperlink.
        links = list(main.iter(w('hyperlink')))
        self.assertEqual(''.join(text(x) for x in links), '굵은 링크')
        rels = self.parts['word/_rels/document.xml.rels']
        targets = {next(r.get('Target') for r in rels if r.get('Id') == x.get('{%s}id' % R)) for x in links}
        self.assertEqual(targets, {'https://example.com/a?b=1'})
        self.assertIn('앞 굵은 링크 뒤내부', text(main))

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


if __name__ == '__main__':
    unittest.main()
