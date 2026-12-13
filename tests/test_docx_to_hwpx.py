"""Exercise both reverse CLI paths on independent OPC and HWPX fixtures without Word."""
from __future__ import annotations

import base64
from contextlib import redirect_stdout
from copy import deepcopy
from io import StringIO
import json
from pathlib import Path
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.cli import main
from hwp_docx_ai.hwpx_roundtrip import ITEM
from hwp_docx_ai.hwpx_package import HWPXPackage, minimal_section, publish_hwpx, qn
from hwp_docx_ai.verify_hwpx import verify_hwpx
from lxml import etree as LX

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
MAIN = 'word/document.xml'
SECTION = 'Contents/section0.xml'
HEAD = 'Contents/header.xml'
PNG = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYmYBAAAUAAqXSqNPAAAAAElFTkSuQmCC')
NS = {'w': W, **{n: qn(n, '')[1:-1] for n in ('hp', 'hh', 'hc')}}


def assert_sdk_clean(case, sdk):
    # The Open XML SDK check is skipped when sdk/DocumentFormat.OpenXml.dll is not installed.
    if not sdk.get('skipped'):
        case.assertEqual(sdk['errors'], 0)


def w(name):
    return f'{{{W}}}{name}'


def xmlpart(path, name):
    with ZipFile(path) as z:
        return ET.fromstring(z.read(name))


def rewrite(path, dest, edit, part=MAIN):
    with ZipFile(path) as before, ZipFile(dest, 'w') as after:
        for entry in before.infolist():
            data = before.read(entry)
            if entry.filename == part:
                root = LX.fromstring(data)
                edit(root)
                data = LX.tostring(root, encoding='utf-8', xml_declaration=True)
            after.writestr(entry, data)


def relationships(entries):
    root = ET.Element('Relationships', xmlns=P)
    for ident, kind, target in entries:
        ET.SubElement(root, 'Relationship', Id=ident, Type=R + '/' + kind, Target=target)
    return ET.tostring(root)


def source_docx(path):
    """Fixture with explicit geometry, named style inheritance and instance numbering."""
    def para(text):
        return f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p>'

    def cell(contents, props=''):
        return f'<w:tc><w:tcPr>{props}</w:tcPr>{contents}</w:tc>'

    nested = ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr>'
              + cell(para('안쪽 표')) + '</w:tr></w:tbl>')
    merge = '<w:gridSpan w:val="2"/>'
    first_row = (cell(para('병합 셀'), merge + '<w:vMerge w:val="restart"/><w:shd w:val="clear" w:fill="EEEEEE"/>')
                 + cell(para('오른쪽')))
    second_row = cell('<w:p/>', merge + '<w:vMerge/>') + cell(para('바깥 표') + nested + '<w:p/>')
    table = ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1400"/><w:gridCol w:w="1600"/>'
             '<w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="400"/>'
             '<w:tblHeader/></w:trPr>' + first_row + '</w:tr><w:tr>' + second_row + '</w:tr></w:tbl>')
    rels = [('s', 'styles', 'styles.xml'), ('n', 'numbering', 'numbering.xml'), ('h', 'header', 'header1.xml'),
            ('f', 'footer', 'footer1.xml'), ('fn', 'footnotes', 'footnotes.xml'),
            ('en', 'endnotes', 'endnotes.xml'), ('picture', 'image', 'media/one.png')]
    drawing = """<w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>
      <wp:docPr id="1" name="Image"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
      <pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="one.png"/><pic:cNvPicPr/></pic:nvPicPr>
      <pic:blipFill><a:blip r:embed="picture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
      <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"""
    body = f"""<w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr><w:r><w:rPr><w:i/></w:rPr>
      <w:t>투자 검토</w:t><w:tab/><w:t>탭</w:t><w:br/><w:t>새 줄</w:t></w:r></w:p>
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr></w:pPr>
      <w:r><w:t>목록</w:t></w:r></w:p>{table}<w:p><w:r>{drawing}</w:r>
      <w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="2"/></w:r></w:p>
      <w:sectPr><w:headerReference w:type="default" r:id="h"/><w:footerReference w:type="default" r:id="f"/>
      <w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1200" w:left="900"
      w:right="1000" w:header="600" w:footer="400" w:gutter="0"/><w:cols w:num="1"/></w:sectPr>"""
    parts = {
        'document': ('document', '<w:body>' + body + '</w:body>', 'document.main'),
        'header1': ('hdr', para('머리말'), 'header'),
        'footer1': ('ftr', para('꼬리말') + '<w:p><w:fldSimple w:instr=" PAGE "/></w:p>', 'footer'),
        'footnotes': ('footnotes', '<w:footnote w:id="1">' + para('각주 본문') + '</w:footnote>', 'footnotes'),
        'endnotes': ('endnotes', '<w:endnote w:id="2">' + para('미주 본문') + '</w:endnote>', 'endnotes'),
        'styles': ('styles', """<w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/>
          <w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="바탕"/><w:b/><w:color w:val="123456"/>
          <w:sz w:val="26"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Body">
          <w:name w:val="본문"/><w:basedOn w:val="Base"/><w:pPr><w:spacing w:line="276"
          w:lineRule="auto"/><w:jc w:val="center"/></w:pPr></w:style>""", 'styles'),
        'numbering': ('numbering', """<w:abstractNum w:abstractNumId="3"><w:lvl w:ilvl="0"><w:start w:val="1"/>
          <w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="7">
          <w:abstractNumId w:val="3"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/>
          </w:lvlOverride></w:num>""", 'numbering')
    }
    types = ET.Element('Types', xmlns=CT)
    for ext, mime in [('rels', 'application/vnd.openxmlformats-package.relationships+xml'), ('png', 'image/png'),
                      ('xml', 'application/xml')]:
        ET.SubElement(types, 'Default', Extension=ext, ContentType=mime)
    with ZipFile(path, 'w', ZIP_DEFLATED) as z:
        z.writestr('_rels/.rels', relationships([('main', 'officeDocument', MAIN)]))
        z.writestr('word/_rels/document.xml.rels', relationships(rels))
        z.writestr('word/media/one.png', PNG)
        for name, (tag, payload, subtype) in parts.items():
            part = f'word/{name}.xml'
            ET.SubElement(types, 'Override', PartName='/' + part, ContentType=(
                'application/vnd.openxmlformats-officedocument.wordprocessingml.' + subtype + '+xml'))
            z.writestr(part, f'<w:{tag} xmlns:w="{W}" xmlns:r="{R}" '
                       'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
                       'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                       'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                       + payload + f'</w:{tag}>')
        z.writestr('[Content_Types].xml', ET.tostring(types))


def template_hwpx(path):
    section = ET.fromstring(minimal_section())
    section.find('.//hp:t', NS).text = '검토 대상'
    def paragraph(parent, value, ident):
        p = ET.SubElement(parent, qn('hp', 'p'), id=str(ident), paraPrIDRef='0', styleIDRef='0')
        r = ET.SubElement(p, qn('hp', 'run'), charPrIDRef='0')
        ET.SubElement(r, qn('hp', 't')).text = value
        return r

    paragraph(section, '☐ 승인', 1)
    host = paragraph(section, None, 2)
    tbl = ET.SubElement(host, qn('hp', 'tbl'), rowCnt='2', colCnt='1', borderFillIDRef='1')
    ET.SubElement(tbl, qn('hp', 'sz'), width='10000', height='4000')
    for idx, value in enumerate(('항목', '원래 행')):
        row = ET.SubElement(tbl, qn('hp', 'tr'))
        cell = ET.SubElement(row, qn('hp', 'tc'), borderFillIDRef='1')
        sub = ET.SubElement(cell, qn('hp', 'subList'))
        paragraph(sub, value, idx + 3)
        ET.SubElement(cell, qn('hp', 'cellAddr'), colAddr='0', rowAddr=str(idx))
        ET.SubElement(cell, qn('hp', 'cellSpan'), colSpan='1', rowSpan='1')
        ET.SubElement(cell, qn('hp', 'cellSz'), width='10000', height='2000')
    paragraph(section, '마지막 문단', 5)
    pkg = HWPXPackage()
    pkg.register_section(section, index=0)
    pkg.publish(path, verify=verify_hwpx)


class ConversionTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory(prefix='docx2hwpx_')
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)

    def invoke(self, *args, exit_code=0):
        stdout = StringIO()
        with redirect_stdout(stdout):
            code = main([str(x) for x in args] + ['--json'])
        self.assertEqual(code, exit_code, stdout.getvalue())
        return json.loads(stdout.getvalue())

    def prepare(self):
        template, edited = self.dir / 'template.hwpx', self.dir / 'editable.docx'
        template_hwpx(template)
        self.invoke('convert', template, '--roundtrip-anchors', '-o', edited)
        return template, edited

    def test_mode_a_line_spacing_with_different_fonts_and_fixed_rule(self):
        original, source, result, forward = (self.dir / n for n in
            ('original.docx', 'spacing.docx', 'spacing.hwpx', 'spacing-forward.docx'))
        source_docx(original)
        def edit(root):
            paragraphs = list(root.iter(w('p')))
            for p, line, rule, face in zip(paragraphs[:3], (185, 160, 260),
                                            ('auto', 'auto', 'exact'), ('Arial', '바탕', 'Arial')):
                props = p.find(w('pPr'))
                if props is None:
                    props = LX.Element(w('pPr')); p.insert(0, props)
                spacing = props.find(w('spacing'))
                if spacing is None: spacing = LX.SubElement(props, w('spacing'))
                spacing.set(w('line'), str(line)); spacing.set(w('lineRule'), rule)
                run = p.find(w('r'))
                rpr = run.find(w('rPr'))
                if rpr is None:
                    rpr = LX.Element(w('rPr')); run.insert(0, rpr)
                fonts = rpr.find(w('rFonts'))
                if fonts is None: fonts = LX.Element(w('rFonts')); rpr.insert(0, fonts)
                for slot in ('ascii', 'hAnsi', 'eastAsia'): fonts.set(w(slot), face)
        rewrite(original, source, edit)
        self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        self.invoke('convert', result, '-o', forward)
        paras = list(xmlpart(forward, MAIN).iter(w('p')))
        for label, expected, rule in zip(('투자 검토', '목록', '병합 셀'), (185, 160, 260), ('auto', 'auto', 'atLeast')):
            paragraph = next(p for p in paras if label in ''.join(t.text or '' for t in p.findall('w:r/w:t', NS)))
            spacing = paragraph.find('w:pPr/w:spacing', NS)
            self.assertEqual(spacing.get(w('lineRule')), rule)
            self.assertLessEqual(abs(int(spacing.get(w('line'))) - expected), 2)
        # The forward reader currently relaxes exact spacing inside table cells;
        # the writer must still encode the DOCX fixed value without calibration.
        self.assertIsNotNone(xmlpart(result, HEAD).find(".//hh:lineSpacing[@type='FIXED'][@value='1300']", NS))

    def test_mode_a_forward_and_semantic_parity(self):
        source, result, forward = (self.dir / n for n in ('source.docx', 'out.hwpx', 'forward.docx'))
        source_docx(source)
        self.invoke('docx-to-hwpx', source, '-o', result)
        check = self.invoke('verify-hwpx', result, '--source-docx', source)
        self.assertTrue(check['ok'], check)
        body, header = xmlpart(result, SECTION), xmlpart(result, HEAD)
        margin = body.find('hp:p/hp:run/hp:secPr/hp:pagePr/hp:margin', NS)
        self.assertEqual([margin.get(k) for k in ('top', 'header', 'bottom', 'footer')],
                         ['3000', '4200', '2000', '4000'])
        self.assertEqual(len(body.findall('.//hp:tbl', NS)), 2)
        self.assertEqual(len(body.findall('.//hp:tbl/hp:tr/hp:tc', NS)), 4)
        owner = body.find('.//hp:tbl/hp:tr/hp:tc', NS)
        self.assertEqual(owner.find('hp:cellSpan', NS).attrib, {'colSpan': '2', 'rowSpan': '2'})
        self.assertEqual(owner.find('hp:cellSz', NS).get('width'), '15000')
        self.assertIsNotNone(body.find('.//hp:pic/hc:img', NS))
        self.assertIsNotNone(header.find(".//hh:font[@face='바탕']", NS))
        run = next(n for n in body.iter(qn('hp', 'run')) if any(t.text == '투자 검토' or
                   (t.text or '').startswith('투자 검토') for t in n.findall('hp:t', NS)))
        style = header.find(f".//hh:charPr[@id='{run.get('charPrIDRef')}']", NS)
        self.assertEqual(style.get('height'), '1300')
        self.assertEqual(style.get('textColor').upper(), '#123456')
        for tag in ('bold', 'italic'):
            self.assertIsNotNone(style.find('hh:' + tag, NS))
        self.assertIsNotNone(header.find(".//hh:lineSpacing[@type='PERCENT'][@value='115']", NS))
        number = header.find(".//hh:numbering/hh:paraHead[@level='1']", NS)
        self.assertEqual((number.get('start'), number.text), ('4', '^1.'))
        with ZipFile(result) as z:
            self.assertEqual([z.read(p) for p in z.namelist() if p.startswith('BinData/')], [PNG])
        verified = self.invoke('convert', result, '-o', forward, '--verify')['verification']
        assert_sdk_clean(self, verified['open_xml_sdk'])
        with ZipFile(forward) as z:
            for pattern, label in [('header', '머리말'), ('footer', '꼬리말'),
                                   ('footnotes', '각주 본문'), ('endnotes', '미주 본문')]:
                parts = [p for p in z.namelist() if p.startswith('word/' + pattern) and p.endswith('.xml')]
                self.assertTrue(any(label in ''.join(ET.fromstring(z.read(p)).itertext()) for p in parts), pattern)
        doc = xmlpart(forward, MAIN)
        self.assertEqual(''.join(x.text or '' for x in doc.iter(w('t'))),
                         '투자 검토탭새 줄목록병합 셀오른쪽바깥 표안쪽 표')
        self.assertEqual(len(doc.findall('.//w:r/w:tab', NS)), 1)
        self.assertEqual(len(list(doc.iter(w('br')))), 1)
        self.assertEqual(len(list(doc.iter(w('tbl')))), 2)
        # A different DOCX with identical table counts still fails text parity.
        different = self.dir / 'different.docx'
        rewrite(source, different, lambda root: setattr(next(root.iter(w('t'))), 'text', '바뀐 내용'))
        self.assertFalse(self.invoke('verify-hwpx', result, '--source-docx', different, exit_code=1)['ok'])

    def test_mode_b_unchanged_is_byte_identical(self):
        template, edited = self.prepare()
        out = self.dir / 'clone.hwpx'
        self.invoke('roundtrip', edited, '--template', template, '-o', out, '--verify')
        self.assertEqual(template.read_bytes(), out.read_bytes())
        self.assertTrue(verify_hwpx(out)['ok'])
        with ZipFile(edited) as z:
            self.assertTrue(any(k.startswith('customXml/') and k.endswith('.xml') for k in z.namelist()))
        anchors = [b.get(w('name'), '') for b in xmlpart(edited, MAIN).iter(w('bookmarkStart'))]
        self.assertTrue(any(name.startswith('Db') for name in anchors))

    def test_editable_docx_save_and_edit_through_library(self):
        from docx import Document
        template, edited = self.prepare()
        document = Document(edited)
        saved, result = self.dir / 'saved.docx', self.dir / 'saved.hwpx'
        document.save(saved)
        self.invoke('roundtrip', saved, '--template', template, '-o', result)
        self.assertEqual(result.read_bytes(), template.read_bytes())
        run = next(r for p in document.paragraphs for r in p.runs if '대상' in r.text)
        run.text = run.text.replace('대상', '완료')
        document.save(saved)
        self.invoke('roundtrip', saved, '--template', template, '-o', result, '--overwrite')
        self.assertIn('검토 완료', ''.join(xmlpart(result, SECTION).itertext()))

    def test_wrong_template_and_missing_manifest(self):
        template, edited = self.prepare()
        other, result = self.dir / 'other.hwpx', self.dir / 'result.hwpx'
        rewrite(template, other, lambda root: setattr(root.find('.//hp:t', NS), 'text', '별도 양식'), part=SECTION)
        mismatch = self.invoke('roundtrip', edited, '--template', other, '-o', result, exit_code=1)
        self.assertIn('TEMPLATE_MISMATCH', json.dumps(mismatch))
        plain = self.dir / 'unanchored.docx'
        self.invoke('convert', template, '-o', plain)
        denied = self.invoke('roundtrip', plain, '--template', template, '-o', result, '--allow-partial', exit_code=1)
        self.assertIs(denied['published'], False)
        self.assertFalse(result.exists())

    def test_first_page_visibility_inheritance_and_semantic_guard(self):
        original, source, result, forward = (self.dir / n for n in ('base.docx', 'sections.docx', 'sections.hwpx', 'forward.docx'))
        source_docx(original)
        def sections(root):
            body = root.find(w('body'))
            final = body.find(w('sectPr'))
            first = deepcopy(final)
            para = body.find(w('p'))
            para.find(w('pPr')).append(first)
            for ref in list(final):
                if ref.tag in (w('headerReference'), w('footerReference')):
                    final.remove(ref)
            LX.SubElement(final, w('titlePg'))
        rewrite(original, source, sections)
        self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        first, second = (xmlpart(result, 'Contents/section%d.xml' % i) for i in range(2))
        visibility = second.find('.//hp:visibility', NS)
        self.assertEqual((visibility.get('hideFirstHeader'), visibility.get('hideFirstFooter')), ('1', '1'))
        for tag, text in [('header', '머리말'), ('footer', '꼬리말')]:
            self.assertIn(text, ''.join(second.find('.//hp:' + tag, NS).itertext()))
        corrupt = self.dir / 'bad-visibility.hwpx'
        rewrite(result, corrupt, lambda root: root.find('.//' + qn('hp', 'visibility')).set('hideFirstHeader', '0'),
                part='Contents/section1.xml')
        failed = self.invoke('verify-hwpx', corrupt, '--source-docx', source, exit_code=1)
        self.assertFalse(failed['checks']['source_docx_semantics'])
        verified = self.invoke('convert', result, '-o', forward, '--verify')['verification']
        assert_sdk_clean(self, verified['open_xml_sdk'])
        document = xmlpart(forward, MAIN)
        sections_out = list(document.iter(w('sectPr')))
        self.assertEqual(len(sections_out), 2)
        self.assertIsNotNone(sections_out[1].find(w('titlePg')))
        for kind in ('header', 'footer'):
            types = [ref.get(w('type')) for ref in sections_out[1].findall(w(kind + 'Reference'))]
            self.assertEqual(sorted(types), ['default', 'first'])

    def test_same_nonempty_first_and_default_story_is_preserved(self):
        original, source, result, forward = (self.dir / n for n in ('base.docx', 'first.docx', 'first.hwpx', 'first-forward.docx'))
        source_docx(original)
        def edit(root):
            sect = root.find('.//' + w('sectPr'))
            ref = deepcopy(sect.find(w('headerReference')))
            ref.set(w('type'), 'first')
            sect.insert(0, ref)
            LX.SubElement(sect, w('titlePg'))
        rewrite(original, source, edit)
        verified = self.invoke('docx-to-hwpx', source, '-o', result, '--verify')['verification']
        self.assertTrue(verified['semantic_comparison']['equal'])
        section = xmlpart(result, SECTION)
        visibility = section.find('.//hp:visibility', NS)
        self.assertEqual((visibility.get('hideFirstHeader'), visibility.get('hideFirstFooter')), ('0', '1'))
        self.assertIn('머리말', ''.join(section.find('.//hp:header', NS).itertext()))
        corrupt = self.dir / 'first-hidden.hwpx'
        rewrite(result, corrupt, lambda root: root.find('.//' + qn('hp', 'visibility')).set('hideFirstHeader', '1'), part=SECTION)
        self.assertFalse(self.invoke('verify-hwpx', corrupt, '--source-docx', source, exit_code=1)['checks']['source_docx_semantics'])
        corrupt_story = self.dir / 'first-story-changed.hwpx'
        def change_story(root):
            root.find('.//' + qn('hp', 'header') + '//' + qn('hp', 't')).text = '다른 머리말'
        rewrite(result, corrupt_story, change_story, part=SECTION)
        self.assertFalse(self.invoke('verify-hwpx', corrupt_story, '--source-docx', source, exit_code=1)['checks']['source_docx_semantics'])
        check = self.invoke('convert', result, '-o', forward, '--verify')['verification']
        assert_sdk_clean(self, check['open_xml_sdk'])
        sect = xmlpart(forward, MAIN).find('.//' + w('sectPr'))
        header_refs = {ref.get(w('type')): ref.get('{%s}id' % R) for ref in sect.findall(w('headerReference'))}
        self.assertEqual(header_refs['first'], header_refs['default'])
        footer_refs = {ref.get(w('type')): ref.get('{%s}id' % R) for ref in sect.findall(w('footerReference'))}
        self.assertNotEqual(footer_refs['first'], footer_refs['default'])

    def test_distinct_nonempty_first_page_story_reports_loss(self):
        original, source, result = (self.dir / n for n in ('base.docx', 'first-only.docx', 'first-only.hwpx'))
        source_docx(original)
        def edit(root):
            sect = root.find('.//' + w('sectPr'))
            # The only header is first-only, so there is no regular story to reuse.
            sect.find(w('headerReference')).set(w('type'), 'first')
            LX.SubElement(sect, w('titlePg'))
        rewrite(original, source, edit)
        # Check the real source reference and its content independently of the
        # converter's projected semantic comparison.
        source_section = xmlpart(source, MAIN).find('.//' + w('sectPr'))
        source_ref = source_section.find(w('headerReference'))
        self.assertEqual(source_ref.get(w('type')), 'first')
        self.assertEqual(source_ref.get('{%s}id' % R), 'h')
        self.assertIn('머리말', ''.join(xmlpart(source, 'word/header1.xml').itertext()))
        report = self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        comparison = report['verification']['semantic_comparison']
        self.assertTrue(report['verification']['ok'])
        self.assertTrue(comparison['equal'])  # Compared projection, not full source fidelity.
        self.assertFalse(comparison['text_equal'])
        self.assertFalse(comparison['full_text_fidelity'])
        self.assertIn('section[0]/headers/distinct_first_page_story', comparison['lossy_features'])
        self.assertTrue(any(x.get('feature') == 'distinct_first_page_header' for x in report['warnings']))
        header = xmlpart(result, SECTION).find('.//hp:header', NS)
        self.assertNotIn('머리말', ''.join(header.itertext()))
        self.assertIn('투자 검토', ''.join(xmlpart(result, SECTION).itertext()))

    def test_even_header_activation_and_empty_odd_story(self):
        original, source, result, forward = (self.dir / n for n in ('base.docx', 'even.docx', 'even.hwpx', 'even-forward.docx'))
        source_docx(original)
        with ZipFile(original) as before, ZipFile(source, 'w') as after:
            for entry in before.infolist():
                data = before.read(entry)
                if entry.filename == MAIN:
                    root = LX.fromstring(data)
                    root.find('.//' + w('headerReference')).set(w('type'), 'even')
                    data = LX.tostring(root)
                elif entry.filename == 'word/_rels/document.xml.rels':
                    root = LX.fromstring(data)
                    LX.SubElement(root, '{%s}Relationship' % P, Id='settings', Type=R + '/settings', Target='settings.xml')
                    data = LX.tostring(root)
                elif entry.filename == '[Content_Types].xml':
                    root = LX.fromstring(data)
                    LX.SubElement(root, '{%s}Override' % CT, PartName='/word/settings.xml',
                                  ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml')
                    data = LX.tostring(root)
                after.writestr(entry, data)
            after.writestr('word/settings.xml', '<w:settings xmlns:w="%s"><w:evenAndOddHeaders/></w:settings>' % W)
        self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        section = xmlpart(result, SECTION)
        headers = {n.get('applyPageType'): ''.join(n.itertext()) for n in section.findall('.//hp:header', NS)}
        footers = {n.get('applyPageType'): ''.join(n.itertext()) for n in section.findall('.//hp:footer', NS)}
        self.assertEqual(headers, {'ODD_PAGE': '', 'EVEN_PAGE': '머리말'})
        self.assertEqual(footers['EVEN_PAGE'], '')
        self.assertIn('꼬리말', footers['ODD_PAGE'])
        assert_sdk_clean(self, self.invoke('convert', result, '-o', forward, '--verify')['verification']['open_xml_sdk'])
        self.assertIsNotNone(xmlpart(forward, 'word/settings.xml').find(w('evenAndOddHeaders')))
        same, same_out, same_forward = (self.dir / n for n in ('same-even.docx', 'same-even.hwpx', 'same-even-forward.docx'))
        def same_all_pages(root):
            sect = root.find('.//' + w('sectPr'))
            even = sect.find(w('headerReference'))
            for typ in ('default', 'first'):
                ref = deepcopy(even)
                ref.set(w('type'), typ)
                sect.insert(0, ref)
            LX.SubElement(sect, w('titlePg'))
        rewrite(source, same, same_all_pages)
        self.assertTrue(self.invoke('docx-to-hwpx', same, '-o', same_out, '--verify')['verification']['semantic_comparison']['equal'])
        assert_sdk_clean(self, self.invoke('convert', same_out, '-o', same_forward, '--verify')['verification']['open_xml_sdk'])
        differs = self.dir / 'first-parity-diff.docx'
        def different_even(root):
            sect = root.find('.//' + w('sectPr'))
            for ref in list(sect.findall(w('headerReference'))):
                if ref.get(w('type')) == 'even':
                    sect.remove(ref)
        rewrite(same, differs, different_even)
        parity_out = self.dir / 'parity-diff.hwpx'
        parity_report = self.invoke('docx-to-hwpx', differs, '-o', parity_out, '--verify')
        comparison = parity_report['verification']['semantic_comparison']
        self.assertTrue(parity_report['verification']['ok'])
        self.assertFalse(comparison['full_text_fidelity'])
        self.assertIn('section[0]/headers/distinct_first_page_story', comparison['lossy_features'])
        self.assertTrue(any(x.get('feature') == 'distinct_first_page_header' for x in parity_report['warnings']))
        headers = {n.get('applyPageType'): ''.join(n.itertext())
                   for n in xmlpart(parity_out, SECTION).findall('.//hp:header', NS)}
        self.assertIn('머리말', headers['ODD_PAGE'])
        self.assertEqual(headers['EVEN_PAGE'], '')
        section_source = xmlpart(differs, MAIN).find('.//' + w('sectPr'))
        refs = {ref.get(w('type')): ref.get('{%s}id' % R) for ref in section_source.findall(w('headerReference'))}
        self.assertEqual(refs['first'], refs['default'])
        self.assertNotIn('even', refs)

    def test_mode_a_existing_output_and_same_path(self):
        source, result = self.dir / 'source.docx', self.dir / 'out.hwpx'
        source_docx(source)
        original = source.read_bytes()
        result.write_bytes(b'previous')
        args = ('docx-to-hwpx', source, '-o')
        self.invoke(*args, result, exit_code=1)
        self.assertEqual(result.read_bytes(), b'previous')
        self.invoke(*args, source, '--overwrite', exit_code=1)
        self.assertEqual(source.read_bytes(), original)
        self.invoke(*args, result, '--overwrite')
        self.assertTrue(verify_hwpx(result, allow_legacy_fixtures=False)['ok'])

    def test_checkbox_rejects_caption_and_unrelated_changes(self):
        from hwp_docx_ai.hwpx_roundtrip import _replace_source_text
        hp = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
        para = LX.fromstring(('<hp:p xmlns:hp="%s"><hp:run><hp:checkBtn value="UNCHECKED" caption="Label"/>'
                              '<hp:t> text</hp:t></hp:run></hp:p>') % hp[1:-1])
        rec = {'kind': 'checkbox', 'text': '\u2610 Label text', 'check_positions': [0]}
        self.assertFalse(_replace_source_text(para, rec, '\u2611 Other text'))
        self.assertEqual(para.find('.//' + hp + 'checkBtn').get('value'), 'UNCHECKED')
        self.assertTrue(_replace_source_text(para, rec, '\u2611 Label text'))
        self.assertEqual(para.find('.//' + hp + 'checkBtn').get('value'), 'CHECKED')

    def test_checkbox_uses_visible_offsets_without_rewriting_legacy_captions(self):
        from unittest.mock import patch
        from hwp_docx_ai.hwpx_roundtrip import embed_anchors
        base, faces, template = (self.dir / name for name in ('base.hwpx', 'faces.hwpx', 'template.hwpx'))
        template_hwpx(base)
        def symbol(root):
            pool = root.find('.//hh:fontface[@lang="USER"]', NS)
            face = deepcopy(pool[0])
            face.set('id', str(len(pool)))
            face.set('face', 'Symbol')
            pool.append(face)
            pool.set('fontCnt', str(len(pool)))
            chars = root.find('.//hh:charProperties', NS)
            char = deepcopy(chars[0])
            char.set('id', str(len(chars)))
            char.find('hh:fontRef', NS).set('user', face.get('id'))
            chars.append(char)
            chars.set('itemCnt', str(len(chars)))
        rewrite(base, faces, symbol, HEAD)
        named = xmlpart(faces, HEAD).find('.//hh:charProperties', NS)[-1].get('id')
        def controls(root):
            run = root.findall('hp:p', NS)[1].find('hp:run', NS)
            run.remove(run.find('hp:t', NS))
            LX.SubElement(run, qn('hp', 'checkBtn'), caption='A \U000f012b', value='0')
            LX.SubElement(run, qn('hp', 't')).text = ' | '
            btn = LX.SubElement(run, qn('hp', 'checkBtn'), caption='B \uf022', value='UNCHECKED')
            LX.SubElement(btn, qn('hp', 'formCharPr'), followContext='0', charPrIDRef=named)
        rewrite(faces, template, controls, SECTION)
        prepared, edit, out = (self.dir / name for name in ('prepared.docx', 'edit.docx', 'out.hwpx'))
        self.invoke('convert', template, '-o', prepared, '--roundtrip-anchors', '--verify')
        def toggle(root):
            marks = [n for n in root.iter(w('t')) if n.text == '☐']
            marks[1].text = '☑'
        rewrite(prepared, edit, toggle)
        self.invoke('roundtrip', edit, '--template', template, '-o', out, '--verify')
        expected = xmlpart(template, SECTION)
        list(expected.iter(qn('hp', 'checkBtn')))[1].set('value', 'CHECKED')
        self.assertEqual(ET.tostring(xmlpart(out, SECTION)), ET.tostring(expected))
        manifest = json.loads(base64.b64decode(xmlpart(prepared, ITEM).text))
        record, = [a for a in manifest['anchors'] if a.get('kind') == 'checkbox']
        self.assertEqual(record['text'], '☐ A (인) | ☐ B ∀')
        self.assertEqual(record['check_positions'], [0, len('☐ A (인) | ')])
        def relabel(root):
            toggle(root)
            next(n for n in root.iter(w('t')) if n.text == '인').text = '외'
        rewrite(prepared, edit, relabel)
        bad = self.dir / 'bad.hwpx'
        self.invoke('roundtrip', edit, '--template', template, '-o', bad, exit_code=1)
        self.assertFalse(bad.exists())
        def shift(root):
            record['check_positions'][1] -= 2
            root.text = base64.b64encode(json.dumps(manifest).encode()).decode()
        rewrite(prepared, edit, shift, ITEM)
        result = self.invoke('roundtrip', edit, '--template', template, '-o', bad, exit_code=1)
        self.assertEqual(result['error_code'], 'ANCHORS_LOST')
        with patch('hwp_docx_ai.hwpx_roundtrip.embed_anchors',
                   lambda e, digest: embed_anchors(e, digest, legacy_labels=True)):
            self.invoke('convert', template, '-o', self.dir / 'old.docx', '--roundtrip-anchors')
        self.invoke('roundtrip', self.dir / 'old.docx', '--template', template, '-o', self.dir / 'old.hwpx')
        self.assertEqual(template.read_bytes(), (self.dir / 'old.hwpx').read_bytes())

    def test_protected_space_child_and_tail(self):
        from hwp_docx_ai.hwpx_roundtrip import _replace_source_text
        hp = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
        para = LX.fromstring(('<hp:p xmlns:hp="%s"><hp:run><hp:t>A<hp:fwSpace/>B</hp:t></hp:run></hp:p>') % hp[1:-1])
        rec = {'kind': 'inline_spaces', 'text': 'A B', 'protected_positions': [1], 'slots': [
            {'text_index': 0, 'child_index': None, 'text': 'A', 'start': 0, 'end': 1},
            {'text_index': 0, 'child_index': 0, 'text': 'B', 'start': 2, 'end': 3}]}
        before = LX.tostring(para)
        self.assertFalse(_replace_source_text(para, rec, 'AB'))
        self.assertEqual(before, LX.tostring(para))
        self.assertTrue(_replace_source_text(para, rec, 'A C'))
        node = para.find('.//' + hp + 'fwSpace')
        self.assertIsNotNone(node)
        self.assertEqual(node.tail, 'C')

    def test_empty_cell_without_run_and_with_multiple_empty_runs(self):
        original, source, baseline, edited, output = (self.dir / name for name in
            ('empty_base.hwpx', 'empty.hwpx', 'empty.docx', 'filled.docx', 'filled.hwpx'))
        template_hwpx(original)
        hp = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
        def make_empty(root):
            paras = [tc.find('.//' + hp + 'p') for tc in root.iter(hp + 'tc')]
            for child in list(paras[0]):
                if child.tag == hp + 'run': paras[0].remove(child)
            run = paras[1].find(hp + 'run')
            run.remove(run.find(hp + 't'))
            LX.SubElement(paras[1], hp + 'run', charPrIDRef='0')
        rewrite(original, source, make_empty, part=SECTION)
        self.invoke('convert', source, '--roundtrip-anchors', '-o', baseline)
        def fill(root):
            paras = [tc.find('.//' + w('p')) for tc in root.iter(w('tc'))]
            for para, value in zip(paras, ('First', 'Second')):
                self.assertIsNotNone(para.find(w('bookmarkStart')))
                para.find('.//' + w('t')).text = value
        rewrite(baseline, edited, fill)
        self.invoke('roundtrip', edited, '--template', source, '-o', output, '--verify')
        root = xmlpart(output, SECTION)
        paras = [tc.find('.//' + hp + 'p') for tc in root.iter(hp + 'tc')]
        self.assertEqual([p.find('.//' + hp + 't').text for p in paras], ['First', 'Second'])
        self.assertEqual([len(p.findall(hp + 'run')) for p in paras], [1, 2])
        self.assertEqual([p.find(hp + 'run').get('charPrIDRef') for p in paras], ['0', '0'])

    def test_mode_b_text_and_checkbox(self):
        template, edited = self.prepare()
        modified, result = self.dir / 'modified.docx', self.dir / 'output.hwpx'
        def edit(root):
            for text in root.iter(w('t')):
                text.text = (text.text or '').replace('대상', '완료').replace('☐', '☑')
        rewrite(edited, modified, edit)
        self.invoke('roundtrip', modified, '--template', template, '-o', result)
        self.assertTrue(verify_hwpx(result)['ok'])
        with ZipFile(template) as before, ZipFile(result) as after:
            self.assertEqual(set(before.namelist()), set(after.namelist()))
            self.assertEqual([p for p in before.namelist() if before.read(p) != after.read(p)], [SECTION])
        self.assertEqual([t.text for t in xmlpart(result, SECTION).iter(qn('hp', 't')) if t.text],
                         ['검토 완료', '☑ 승인', '항목', '원래 행', '마지막 문단'])

    def test_mode_b_preserves_distinct_source_runs(self):
        template = self.dir / 'template.hwpx'
        template_hwpx(template)
        styled = self.dir / 'styled.hwpx'
        defs = self.dir / 'defs.hwpx'
        def add_style(head):
            props = head.find('.//hh:charProperties', NS)
            copy = deepcopy(props[0])
            copy.set('id', '1')
            copy.set('textColor', '#005599')
            props.append(copy)
            props.set('itemCnt', '2')
        rewrite(template, defs, add_style, part=HEAD)
        def split_run(root):
            first = root.find('hp:p', NS)
            first.find('.//hp:t', NS).text = '검토'
            run = LX.SubElement(first, qn('hp', 'run'), charPrIDRef='1')
            LX.SubElement(run, qn('hp', 't')).text = ' 대상'
        rewrite(defs, styled, split_run, part=SECTION)
        edited, modified, result = (self.dir / x for x in ('edited.docx', 'change.docx', 'out.hwpx'))
        self.invoke('convert', styled, '--roundtrip-anchors', '-o', edited)
        def replace(root):
            for text in root.iter(w('t')):
                text.text = (text.text or '').replace('대상', '완료')
        rewrite(edited, modified, replace)
        self.invoke('roundtrip', modified, '--template', styled, '-o', result)
        p = xmlpart(result, SECTION).find('hp:p', NS)
        self.assertEqual([node.text for node in p.findall('hp:run/hp:t', NS)], ['검토', ' 완료'])
        self.assertEqual([node.get('charPrIDRef') for node in p.findall('hp:run', NS)], ['0', '1'])

    def test_mode_b_insert_row_and_paragraph(self):
        template, edited = self.prepare()
        modified, result = self.dir / 'modified.docx', self.dir / 'output.hwpx'
        def edit(root):
            tbl = next(root.iter(w('tbl')))
            row = deepcopy(tbl.findall(w('tr'))[-1])
            for parent in row.iter():
                for child in list(parent):
                    if child.tag in (w('bookmarkStart'), w('bookmarkEnd')):
                        parent.remove(child)
            row_text = list(row.iter(w('t')))
            row_text[0].text = '신규 행'
            for token in row_text[1:]:
                token.text = ''
            tbl.append(row)
            body = root.find(w('body'))
            p = LX.Element(w('p'))
            LX.SubElement(LX.SubElement(p, w('r')), w('t')).text = '신규 문단'
            body.insert(list(body).index(tbl) + 1, p)
        rewrite(edited, modified, edit)
        self.invoke('roundtrip', modified, '--template', template, '-o', result)
        self.assertTrue(verify_hwpx(result)['ok'])
        section = xmlpart(result, SECTION)
        tbl = section.find('.//hp:tbl', NS)
        self.assertEqual(tbl.get('rowCnt'), '3')
        self.assertEqual([x.get('rowAddr') for x in tbl.iter(qn('hp', 'cellAddr'))], ['0', '1', '2'])
        self.assertIn('신규 행', ''.join(tbl.itertext()))
        texts = ''.join(section.itertext())
        self.assertLess(texts.index('신규 행'), texts.index('신규 문단'))
        self.assertLess(texts.index('신규 문단'), texts.index('마지막 문단'))

    def test_mode_b_delete_safe_row(self):
        template, edited = self.prepare()
        modified, result = self.dir / 'modified.docx', self.dir / 'output.hwpx'
        def edit(root):
            table = next(root.iter(w('tbl')))
            table.remove(table.findall(w('tr'))[0])
        rewrite(edited, modified, edit)
        self.invoke('roundtrip', modified, '--template', template, '-o', result)
        self.assertTrue(verify_hwpx(result)['ok'])
        table = xmlpart(result, SECTION).find('.//hp:tbl', NS)
        self.assertEqual(table.get('rowCnt'), '1')
        self.assertEqual(table.find('.//hp:cellAddr', NS).get('rowAddr'), '0')
        self.assertIn('원래 행', ''.join(table.itertext()))

    def test_mode_b_unapplied_edits_require_partial(self):
        template, edited = self.prepare()
        modified, result = self.dir / 'modified.docx', self.dir / 'output.hwpx'
        def edit(root):
            next(root.iter(w('t'))).text = '반영할 변경'
            root.find('.//w:pgMar', NS).set(w('left'), '2000')
        rewrite(edited, modified, edit)
        args = ('roundtrip', modified, '--template', template, '-o', result)
        denied = self.invoke(*args, exit_code=1)
        self.assertIs(denied['published'], False)
        self.assertFalse(result.exists())
        partial = self.invoke(*args, '--allow-partial')
        self.assertTrue(partial['published'])
        self.assertTrue(verify_hwpx(result)['ok'])
        self.assertIn('반영할 변경', ''.join(xmlpart(result, SECTION).itertext()))

    def test_hwp5_template_and_atomic_overwrite(self):
        template, edited = self.prepare()
        hwp = self.dir / 'old.hwp'
        hwp.write_bytes(bytes.fromhex('D0CF11E0A1B11AE1'))
        target = self.dir / 'output.hwpx'
        rejected = self.invoke('roundtrip', edited, '--template', hwp, '-o', target, exit_code=1)
        self.assertIn('TEMPLATE_IS_HWP5', json.dumps(rejected))
        self.assertFalse(target.exists())
        target.write_bytes(b'previous')
        self.invoke('roundtrip', edited, '--template', template, '-o', target, exit_code=1)
        self.assertEqual(target.read_bytes(), b'previous')
        with self.assertRaises(ValueError):
            publish_hwpx(b'invalid', target, verify=verify_hwpx, overwrite=True)
        self.assertEqual(target.read_bytes(), b'previous')
        self.invoke('roundtrip', edited, '--template', template, '-o', target, '--overwrite')
        self.assertEqual(target.read_bytes(), template.read_bytes())


    def test_mode_a_image_normalization_and_pixel_verification(self):
        import io
        from PIL import Image, features

        original = self.dir / 'image-original.docx'
        source_docx(original)
        for fmt, ext, mime in [('GIF', 'gif', 'image/gif'), ('BMP', 'bmp', 'image/bmp'),
                               ('TIFF', 'tiff', 'image/tiff'), ('WEBP', 'webp', 'image/webp'),
                               ('JPEG', 'jpg', 'image/jpeg')]:
            if fmt == 'WEBP' and not features.check('webp'):
                continue
            with self.subTest(format=fmt):
                image = Image.new('RGB', (3, 2), (52, 127, 201))
                if fmt in ('GIF', 'TIFF', 'WEBP'):
                    image = image.convert('RGBA')
                    image.putpixel((1, 1), (50, 100, 150, 0))
                buf = io.BytesIO()
                image.save(buf, format=fmt, lossless=True) if fmt == 'WEBP' else image.save(buf, format=fmt)
                data = buf.getvalue()
                source = self.dir / ('image-' + ext + '.docx')
                dest = self.dir / ('image-' + ext + '.hwpx')
                with ZipFile(original) as src, ZipFile(source, 'w', ZIP_DEFLATED) as out:
                    for entry in src.infolist():
                        raw = src.read(entry)
                        name = entry.filename
                        if name == 'word/media/one.png':
                            name, raw = 'word/media/one.' + ext, data
                        elif name == 'word/_rels/document.xml.rels':
                            raw = raw.replace(b'media/one.png', ('media/one.' + ext).encode())
                        elif name == '[Content_Types].xml':
                            types = ET.fromstring(raw)
                            ET.SubElement(types, '{%s}Default' % CT, Extension=ext, ContentType=mime)
                            raw = ET.tostring(types)
                        out.writestr(name, raw)
                result = self.invoke('docx-to-hwpx', source, '-o', dest)
                self.assertTrue(result['verification']['checks']['source_docx_semantics'])
                with ZipFile(dest) as z:
                    media = next(n for n in z.namelist() if n.startswith('BinData/'))
                    embedded = z.read(media)
                    manifest = ET.fromstring(z.read('Contents/content.hpf'))
                    items = [e for e in manifest.iter() if e.get('href', '').startswith('BinData/')]
                    self.assertEqual(items[0].get('media-type'), 'image/jpeg' if fmt == 'JPEG' else 'image/png')
                if fmt == 'JPEG':
                    self.assertEqual(embedded, data)
                else:
                    self.assertTrue(embedded.startswith(b'\x89PNG\r\n\x1a\n'))
                    with Image.open(io.BytesIO(data)) as a, Image.open(io.BytesIO(embedded)) as b:
                        self.assertEqual(a.convert('RGBA').tobytes(), b.convert('RGBA').tobytes())
                    altered = self.dir / ('altered-' + ext + '.hwpx')
                    bad = io.BytesIO()
                    Image.new('RGBA', (3, 2), (0, 0, 0, 255)).save(bad, 'PNG')
                    with ZipFile(dest) as src, ZipFile(altered, 'w') as out:
                        for entry in src.infolist():
                            out.writestr(entry, bad.getvalue() if entry.filename == media else src.read(entry))
                    check = verify_hwpx(altered, source_docx=source)
                    self.assertFalse(check['checks']['source_docx_semantics'])
                    self.assertIn('pixels differ', check['semantic_comparison']['first_difference'])

    def test_mode_a_unrenderable_vector_skipped_with_explicit_warning(self):
        original, source, dest = (self.dir / n for n in ('vector-original.docx', 'vector.docx', 'vector.hwpx'))
        source_docx(original)
        with ZipFile(original) as src, ZipFile(source, 'w', ZIP_DEFLATED) as out:
            for entry in src.infolist():
                name, raw = entry.filename, src.read(entry)
                if name == 'word/media/one.png':
                    name, raw = 'word/media/one.emf', b'not-rasterizable-vector'
                elif name == 'word/_rels/document.xml.rels':
                    raw = raw.replace(b'media/one.png', b'media/one.emf')
                out.writestr(name, raw)
        result = self.invoke('docx-to-hwpx', source, '-o', dest)
        warnings = [w for w in result['warnings'] if w.get('kind') == 'unsupported_image_format_skipped']
        self.assertEqual([w['part'] for w in warnings], ['word/media/one.emf'])
        self.assertTrue(result['verification']['ok'])
        self.assertEqual(result['verification']['semantic_comparison']['skipped_image_parts'], ['word/media/one.emf'])
        self.assertTrue(verify_hwpx(dest)['ok'])
        self.assertFalse(verify_hwpx(dest, source_docx=source)['ok'])
        self.assertTrue(verify_hwpx(dest, source_docx=source, skipped_image_parts=['word/media/one.emf'])['ok'])
        self.assertFalse(verify_hwpx(dest, source_docx=source, skipped_image_parts=['word/media/one.emf', 'other.emf'])['ok'])
        self.assertIn('투자 검토', ''.join(xmlpart(dest, SECTION).itertext()))

    def test_word_objects_and_cached_fields_preserve_visible_text(self):
        original, source, result = (self.dir / n for n in ('obj-base.docx', 'objects.docx', 'objects.hwpx'))
        source_docx(original)
        def edit(root):
            p = root.find('.//' + w('body') + '/' + w('p'))
            xml = '''<w:r xmlns:w="%s" xmlns:v="urn:schemas-microsoft-com:vml"><w:pict>
                <v:roundrect><v:textbox><w:txbxContent><w:p><w:r><w:t>Textbox A</w:t></w:r></w:p>
                <w:p><w:r><w:t>Textbox B</w:t></w:r></w:p></w:txbxContent></v:textbox></v:roundrect>
                </w:pict><w:object/></w:r>''' % W
            p.append(LX.fromstring(xml))
            p.append(LX.fromstring(('''<w:fldSimple xmlns:w="%s" w:instr=" TOC ">
                <w:r><w:t>Cached simple</w:t></w:r></w:fldSimple>''') % W))
            for typ, val in (('begin', None), ('instr', ' REF target '), ('separate', None),
                             ('text', 'Cached complex'), ('end', None)):
                r = LX.SubElement(p, w('r'))
                if typ in ('begin', 'separate', 'end'):
                    LX.SubElement(r, w('fldChar')).set(w('fldCharType'), typ)
                else:
                    LX.SubElement(r, w('instrText' if typ == 'instr' else 't')).text = val
        rewrite(original, source, edit)
        report = self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        self.assertTrue(report['verification']['ok'])
        text = ''.join(xmlpart(result, SECTION).itertext())
        for value in ('Textbox A', 'Textbox B', 'Cached simple', 'Cached complex', '투자 검토', '안쪽 표'):
            self.assertIn(value, text)
        self.assertNotIn('REF target', text)
        self.assertTrue(any(x.get('kind') == 'unsupported_word_object_skipped' for x in report['warnings']))
        self.assertTrue(any(x.get('feature') == 'field' for x in report['warnings']))

    def test_distinct_first_page_story_and_inherited_regular_story(self):
        original, source, result = (self.dir / n for n in ('first-base.docx', 'first-story.docx', 'first-story.hwpx'))
        source_docx(original)
        def edit(root):
            body = root.find(w('body'))
            final = body.find(w('sectPr'))
            first = deepcopy(final)
            first.find(w('headerReference')).set(w('type'), 'first')
            LX.SubElement(first, w('titlePg'))
            para = body.find(w('p'))
            para.find(w('pPr')).append(first)
            # The first section has only a first-page header; the second inherits
            # it but has a default header and no titlePg.
            LX.SubElement(final, w('type')).set(w('val'), 'continuous')
        rewrite(original, source, edit)
        report = self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        self.assertTrue(report['verification']['ok'])
        comparison = report['verification']['semantic_comparison']
        self.assertTrue(comparison['equal'])
        self.assertFalse(comparison['text_equal'])
        self.assertFalse(comparison['full_text_fidelity'])
        self.assertIn('section[0]/headers/distinct_first_page_story', comparison['lossy_features'])
        features = [x.get('feature') for x in report['warnings']]
        self.assertIn('distinct_first_page_header', features)
        self.assertIn('continuous_section', features)
        first, second = (xmlpart(result, 'Contents/section%d.xml' % i) for i in range(2))
        self.assertNotIn('머리말', ''.join(first.find('.//hp:header', NS).itertext()))
        self.assertIn('머리말', ''.join(second.find('.//hp:header', NS).itertext()))
        self.assertIn('투자 검토', ''.join(first.itertext()))
        self.assertIn('목록', ''.join(second.itertext()))
        corrupt = self.dir / 'first-corrupt.hwpx'
        def tamper(root):
            root.find('.//' + qn('hp', 'header') + '//' + qn('hp', 't')).text = 'changed'
        rewrite(result, corrupt, tamper, part='Contents/section1.xml')
        self.assertFalse(self.invoke('verify-hwpx', corrupt, '--source-docx', source, exit_code=1)['checks']['source_docx_semantics'])

    def test_alternate_content_prefers_single_choice_and_reports_shape_loss(self):
        original, source, result = (self.dir / n for n in ('alt-base.docx', 'alt.docx', 'alt.hwpx'))
        source_docx(original)
        def edit(root):
            run = root.find('.//' + w('body') + '/' + w('p') + '/' + w('r'))
            alt = '''<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                xmlns:w="%s" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
                <mc:Choice Requires="wps"><w:drawing><wp:inline><w:txbxContent><w:p><w:r><w:t>Choice text</w:t></w:r></w:p></w:txbxContent></wp:inline></w:drawing></mc:Choice>
                <mc:Fallback><w:pict><w:txbxContent><w:p><w:r><w:t>Fallback text</w:t></w:r></w:p></w:txbxContent></w:pict></mc:Fallback>
                </mc:AlternateContent>''' % W
            run.append(LX.fromstring(alt))
        rewrite(original, source, edit)
        report = self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        text = ''.join(xmlpart(result, SECTION).itertext())
        self.assertIn('Choice text', text)
        self.assertNotIn('Fallback text', text)
        self.assertTrue(any(x.get('textbox_text_preserved') for x in report['warnings']))

    def test_complex_field_spans_paragraphs_and_keeps_cached_results(self):
        original, source, result = (self.dir / n for n in ('field-base.docx', 'field.docx', 'field.hwpx'))
        source_docx(original)
        def edit(root):
            body = root.find(w('body'))
            final = body.find(w('sectPr'))
            for xml in (
                '<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> TOC </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>Result one</w:t></w:r></w:p>',
                '<w:p><w:r><w:t>Result two</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>'):
                body.insert(body.index(final), LX.fromstring('<root xmlns:w="%s">' % W + xml + '</root>')[0])
        rewrite(original, source, edit)
        report = self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        text = ''.join(xmlpart(result, SECTION).itertext())
        self.assertIn('Result one', text)
        self.assertIn('Result two', text)
        self.assertNotIn('TOC', text)
        self.assertFalse(any(x.get('feature') in ('unclosed_field', 'unmatched_field_end') for x in report['warnings']))

    def test_unsupported_floating_layout_preserves_picture_inline(self):
        original, source, result = (self.dir / n for n in ('anchor-base.docx', 'anchor.docx', 'anchor.hwpx'))
        source_docx(original)
        def edit(root):
            wp = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
            inline = root.find('.//' + wp + 'inline')
            inline.tag = wp + 'anchor'
            # Omitting anchor positioning forces the deliberate inline fallback.
        rewrite(original, source, edit)
        report = self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        self.assertTrue(report['verification']['ok'])
        self.assertTrue(any(x.get('feature') == 'floating_image_layout' and x.get('fallback') == 'inline'
                            for x in report['warnings']))
        pic = xmlpart(result, SECTION).find('.//hp:pic', NS)
        self.assertIsNotNone(pic)
        self.assertEqual(pic.find('hp:pos', NS).get('treatAsChar'), '1')

    def test_number_formats_and_fallback_diagnostics(self):
        formats = {
            'decimalEnclosedCircle': 'CIRCLED_DIGIT', 'ganada': 'HANGUL_SYLLABLE',
            'koreanCounting': 'HANGUL_SYLLABLE', 'koreanLegal': 'HANGUL_SYLLABLE',
            'koreanDigital': 'HANGUL_SYLLABLE', 'chosung': 'HANGUL_PHONETIC',
            'ideographTraditional': 'HANJA_DIGIT', 'chineseCounting': 'HANJA_DIGIT',
            'ideographDigital': 'HANJA_DIGIT', 'circledLowerLetter': 'CIRCLED_LATIN_SMALL',
            'circledUpperLetter': 'CIRCLED_LATIN_CAPITAL', 'upperLetter': 'LATIN_CAPITAL',
            'lowerLetter': 'LATIN_SMALL', 'upperRoman': 'ROMAN_CAPITAL',
            'lowerRoman': 'ROMAN_SMALL', 'decimal': 'DIGIT', 'none': 'DIGIT',
            'unknownFormat': 'DIGIT',
        }
        original = self.dir / 'number_original.docx'
        source_docx(original)
        for fmt, expected in formats.items():
            with self.subTest(format=fmt):
                source, output = self.dir / (fmt + '.docx'), self.dir / (fmt + '.hwpx')
                def change(root):
                    root.find('.//' + w('numFmt')).set(w('val'), fmt)
                rewrite(original, source, change, part='word/numbering.xml')
                report = self.invoke('docx-to-hwpx', source, '-o', output, '--verify')
                heads = xmlpart(output, HEAD).findall('.//hh:numbering/hh:paraHead', NS)
                self.assertTrue(heads)
                self.assertEqual(heads[0].get('numFormat'), expected)
                if fmt == 'none': self.assertFalse(heads[0].text)
                warnings = [x for x in report['warnings'] if x.get('kind') == 'fallback_numbering_format']
                self.assertEqual(bool(warnings), fmt == 'unknownFormat')
                if warnings: self.assertEqual((warnings[0]['format'], warnings[0]['fallback']), (fmt, 'DIGIT'))

    def test_bullet_is_preserved(self):
        original, source, output = (self.dir / n for n in ('bullet_original.docx', 'bullet.docx', 'bullet.hwpx'))
        source_docx(original)
        def change(root):
            root.find('.//' + w('numFmt')).set(w('val'), 'bullet')
            root.find('.//' + w('lvlText')).set(w('val'), '•')
        rewrite(original, source, change, part='word/numbering.xml')
        report = self.invoke('docx-to-hwpx', source, '-o', output, '--verify')
        self.assertEqual(xmlpart(output, HEAD).find('.//hh:bullet', NS).get('char'), '•')
        self.assertTrue(any(x.get('kind') == 'ignored_bullet_start' for x in report['warnings']))

    def test_mixed_bullet_and_numbering_levels(self):
        original, numbered, source, output = (self.dir / n for n in
            ('mixed_original.docx', 'mixed_numbering.docx', 'mixed.docx', 'mixed.hwpx'))
        source_docx(original)
        def change_numbers(root):
            abstract = root.find('.//' + w('abstractNum'))
            lvl = LX.SubElement(abstract, w('lvl'), {w('ilvl'): '1'})
            LX.SubElement(lvl, w('start'), {w('val'): '3'})
            LX.SubElement(lvl, w('numFmt'), {w('val'): 'bullet'})
            LX.SubElement(lvl, w('lvlText'), {w('val'): '•'})
        rewrite(original, numbered, change_numbers, part='word/numbering.xml')
        def change_body(root):
            body = root.find(w('body'))
            p = LX.Element(w('p'))
            ppr = LX.SubElement(p, w('pPr'))
            num = LX.SubElement(ppr, w('numPr'))
            LX.SubElement(num, w('ilvl'), {w('val'): '1'})
            LX.SubElement(num, w('numId'), {w('val'): '7'})
            LX.SubElement(LX.SubElement(p, w('r')), w('t')).text = 'Second level'
            body.insert(2, p)
        rewrite(numbered, source, change_body)
        report = self.invoke('docx-to-hwpx', source, '-o', output, '--verify')
        head = xmlpart(output, HEAD)
        self.assertIsNotNone(head.find('.//hh:numbering', NS))
        self.assertEqual(head.find('.//hh:bullet', NS).get('char'), '•')
        headings = {x.get('type') for x in head.findall('.//hh:heading', NS)}
        self.assertTrue({'NUMBER', 'BULLET'} <= headings)
        kinds = {x.get('kind') for x in report['warnings']}
        self.assertTrue({'mixed_numbering_levels', 'ignored_bullet_start'} <= kinds)

    def test_cell_and_paragraph_pattern_shading(self):
        original, source, output = (self.dir / n for n in ('shading_original.docx', 'shading.docx', 'shading.hwpx'))
        source_docx(original)
        def change(root):
            ppr = root.find('.//' + w('pPr'))
            LX.SubElement(ppr, w('shd'), {w('val'): 'pct15', w('color'): 'FF0000', w('fill'): 'FFFFFF'})
            shd = root.find('.//' + w('tcPr') + '/' + w('shd'))
            shd.set(w('val'), 'pct5'); shd.set(w('color'), 'auto'); shd.set(w('fill'), 'auto')
        rewrite(original, source, change)
        report = self.invoke('docx-to-hwpx', source, '-o', output, '--verify')
        head = xmlpart(output, HEAD)
        colors = [x.get('faceColor') for x in head.findall('.//hc:winBrush', NS)]
        self.assertIn('#FFD9D9', colors)
        self.assertIn('#F2F2F2', colors)
        patterns = {x.get('pattern') for x in report['warnings'] if x.get('kind') == 'approximated_shading_pattern'}
        self.assertTrue({'pct15', 'pct5'} <= patterns)
        para_refs = {x.get('borderFillIDRef') for x in head.findall('.//hh:paraPr/hh:border', NS)}
        red_ids = {x.get('id') for x in head.findall('.//hh:borderFill', NS)
                   if x.find('.//hc:winBrush', NS) is not None
                   and x.find('.//hc:winBrush', NS).get('faceColor') == '#FFD9D9'}
        self.assertTrue(para_refs & red_ids)

    def test_shading_percentages_and_stripes(self):
        from hwp_docx_ai.hwpx_write_styles import StylePool
        doc = {'sections': []}
        pool = StylePool(doc)
        for pattern, expected in [('pct12', '#DFDFDF'), ('pct37', '#9F9F9F'),
                                  ('pct95', '#0D0D0D'), ('thinHorzStripe', '#DFDFDF'),
                                  ('solid', '#000000'), ('clear', '#FFFFFF')]:
            with self.subTest(pattern=pattern):
                shd = ET.Element(w('shd'), {w('val'): pattern, w('fill'): 'FFFFFF', w('color'): '000000'})
                ident = pool.border_id(shading=shd)
                node = next(x for x in pool._pool('borderFills') if x.get('id') == ident)
                self.assertEqual(node.find('.//hc:winBrush', NS).get('faceColor'), expected)
        self.assertTrue(any(x.get('pattern') == 'thinHorzStripe' for x in doc['diagnostics']))

    def test_ratio_and_spacing_from_effective_run(self):
        original, source, output = (self.dir / n for n in ('run_original.docx', 'run.docx', 'run.hwpx'))
        source_docx(original)
        def change(root):
            rpr = root.find('.//' + w('rPr'))
            LX.SubElement(rpr, w('w'), {w('val'): '95'})
            LX.SubElement(rpr, w('spacing'), {w('val'): '-13'})
        rewrite(original, source, change)
        self.invoke('docx-to-hwpx', source, '-o', output, '--verify')
        head = xmlpart(output, HEAD)
        # Effective size is inherited 26 half-points (13 pt), so -13 twips is -5%.
        nodes = [x for x in head.findall('.//hh:charPr', NS)
                 if x.find('hh:ratio', NS).get('hangul') == '95']
        self.assertTrue(nodes)
        for node in nodes:
            for lang in ('hangul', 'latin', 'hanja', 'japanese', 'other', 'symbol', 'user'):
                self.assertEqual(node.find('hh:ratio', NS).get(lang), '95')
                self.assertEqual(node.find('hh:spacing', NS).get(lang), '-5')

    def test_late_style_diagnostics_are_reported(self):
        from hwp_docx_ai.hwpx_writer import _Writer
        document = {'sections': []}
        writer = _Writer(document)
        shading = ET.Element(w('shd'), {w('val'): 'pct20', w('fill'): 'FFFFFF'})
        writer.pool.border_id(shading=shading)
        self.assertIs(writer.warnings, document['diagnostics'])
        self.assertTrue(any(x.get('pattern') == 'pct20' for x in writer.warnings))

    def test_forward_number_formats_are_sdk_valid(self):
        original = self.dir / 'forward_numbers_original.docx'
        source_docx(original)
        for fmt, expected in [('ideographTraditional', 'ideographTraditional'),
                              ('circledLowerLetter', 'lowerLetter'),
                              ('circledUpperLetter', 'upperLetter'),
                              ('chosung', 'koreanCounting')]:
            with self.subTest(format=fmt):
                source = self.dir / (fmt + '_source.docx')
                intermediate = self.dir / (fmt + '_intermediate.hwpx')
                output = self.dir / (fmt + '_forward.docx')
                def change(root): root.find('.//' + w('numFmt')).set(w('val'), fmt)
                rewrite(original, source, change, part='word/numbering.xml')
                self.invoke('docx-to-hwpx', source, '-o', intermediate, '--verify')
                report = self.invoke('convert', intermediate, '-o', output, '--verify')
                assert_sdk_clean(self, report['verification']['open_xml_sdk'])
                fmts = [x.get(w('val')) for x in xmlpart(output, 'word/numbering.xml').iter(w('numFmt'))]
                self.assertIn(expected, fmts)

    def test_none_numbering_survives_forward_conversion(self):
        original, source, mid, output = (self.dir / n for n in
            ('none_original.docx', 'none_source.docx', 'none_mid.hwpx', 'none_forward.docx'))
        source_docx(original)
        def change(root): root.find('.//' + w('numFmt')).set(w('val'), 'none')
        rewrite(original, source, change, part='word/numbering.xml')
        self.invoke('docx-to-hwpx', source, '-o', mid, '--verify')
        head = xmlpart(mid, HEAD).find('.//hh:numbering/hh:paraHead', NS)
        self.assertIsNotNone(head)
        self.assertFalse(head.text)
        report = self.invoke('convert', mid, '-o', output, '--verify')
        assert_sdk_clean(self, report['verification']['open_xml_sdk'])
        numbering = xmlpart(output, 'word/numbering.xml')
        levels = [x for x in numbering.findall('.//w:lvl', NS)
                  if x.get(w('ilvl')) == '0' and x.find(w('numFmt')).get(w('val')) == 'none']
        self.assertEqual(len(levels), 1)
        self.assertEqual(levels[0].find(w('lvlText')).get(w('val')), '')
        self.assertEqual(levels[0].find(w('suff')).get(w('val')), 'nothing')
        absent = [x for x in numbering.findall('.//w:lvl', NS)
                  if x.get(w('ilvl')) == '1']
        self.assertEqual(len(absent), 1)
        self.assertEqual(absent[0].find(w('numFmt')).get(w('val')), 'decimal')
        self.assertEqual(absent[0].find(w('lvlText')).get(w('val')), '%2.')
        self.assertIn('목록', ''.join(xmlpart(output, MAIN).itertext()))

    def test_visible_numbering_keeps_label(self):
        original, mid, output = (self.dir / n for n in
            ('visible_original.docx', 'visible_mid.hwpx', 'visible_forward.docx'))
        source_docx(original)
        self.invoke('docx-to-hwpx', original, '-o', mid, '--verify')
        report = self.invoke('convert', mid, '-o', output, '--verify')
        assert_sdk_clean(self, report['verification']['open_xml_sdk'])
        levels = [x for x in xmlpart(output, 'word/numbering.xml').findall('.//w:lvl', NS)
                  if x.get(w('ilvl')) == '0' and x.find(w('start')).get(w('val')) == '4']
        self.assertEqual(len(levels), 1)
        self.assertEqual(levels[0].find(w('numFmt')).get(w('val')), 'decimal')
        self.assertEqual(levels[0].find(w('lvlText')).get(w('val')), '%1.')

    def _vml_preview_fixture(self, kind, style, rid='picture'):
        original, source = self.dir / ('base-' + kind + '.docx'), self.dir / (kind + '.docx')
        source_docx(original)
        def edit(root):
            p = root.find('.//' + w('body') + '/' + w('p'))
            xml = '''<w:r xmlns:w="%s" xmlns:r="%s" xmlns:v="urn:schemas-microsoft-com:vml"
                xmlns:o="urn:schemas-microsoft-com:office:office"><w:%s><v:shape style="%s">
                <v:imagedata r:id="%s"/><v:textbox><w:txbxContent><w:p><w:r><w:t>Preview text</w:t>
                </w:r></w:p></w:txbxContent></v:textbox></v:shape><o:OLEObject r:id="unrelated"/>
                </w:%s></w:r>''' % (W, R, kind, style, rid, kind)
            p.append(LX.fromstring(xml))
        rewrite(original, source, edit)
        return source

    def test_ole_and_pict_preview_semantics_forward_and_intrinsic(self):
        for kind, style, expected in [('object', 'width:150pt;height:80pt', ('15000', '8000')),
                                      ('pict', '', ('75', '75'))]:
            with self.subTest(kind=kind):
                source = self._vml_preview_fixture(kind, style)
                mid, output = self.dir / (kind + '.hwpx'), self.dir / (kind + '-forward.docx')
                report = self.invoke('docx-to-hwpx', source, '-o', mid, '--verify')
                self.assertTrue(report['verification']['checks']['source_docx_semantics'])
                pictures = xmlpart(mid, SECTION).findall('.//hp:pic', NS)
                self.assertEqual(len(pictures), 2)  # Existing DrawingML plus exactly one VML preview.
                self.assertEqual((pictures[0].find('hp:sz', NS).get('width'),
                                  pictures[0].find('hp:sz', NS).get('height')), expected)
                self.assertIn('Preview text', ''.join(xmlpart(mid, SECTION).itertext()))
                self.assertTrue(any(x.get('feature') == 'vml_preview_layout' for x in report['warnings']))
                if kind == 'object':
                    self.assertTrue(any(x.get('feature') == 'ole_object_payload_skipped' for x in report['warnings']))
                else:
                    self.assertTrue(any(x.get('feature') == 'vml_preview_intrinsic_dimensions' for x in report['warnings']))
                forward = self.invoke('convert', mid, '-o', output, '--verify')
                assert_sdk_clean(self, forward['verification']['open_xml_sdk'])
                self.assertEqual(len(list(xmlpart(output, MAIN).iter('{http://schemas.openxmlformats.org/drawingml/2006/main}blip'))), 2)
                if kind == 'object':
                    from io import BytesIO
                    from PIL import Image
                    altered = self.dir / 'tampered.hwpx'
                    replacement = BytesIO()
                    Image.new('RGB', (1, 1), (255, 0, 0)).save(replacement, 'PNG')
                    with ZipFile(mid) as src, ZipFile(altered, 'w') as dst:
                        for entry in src.infolist():
                            dst.writestr(entry, replacement.getvalue() if entry.filename.startswith('BinData/') else src.read(entry))
                    self.assertFalse(verify_hwpx(altered, source_docx=source)['checks']['source_docx_semantics'])

    def test_external_preview_is_skipped_and_never_fetched(self):
        source = self._vml_preview_fixture('object', 'width:150pt;height:80pt', rid='remote')
        changed = self.dir / 'external.docx'
        def edit(root):
            rel = LX.SubElement(root, '{http://schemas.openxmlformats.org/package/2006/relationships}Relationship')
            rel.set('Id', 'remote'); rel.set('Type', R + '/image')
            rel.set('Target', 'https://example.invalid/preview.png'); rel.set('TargetMode', 'External')
        rewrite(source, changed, edit, part='word/_rels/document.xml.rels')
        mid = self.dir / 'external.hwpx'
        report = self.invoke('docx-to-hwpx', changed, '-o', mid, '--verify')
        self.assertTrue(any(x.get('feature') == 'external_or_missing_vml_image' for x in report['warnings']))
        self.assertEqual(len(xmlpart(mid, SECTION).findall('.//hp:pic', NS)), 1)
        self.assertIn('Preview text', ''.join(xmlpart(mid, SECTION).itertext()))
        self.assertTrue(verify_hwpx(mid, source_docx=changed)['ok'])

from hwp_docx_ai.hwpx_write_tables import _grid, _checked_borders, child, val
from hwp_docx_ai.hwpx_writer import docx_to_hwpx

def _grid_table_cell(span=1, merge=None, content=False, shade=None, border=None):
 cp=ET.Element(w('tcPr'))
 if span!=1:ET.SubElement(cp,w('gridSpan'),{w('val'):str(span)})
 if merge is not None:ET.SubElement(cp,w('vMerge'),{w('val'):merge})
 if shade:ET.SubElement(cp,w('shd'),{w('val'):'clear',w('fill'):shade})
 if border:
  b=ET.SubElement(cp,w('tcBorders'));ET.SubElement(b,w(border[0]),{w('val'):border[1]})
 return {'tcPr':cp,'blocks':[{'kind':'p','runs':[{'items':[{'kind':'text','text':'x'}]}]}] if content else []}

def _grid_table_fixture(rows,grid=(1000,1000)):
 return {'rows':[{'trPr':None,'cells':r} for r in rows],'grid':list(grid),'part':'word/document.xml'}

class TableGridRegression(unittest.TestCase):
 def setUp(self):
  tmp = tempfile.TemporaryDirectory(prefix='table_grid_')
  self.addCleanup(tmp.cleanup)
  self.dir = Path(tmp.name)
 def test_conflict_is_warned_and_both_edges_retained(self):
  t=_grid_table_fixture([[_grid_table_cell(border=('right','single')),_grid_table_cell(border=('left','double'))]])
  widths,origins=_grid(t); warnings=[];_checked_borders(t,widths,origins,warnings)
  self.assertEqual(val(child(origins[0][0]['borders'],'right')),'single')
  self.assertEqual(val(child(origins[0][1]['borders'],'left')),'double')
  self.assertEqual(warnings[0]['feature'],'adjacent_cell_borders');self.assertEqual(warnings[0]['count'],1)
 def test_merged_shading_and_side_appearance_warning(self):
  t=_grid_table_fixture([[_grid_table_cell(span=2,merge='restart',shade='AAAAAA',border=('left','single'))],
           [_grid_table_cell(span=2,merge='continue',shade='BBBBBB',border=('left','double'))]])
  widths,origins=_grid(t);warnings=[];_checked_borders(t,widths,origins,warnings)
  self.assertEqual(origins[0][0]['rowspan'],2)
  self.assertEqual({x['feature'] for x in warnings},{'merged_cell_border','merged_cell_shading'})
  self.assertEqual(val(origins[0][0]['shade'],'fill'),'AAAAAA')
 def test_malformed_geometry_and_content_still_rejected(self):
  cases=[_grid_table_fixture([[_grid_table_cell(merge='continue'),_grid_table_cell()]]), _grid_table_fixture([[_grid_table_cell(merge='restart'),_grid_table_cell()],[_grid_table_cell(merge='continue',content=True),_grid_table_cell()]]), _grid_table_fixture([[_grid_table_cell(span=3)]]), _grid_table_fixture([[_grid_table_cell()]],grid=(0,0))]
  for bad in cases:
   with self.subTest(bad=bad), self.assertRaises(ValueError):_grid(bad)
 def test_sparse_fixture_verified_and_nonempty_filler_detected(self):
  src=self.dir/'sparse-input.docx';changed=self.dir/'sparse.docx';out=self.dir/'sparse.hwpx';bad=self.dir/'sparse-tampered.hwpx'
  source_docx(src)
  def edit(root):
   ns={'w':w('x')[1:-2]};table=root.find('.//w:tbl',ns)
   xml='''<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr><w:tc><w:tcPr><w:tcBorders><w:right w:val="single"/></w:tcBorders></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcBorders><w:left w:val="double"/></w:tcBorders></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:trPr><w:gridAfter w:val="1"/></w:trPr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'''
   node=LX.fromstring(xml.encode())
   row=node.find('{%s}tr' % ns['w'])
   ex=LX.fromstring(('''<w:tblPrEx xmlns:w="%s"><w:tblCellMar><w:left w:type="dxa" w:w="15"/></w:tblCellMar><w:tblLook w:val="04A0"/></w:tblPrEx>''' % ns['w']).encode())
   row.insert(0,ex)
   table.getparent().replace(table,node)
  rewrite(src,changed,edit)
  result=docx_to_hwpx(changed,out,overwrite=True)
  self.assertTrue(result['ok'],result.get('error'));self.assertTrue(result['verification']['semantic_comparison']['equal'])
  self.assertEqual({x.get('feature') for x in result['warnings'] if x.get('kind','').startswith('degraded_table')},{'omitted_grid_slots','adjacent_cell_borders'})
  self.assertTrue(any(x.get('feature')=='table_row_properties' and x.get('properties')==['tblLook'] for x in result['warnings']))
  with ZipFile(out) as z, ZipFile(bad,'w') as dest:
   for info in z.infolist():
    data=z.read(info.filename)
    if info.filename=='Contents/section0.xml':
     root=ET.fromstring(data);filler=root.find('.//'+qn('hp','tbl')+'/'+qn('hp','tr')+'/'+qn('hp','tc'))
     self.assertEqual(filler.get('hasMargin'),'1')
     self.assertEqual(filler.find(qn('hp','cellMargin')).get('left'),'75')
     filler.find('.//'+qn('hp','t')).text='unexpected'
     data=ET.tostring(root,encoding='utf-8',xml_declaration=True)
    dest.writestr(info,data)
  self.assertFalse(verify_hwpx(bad,source_docx=changed)['checks']['source_docx_semantics'])


from hwp_docx_ai.docx_source import resolve_pct_grid
from hwp_docx_ai.pua_map import symbol_font_glyphs


def _pct_cell(kind, width, span=1, text='x'):
    span_xml = f'<w:gridSpan w:val="{span}"/>' if span != 1 else ''
    return (f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="{kind}"/>{span_xml}</w:tcPr>'
            f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>')


def _pct_table(grid, rows, layout=''):
    cols = ''.join(f'<w:gridCol w:w="{g}"/>' for g in grid)
    body = ''.join('<w:tr>' + ''.join(row) + '</w:tr>' for row in rows)
    return (f'<w:tbl xmlns:w="{W}"><w:tblPr><w:tblW w:w="5000" w:type="pct"/>{layout}</w:tblPr>'
            f'<w:tblGrid>{cols}</w:tblGrid>{body}</w:tbl>')


def _pct_parsed(xml):
    """Parse a table snippet into the docx_source row shape used by the resolver."""
    node = ET.fromstring(xml)
    rows = [{'trPr': tr.find(w('trPr')), 'cells': [{'tcPr': tc.find(w('tcPr'))} for tc in tr.findall(w('tc'))]}
            for tr in node.findall(w('tr'))]
    grid = [int(g.get(w('w'))) for g in node.find(w('tblGrid'))]
    return grid, node.find(w('tblPr')), rows


# Auto-fit table: cell pct widths 26/74/74 with a stale 224-twip gridCol.
_COLLAPSED_PCT_TABLE = ([2339, 6863, 224],
                  [[_pct_cell('pct', 1300, 2, 'Head'), _pct_cell('pct', 3700, 1, 'Body')],
                   [_pct_cell('pct', 1300, 1, 'Group'), _pct_cell('pct', 3700, 1, 'Item'),
                    _pct_cell('pct', 3700, 1, 'Detail')]])


class ModeAPolish(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory(prefix='mode_a_polish_')
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)

    def convert(self, source, output):
        result = docx_to_hwpx(source, output, overwrite=True)
        self.assertTrue(result['ok'], result.get('error'))
        self.assertTrue(result['verification']['ok'])
        return result

    def test_collapsed_grid_rebuilt_from_pct_widths(self):
        grid, tblpr, rows = _pct_parsed(_pct_table(*_COLLAPSED_PCT_TABLE))
        resolved = resolve_pct_grid(grid, tblpr, rows)
        self.assertEqual(sum(resolved), sum(grid))
        self.assertEqual(resolved, [1408, 4010, 4008])
        self.assertGreater(resolved[2], sum(grid) * 0.4)

    def test_pct_resolution_leaves_consistent_dxa_and_fixed_tables(self):
        consistent = ([1300, 3700], [[_pct_cell('pct', 1300), _pct_cell('pct', 3700)]])
        dxa = ([2339, 6863, 224], [[_pct_cell('dxa', 2339), _pct_cell('dxa', 6863), _pct_cell('dxa', 224)]])
        mixed = ([2339, 6863, 224], [[_pct_cell('pct', 1300), _pct_cell('pct', 3700), _pct_cell('dxa', 224)]])
        for name, (grid_in, rows_in), layout in (('consistent', consistent, ''), ('dxa', dxa, ''), ('mixed', mixed, ''),
                                                 ('fixed', _COLLAPSED_PCT_TABLE, '<w:tblLayout w:type="fixed"/>')):
            with self.subTest(name):
                grid, tblpr, rows = _pct_parsed(_pct_table(grid_in, rows_in, layout))
                self.assertIsNone(resolve_pct_grid(grid, tblpr, rows))

    def test_collapsed_pct_table_hwpx_width_and_verification(self):
        original, source, output = (self.dir / n for n in ('pct_original.docx', 'pct.docx', 'pct.hwpx'))
        source_docx(original)
        def edit(root):
            table = root.find('.//' + w('tbl'))
            table.getparent().replace(table, LX.fromstring(_pct_table(*_COLLAPSED_PCT_TABLE).encode()))
        rewrite(original, source, edit)
        result = self.convert(source, output)
        warnings = [x for x in result['warnings'] if x.get('feature') == 'collapsed_grid_pct_widths']
        self.assertEqual(len(warnings), 1)
        self.assertEqual(warnings[0]['source_grid'], [2339, 6863, 224])
        cells = xmlpart(output, SECTION).findall('.//hp:tbl/hp:tr/hp:tc', NS)
        widths = {(c.find('hp:cellAddr', NS).get('rowAddr'), c.find('hp:cellAddr', NS).get('colAddr')):
                  int(c.find('hp:cellSz', NS).get('width')) for c in cells}
        self.assertEqual(widths[('1', '2')], 4008 * 5)
        self.assertEqual(widths[('0', '0')], (1408 + 4010) * 5)

    def test_dxa_table_width_unchanged(self):
        original, output = self.dir / 'dxa.docx', self.dir / 'dxa.hwpx'
        source_docx(original)
        result = self.convert(original, output)
        self.assertFalse(any(x.get('feature') == 'collapsed_grid_pct_widths' for x in result['warnings']))
        outer = xmlpart(output, SECTION).find('.//hp:tbl', NS)
        self.assertEqual(int(outer.find('hp:sz', NS).get('width')), (1400 + 1600 + 1800) * 5)

    def test_symbol_font_bullet_glyphs(self):
        cases = [('\xa7', 'Wingdings', '▪'), ('l', 'Wingdings', '●'), ('n', 'Wingdings', '■'),
                 ('v', 'Wingdings', '❖'), ('\xfc', 'Wingdings', '✓'), ('\xb7', 'Symbol', '•'),
                 ('', 'Wingdings', '▪'), ('', 'Symbol', '•')]
        for text, font, expected in cases:
            with self.subTest(text=text, font=font):
                self.assertEqual(symbol_font_glyphs(text, font), (expected, []))
        self.assertEqual(symbol_font_glyphs('\xa7', 'Arial'), ('\xa7', []))
        self.assertEqual(symbol_font_glyphs('•', 'Symbol'), ('•', []))
        self.assertEqual(symbol_font_glyphs('P', 'Wingdings 2'), ('P', ['P']))

    def bullet(self, name, text, fonts):
        original, source, output = (self.dir / n for n in (name + '_original.docx', name + '.docx', name + '.hwpx'))
        source_docx(original)
        def change(root):
            lvl = root.find('.//' + w('lvl'))
            lvl.find(w('numFmt')).set(w('val'), 'bullet')
            lvl.find(w('lvlText')).set(w('val'), text)
            if fonts:
                rpr = LX.SubElement(lvl, w('rPr'))
                LX.SubElement(rpr, w('rFonts'), {w('ascii'): fonts, w('hAnsi'): fonts, w('hint'): 'default'})
        rewrite(original, source, change, part='word/numbering.xml')
        result = self.convert(source, output)
        return xmlpart(output, HEAD).find('.//hh:bullet', NS).get('char'), result

    def test_wingdings_section_sign_bullet_becomes_black_small_square(self):
        char, _ = self.bullet('wingdings', '\xa7', 'Wingdings')
        self.assertEqual(char, '▪')

    def test_non_symbol_font_section_sign_and_unmapped_bullets_kept(self):
        char, _ = self.bullet('arial', '\xa7', 'Arial')
        self.assertEqual(char, '\xa7')
        char, _ = self.bullet('nofont', '\xa7', None)
        self.assertEqual(char, '\xa7')
        char, result = self.bullet('wingdings2', 'P', 'Wingdings 2')
        self.assertEqual(char, 'P')
        warning = next(x for x in result['warnings'] if x.get('kind') == 'unmapped_symbol_bullet')
        self.assertEqual((warning['font'], warning['codes']), ('Wingdings 2', ['U+0050']))



class SourceFonts(unittest.TestCase):
    setUp = ConversionTests.setUp
    invoke = ConversionTests.invoke
    def test_font_metadata_options_and_word_byte_identity(self):
        from unittest.mock import patch
        from hwp_docx_ai.source_fonts import ITEM, read
        template = self.dir / 'template.hwpx'
        template_hwpx(template)
        original, plain = self.dir / 'original.docx', self.dir / 'plain.docx'
        self.invoke('convert', template, '-o', original)
        with patch('hwp_docx_ai.source_fonts.add_to_package'):
            self.invoke('convert', template, '-o', plain)
        with ZipFile(original) as a, ZipFile(plain) as b:
            rels = 'word/_rels/document.xml.rels'
            self.assertEqual({n: a.read(n) for n in a.namelist() if n.startswith('word/') and n != rels},
                             {n: b.read(n) for n in b.namelist() if n.startswith('word/') and n != rels})
            root = LX.fromstring(a.read(rels))
            extra, = [r for r in root if r.get('Target') == '../' + ITEM]
            self.assertTrue(extra.get('Type').endswith('/customXml'))
            root.remove(extra)
            self.assertEqual(LX.tostring(root, method='c14n'), LX.tostring(LX.fromstring(b.read(rels)), method='c14n'))
            self.assertEqual(read({ITEM: a.read(ITEM)}), 'Arial')
        edited = self.dir / 'edited.docx'
        def change(root):
            for run in root.iter(w('r')):
                rpr = run.find(w('rPr'))
                if rpr is None: rpr = LX.Element(w('rPr')); run.insert(0, rpr)
                fonts = rpr.find(w('rFonts'))
                if fonts is None: fonts = LX.SubElement(rpr, w('rFonts'))
                for slot in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
                    fonts.set(w(slot), '\ub9d1\uc740 \uace0\ub515' if slot == 'eastAsia' else 'Calibri')
        rewrite(original, edited, change)
        for option, expected in (((), '맑은 고딕'), (('--match-source-font',), 'Arial'), (('--keep-docx-fonts',), '\ub9d1\uc740 \uace0\ub515'), (('--target-font', 'HY\uc2e0\uba85\uc870'), 'HY\uc2e0\uba85\uc870')):
            out = self.dir / ((option[0] if option else 'default') + '.hwpx')
            result = self.invoke('docx-to-hwpx', edited, '-o', out, *option)
            head = xmlpart(out, HEAD)
            faces = {x.get('id'): x.get('face') for x in head.findall('.//hh:fontface[@lang="HANGUL"]/hh:font', NS)}
            refs = {x.get('id'): x.find('hh:fontRef', NS).get('hangul') for x in head.findall('.//hh:charPr', NS)}
            section = xmlpart(out, SECTION)
            used = {faces[refs[r.get('charPrIDRef')]] for r in section.findall('.//hp:run', NS) if any((t.text or '').strip() for t in r.findall('hp:t', NS))}
            self.assertIn(expected, used)
            self.assertEqual(used, {expected})
            self.assertEqual(result['source_font_restored']['font'], expected if option in (('--match-source-font',), ('--target-font', 'HY신명조')) else None)
        no_metadata = self.dir / 'no-metadata.hwpx'
        self.assertIsNone(self.invoke('docx-to-hwpx', plain, '-o', no_metadata)['source_font_restored']['font'])

    def test_synthetic_hwp5_profile_namespaces_and_restore(self):
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import hwp5_builder
        from hwp_docx_ai.source_fonts import ITEM, read
        source, prepared, edited = (self.dir / n for n in ('source.hwp', 'hwp5.docx', 'hwp5-edited.docx'))
        hwp5_builder.hwp5_file(source, [('\uac00\ub098\ub2e4 \ub77c\ub9c8\ubc14\uc0ac', 0), ('\uc544\uc790\ucc28 \uce74\ud0c0', 0)],
                               bullets=(), para_shapes=((0, 0),))
        report = self.invoke('convert', source, '-o', prepared, '--verify')
        self.assertTrue(report['verification']['ok'])
        assert_sdk_clean(self, report['verification']['open_xml_sdk'])
        with ZipFile(prepared) as z:
            self.assertIn(ITEM, z.namelist())
            self.assertEqual(read({ITEM: z.read(ITEM)}), 'Test Font')
            # Rewriting the package parts must keep their default OPC namespaces.
            for part, namespace in (('[Content_Types].xml', CT), ('_rels/.rels', P)):
                root = LX.fromstring(z.read(part))
                self.assertEqual(root.nsmap.get(None), namespace)
                self.assertTrue(all(isinstance(n.tag, str) and n.tag.startswith('{%s}' % namespace) for n in root))
        def change(root):
            for index, run in enumerate(root.iter(w('r'))):
                rpr = run.find(w('rPr'))
                if rpr is None: rpr = LX.Element(w('rPr')); run.insert(0, rpr)
                fonts = rpr.find(w('rFonts'))
                if fonts is None: fonts = LX.SubElement(rpr, w('rFonts'))
                for slot in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
                    fonts.set(w(slot), '\ub9d1\uc740 \uace0\ub515' if index % 2 else 'Calibri')
        rewrite(prepared, edited, change)
        out = self.dir / 'hwp5.hwpx'
        result = self.invoke('docx-to-hwpx', edited, '-o', out, '--verify', '--match-source-font')
        self.assertEqual(result['source_font_restored']['font'], 'Test Font')
        header = xmlpart(out, HEAD)
        faces = {x.get('id'): x.get('face') for x in header.findall('.//hh:fontface[@lang="HANGUL"]/hh:font', NS)}
        refs = {x.get('id'): x.find('hh:fontRef', NS).get('hangul') for x in header.findall('.//hh:charPr', NS)}
        section = xmlpart(out, SECTION)
        used = {faces[refs[r.get('charPrIDRef')]] for r in section.findall('.//hp:run', NS) if any((t.text or '').strip() for t in r.findall('hp:t', NS))}
        self.assertEqual(used, {'Test Font'})

    def test_hangul_body_outweighs_english_and_header(self):
        from types import SimpleNamespace
        from hwp_docx_ai.source_fonts import hwpx_profile, read, ITEM
        from io import BytesIO
        xml = ('<sec xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph">'
               '<hp:run charPrIDRef="0"><hp:t>' + 'A' * 2000 + '</hp:t></hp:run>'
               '<hp:run charPrIDRef="1"><hp:t>\uac00\ub098\ub2e4</hp:t></hp:run>'
               '<hp:header><hp:run charPrIDRef="0"><hp:t>' + '\uac00' * 500 + '</hp:t></hp:run></hp:header></sec>')
        refs = [LX.fromstring(b'<char xmlns:h="urn:hh"><h:fontRef hangul="0"/></char>'), LX.fromstring(b'<char xmlns:h="urn:hh"><h:fontRef hangul="1"/></char>')]
        buf = BytesIO()
        with ZipFile(buf, 'w') as z: z.writestr('section.xml', xml)
        buf.seek(0)
        with ZipFile(buf) as z:
            engine = SimpleNamespace(src=SimpleNamespace(sections=['section.xml'], z=z),
                styles=SimpleNamespace(maps={'charPr': {'0': refs[0], '1': refs[1]}}, faces={'hangul': {'0': 'English', '1': 'Korean'}}), subst={})
            self.assertEqual(read({ITEM: hwpx_profile(engine)}), 'Korean')

    def test_complex_script_font_uses_other_with_inheritance_and_overrides(self):
        from docx import Document
        from docx.enum.style import WD_STYLE_TYPE
        from hwp_docx_ai.source_fonts import embed
        doc = Document()
        style = doc.styles.add_style('Arabic', WD_STYLE_TYPE.PARAGRAPH)
        style._element.get_or_add_rPr().get_or_add_rFonts().set(w('cs'), 'Traditional Arabic')
        for i in range(4):
            p = doc.add_paragraph(style=style if i in (1, 2) else None)
            run = p.add_run('한글 ABC مرحبا')
            fonts = run._r.get_or_add_rPr().get_or_add_rFonts()
            fonts.set(w('eastAsia'), '굴림')
            fonts.set(w('ascii'), 'Arial')
            fonts.set(w('hAnsi'), 'Cambria')
            if i in (0, 2):
                fonts.set(w('cs'), 'Arabic Typesetting')
        src = self.dir / 'arabic.docx'
        doc.save(src)
        names = ['Arabic Typesetting', 'Traditional Arabic', 'Arabic Typesetting', 'Arial']
        for mode, options, forced in [('plain', (), None), ('source', ('--match-source-font',), '바탕'),
                                      ('keep', ('--keep-docx-fonts',), None),
                                      ('target', ('--target-font', '돋움'), '돋움')]:
            with self.subTest(mode=mode):
                if mode == 'source':
                    embed(src, {'바탕': 1}, {})
                out = self.dir / (mode + '.hwpx')
                self.invoke('docx-to-hwpx', src, '-o', out, '--verify', *options)
                hd = xmlpart(out, HEAD)
                pools = {f.get('lang').lower(): {e.get('id'): e.get('face') for e in f}
                         for f in hd.iter(qn('hh', 'fontface'))}
                refs = {c.get('id'): c.find(qn('hh', 'fontRef')) for c in hd.iter(qn('hh', 'charPr'))}
                used = [refs[r.get('charPrIDRef')] for r in xmlpart(out, SECTION).iter(qn('hp', 'run'))
                        if any('مرحبا' in (t.text or '') for t in r.findall(qn('hp', 't')))]
                for slot, expected in [('other', names), ('latin', ['Arial'] * 4), ('hangul', ['굴림'] * 4)]:
                    self.assertEqual([pools[slot][r.get(slot)] for r in used], [forced] * 4 if forced else expected)
                if mode == 'keep':
                    back = self.dir / 'back.docx'
                    report = self.invoke('convert', out, '-o', back, '--verify')
                    styles = {e.get(w('styleId')): e.find('w:rPr/w:rFonts', NS)
                              for e in xmlpart(back, 'word/styles.xml').iter(w('style'))}
                    actual = [styles[r.find('w:rPr/w:rStyle', NS).get(w('val'))].get(w('cs'))
                              for r in xmlpart(back, MAIN).iter(w('r')) if r.findtext(w('t')) == 'مرحبا']
                    self.assertEqual(actual, [report['font_substitutions'].get(name, name) for name in names])

    def test_source_font_counts_body_tails_and_cells_but_not_memo_contents(self):
        from unittest.mock import patch
        from docx import Document
        from hwp_docx_ai.source_fonts import ITEM as FONT_ITEM, hwpx_profile
        def face(run, name):
            fonts = run._r.get_or_add_rPr().get_or_add_rFonts()
            for slot in ('ascii', 'hAnsi', 'eastAsia'):
                fonts.set(w(slot), name)
        for case, text in (('tab', 'X\t나다'), ('line', 'X\n나다'), ('memo', '나다'), ('table', '나다')):
            with self.subTest(case=case):
                source = self.dir / (case + '.docx')
                template = source.with_suffix('.hwpx')
                doc = Document()
                p = doc.add_paragraph()
                run = p.add_run('가')
                face(run, '바탕')
                if case == 'memo':
                    extra = doc.add_comment(run, text=text, author='A').paragraphs[0].runs[-1]
                elif case == 'table':
                    extra = doc.add_table(1, 1).cell(0, 0).paragraphs[0].add_run(text)
                else:
                    extra = p.add_run(text)
                face(extra, '돋움')
                doc.save(source)
                self.invoke('docx-to-hwpx', source, '-o', template, '--verify')
                prepared = self.dir / (case + '-prepared.docx')
                self.invoke('convert', template, '-o', prepared, '--roundtrip-anchors', '--verify')
                expected = {'바탕': 1} if case == 'memo' else {'바탕': 1, '돋움': 2}
                dominant = '바탕' if case == 'memo' else '돋움'
                def counts(path):
                    with ZipFile(path) as z:
                        meta = LX.fromstring(z.read(FONT_ITEM))
                    return {n.get('name'): int(n.get('weight')) for n in meta.findall('{*}font')}
                self.assertEqual(counts(prepared), expected)
                new = self.dir / (case + '-new.hwpx')
                result = self.invoke('docx-to-hwpx', prepared, '-o', new, '--verify')
                self.assertEqual(result['source_font_restored']['source_font'], dominant)
                self.assertEqual(result['source_font_restored']['mode'], 'selective')
                uniform = self.dir / (case + '-uniform.hwpx')
                result = self.invoke('docx-to-hwpx', prepared, '-o', uniform, '--match-source-font', '--verify')
                self.assertEqual(result['source_font_restored']['font'], dominant)
                self.invoke('roundtrip', prepared, '--template', template, '-o', prepared.with_suffix('.hwpx'))
                if case != 'table':
                    old = self.dir / (case + '-old.docx')
                    with patch('hwp_docx_ai.source_fonts.hwpx_profile', lambda e: hwpx_profile(e, legacy=True)):
                        self.invoke('convert', template, '-o', old, '--roundtrip-anchors')
                    self.assertNotEqual(counts(old), expected)
                    self.invoke('roundtrip', old, '--template', template, '-o', old.with_suffix('.hwpx'))

    def test_source_font_uses_accepted_body_and_handles_legacy_missing_profile(self):
        from unittest.mock import patch
        from docx import Document
        from hwp_docx_ai.source_fonts import ITEM as FONT_ITEM, hwpx_profile
        for case in ('delete', 'insert', 'delete-table', 'tail-only'):
            with self.subTest(case=case):
                doc = Document()
                p = doc.add_paragraph()
                if case != 'tail-only':
                    p.add_run('가')._r.get_or_add_rPr().get_or_add_rFonts().set(w('eastAsia'), '바탕')
                if case == 'delete-table':
                    p = doc.add_table(1, 1).cell(0, 0).paragraphs[0]
                run = p.add_run('나다')
                run._r.get_or_add_rPr().get_or_add_rFonts().set(w('eastAsia'), '돋움')
                src, seed, template = (self.dir / (case + ext) for ext in ('.docx', '-seed.hwpx', '.hwpx'))
                doc.save(src)
                self.invoke('docx-to-hwpx', src, '-o', seed, '--verify')
                def change(root):
                    text = next(t for t in root.iter(qn('hp', 't')) if t.text == '나다')
                    if case == 'tail-only':
                        text.text = None
                        LX.SubElement(text, qn('hp', 'tab'), width='4000', leader='0', type='1').tail = '나다'
                        return
                    target = next(root.iter(qn('hp', 'tbl'))) if case == 'delete-table' else text
                    kind = 'insert' if case == 'insert' else 'delete'
                    for suffix, place in [('Begin', target.addprevious), ('End', target.addnext)]:
                        ctrl = LX.Element(qn('hp', 'ctrl'))
                        LX.SubElement(ctrl, qn('hp', kind + suffix), Id='7')
                        place(ctrl)
                rewrite(seed, template, change, SECTION)
                prepared = self.dir / (case + '-prepared.docx')
                self.invoke('convert', template, '-o', prepared, '--roundtrip-anchors', '--verify')
                with ZipFile(prepared) as z:
                    meta = LX.fromstring(z.read(FONT_ITEM))
                    shown = ''.join(LX.fromstring(z.read(MAIN)).itertext(w('t')))
                self.assertEqual(shown, '가' if case.startswith('delete') else '나다' if case == 'tail-only' else '가나다')
                self.assertEqual(meta.get('dominant'), '바탕' if case.startswith('delete') else '돋움')
                self.invoke('roundtrip', prepared, '--template', template, '-o', prepared.with_suffix('.hwpx'))
                old = self.dir / (case + '-old.docx')
                with patch('hwp_docx_ai.source_fonts.hwpx_profile', lambda e: hwpx_profile(e, legacy=True)):
                    self.invoke('convert', template, '-o', old, '--roundtrip-anchors')
                with ZipFile(old) as z:
                    self.assertEqual(FONT_ITEM in z.namelist(), case != 'tail-only')
                self.invoke('roundtrip', old, '--template', template, '-o', old.with_suffix('.hwpx'))
                if case == 'tail-only':
                    def drop_digest(root):
                        manifest = json.loads(base64.b64decode(root.text))
                        del manifest['protected'][FONT_ITEM]
                        root.text = base64.b64encode(json.dumps(manifest).encode()).decode()
                    damaged = self.dir / 'damaged.docx'
                    rewrite(prepared, damaged, drop_digest, ITEM)
                    rep = self.invoke('roundtrip', damaged, '--template', template, '-o', self.dir / 'bad.hwpx', exit_code=1)
                    self.assertEqual(rep['error_code'], 'ANCHORS_LOST')

    def test_anchored_new_and_legacy_metadata_projections(self):
        from unittest.mock import patch
        template = self.dir / 'template.hwpx'
        template_hwpx(template)
        for legacy in (False, True):
            docx = self.dir / ('legacy.docx' if legacy else 'new.docx')
            if legacy:
                with patch('hwp_docx_ai.source_fonts.add_to_package'):
                    self.invoke('convert', template, '--roundtrip-anchors', '-o', docx)
            else:
                self.invoke('convert', template, '--roundtrip-anchors', '-o', docx)
            self.invoke('roundtrip', docx, '--template', template, '-o', docx.with_suffix('.hwpx'))


class StylesGridFooter(unittest.TestCase):
    setUp = ConversionTests.setUp
    invoke = ConversionTests.invoke

    def test_border_styles_and_approximations(self):
        from hwp_docx_ai.hwpx_write_styles import StylePool
        document = {'sections': [], 'diagnostics': []}
        pool = StylePool(document)
        styles = {'thinThickSmallGap': 'SLIM_THICK', 'thickThinSmallGap': 'THICK_SLIM',
                  'thinThickThinSmallGap': 'SLIM_THICK_SLIM', 'doubleWave': 'DOUBLE_WAVE',
                  'thinThickMediumGap': 'SLIM_THICK', 'thickThinLargeGap': 'THICK_SLIM',
                  'triple': 'SLIM_THICK_SLIM', 'unexpectedBorder': 'SOLID'}
        for style, expected in styles.items():
            with self.subTest(style=style):
                borders = ET.Element(w('tblBorders'))
                ET.SubElement(borders, w('left'), {w('val'): style})
                ident = pool.border_id(borders)
                node = next(x for x in pool.refs.find(qn('hh', 'borderFills')) if x.get('id') == ident)
                self.assertEqual(node.find(qn('hh', 'leftBorder')).get('type'), expected)
        warnings = {d.get('source_style') for d in document['diagnostics'] if d.get('feature') == 'border_style'}
        self.assertEqual(warnings, {'thinThickMediumGap', 'thickThinLargeGap', 'triple', 'unexpectedBorder'})
        borders = ET.Element(w('tblBorders'))
        ET.SubElement(borders, w('tr2bl'), {w('val'): 'unknownDiagonal'})
        pool.border_id(borders)
        self.assertTrue(any(d.get('source_style') == 'unknownDiagonal' for d in document['diagnostics']))

    def test_nonpositive_grid_preserves_total_when_possible(self):
        from hwp_docx_ai.hwpx_write_tables import _grid
        def table(widths):
            return {'grid': widths, 'part': 'word/document.xml',
                    'rows': [{'cells': [{'tcPr': None, 'blocks': []} for _ in widths]}]}
        for source, expected in [([10, 0, 5], [9, 1, 5]), ([0, -4], [1, 1]), ([2, 0, 0], [1, 1, 1])]:
            with self.subTest(source=source):
                diagnostics = []
                result, _ = _grid(table(source), diagnostics)
                self.assertEqual(result, expected)
                self.assertEqual(diagnostics[0]['source_grid'], source)
                self.assertEqual(diagnostics[0]['resolved_grid'], expected)
        diagnostics = []
        self.assertEqual(_grid(table([10, 5]), diagnostics)[0], [10, 5])
        self.assertEqual(diagnostics, [])

    def test_footer_literal_text_surrounds_page_field(self):
        original, source, hwpx, result = (self.dir / n for n in
                                          ('base.docx', 'source.docx', 'out.hwpx', 'out.docx'))
        source_docx(original)
        def edit(root):
            root[:] = []
            p = LX.SubElement(root, w('p'))
            run = LX.SubElement(p, w('r'))
            text = LX.SubElement(run, w('t'))
            text.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            text.text = '- '
            LX.SubElement(p, w('fldSimple'), {w('instr'): ' PAGE '})
            run = LX.SubElement(p, w('r'))
            text = LX.SubElement(run, w('t'))
            text.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            text.text = ' -'
        rewrite(original, source, edit, part='word/footer1.xml')
        self.invoke('docx-to-hwpx', source, '-o', hwpx, '--verify')
        self.invoke('convert', hwpx, '-o', result, '--verify')
        with ZipFile(result) as z:
            footer = LX.fromstring(z.read('word/footer1.xml'))
        events = []
        for node in footer.iter():
            if node.tag == w('fldSimple'):
                events.append(('field', (node.get(w('instr')) or '').strip()))
            elif node.tag == w('t') and not any(a.tag == w('fldSimple') for a in node.iterancestors()):
                value = node.text or ''
                if events and events[-1][0] == 'text':
                    events[-1] = ('text', events[-1][1] + value)
                else:
                    events.append(('text', value))
        self.assertEqual(events, [('text', '- '), ('field', 'PAGE'), ('text', ' -')])



from hwp_docx_ai.hwpx_roundtrip import _bookmarks, embed_anchors, _hash
from hwp_docx_ai.converter_hwpx import Engine
from hwp_docx_ai.hwpx_xml import Source

class AnchorFixTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory(prefix='anchor_fix_'); self.addCleanup(tmp.cleanup); self.dir = Path(tmp.name)
    def invoke(self, *args, code=0):
        output = StringIO()
        with redirect_stdout(output): actual = main([str(a) for a in args] + ['--json'])
        self.assertEqual(actual, code, output.getvalue()); return json.loads(output.getvalue())
    def test_title_page_switch_is_reported_even_with_unchanged_story_references(self):
        from docx import Document
        for enabled in (False, True):
            source, template, prepared, edit = (self.dir / f'{enabled}-{name}' for name in
                                                 ('src.docx', 'src.hwpx', 'prepared.docx', 'edit.docx'))
            doc = Document()
            doc.sections[0].header.paragraphs[0].text = 'Header'
            doc.sections[0].different_first_page_header_footer = enabled
            doc.add_paragraph('First')
            doc.add_paragraph('Second')
            doc.save(source)
            self.invoke('docx-to-hwpx', source, '-o', template, '--verify')
            self.invoke('convert', template, '-o', prepared, '--roundtrip-anchors', '--verify')
            for position in ('single', 'head', 'tail'):
                for value in (None, 'false', '1'):
                    with self.subTest(enabled=enabled, position=position, value=value):
                        def change(root):
                            body = root.find(w('body'))
                            section = body.find(w('sectPr'))
                            if position != 'single':
                                head = deepcopy(section)
                                body.find('w:p/w:pPr', NS).append(head)
                                if position == 'head':
                                    section = head
                            if enabled:
                                section.remove(section.find(w('titlePg')))
                            if value is not None:
                                LX.SubElement(section, w('titlePg'), {w('val'): value})
                        rewrite(prepared, edit, change)
                        dest = self.dir / f'{enabled}-{position}-{value}.hwpx'
                        args = ('roundtrip', edit, '--template', template, '-o', dest, '--verify')
                        if enabled == (value == '1'):
                            self.assertEqual(self.invoke(*args)['unapplied'], [])
                            continue
                        result = self.invoke(*args, code=1)
                        self.assertFalse(dest.exists())
                        partial = self.invoke(*args, '--allow-partial')
                        for report in (result, partial):
                            miss, = report['unapplied']
                            self.assertEqual(miss['reason'], 'SECTION_TITLE_PAGE_NOT_APPLIED')
                            self.assertEqual(miss['where'], 'Section 2' if position == 'tail' else 'Section 1')

    def test_split_keeps_inherited_references_and_reports_swapped_stories(self):
        from docx import Document
        source, template, prepared, edit = (self.dir / name for name in
                                            ('src.docx', 'src.hwpx', 'prepared.docx', 'edit.docx'))
        doc = Document()
        doc.settings.odd_and_even_pages_header_footer = True
        for kind in ('header', 'footer'):
            getattr(doc.sections[0], kind).paragraphs[0].text = kind + ' A'
            getattr(doc.sections[0], 'even_page_' + kind).paragraphs[0].text = kind + ' B'
        doc.add_paragraph('First')
        doc.add_paragraph('Second')
        doc.save(source)
        self.invoke('docx-to-hwpx', source, '-o', template, '--verify')
        self.invoke('convert', template, '-o', prepared, '--roundtrip-anchors', '--verify')
        for case, expected in [('single', None), ('inherit', None), ('same', None),
                               ('continuous', 'SECTION_PROPERTIES_CHANGED'),
                               ('head-odd', 'SECTION_START_NOT_APPLIED'),
                               ('header', 'SECTION_REFERENCE_NOT_APPLIED'),
                               ('footer', 'SECTION_REFERENCE_NOT_APPLIED')]:
            with self.subTest(case=case):
                def change(root):
                    body = root.find(w('body'))
                    tail = body.find(w('sectPr'))
                    if case != 'single':
                        head = deepcopy(tail)
                        body.find('w:p/w:pPr', NS).append(head)
                        if case == 'head-odd':
                            head.find(w('pgSz')).addprevious(LX.Element(w('type'), {w('val'): 'oddPage'}))
                    if case == 'inherit':
                        for ref in list(tail):
                            if ref.tag in (w('headerReference'), w('footerReference')):
                                tail.remove(ref)
                    if case in ('header', 'footer'):
                        first, second = tail.findall(w(case + 'Reference'))
                        rid = '{%s}id' % R
                        first.attrib[rid], second.attrib[rid] = second.get(rid), first.get(rid)
                    kind = 'continuous' if case == 'continuous' else 'nextPage'
                    tail.find(w('pgSz')).addprevious(LX.Element(w('type'), {w('val'): kind}))
                rewrite(prepared, edit, change)
                dest = self.dir / (case + '.hwpx')
                args = ('roundtrip', edit, '--template', template, '-o', dest, '--verify')
                if expected is None:
                    self.assertEqual(self.invoke(*args)['unapplied'], [])
                    with ZipFile(dest) as z:
                        self.assertEqual('Contents/section1.xml' in z.namelist(), case != 'single')
                else:
                    result = self.invoke(*args, code=1)
                    self.assertFalse(dest.exists())
                    self.assertIn(expected, [u['reason'] for u in result['unapplied']])
                    partial = self.invoke(*args, '--allow-partial')
                    self.assertIn(expected, [u['reason'] for u in partial['unapplied']])

    def floating_picture_template(self, horizontal, vertical, offsets=('0', '127000'), *, repeat=False):
        from docx import Document
        from io import BytesIO
        source, template = self.dir / 'picture.docx', self.dir / 'picture.hwpx'
        doc = Document()
        doc.add_paragraph('Heading')
        doc.add_paragraph('Editable')
        inline = doc.add_paragraph().add_run().add_picture(BytesIO(PNG))._inline
        wp = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
        inline.tag = wp + 'anchor'
        inline.attrib.update(dict(simplePos='0', relativeHeight='1', behindDoc='0', locked='0',
                                  layoutInCell='1', allowOverlap='1'))
        inline.insert(0, LX.Element(wp + 'simplePos', x='0', y='0'))
        for index, (axis, ref, offset) in enumerate([('H', horizontal, offsets[0]), ('V', vertical, offsets[1])], 1):
            position = LX.Element(wp + 'position' + axis, relativeFrom=ref)
            LX.SubElement(position, wp + 'posOffset').text = offset
            inline.insert(index, position)
        inline.find(wp + 'docPr').addprevious(LX.Element(wp + 'wrapNone'))
        if repeat:
            second = deepcopy(inline.getparent())
            second.find('.//' + wp + 'docPr').set('id', '2')
            second.find('.//' + wp + 'positionV')[0].text = '254000'
            doc.add_paragraph().add_run()._r.append(second)
        doc.save(source)
        self.invoke('docx-to-hwpx', source, '-o', template, '--verify', '--overwrite')
        return template

    def test_floating_picture_margin_and_paper_origins_are_independent(self):
        wp = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
        for horizontal, vertical in [('page', 'page'), ('margin', 'page'), ('page', 'margin'), ('margin', 'margin')]:
            with self.subTest(horizontal=horizontal, vertical=vertical):
                template = self.floating_picture_template(horizontal, vertical)
                pos = xmlpart(template, SECTION).find('.//hp:pic/hp:pos', NS)
                relative = {'page':'PAPER', 'margin':'PAGE'}
                self.assertEqual((pos.get('horzRelTo'), pos.get('vertRelTo')), (relative[horizontal], relative[vertical]))
                prepared = self.dir / 'prepared.docx'
                self.invoke('convert', template, '-o', prepared, '--roundtrip-anchors', '--verify', '--overwrite')
                anchor = xmlpart(prepared, MAIN).find('.//' + wp + 'anchor')
                h, v = [anchor.find(wp + 'position' + axis) for axis in ('H', 'V')]
                self.assertEqual((h.get('relativeFrom'), v.get('relativeFrom')), (horizontal, vertical))
                self.assertEqual(h.findtext(wp + 'align'), 'left')
                self.assertEqual(v.findtext(wp + 'posOffset'), '127000')

    def test_signed_margin_offsets_and_previous_picture_projections(self):
        from hwp_docx_ai.source_fonts import add_to_package
        wp = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
        template = self.floating_picture_template('margin', 'margin', ('-360000', '-127000'))
        current, prior, output = (self.dir / n for n in ('new.docx', 'old.docx', 'saved.hwpx'))
        self.invoke('convert', template, '-o', current, '--roundtrip-anchors', '--verify')
        picture = xmlpart(current, MAIN).find('.//' + wp + 'anchor')
        for axis, expected in [('H', -2835 * 127), ('V', -127000)]:
            position = picture.find(wp + 'position' + axis)
            self.assertEqual(position.get('relativeFrom'), 'margin')
            self.assertEqual(int(position.findtext(wp + 'posOffset')), expected)
        for empty_stories in (False, True):
            with self.subTest(empty_stories=empty_stories), ZipFile(template) as original:
                engine = Engine(Source(original), True, True, legacy_page_origin=True)
                engine.convert()
                add_to_package(engine)
                embed_anchors(engine, _hash(template.read_bytes()), empty_stories=empty_stories)
                engine.pkg.save(prior)
                root = xmlpart(prior, MAIN)
                first = root.find(w('body') + '/' + w('p'))
                self.assertEqual(first.find(w('bookmarkStart')) is not None, empty_stories)
                anchor = root.find('.//' + wp + 'anchor')
                for axis, expected in [('H', 'left'), ('V', 'top')]:
                    position = anchor.find(wp + 'position' + axis)
                    self.assertEqual(position.get('relativeFrom'), 'page')
                    self.assertEqual(position.findtext(wp + 'align'), expected)
                self.invoke('roundtrip', prior, '--template', template, '-o', output, '--verify', '--overwrite')
                self.assertEqual(output.read_bytes(), template.read_bytes())
                # Force the alignment path, which must compare with the old
                # baseline and not the new margin-based forward projection.
                edited = self.dir / 'old-resaved.docx'
                def change_text(root):
                    p = next(p for p in root.iter(w('p')) if any(t.text == 'Editable' for t in p.iter(w('t'))))
                    for mark in list(p.iter(w('bookmarkStart'), w('bookmarkEnd'))):
                        p.remove(mark)
                    p.find('.//' + w('t')).text = 'Changed'
                rewrite(prior, edited, change_text)
                result = self.invoke('roundtrip', edited, '--template', template, '-o', output, '--verify', '--overwrite')
                self.assertEqual(result['path'], 'aligned')
                self.assertEqual(result['unapplied'], [])

    def test_existing_floating_picture_edits_are_reported(self):
        template = self.floating_picture_template('margin', 'page')
        prepared, edited = self.dir / 'prepared.docx', self.dir / 'edited.docx'
        self.invoke('convert', template, '-o', prepared, '--roundtrip-anchors')
        wp = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
        for change in ('origin', 'align', 'offset'):
            with self.subTest(change=change):
                def move(root):
                    anchor = root.find('.//' + wp + 'anchor')
                    if change == 'origin':
                        anchor.find(wp + 'positionH').set('relativeFrom', 'page')
                    elif change == 'align':
                        anchor.find('.//' + wp + 'align').text = 'right'
                    else:
                        anchor.find('.//' + wp + 'posOffset').text = '127064'
                    next(t for t in root.iter(w('t')) if t.text == 'Editable').text = 'Updated'
                rewrite(prepared, edited, move)
                dest = self.dir / (change + '.hwpx')
                args = ('roundtrip', edited, '--template', template, '-o', dest, '--verify')
                blocked = self.invoke(*args, code=1)
                self.assertFalse(dest.exists())
                self.assertEqual([u['reason'] for u in blocked['unapplied']], ['PICTURE_POSITION_NOT_APPLIED'])
                partial = self.invoke(*args, '--allow-partial')
                self.assertEqual(partial['fidelity'], 'template_patched_partial')
                self.assertEqual([u['reason'] for u in partial['unapplied']], ['PICTURE_POSITION_NOT_APPLIED'])
                self.assertIn('Updated', ''.join(xmlpart(dest, SECTION).itertext()))
                self.assertEqual(xmlpart(dest, SECTION).find('.//hp:pic/hp:pos', NS).attrib,
                                 xmlpart(template, SECTION).find('.//hp:pic/hp:pos', NS).attrib)

    def test_existing_floating_crop_is_compared_by_value(self):
        template = self.floating_picture_template('margin', 'page')
        cropped, prepared, edited = (self.dir / name for name in ('cropped.hwpx', 'before.docx', 'edit.docx'))
        def crop(root):
            pic = root.find('.//hp:pic', NS)
            pic.find('hp:imgDim', NS).set('dimwidth', '10000')
            pic.find('hp:imgClip', NS).attrib.update({'left': '1000', 'right': '10000'})
        rewrite(template, cropped, crop, SECTION)
        self.invoke('convert', cropped, '-o', prepared, '--roundtrip-anchors')
        for value in ('10%', '10000', None, '0', '20000', 'omit_zero'):
            with self.subTest(value=value):
                def change(root):
                    rect = root.find('.//{*}srcRect')
                    self.assertEqual(rect.get('l'), '10000')
                    if value == 'omit_zero':
                        for key in ('t', 'b'):
                            self.assertEqual(rect.attrib.pop(key), '0')
                    elif value is None:
                        rect.getparent().remove(rect)
                    else:
                        rect.set('l', value)
                rewrite(prepared, edited, change)
                dest = self.dir / f'crop-{value}.hwpx'
                args = ('roundtrip', edited, '--template', cropped, '-o', dest, '--verify')
                if value == 'omit_zero':
                    result = self.invoke(*args)
                    self.assertEqual(result['unapplied'], [])
                    self.assertNotIn('FORMATTING_CHANGE_NOT_APPLIED', [w['code'] for w in result['warnings']])
                    self.assertEqual(dest.read_bytes(), cropped.read_bytes())
                elif value in ('10%', '10000'):
                    self.assertEqual(self.invoke(*args)['unapplied'], [])
                else:
                    blocked = self.invoke(*args, code=1)
                    self.assertFalse(dest.exists())
                    partial = self.invoke(*args, '--allow-partial')
                    for report in (blocked, partial):
                        self.assertEqual([u['reason'] for u in report['unapplied']], ['PICTURE_CROP_NOT_APPLIED'])
                self.assertEqual(xmlpart(dest, SECTION).find('.//hp:imgClip', NS).get('left'), '1000')

    def test_existing_floating_orientation_distinguishes_full_turn(self):
        template = self.floating_picture_template('margin', 'page')
        prepared, edited = (self.dir / n for n in ('prepared.docx', 'edited.docx'))
        self.invoke('convert', template, '-o', prepared, '--roundtrip-anchors')
        for key, value in (('rot', '21600000'), ('flipH', 'false'), ('rot', '-5400000'), ('flipV', 'true')):
            with self.subTest(key=key, value=value):
                def change(root):
                    root.find('.//{*}anchor//{*}xfrm').set(key, value)
                rewrite(prepared, edited, change)
                dest = self.dir / f'{key}-{value}.hwpx'
                args = ('roundtrip', edited, '--template', template, '-o', dest, '--verify')
                if value in ('21600000', 'false'):
                    self.assertEqual(self.invoke(*args)['unapplied'], [])
                else:
                    blocked = self.invoke(*args, code=1)
                    self.assertFalse(dest.exists())
                    partial = self.invoke(*args, '--allow-partial')
                    for report in (blocked, partial):
                        item, = report['unapplied']
                        self.assertEqual(item['reason'], 'PICTURE_TRANSFORM_NOT_APPLIED')
                        self.assertEqual(item['attributes'], [key])
                self.assertEqual(dest.read_bytes(), template.read_bytes())

    def test_picture_positions_are_ordered_for_repeated_media(self):
        template = self.floating_picture_template('margin', 'page', repeat=True)
        prepared, edited, out = (self.dir / n for n in ('prepared.docx', 'edited.docx', 'out.hwpx'))
        self.invoke('convert', template, '-o', prepared, '--roundtrip-anchors')
        def swap(root):
            embeds = [b.get('{%s}embed' % R) for b in root.iter('{*}blip')]
            self.assertEqual(len(embeds), 2)
            self.assertEqual(embeds[0], embeds[1])
            first, second = [node[0] for node in root.iter('{*}positionV')]
            self.assertNotEqual(first.text, second.text)
            first.text, second.text = second.text, first.text
        rewrite(prepared, edited, swap)
        blocked = self.invoke('roundtrip', edited, '--template', template, '-o', out, code=1)
        self.assertFalse(out.exists())
        self.assertEqual([u['reason'] for u in blocked['unapplied']], ['PICTURE_POSITION_NOT_APPLIED'] * 2)

    def test_existing_picture_resave_ignores_renumbering_and_subunit_rounding(self):
        template = self.floating_picture_template('margin', 'page')
        prepared, edited, out = (self.dir / n for n in ('prepared.docx', 'edited.docx', 'out.hwpx'))
        self.invoke('convert', template, '-o', prepared, '--roundtrip-anchors')
        wp = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
        with ZipFile(prepared) as z:
            parts = {k: z.read(k) for k in z.namelist()}
        rels = 'word/_rels/document.xml.rels'
        relroot = LX.fromstring(parts[rels])
        rel = next(r for r in relroot if r.get('Type').endswith('/image'))
        rel.set('Id', 'rIdNew')
        root = LX.fromstring(parts[MAIN])
        anchor = root.find('.//' + wp + 'anchor')
        anchor.find('.//{*}blip').set('{%s}embed' % R, 'rIdNew')
        anchor.find(wp + 'docPr').set('id', '99')
        anchor.find(wp + 'simplePos').set('x', '999')
        anchor.set('{http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing}anchorId', '12345678')
        zero = anchor.find('.//' + wp + 'align')
        zero.tag = wp + 'posOffset'
        zero.text = '-1'
        anchor.find(wp + 'positionV')[0].text = '127001'
        parts[MAIN], parts[rels] = LX.tostring(root), LX.tostring(relroot)
        with ZipFile(edited, 'w') as z:
            for name, value in parts.items():
                z.writestr(name, value)
        result = self.invoke('roundtrip', edited, '--template', template, '-o', out, '--verify')
        self.assertEqual(result['unapplied'], [])
        self.assertEqual(out.read_bytes(), template.read_bytes())

    def test_nested_shape_bookmark_belongs_only_to_inner_paragraph(self):
        root=LX.Element(w('document')); body=LX.SubElement(root,w('body')); outer=LX.SubElement(body,w('p'))
        run=LX.SubElement(outer,w('r')); box=LX.SubElement(run,w('txbxContent')); inner=LX.SubElement(box,w('p'))
        LX.SubElement(inner,w('bookmarkStart'),{w('name'):'DbINNER',w('id'):'1'})
        LX.SubElement(inner,w('bookmarkEnd'),{w('id'):'1'})
        self.assertEqual(_bookmarks(root),{'DbINNER':[inner]})
        LX.SubElement(outer,w('bookmarkStart'),{w('name'):'DbOUTER',w('id'):'2'})
        self.assertEqual(_bookmarks(root),{'DbOUTER':[outer], 'DbINNER':[inner]})
    def test_empty_text_with_column_control_roundtrips_without_losing_control(self):
        base,source,prepared,edited,out=(self.dir/n for n in ('base.hwpx','source.hwpx','prepared.docx','edited.docx','out.hwpx'))
        template_hwpx(base); hp='{http://www.hancom.co.kr/hwpml/2011/paragraph}'
        def add_control(root):
            p=next(root.iter(hp+'tc')).find('.//'+hp+'p'); run=p.find(hp+'run'); run.find(hp+'t').text=None
            ctrl=LX.Element(hp+'ctrl'); LX.SubElement(ctrl,hp+'colPr',id='',type='NEWSPAPER',layout='LEFT',colCount='1',sameSz='1',sameGap='0')
            ctrlrun=LX.Element(hp+'run',charPrIDRef='0'); ctrlrun.append(ctrl); p.insert(0,ctrlrun)
        rewrite(base,source,add_control,part=SECTION)
        # Public manifests emitted before editable empty slots remain valid.
        old_public=self.dir/'old-public.docx'
        with ZipFile(source) as z:
            engine=Engine(Source(z),True,True); engine.convert()
            embed_anchors(engine,_hash(source.read_bytes()),old_projection=True); engine.pkg.save(old_public)
        self.assertTrue(self.invoke('roundtrip',old_public,'--template',source,'-o',self.dir/'old-public.hwpx','--verify')['ok'])
        self.invoke('convert',source,'--roundtrip-anchors','-o',prepared)
        def edit(root):
            p=next(root.iter(w('tc'))).find('.//'+w('p'))
            self.assertIsNotNone(p.find(w('bookmarkStart'))); t=p.find('.//'+w('t')); self.assertIsNotNone(t); t.text='Inserted'
        rewrite(prepared,edited,edit)
        result=self.invoke('roundtrip',edited,'--template',source,'-o',out,'--verify'); self.assertTrue(result['verification']['ok'])
        p=next(xmlpart(out,SECTION).iter(hp+'tc')).find('.//'+hp+'p')
        self.assertEqual(p.find('.//'+hp+'t').text,'Inserted'); self.assertIsNotNone(p.find('.//'+hp+'colPr'))
if __name__ == '__main__':
    unittest.main()
