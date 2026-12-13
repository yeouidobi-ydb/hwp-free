"""Accepted revisions, chart relationships and equation warnings in HWPX conversion."""
import io
import posixpath
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from hwp_docx_ai.converter_hwpx import convert_to_docx
from hwp_docx_ai.hwpx_charts import series_signature
from hwp_docx_ai.hwpx_image_checks import check_images
from hwp_docx_ai.hwpx_xml import NS, q, xml
from hwp_docx_ai.verifier import read_doc, source_model, verify

P="http://www.hancom.co.kr/hwpml/2016/paragraph"
H="http://www.hancom.co.kr/hwpml/2011/head"
F="http://www.idpf.org/2007/opf"
R="http://schemas.openxmlformats.org/package/2006/relationships"
C=NS["c"]
OFF=NS["r"]


def package(path, body, items="", extra=None):
    manifest=f'<package xmlns="{F}"><manifest><item id="h" href="header.xml" media-type="application/xml"/><item id="s" href="section0.xml" media-type="application/xml"/>{items}</manifest><spine><itemref idref="h"/><itemref idref="s"/></spine></package>'
    section=f'<sec xmlns="{P}">{body}</sec>'
    with ZipFile(path,"w") as z:
        z.writestr("Contents/content.hpf",manifest)
        z.writestr("Contents/header.xml",f'<head xmlns="{H}"><charPr id="0" height="1000"/></head>')
        z.writestr("Contents/section0.xml",section)
        for name,data in (extra or {}).items():z.writestr(name,data)


def para(body):
    return f'<p><run charPrIDRef="0">{body}</run></p>'


def tbl(content):
    return f'<tbl id="t" colCnt="1" rowCnt="1"><sz width="4000" height="1000"/><tr><tc><cellAddr rowAddr="0" colAddr="0"/><cellSpan rowSpan="1" colSpan="1"/><cellSz width="4000" height="1000"/><subList>{content}</subList></tc></tr></tbl>'


class HwpxRevisionsAndCharts(unittest.TestCase):
    def test_verify_inline_picture_owner_in_plain_and_merged_cells(self):
        from copy import deepcopy
        from docx import Document
        from docx.shared import Mm
        from lxml import etree as ET
        from PIL import Image
        from hwp_docx_ai.hwpx_writer import docx_to_hwpx

        with tempfile.TemporaryDirectory() as tmp:
            for kind in ('plain', 'empty', 'horizontal', 'vertical', 'nested'):
                seed, src, out, edited = (Path(tmp) / f'{kind}{suffix}' for suffix in
                                          ('-seed.docx', '.hwpx', '.docx', '-edit.docx'))
                doc = Document()
                table = doc.add_table(2, 3)
                cell = table.cell(0, 0)
                if kind == 'horizontal':
                    cell.merge(table.cell(0, 1))
                if kind == 'vertical':
                    cell.merge(table.cell(1, 0))
                if kind == 'nested':
                    cell = cell.add_table(1, 2).cell(0, 0)
                p = cell.paragraphs[0]
                if kind != 'empty':
                    p.add_run('12')
                stream = io.BytesIO()
                Image.new('RGB', (15, 20), 'navy').save(stream, 'PNG')
                p.add_run().add_picture(stream, width=Mm(4), height=Mm(5))
                doc.save(seed)
                self.assertTrue(docx_to_hwpx(seed, src)['published'])
                convert_to_docx(src, out)
                main, rels = 'word/document.xml', 'word/_rels/document.xml.rels'
                with ZipFile(out) as z:
                    parts = {name: z.read(name) for name in z.namelist()}
                for mode in ('split', 'renumber', 'move'):
                    with self.subTest(kind=kind, mode=mode):
                        root, links = xml(parts[main]), xml(parts[rels])
                        blip, = root.iter(q('a:blip'))
                        run = next(blip.iterancestors(q('w:r')))
                        owner = next(run.iterancestors(q('w:tc')))
                        if mode == 'split' and kind != 'empty':
                            txt = next(run.getparent().iter(q('w:t')))
                            txt.text = '1'
                            extra = deepcopy(txt.getparent())
                            extra.find(q('w:t')).text = '2'
                            txt.getparent().addnext(extra)
                        if mode == 'renumber':
                            node = next(r for r in links if r.get('Id') == blip.get(q('r:embed')))
                            node.set('Id', 'rIdOther')
                            blip.set(q('r:embed'), 'rIdOther')
                        if mode == 'move':
                            owner.getnext().find(q('w:p')).append(run)
                        changed = {main: ET.tostring(root), rels: ET.tostring(links)}
                        with ZipFile(edited, 'w') as z:
                            for name, data in parts.items():
                                z.writestr(name, changed.get(name, data))
                        result = verify(edited, src)
                        self.assertTrue(result['checks']['picture_content_crop_order'])
                        self.assertEqual([k for k, v in result['checks'].items() if not v],
                                         ['inline_picture_cells'] if mode == 'move' else [])

    def test_verify_equation_context_even_with_same_math_and_text_inventory(self):
        from copy import deepcopy
        from lxml import etree as ET

        def expr(symbols):
            equations = ''.join(f'<equation><script>{c}</script></equation>' for c in symbols)
            return para('<t>XX</t>' + equations + '<t>=Y</t>')

        section = para('<secPr><pagePr width="59530" height="84190"><margin/></pagePr></secPr>')
        cells = ''.join(f'<tc><cellAddr rowAddr="0" colAddr="{i}"/><cellSpan rowSpan="1" colSpan="1"/>'
                        f'<cellSz width="4000" height="1000"/><subList>{expr(c)}</subList></tc>'
                        for i, c in enumerate('xz'))
        table = para(f'<tbl id="t" colCnt="2" rowCnt="1"><sz width="8000" height="1000"/><tr>{cells}</tr></tbl>')
        notes = ''.join(para(f'<t>P</t><ctrl><footNote><subList>{expr(c)}</subList></footNote></ctrl>') for c in 'xz')
        with tempfile.TemporaryDirectory() as tmp:
            for story, body in [('adjacent', expr('xz')), ('cells', table), ('notes', notes)]:
                src, out, edited = (Path(tmp) / f'{story}{suffix}' for suffix in ('.hwpx', '.docx', '-edit.docx'))
                package(src, section + body)
                convert_to_docx(src, out)
                part = 'word/footnotes.xml' if story == 'notes' else 'word/document.xml'
                with ZipFile(out) as z:
                    parts = {name: z.read(name) for name in z.namelist()}
                cases = ['split', 'swap', 'move']
                if story != 'adjacent':
                    cases.append('cross')
                if story == 'notes':
                    cases.append('reverse')
                for case in cases:
                    with self.subTest(story=story, case=case):
                        root = xml(parts[part])
                        a, b = root.iter(q('m:oMath'))
                        if case == 'split':
                            start = next(root.iter(q('w:t')))
                            start.text = 'X'
                            start.getparent().addnext(deepcopy(start.getparent()))
                        if case == 'swap':
                            marker = ET.Element('placeholder')
                            a.getparent().replace(a, marker)
                            b.getparent().replace(b, a)
                            marker.getparent().replace(marker, b)
                        if case == 'move':
                            tail = next(t for t in b.getparent().iter(q('w:t')) if t.text == '=Y')
                            tail.text = '='
                            trailing = deepcopy(tail.getparent())
                            trailing.find(q('w:t')).text = 'Y'
                            tail.getparent().addnext(trailing)
                            trailing.addprevious(b)
                        if case == 'cross':
                            b.addprevious(a)
                        if case == 'reverse':
                            root[-2].addprevious(root[-1])
                        with ZipFile(edited, 'w') as z:
                            for name, data in parts.items():
                                z.writestr(name, ET.tostring(root) if name == part else data)
                        result = verify(edited, src)
                        self.assertTrue(result['checks']['equation_structures'])
                        self.assertEqual([k for k, v in result['checks'].items() if not v],
                                         [] if case in ('split', 'reverse') else ['equation_positions'])

    def test_verify_note_positions_and_contents_in_identical_cells(self):
        from lxml import etree as ET

        def cell(col, value):
            text = para(f'<t>{value}</t>')
            body = para(f'<t>XX</t><ctrl><{control}><subList>{text}</subList></{control}></ctrl><t>Y</t>')
            return (f'<tc><cellAddr rowAddr="0" colAddr="{col}"/><cellSpan rowSpan="1" colSpan="1"/>'
                    f'<cellSz width="4000" height="1000"/><subList>{body}</subList></tc>')

        with tempfile.TemporaryDirectory() as tmp:
            for control in ('footNote', 'endNote'):
                kind = control.lower()
                src, out, edited = (Path(tmp) / f'{kind}{suffix}' for suffix in ('.hwpx', '.docx', '-edit.docx'))
                table = ('<tbl id="t" colCnt="2" rowCnt="1"><sz width="8000" height="1000"/><tr>'
                         + cell(0, '100') + cell(1, '200') + '</tr></tbl>')
                package(src, para('<secPr><pagePr width="59530" height="84190"><margin/></pagePr></secPr>') + para(table))
                convert_to_docx(src, out)
                main, part = 'word/document.xml', 'word/' + kind + 's.xml'
                with ZipFile(out) as z:
                    parts = {name: z.read(name) for name in z.namelist()}
                for case in ('same', 'move', 'cell', 'swap', 'renumber', 'reverse', 'duplicate', 'text', 'separator'):
                    with self.subTest(kind=kind, case=case):
                        root, notes = xml(parts[main]), xml(parts[part])
                        left, right = root.iter(q('w:' + kind + 'Reference'))
                        a, b = [n for n in notes if n.get(q('w:type'), 'normal') == 'normal']
                        ident = q('w:id')
                        if case == 'move':
                            left.getparent().getparent().append(left.getparent())
                        if case == 'cell':
                            right.getparent().addprevious(left.getparent())
                        if case == 'swap':
                            left.set(ident, b.get(ident))
                            right.set(ident, a.get(ident))
                        if case == 'renumber':
                            for n in (a, left):
                                n.set(ident, '57')
                        if case == 'reverse':
                            a.addprevious(b)
                        if case == 'duplicate':
                            right.set(ident, a.get(ident))
                            b.set(ident, a.get(ident))
                        if case == 'text':
                            next(a.iter(q('w:t'))).text = '100 '
                        if case == 'separator':
                            sep = next(n for n in notes if n.get(q('w:type')) == 'separator')
                            ET.SubElement(next(sep.iter(q('w:r'))), q('w:t')).text = 'Extra'
                        with ZipFile(edited, 'w') as z:
                            for name, data in parts.items():
                                z.writestr(name, ET.tostring(root) if name == main else ET.tostring(notes) if name == part else data)
                        result = verify(edited, src)
                        self.assertTrue(result['checks'][kind + '_references'])
                        self.assertEqual(result['ok'], case in ('same', 'renumber', 'reverse'), result)
                        if case in ('move', 'cell', 'swap', 'duplicate', 'text'):
                            self.assertFalse(result['checks'][kind + '_positions_and_contents'])
                        if case in ('text', 'separator'):
                            self.assertFalse(result['checks']['accepted_' + kind + '_text'])

    def test_verify_ordinary_list_instances_and_effective_start(self):
        from copy import deepcopy
        from lxml import etree as ET
        from docx import Document
        from hwp_docx_ai.hwpx_writer import docx_to_hwpx
        with tempfile.TemporaryDirectory() as folder:
            seed, src, out, edited = (Path(folder)/name for name in ('seed.docx', 'source.hwpx', 'out.docx', 'edit.docx'))
            doc = Document()
            pool = doc.part.numbering_part.element
            original = next(n for n in pool.findall(q('w:num')) if n.get(q('w:numId')) == '5')
            extra = deepcopy(original)
            extra.set(q('w:numId'), '71')
            pool.append(extra)
            for i, ident in enumerate((5, 5, None, 71, 71, 5)):
                p = doc.add_paragraph(str(i))
                if ident:
                    pr = p._p.get_or_add_pPr().get_or_add_numPr()
                    pr.get_or_add_ilvl().val = 0
                    pr.get_or_add_numId().val = ident
            doc.save(seed)
            self.assertTrue(docx_to_hwpx(seed, src)['published'])
            convert_to_docx(src, out)
            for case in ('same', 'renumber', 'compensated', 'join', 'split', 'start', 'override', 'format', 'label', 'level'):
                with self.subTest(case=case), ZipFile(out) as z:
                    main, numbering = (xml(z.read(name)) for name in ('word/document.xml', 'word/numbering.xml'))
                    refs = list(main.iter(q('w:numId')))
                    a, b = refs[0].get(q('w:val')), refs[2].get(q('w:val'))
                    self.assertNotEqual(a, b)
                    num = next(n for n in numbering.findall(q('w:num')) if n.get(q('w:numId')) == b)
                    aid = num.find(q('w:abstractNumId')).get(q('w:val'))
                    abstract = next(n for n in numbering.findall(q('w:abstractNum')) if n.get(q('w:abstractNumId')) == aid)
                    level = abstract.find(q('w:lvl'))
                    if case == 'join':
                        for ref in refs[2:4]:
                            ref.set(q('w:val'), a)
                    if case in ('split', 'renumber'):
                        if case == 'split':
                            num = deepcopy(num)
                            numbering.append(num)
                        num.set(q('w:numId'), '723')
                        for ref in refs[2:3 if case == 'split' else 4]:
                            ref.set(q('w:val'), '723')
                    if case in ('start', 'compensated'):
                        level.find(q('w:start')).set(q('w:val'), '5')
                    if case in ('override', 'compensated'):
                        override = ET.SubElement(num, q('w:lvlOverride'), {q('w:ilvl'): '0'})
                        ET.SubElement(override, q('w:startOverride'), {q('w:val'): '1' if case == 'compensated' else '5'})
                    if case == 'format':
                        level.find(q('w:numFmt')).set(q('w:val'), 'upperRoman')
                    if case == 'label':
                        level.find(q('w:lvlText')).set(q('w:val'), '%1)')
                    if case == 'level':
                        refs[2].getparent().find(q('w:ilvl')).set(q('w:val'), '1')
                    changed = {'word/document.xml': main, 'word/numbering.xml': numbering}
                    with ZipFile(edited, 'w') as target:
                        for name in z.namelist():
                            target.writestr(name, ET.tostring(changed[name]) if name in changed else z.read(name))
                    result = verify(edited, src)
                    self.assertTrue(result['checks']['list_paragraphs'])
                    self.assertEqual(result['ok'], case in ('same', 'renumber', 'compensated'), result)

            # Mixed-level labels are outside the first-level counter check.
            mixed = Path(folder)/'mixed.hwpx'
            with ZipFile(src) as z, ZipFile(mixed, 'w') as target:
                for info in z.infolist():
                    data = z.read(info)
                    if info.filename == 'Contents/header.xml':
                        self.assertIn(b'^1.', data)
                        data = data.replace(b'^1.', b'^1.^2.')
                    target.writestr(info, data)
            mixed_out = mixed.with_suffix('.docx')
            convert_to_docx(mixed, mixed_out)
            self.assertTrue(verify(mixed_out, mixed)['ok'])

    def test_live_sections_preserve_order_missing_sizes_and_column_boundaries(self):
        from copy import deepcopy
        from lxml import etree
        def section(width, cols):
            page = f'<secPr><pagePr width="{width}" height="84190" landscape="WIDELY"><margin/></pagePr></secPr>' if width else ''
            return ''.join(para((page if i == 0 else '') + f'<ctrl><colPr colCount="{n}"/></ctrl><t>{i}</t>')
                           for i, n in enumerate(cols))
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp)/'source.hwpx'
            out = Path(tmp)/'actual.docx'
            changed = Path(tmp)/'changed.docx'
            package(src, section(59530, [1, 1, 2]))
            with ZipFile(src) as z:
                entries = {n:z.read(n) for n in z.namelist()}
            manifest = xml(entries['Contents/content.hpf'])
            for i, size in enumerate((41722, None), 1):
                name = f'section{i}.xml'
                entries['Contents/' + name] = f'<sec xmlns="{P}">{section(size, [1])}</sec>'.encode()
                etree.SubElement(manifest[0], '{%s}item' % F, id=f's{i}', href=name)
                etree.SubElement(manifest[1], '{%s}itemref' % F, idref=f's{i}')
            entries['Contents/content.hpf'] = etree.tostring(manifest)
            with ZipFile(src, 'w') as z:
                for name, data in entries.items():
                    z.writestr(name, data)
            convert_to_docx(src, out)
            self.assertTrue(verify(out, src)['checks']['section_geometry'])
            with ZipFile(out) as z:
                data = {n:z.read(n) for n in z.namelist()}
            for case in ('swap', 'remove', 'remove_size', 'extra', 'orient', 'twip', 'history', 'default', 'hide_in_history'):
                with self.subTest(case=case):
                    root = xml(data['word/document.xml'])
                    first, second, third, last = root.iter(q('w:sectPr'))
                    sizes = list(root.iter(q('w:pgSz')))
                    self.assertEqual([x.get(q('w:w')) for x in sizes], ['11906', '11906', '8344'])
                    if case == 'swap':
                        sizes[0].set(q('w:w'), '8344')
                        sizes[2].set(q('w:w'), '11906')
                    if case in ('remove', 'hide_in_history'):
                        second.getparent().remove(second)
                    if case == 'remove_size':
                        first.remove(sizes[0])
                    if case == 'extra':
                        paragraph = etree.Element(q('w:p'))
                        etree.SubElement(paragraph, q('w:pPr')).append(deepcopy(last))
                        last.addprevious(paragraph)
                    if case == 'orient':
                        sizes[0].set(q('w:orient'), 'landscape')
                    if case == 'twip':
                        sizes[0].set(q('w:w'), '11907')
                    if case == 'default':
                        del sizes[0].attrib[q('w:orient')]
                    if case in ('history', 'hide_in_history'):
                        hist = etree.SubElement(first, q('w:sectPrChange'), {q('w:id'): '2', q('w:author'): 'A'})
                        etree.SubElement(hist, q('w:sectPr')).append(deepcopy(sizes[0]))
                    with ZipFile(changed, 'w') as z:
                        for name, payload in data.items():
                            z.writestr(name, etree.tostring(root) if name == 'word/document.xml' else payload)
                    self.assertEqual(verify(changed, src)['checks']['section_geometry'], case in ('history', 'default'))

    def test_replaced_page_number_and_explicit_footer_are_verified(self):
        with tempfile.TemporaryDirectory() as tmp:
            src=Path(tmp)/'source.hwpx'; out=Path(tmp)/'result.docx'; wrong=Path(tmp)/'wrong.docx'
            # A later pageNum replaces only the earlier generated paragraph;
            # a real footer story between them remains in the Word output.
            body=para('<ctrl><pageNum pos="BOTTOM_CENTER" sideChar="-"/></ctrl>')
            body+=para('<ctrl><footer applyPageType="BOTH"><subList>'+para('<t>literal-</t>')+'</subList></footer></ctrl>')
            body+=para('<ctrl><pageNum pos="BOTTOM_CENTER" sideChar="*"/></ctrl>')
            package(src,body)
            convert_to_docx(src,out)
            self.assertEqual(source_model(src)[3]['footer'],'literal-**')
            self.assertEqual(read_doc(out)[2]['footer'],'literal-**')
            self.assertTrue(verify(out,src)['checks']['accepted_footer_text'])
            with ZipFile(out) as before, ZipFile(wrong,'w') as after:
                for entry in before.infolist():
                    data=before.read(entry.filename)
                    if entry.filename=='word/footer1.xml':
                        root=xml(data)
                        decorations=root.xpath('./w:p[w:fldSimple]/w:r/w:t',namespaces=NS)
                        self.assertEqual([n.text for n in decorations],['*','*'])
                        decorations[1].text='-'
                        from lxml import etree
                        data=etree.tostring(root,encoding='utf-8',xml_declaration=True)
                    after.writestr(entry,data)
            self.assertFalse(verify(wrong,src)['checks']['accepted_footer_text'])

    def test_deleted_objects_and_nested_ranges(self):
        with tempfile.TemporaryDirectory() as tmp:
            src=Path(tmp)/"source.hwpx";out=Path(tmp)/"result.docx"
            # Outer range spans paragraphs, a table, and floating shapes.
            # Inner deletion starts and ends in a retained table cell.
            nested=para('<ctrl><deleteBegin Id="inner"/></ctrl>'+tbl(para('<t>discarded</t>'))+'<rect id="inside"><sz width="1000" height="1000"/></rect><ctrl><deleteEnd Id="inner"/></ctrl><t>cell-kept</t>')
            body=para('<t>before</t><ctrl><deleteBegin Id="outer"/></ctrl>'+tbl(para('<t>deleted table</t>'))+'<rect id="shape"><sz width="1000" height="1000"/><pos treatAsChar="0"/></rect>')
            body+=para('<t>deleted</t><ctrl><deleteEnd Id="outer"/></ctrl><t>after</t>')
            body+=para(tbl(nested))
            package(src,body)
            report=convert_to_docx(src,out)
            self.assertEqual(report["stats"]["deleted_tables_dropped"],2)
            self.assertEqual(report["stats"]["deleted_shapes_dropped"],2)
            self.assertEqual({x["code"] for x in report["issues"]} & {"deleted_table_dropped","deleted_shape_dropped"},{"deleted_table_dropped","deleted_shape_dropped"})
            with ZipFile(out) as z:
                doc=xml(z.read("word/document.xml"))
                text="".join(doc.xpath(".//w:t/text()",namespaces=NS))
                self.assertEqual(text,"beforeaftercell-kept")
                self.assertEqual(len(list(doc.iter(q("w:tbl")))),1)
                self.assertEqual(len(list(doc.iter(q("w:drawing")))),0)
            grid,imgs,charts,expected,*_=source_model(src)
            counts,actual_grid,actual_text,_=read_doc(out)
            self.assertEqual(grid,actual_grid)
            self.assertEqual(expected["body"],actual_text["body"])
            self.assertEqual(len(imgs),counts["images"])
            self.assertEqual(charts,[])
            self.assertTrue(check_images(src,out)["ok"])
            result=verify(out,src)
            self.assertTrue(result["ok"],result)

    def test_unsupported_equation_warning_and_literal(self):
        with tempfile.TemporaryDirectory() as tmp:
            src=Path(tmp)/"source.hwpx";out=Path(tmp)/"result.docx"
            package(src,para('<equation><script>CASES {x # y}</script></equation><equation><script>{a} OVER {b}</script></equation>'))
            report=convert_to_docx(src,out)
            self.assertTrue(any(x["code"]=="unsupported_equation_token" and x["severity"]=="warning" for x in report["issues"]))
            with ZipFile(out) as z:
                root=xml(z.read("word/document.xml"))
                self.assertIn("CASES {x # y}","".join(root.xpath(".//m:t/text()",namespaces=NS)))
                self.assertEqual(len(list(root.iter(q("m:f")))),1)

    def test_deletion_ending_inside_omitted_shape_and_picture_verifier(self):
        with tempfile.TemporaryDirectory() as tmp:
            src=Path(tmp)/"source.hwpx";out=Path(tmp)/"result.docx"
            from PIL import Image
            image=io.BytesIO();Image.new("RGB",(2,2),"red").save(image,format="PNG")
            items='<item id="img" href="image.png" media-type="image/png"/>'
            body=para('<ctrl><deleteBegin Id="x"/></ctrl><pic id="gone"><sz width="1000" height="1000"/><img binaryItemIDRef="img"/><deleteEnd Id="x"/></pic><t>after</t>')
            package(src,body,items,{"Contents/image.png":image.getvalue()})
            report=convert_to_docx(src,out)
            self.assertEqual(report["stats"]["deleted_shapes_dropped"],1)
            self.assertTrue(check_images(src,out)["ok"])
            self.assertEqual(source_model(src)[3]["body"],"after")
            with ZipFile(out) as z:
                root=xml(z.read("word/document.xml"))
                self.assertEqual("".join(root.xpath(".//w:t/text()",namespaces=NS)),"after")
                self.assertEqual(len(list(root.iter(q("w:drawing")))),0)

    def test_nested_textbox_revision_does_not_close_outer_range(self):
        with tempfile.TemporaryDirectory() as tmp:
            src=Path(tmp)/"source.hwpx";out=Path(tmp)/"result.docx"
            nested=para('<ctrl><deleteEnd Id="x"/></ctrl><t>not visible</t>')
            body=para('<ctrl><deleteBegin Id="x"/></ctrl><rect><sz width="1000" height="1000"/><drawText><subList>'+nested+'</subList></drawText></rect><t>still deleted</t><ctrl><deleteEnd Id="x"/></ctrl><t>visible</t>')
            package(src,body)
            convert_to_docx(src,out)
            self.assertEqual(source_model(src)[3]["body"],"visible")
            with ZipFile(out) as z:
                root=xml(z.read("word/document.xml"))
                self.assertEqual("".join(root.xpath(".//w:t/text()",namespaces=NS)),"visible")

    def test_nonaccepted_mode_retains_objects(self):
        with tempfile.TemporaryDirectory() as tmp:
            src=Path(tmp)/"source.hwpx";out=Path(tmp)/"result.docx"
            body=para('<ctrl><deleteBegin Id="x"/></ctrl>'+tbl(para('<t>table content</t>'))+'<rect><sz width="1000" height="1000"/></rect><ctrl><deleteEnd Id="x"/></ctrl>')
            package(src,body)
            result=convert_to_docx(src,out,accept_revisions=False)
            self.assertEqual(result["stats"]["deleted_tables_dropped"],0)
            self.assertEqual(result["stats"]["deleted_shapes_dropped"],0)
            with ZipFile(out) as z:
                root=xml(z.read("word/document.xml"))
                self.assertEqual(len(list(root.iter(q("w:tbl")))),1)
                self.assertEqual(len(list(root.iter(q("w:drawing")))),1)

    def test_chart_workbooks_relationship_ids_and_collisions(self):
        with tempfile.TemporaryDirectory() as tmp:
            src=Path(tmp)/"source.hwpx";out=Path(tmp)/"result.docx"
            chart=f'<c:chartSpace xmlns:c="{C}" xmlns:r="{OFF}"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Sheet1!$A$1</c:f><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>42</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart><c:externalData r:id="rIdBook"/></c:chartSpace>'
            rel=f'<Relationships xmlns="{R}"><Relationship Id="rIdBook" Type="{OFF}/package" Target="../books/data.xlsx"/><Relationship Id="rIdWeb" Type="{OFF}/hyperlink" Target="https://example.org/" TargetMode="External"/></Relationships>'
            def book(value):
                data=io.BytesIO();workbook=Workbook();workbook.active["A1"]=value;workbook.save(data)
                return data.getvalue()
            books=[book("first"),book("second")]
            extra={}
            for i in (1,2):
                extra[f"Charts{i}/chart.xml"]=chart
                extra[f"Charts{i}/_rels/chart.xml.rels"]=rel
                extra[f"books/data{i}.xlsx"]=books[i-1]
                # Both relationships have the same basename in separate folders.
                extra[f"Charts{i}/books/data.xlsx"]=books[i-1]
                extra[f"Charts{i}/_rels/chart.xml.rels"]=rel.replace('../books/', 'books/')
            items=''.join(f'<item id="chart{i}" href="Charts{i}/chart.xml" media-type="application/xml"/>' for i in (1,2))
            body=para(''.join(f'<chart chartIDRef="chart{i}"><sz width="4000" height="3000"/></chart>' for i in (1,2)))
            package(src,body,items,extra)
            report=convert_to_docx(src,out)
            self.assertEqual(report["stats"]["charts"],2)
            with ZipFile(out) as z:
                targets=[]
                for i in (1,2):
                    name=f"word/charts/chart{i}.xml";root=xml(z.read(name))
                    self.assertEqual(series_signature(z.read(name)),series_signature(chart.encode()))
                    self.assertEqual(root.find(q("c:externalData")).get(q("r:id")),"rIdBook")
                    rels=xml(z.read(f"word/charts/_rels/chart{i}.xml.rels"))
                    relmap={r.get("Id"):r for r in rels}
                    self.assertEqual(relmap["rIdWeb"].get("TargetMode"),"External")
                    target=posixpath.normpath(posixpath.join("word/charts",relmap["rIdBook"].get("Target")))
                    targets.append(target)
                    self.assertEqual(z.read(target),books[i-1])
                    self.assertEqual(load_workbook(io.BytesIO(z.read(target))).active["A1"].value,("first","second")[i-1])
                self.assertNotEqual(*targets)
                types=xml(z.read("[Content_Types].xml"))
                mapping={n.get("PartName"):n.get("ContentType") for n in types}
                for target in targets:self.assertEqual(mapping["/"+target],"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    def test_missing_chart_workbook_is_rejected(self):
        with tempfile.TemporaryDirectory() as tmp:
            src=Path(tmp)/"source.hwpx";out=Path(tmp)/"result.docx"
            chart=f'<c:chartSpace xmlns:c="{C}" xmlns:r="{OFF}"><c:chart/><c:externalData r:id="rId1"/></c:chartSpace>'
            rel=f'<Relationships xmlns="{R}"><Relationship Id="rId1" Type="{OFF}/package" Target="missing.xlsx"/></Relationships>'
            package(src,para('<chart chartIDRef="chart"><sz width="4000" height="3000"/></chart>'),'<item id="chart" href="chart.xml" media-type="application/xml"/>',{"Contents/chart.xml":chart,"Contents/_rels/chart.xml.rels":rel})
            with self.assertRaisesRegex(ValueError,"Missing chart relationship target"):
                convert_to_docx(src,out)
            self.assertFalse(out.exists())

    def test_missing_chart_relationship_is_reported(self):
        with tempfile.TemporaryDirectory() as tmp:
            src=Path(tmp)/"source.hwpx";out=Path(tmp)/"result.docx"
            chart=f'<c:chartSpace xmlns:c="{C}" xmlns:r="{OFF}"><c:chart/><c:externalData r:id="rId1"/></c:chartSpace>'
            package(src,para('<chart chartIDRef="chart"><sz width="4000" height="3000"/></chart>'),'<item id="chart" href="chart.xml" media-type="application/xml"/>',{"Contents/chart.xml":chart})
            report=convert_to_docx(src,out)
            self.assertTrue(any(x["code"]=="chart_missing_relationship" and x["severity"]=="warning" for x in report["issues"]))


if __name__=="__main__":unittest.main()
