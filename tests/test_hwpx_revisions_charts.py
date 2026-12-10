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
