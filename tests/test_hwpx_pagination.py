"""Pagination repairs in HWPX conversion, using documents built in a temp directory."""
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from hwp_docx_ai.converter_hwpx import convert_to_docx
from hwp_docx_ai.hwpx_xml import q

P = "http://www.hancom.co.kr/hwpml/2016/paragraph"
H = "http://www.hancom.co.kr/hwpml/2011/head"
F = "http://www.idpf.org/2007/opf"


def seg(y, size=1000, gap=0):
    return f'<linesegarray><lineseg vertpos="{y}" vertsize="{size}" spacing="{gap}"/></linesegarray>'


def cell(row, text, height, run_extra="", p_attrs=""):
    run = f'<run charPrIDRef="0">{"<t>" + text + "</t>" if text else ""}{run_extra}</run>'
    return (f'<tc><cellAddr rowAddr="{row}" colAddr="0"/><cellSpan rowSpan="1" colSpan="1"/>'
            f'<cellSz width="4000" height="{height}"/><subList><p {p_attrs}>{run}</p></subList></tc>')


def build_section(spacer_height=400, spacer_run="", spacer_text="", content_p_attrs="", trailing=3):
    rows = [cell(0, "Heading", 1000), cell(1, spacer_text, spacer_height, spacer_run),
            cell(2, "Content", 1000, p_attrs=content_p_attrs)]
    table = (f'<tbl id="t" colCnt="1" rowCnt="3"><sz width="4000" height="2400"/>'
             + "".join(f"<tr>{c}</tr>" for c in rows) + "</tbl>")
    body = f'<p><run charPrIDRef="0">{table}</run>{seg(0, 3000)}</p>'
    for i in range(trailing):
        body += f'<p><run charPrIDRef="0"/>{seg(3000 + i * 1000)}</p>'
    return f'<sec xmlns="{P}">{body}</sec>'


def write_package(path, section):
    manifest = (f'<package xmlns="{F}"><manifest><item id="h" href="header.xml" media-type="application/xml"/>'
                f'<item id="s" href="section0.xml" media-type="application/xml"/></manifest>'
                f'<spine><itemref idref="h"/><itemref idref="s"/></spine></package>')
    with ZipFile(path, "w") as z:
        z.writestr("Contents/content.hpf", manifest)
        z.writestr("Contents/header.xml", f'<head xmlns="{H}"><charPr id="0" height="1000"/></head>')
        z.writestr("Contents/section0.xml", section)


def keeps(paragraph):
    node = paragraph.find("./" + q("w:pPr") + "/" + q("w:keepNext"))
    return node is not None and node.get(q("w:val"), "1") == "1"


def compacted(paragraph):
    spacing = paragraph.find("./" + q("w:pPr") + "/" + q("w:spacing"))
    return (spacing is not None and spacing.get(q("w:line")) == "20" and spacing.get(q("w:lineRule")) == "exact")


class HwpxPagination(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.dir = Path(self.temp.name)

    def convert(self, section, name="doc"):
        src = self.dir / (name + ".hwpx")
        dest = self.dir / (name + ".docx")
        write_package(src, section)
        convert_to_docx(src, dest)
        with ZipFile(dest) as z:
            return etree.fromstring(z.read("word/document.xml"))

    def rows(self, root):
        return root.find(".//" + q("w:tbl")).findall(q("w:tr"))

    def row_paragraphs(self, row):
        return row.findall("./" + q("w:tc") + "/" + q("w:p"))

    def tail(self, root):
        body = root.find(q("w:body"))
        index = max(i for i, n in enumerate(body) if n.tag == q("w:tbl"))
        return [n for n in list(body)[index + 1:] if n.tag == q("w:p")]

    def test_floating_form_below_inline_title(self):
        def render(height=63000, inline=1, offset=4000, suffix=""):
            form = (f'<tbl textWrap="TOP_AND_BOTTOM" colCnt="1" rowCnt="2">'
                    f'<sz width="4000" height="{height}"/>'
                    f'<pos treatAsChar="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" '
                    f'horzAlign="LEFT" horzOffset="15" vertOffset="{offset}"/>'
                    f'<tr>{cell(0, "Form", height//2)}</tr><tr>{cell(1, "귀하", height//2)}</tr></tbl>')
            title = (f'<tbl colCnt="1" rowCnt="1"><sz width="4000" height="3000"/>'
                     f'<pos treatAsChar="{inline}"/><tr>{cell(0, "Title", 3000)}</tr></tbl>')
            section = (f'<sec xmlns="{P}"><p><run>{form}{title}</run>{seg(0, 3000, 500)}</p>'
                       f'<p><run>{suffix}</run>{seg(67000)}</p></sec>')
            root = self.convert(section, f"form-{height}-{inline}-{offset}-{bool(suffix)}")
            tables = root.find(q("w:body")).findall(q("w:tbl"))
            self.assertEqual(["".join(t.itertext(q("w:t"))) for t in tables], ["Form귀하", "Title"])
            self.assertIsNone(tables[1].find(".//" + q("w:tblpPr")))
            return tables[0]

        form = render()
        anchor = form.find(".//" + q("w:tblpPr"))
        self.assertEqual(dict(anchor.attrib), {
            q("w:vertAnchor"): "text", q("w:tblpY"): "800", q("w:tblpX"): "3"})
        self.assertIsNone(form.find(".//" + q("w:tblInd")))
        # Default page height 70000 less offset, one host line and the final blank.
        for table, expected in [(form, 6150), (render(height=58000), 5800)]:
            self.assertEqual(len(list(table.iter(q("w:trHeight")))), 2)
            for row in table.iter(q("w:trHeight")):
                self.assertEqual(row.get(q("w:hRule")), "atLeast")
                self.assertEqual(int(row.get(q("w:val"))), expected)
        for table in (render(inline=0), render(offset=2000), render(height=68000),
                      render(suffix="<t>More</t>")):
            self.assertIsNone(table.find(".//" + q("w:tblpPr")))

    def test_saved_forms_keep_projection_and_underline_semantics(self):
        from hwp_docx_ai.converter_hwpx import Engine
        from hwp_docx_ai.hwpx_package import HWPXPackage, minimal_section
        from hwp_docx_ai.hwpx_roundtrip import _hash, embed_anchors, roundtrip
        from hwp_docx_ai.hwpx_xml import Source
        from hwp_docx_ai.source_fonts import add_to_package

        source = self.dir / "form.hwpx"
        root = etree.fromstring(minimal_section())
        run = root.find("{*}p/{*}run")
        ns = etree.QName(run).namespace
        for idx, (height, text) in enumerate(((60000, "귀하"), (2500, "Title"))):
            table = (f'<tbl xmlns="{ns}" id="{idx}" textWrap="TOP_AND_BOTTOM" colCnt="1" rowCnt="1">'
                     f'<sz width="4000" height="{height}"/><pos treatAsChar="{idx}" vertRelTo="PARA" '
                     f'horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="4000"/>'
                     f'<tr>{cell(0, text, height)}</tr></tbl>')
            run.append(etree.fromstring(table))
        pkg = HWPXPackage()
        pkg.register_section(etree.tostring(root), index=0)
        pkg.publish(source)
        for old_color, old_position in [(True, True), (True, False), (False, False)]:
            with self.subTest(color=old_color, position=old_position), ZipFile(source) as z:
                engine = Engine(Source(z), True, True, legacy_underline_color=old_color,
                                legacy_form_position=old_position)
                engine.convert()
                add_to_package(engine)
                embed_anchors(engine, _hash(source.read_bytes()))
                dest = self.dir / f"form-{old_color}-{old_position}.docx"
                engine.pkg.save(dest)
                with ZipFile(dest) as doc:
                    main = etree.fromstring(doc.read("word/document.xml"))
                    self.assertEqual(next(main.iter(q("w:tblpPr")), None) is None, old_position)
                    styles = etree.fromstring(doc.read("word/styles.xml"))
                    disabled = [u for u in styles.iter(q("w:u")) if u.get(q("w:val")) == "none"]
                    self.assertTrue(disabled)
                    for line in disabled:
                        self.assertEqual(q("w:color") in line.attrib, old_color)
                out = dest.with_suffix(".hwpx")
                result = roundtrip(dest, source, out)
                self.assertTrue(result["ok"], result)
                self.assertEqual(source.read_bytes(), out.read_bytes())

        # An actual coloured underline must retain both its line and colour.
        active = self.dir / "active.hwpx"
        with ZipFile(source) as src, ZipFile(active, "w") as dst:
            for part in src.infolist():
                data = src.read(part)
                if part.filename == "Contents/header.xml":
                    head = etree.fromstring(data)
                    line = next(head.iter("{*}underline"))
                    line.set("type", "BOTTOM")
                    line.set("color", "#AA3322")
                    data = etree.tostring(head)
                dst.writestr(part, data)
        dest = active.with_suffix(".docx")
        convert_to_docx(active, dest)
        with ZipFile(dest) as doc:
            styles = etree.fromstring(doc.read("word/styles.xml"))
            self.assertTrue(any(u.get(q("w:val")) == "single" and u.get(q("w:color")) == "AA3322"
                                for u in styles.iter(q("w:u"))))

    def test_banner_spacer_is_kept_with_content(self):
        rows = self.rows(self.convert(build_section()))
        for row in rows[:2]:
            paragraphs = self.row_paragraphs(row)
            self.assertTrue(paragraphs)
            self.assertTrue(all(keeps(p) for p in paragraphs))
        self.assertFalse(any(keeps(p) for p in self.row_paragraphs(rows[2])))

    def test_spacer_controls_and_content_breaks_are_not_bound(self):
        variants = {"field": dict(spacer_run="<fieldBegin/>"), "space": dict(spacer_text=" "),
                    "height": dict(spacer_height=501), "content_break": dict(content_p_attrs='pageBreak="1"')}
        for mode, options in variants.items():
            with self.subTest(mode=mode):
                rows = self.rows(self.convert(build_section(**options), mode))
                self.assertTrue(all(keeps(p) for p in self.row_paragraphs(rows[0])))
                self.assertFalse(any(keeps(p) for p in self.row_paragraphs(rows[1])))

    def test_trailing_empty_paragraphs_compact_without_changing_text_or_count(self):
        section = build_section()
        root = self.convert(section)
        source = etree.fromstring(section.encode())
        # The source paragraph hosting the table becomes the table itself, not a w:p.
        self.assertEqual(len(root.findall(".//" + q("w:p"))), len(source.findall(".//{%s}p" % P)) - 1)
        self.assertEqual("".join(root.itertext(q("w:t"))), "HeadingContent")
        tail = self.tail(root)
        self.assertEqual(len(tail), 3)
        for paragraph in tail:
            spacing = paragraph.find("./" + q("w:pPr") + "/" + q("w:spacing"))
            self.assertEqual([spacing.get(q("w:" + a)) for a in ("before", "after", "line", "lineRule")],
                             ["0", "0", "20", "exact"])
            size = paragraph.find("./" + q("w:pPr") + "/" + q("w:rPr") + "/" + q("w:sz"))
            self.assertEqual(size.get(q("w:val")), "2")

    def test_single_trailing_empty_paragraph_keeps_original_format(self):
        tail = self.tail(self.convert(build_section(trailing=1)))
        self.assertEqual(len(tail), 1)
        self.assertFalse(compacted(tail[0]))
        self.assertNotEqual(tail[0].find("./" + q("w:pPr") + "/" + q("w:rPr") + "/" + q("w:sz")).get(q("w:val")), "2")

    def test_unproven_or_semantic_trailing_paragraphs_are_not_compacted(self):
        def mutate(section, mode):
            root = etree.fromstring(section.encode())
            p = root[-1]
            line = p.find("{*}linesegarray/{*}lineseg")
            if mode == "new_page":
                line.set("vertpos", "0")
            elif mode == "gap":
                line.set("vertpos", str(int(line.get("vertpos")) + 1))
            elif mode == "missing_layout":
                p.remove(p.find("{*}linesegarray"))
            elif mode == "page_break":
                p.set("pageBreak", "1")
            elif mode == "column_break":
                p.set("columnBreak", "1")
            elif mode == "content":
                etree.SubElement(p.find("{*}run"), "t").text = "content"
            elif mode == "field":
                etree.SubElement(p.find("{*}run"), "fieldBegin")
            elif mode == "revision":
                etree.SubElement(p.find("{*}run"), "insertBegin")
            return etree.tostring(root, encoding="unicode")
        for mode in ("new_page", "gap", "missing_layout", "page_break", "column_break", "content", "field", "revision"):
            with self.subTest(mode=mode):
                tail = self.tail(self.convert(mutate(build_section(), mode), mode))
                self.assertTrue(tail)
                self.assertFalse(any(compacted(p) for p in tail))

    def test_page_break_and_text_are_preserved_on_final_paragraph(self):
        root = etree.fromstring(build_section().encode())
        last = root[-1]
        last.set("pageBreak", "1")
        etree.SubElement(last.find("{*}run"), "{%s}t" % P).text = "intentional page"
        body = self.convert(etree.tostring(root, encoding="unicode"), "break")
        paragraphs = body.xpath('.//w:p[.//w:t[text()="intentional page"]]',
                                namespaces={"w": q("w:p").split("}")[0][1:]})
        self.assertEqual(len(paragraphs), 1)
        self.assertIsNotNone(paragraphs[0].find("./" + q("w:pPr") + "/" + q("w:pageBreakBefore")))
        size = paragraphs[0].find("./" + q("w:pPr") + "/" + q("w:rPr") + "/" + q("w:sz"))
        self.assertTrue(size is None or size.get(q("w:val")) != "2")


if __name__ == "__main__":
    unittest.main()
