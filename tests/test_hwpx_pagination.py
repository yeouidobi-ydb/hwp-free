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
