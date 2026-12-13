from copy import deepcopy
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree as ET
import pytest

from test_rt_row_objects import invoke
from hwp_docx_ai.hwpx_rt_tables import can_clone_row_paragraph, h


def test_insert_inside_vertical_merge_next_to_multiline_cells(tmp_path):
    src, template, work, edited, out = [tmp_path / name for name in
        ('seed.docx', 'base.hwpx', 'work.docx', 'edit.docx', 'out.hwpx')]
    doc = Document()
    table = doc.add_table(2, 3)
    table.cell(0, 0).merge(table.cell(1, 0)).text = "group"
    for i in range(2):
        table.cell(i, 1).text = f"id{i}"
        table.cell(i, 2).text = "first\nsecond"
    doc.save(src)
    invoke("docx-to-hwpx", src, "-o", template, "--verify")
    invoke("convert", template, "-o", work, "--roundtrip-anchors", "--verify")
    doc = Document(work)
    t = doc.tables[0]
    row = deepcopy(t.rows[1]._tr)
    for mark in list(row.iter(qn("w:bookmarkStart"), qn("w:bookmarkEnd"))):
        mark.getparent().remove(mark)
    t.rows[0]._tr.addnext(row)
    left, right = t.rows[1].cells[-2:]
    left.text = "added"
    right.text = "점검을 마쳤습니다. " * 8
    doc.save(edited)
    invoke("roundtrip", edited, "--template", template, "-o", out)
    with ZipFile(out) as z:
        root = ET.fromstring(z.read("Contents/section0.xml"))
    first, new, last = root.find(".//{*}tbl").findall("{*}tr")
    assert first.find("./{*}tc/{*}cellSpan").get("rowSpan") == "3"
    assert ["".join(c.itertext()) for c in new.findall("{*}tc")] == [left.text, right.text]
    assert [len(r.findall(".//{*}lineBreak")) for r in (first, new, last)] == [1, 0, 1]


@pytest.mark.parametrize("unexpected", ["attribute", "object", "text"])
def test_line_break_must_be_empty(unexpected):
    p = ET.Element(h("p"))
    br = ET.SubElement(ET.SubElement(ET.SubElement(p, h("run")), h("t")), h("lineBreak"))
    if unexpected == "attribute":
        br.set("id", "1")
    elif unexpected == "object":
        ET.SubElement(br, h("pic"))
    else:
        br.text = "hidden"
    assert not can_clone_row_paragraph(p)
