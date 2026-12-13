"""New Word imports should expose the difference between a control and a mark."""
from pathlib import Path
import sys
from zipfile import ZipFile
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from lxml import etree as ET
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from hwp_docx_ai.hwpx_writer import docx_to_hwpx
from mac_convert import warning_messages


def convert(tmp_path, state, text, control=True):
    doc = Document()
    p = doc.add_paragraph("확인 ")
    if control:
        p._p.append(parse_xml(f'<w:sdt {nsdecls("w","w14")}><w:sdtPr>'
                              f'<w14:checkbox>{state}</w14:checkbox></w:sdtPr>'
                              f'<w:sdtContent><w:r><w:t>{text}</w:t></w:r></w:sdtContent></w:sdt>'))
    else:
        p.add_run(text)
    p.add_run(" 유지")
    doc.save(tmp_path / "in.docx")
    report = docx_to_hwpx(tmp_path / "in.docx", tmp_path / "out.hwpx")
    assert report["ok"] and report["verification"]["checks"]["source_docx_semantics"]
    with ZipFile(tmp_path / "out.hwpx") as z:
        root = ET.fromstring(z.read("Contents/section0.xml"))
    return "".join(root.itertext("{*}t")), report["warnings"]


@pytest.mark.parametrize("state,mark,expected", [
    ("<w14:checked/>", "☒", "☑"),
    ('<w14:checked w14:val="1"/>', "☐", "☑"),
    ('<w14:checked w14:val="off"/>', "☒", "☐"),
    ("", "☒", "☐"),
    ('<w14:checked w14:val="unexpected"/>', "☐", "☐"),
])
def test_checkbox_state_and_warning(tmp_path, state, mark, expected):
    text, warnings = convert(tmp_path, state, mark)
    assert text == "확인 " + expected + " 유지"
    assert any(w.get("reason") == "CHECKBOX_AS_TEXT" for w in warnings)
    assert any("체크" in msg for msg in warning_messages(warnings))
    if "unexpected" in state:
        assert any(w.get("feature") == "checkbox_state_unknown" for w in warnings)


def test_plain_checkmark_is_not_a_control(tmp_path):
    text, warnings = convert(tmp_path, "", "☒", control=False)
    assert text == "확인 ☒ 유지"
    assert not any(w.get("reason") == "CHECKBOX_AS_TEXT" for w in warnings)
