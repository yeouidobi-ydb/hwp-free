"""Only unambiguous Word FORMCHECKBOX fields without a display cache get a mark."""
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

BEGIN = '<w:fldChar w:fldCharType="begin"/>'
SEP = '<w:fldChar w:fldCharType="separate"/>'
END = '<w:fldChar w:fldCharType="end"/>'
INSTR = '<w:instrText> FORMCHECKBOX </w:instrText>'


def box(state='<w:checked/>'):
    return ('<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Trial"/>'
            f'<w:checkBox><w:sizeAuto/>{state}</w:checkBox></w:ffData></w:fldChar>')


def run_case(tmp_path, parts):
    doc = Document()
    p = doc.add_paragraph("앞")
    for xml in parts:
        if xml == 'paragraph':
            p = doc.add_paragraph()
        elif xml.startswith("<w:fldSimple"):
            p._p.append(parse_xml(xml.replace('<w:fldSimple ', f'<w:fldSimple {nsdecls("w")} ')))
        else:
            p._p.append(parse_xml(f'<w:r {nsdecls("w")}>{xml}</w:r>'))
    p.add_run("뒤")
    doc.save(tmp_path / "in.docx")
    report = docx_to_hwpx(tmp_path / "in.docx", tmp_path / "out.hwpx")
    assert report["ok"] and report["verification"]["checks"]["source_docx_semantics"]
    with ZipFile(tmp_path / "out.hwpx") as z:
        root = ET.fromstring(z.read("Contents/section0.xml"))
    return "".join(root.itertext("{*}t")), report["warnings"]


@pytest.mark.parametrize("state,mark", [
    ('<w:default w:val="0"/><w:checked/>', "☑"),
    ('<w:default/><w:checked w:val="false"/>', "☐"),
    ('<w:default w:val="0"/>', "☐"),
    ('<w:default w:val="on"/>', "☑"),
])
@pytest.mark.parametrize("sep", [True, False])
def test_field_without_display(tmp_path, state, mark, sep):
    text, warnings = run_case(tmp_path, [box(state), INSTR] + ([SEP] if sep else []) + [END])
    assert text == "앞" + mark + "뒤"
    assert any(w.get("feature") == ("field" if sep else "field_without_result") for w in warnings)
    assert any(w.get("reason") == "CHECKBOX_AS_TEXT" for w in warnings)
    assert any("체크" in msg for msg in warning_messages(warnings))


@pytest.mark.parametrize("parts,expected", [
    ([box(), INSTR, SEP, '<w:t>☒</w:t>', END], '☒'),
    ([box(), INSTR, SEP, '<w:t>cached</w:t>', END], 'cached'),
    ([box(), '<w:instrText>OTHER</w:instrText>', SEP, END], ''),
    ([BEGIN, INSTR, SEP, END], ''),
    ([box(''), INSTR, END], ''),
    ([box('<w:checked>0</w:checked>'), INSTR, END], ''),
    ([box('<w:default/><w:invalid/>'), INSTR, END], ''),
    ([box('<w:checked w:val="maybe"/>'), INSTR, END], ''),
    ([box('<w:checked/><w:checked/>'), INSTR, END], ''),
    ([box(), INSTR, SEP, SEP, END], ''),
    ([box(), INSTR, SEP], ''),
    ([box(), INSTR, 'paragraph', END], ''),
    ([BEGIN, box(), INSTR, END, SEP, END], ''),
    ([box(), INSTR, SEP, BEGIN, SEP, END, END], ''),
    ([box(), INSTR, SEP, '<w:fldSimple w:instr="PAGE"/>', END], ''),
    (['<w:fldSimple w:instr="OTHER"><w:r>' + box() + INSTR + END + '</w:r></w:fldSimple>'], ''),
])
def test_no_invented_state(tmp_path, parts, expected):
    text, warnings = run_case(tmp_path, parts)
    assert text == "앞" + expected + "뒤"
    assert not any(w.get("reason") == "CHECKBOX_AS_TEXT" for w in warnings)
