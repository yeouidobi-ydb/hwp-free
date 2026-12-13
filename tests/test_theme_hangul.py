"""Supplemental Word theme fonts must not replace explicit or non-Korean faces."""
from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree as ET
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from hwp_docx_ai.hwpx_writer import docx_to_hwpx


@pytest.mark.parametrize("family,explicit,ea,hang,expected", [
    ("minor", "", "", "Korean", "Korean"),
    ("major", "", "", "Title", "Title"),
    ("minor", "", "  ", "Korean", "Korean"),
    ("minor", "Direct", "", "Korean", "Direct"),
    ("minor", "", "Generic", "Korean", "Generic"),
    ("minor", "", "", "", "Western"),
])
def test_hangul_only_when_east_asia_is_unresolved(tmp_path, family, explicit, ea, hang, expected):
    d = Document()
    run = d.add_paragraph().add_run("한글 漢字 かな Latin")
    fonts = run._r.get_or_add_rPr().get_or_add_rFonts()
    fonts.set(qn("w:ascii"), "Western")
    fonts.set(qn("w:eastAsiaTheme"), family + "EastAsia")
    if explicit:
        fonts.set(qn("w:eastAsia"), explicit)
    theme = next(p for p in d.part.package.parts if p.partname == "/word/theme/theme1.xml")
    root = ET.fromstring(theme.blob)
    scheme = next(root.iter(qn("a:" + family + "Font")))
    scheme.find(qn("a:ea")).set("typeface", ea)
    korean = scheme.find(qn("a:font") + "[@script='Hang']")
    if hang:
        korean.set("typeface", hang)
    else:
        scheme.remove(korean)
    theme._blob = ET.tostring(root)
    d.save(tmp_path / "source.docx")
    result = docx_to_hwpx(tmp_path / "source.docx", tmp_path / "out.hwpx", keep_docx_fonts=True)
    assert result["ok"], result
    with ZipFile(tmp_path / "out.hwpx") as z:
        header = ET.fromstring(z.read("Contents/header.xml"))
        section = ET.fromstring(z.read("Contents/section0.xml"))
    run = next(e for e in section.iter("{*}run") if e.findtext("{*}t") == "한글 漢字 かな Latin")
    refs = header.find(".//{*}charPr[@id='%s']/{*}fontRef" % run.get("charPrIDRef"))
    names = {slot: header.find(".//{*}fontface[@lang='%s']/{*}font[@id='%s']" %
                               (slot.upper(), key)).get("face") for slot, key in refs.attrib.items()}
    assert names["hangul"] == expected
    assert names["hanja"] == names["japanese"] == (explicit or ea.strip() or "Western")
    assert names["latin"] == names["symbol"] == names["user"] == "Western"
