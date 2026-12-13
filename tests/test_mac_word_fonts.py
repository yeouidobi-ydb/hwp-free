"""Mac Word faces should not change native forms or Windows font metrics."""
from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree as ET
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from hwp_docx_ai import hwpx_styles, mac_word_fonts
from hwp_docx_ai.converter_hwpx import convert_to_docx
from hwp_docx_ai.hwpx_writer import docx_to_hwpx


@pytest.mark.parametrize("source", ["target", "keep"])
def test_exact_word_family_roundtrip(tmp_path, monkeypatch, source):
    doc = Document()
    name = "Synthetic Word Family"
    run = doc.add_paragraph("검토대상").runs[0]
    run.font.name = name
    # python-docx's font.name sets only ascii and hAnsi. Specify Korean too.
    run._r.rPr.rFonts.set(qn("w:eastAsia"), name)
    doc.save(tmp_path / "source.docx")
    hwpx = tmp_path / "word.hwpx"
    opts = {"target_font": name} if source == "target" else {"keep_docx_fonts": True}
    result = docx_to_hwpx(tmp_path / "source.docx", hwpx, **opts)
    assert result["ok"], result

    def convert(path, stem, families):
        monkeypatch.setattr(hwpx_styles, "available_families", lambda: families)
        out = tmp_path / (stem + ".docx")
        result = convert_to_docx(path, out, roundtrip_anchors=True)
        paragraph = Document(out).paragraphs[0]
        assert paragraph.text == "검토대상"
        return result["font_substitutions"], paragraph.runs[0].style.element.find(
            ".//" + qn("w:rFonts")).get(qn("w:eastAsia"))

    installed = {name.casefold()}
    changes, actual = convert(hwpx, "matching", installed)
    assert name not in changes and actual == name
    changes, fallback = convert(hwpx, "missing", set())
    assert changes[name] == fallback != name

    native = tmp_path / "native.hwpx"
    with ZipFile(hwpx) as z, ZipFile(native, "w") as out:
        for info in z.infolist():
            data = z.read(info)
            if info.filename == "version.xml":
                version = ET.fromstring(data)
                assert version.get("application") == "hwp-free"
                version.set("application", "Hancom Office Hangul")
                data = ET.tostring(version)
            out.writestr(info, data)
    assert convert(native, "old", installed) == (changes, fallback)


def test_unavailable_mac_fonts(tmp_path, monkeypatch):
    (tmp_path / "NotInstalled.ttf").write_bytes(b"Bad font")
    assert not mac_word_fonts._bundled_families(tmp_path)
    monkeypatch.setattr(sys, "platform", "linux")
    assert not mac_word_fonts.available_families.__wrapped__()
