"""Recover two distinct HWPX faces even when Word displays the same fallback."""
from copy import deepcopy
import json
from xml.etree import ElementTree as ET

from lxml import etree as LX
import pytest

from test_docx_to_hwpx import HEAD, NS, SECTION, main, rewrite, w, xmlpart
from hwp_docx_ai.hwpx_package import HWPXPackage, _header, minimal_section, qn


def mixed_source(path):
    header = ET.fromstring(_header(1))
    faces = header.find('.//hh:fontface[@lang="HANGUL"]', NS)
    faces.set("fontCnt", "2")
    faces[0].set("face", "Original Family One")
    faces.append(deepcopy(faces[0]))
    faces[1].attrib.update(id="1", face="Original Family Two")
    props = header.find(".//hh:charProperties", NS)
    props.set("itemCnt", "2")
    props.append(deepcopy(props[0]))
    props[1].set("id", "1")
    props[1].find("hh:fontRef", NS).set("hangul", "1")
    section = ET.fromstring(minimal_section())
    section.find(".//hp:t", NS).text = "기존본문글꼴유지"
    run = ET.SubElement(section[0], qn("hp", "run"), charPrIDRef="1")
    ET.SubElement(run, qn("hp", "t")).text = "강조수정"
    package = HWPXPackage()
    package.register_section(section, index=0)
    path.write_bytes(package.to_bytes(header=ET.tostring(header, encoding="utf-8")))


def change_suffix(root):
    text = root.find(".//" + w("t") + "[.='강조수정']")
    run = text.getparent()
    text.text = "강조"
    edited = deepcopy(run)
    run.addnext(edited)
    edited.find(w("t")).text = "수정"
    props = edited.find(w("rPr"))
    fonts = props.find(w("rFonts"))
    if fonts is None:
        fonts = LX.SubElement(props, w("rFonts"))
    fonts.set(w("eastAsia"), "굴림")


@pytest.mark.parametrize("option", [(), ("--keep-docx-fonts",), ("--target-font", "돋움")],
                         ids=["default", "keep", "target"])
def test_two_sources_one_substitute_and_one_direct_edit(tmp_path, capsys, option):
    def cli(*args):
        status = main([str(a) for a in args] + ["--verify", "--json"])
        result = json.loads(capsys.readouterr().out)
        assert status == 0, result
        return result

    src, doc, edit, out = (tmp_path / name for name in
                           ["source.hwpx", "word.docx", "edited.docx", "restored.hwpx"])
    mixed_source(src)
    substitutions = cli("convert", src, "-o", doc)["font_substitutions"]
    first, second = "Original Family One", "Original Family Two"
    fallback = substitutions[first]
    assert fallback == substitutions[second]
    rewrite(doc, edit, change_suffix)
    cli("docx-to-hwpx", edit, "-o", out, *option)
    header = xmlpart(out, HEAD)
    faces = {x.get("id"): x.get("face")
             for x in header.findall('.//hh:fontface[@lang="HANGUL"]/hh:font', NS)}
    refs = {x.get("id"): x.find("hh:fontRef", NS).get("hangul")
            for x in header.findall(".//hh:charPr", NS)}
    actual = [(t.text, faces[refs[r.get("charPrIDRef")]])
              for r in xmlpart(out, SECTION).findall(".//hp:run", NS)
              for t in r.findall("hp:t", NS) if t.text]
    expected = {(): [first, second, "굴림"],
                ("--keep-docx-fonts",): [fallback, fallback, "굴림"],
                ("--target-font", "돋움"): ["돋움"] * 3}
    assert actual == list(zip(["기존본문글꼴유지", "강조", "수정"], expected[option]))


@pytest.mark.parametrize("anchors", [False, True])
def test_document_owns_font_map_and_style_change_wins(tmp_path, capsys, anchors):
    from hwp_docx_ai.source_fonts import ITEM
    src, doc, edit, out = (tmp_path / name for name in
                           ["source.hwpx", "word.docx", "edited.docx", "restored.hwpx"])
    mixed_source(src)
    flags = ["--roundtrip-anchors"] if anchors else []
    assert main(["convert", str(src), "-o", str(doc), "--verify", *flags]) == 0
    rels = xmlpart(doc, "word/_rels/document.xml.rels")
    assert sum(r.get("Target") == "../" + ITEM and r.get("Type").endswith("/customXml")
               for r in rels) == 1
    sid = xmlpart(doc, "word/document.xml").find(".//w:rStyle", NS).get(w("val"))

    def change(styles):
        fonts = styles.find(f"w:style[@w:styleId='{sid}']/w:rPr/w:rFonts", NS)
        fonts.set(w("eastAsia"), "새글꼴")
    rewrite(doc, edit, change, "word/styles.xml")
    assert main(["docx-to-hwpx", str(edit), "-o", str(out), "--verify"]) == 0
    head = xmlpart(out, HEAD)
    run = next(r for r in xmlpart(out, SECTION).iter(qn("hp", "run"))
               if r.findtext("hp:t", namespaces=NS) == "기존본문글꼴유지")
    key = run.get("charPrIDRef")
    refs = head.find(f".//hh:charPr[@id='{key}']/hh:fontRef", NS)
    for slot, face in [("hangul", "새글꼴"), ("latin", "Arial")]:
        idx = refs.get(slot)
        node = head.find(f".//hh:fontface[@lang='{slot.upper()}']/hh:font[@id='{idx}']", NS)
        assert node.get("face") == face


def test_legacy_profile_cannot_identify_user_edits(tmp_path, capsys):
    from docx import Document
    from hwp_docx_ai.source_fonts import embed
    doc, out = tmp_path / "old.docx", tmp_path / "out.hwpx"
    word = Document()
    run = word.add_paragraph().add_run("본문")
    run._r.get_or_add_rPr().get_or_add_rFonts().set(w("eastAsia"), "굴림")
    word.save(doc)
    embed(doc, {"바탕": 1}, {"바탕": "굴림"})
    assert main(["docx-to-hwpx", str(doc), "-o", str(out), "--json", "--verify"]) == 0
    report = json.loads(capsys.readouterr().out)
    assert report["source_font_restored"]["mode"] == "word"
    assert any(x["kind"] == "source_font_mapping_missing" for x in report["warnings"])
    head = xmlpart(out, HEAD)
    assert head.find('.//hh:fontface[@lang="HANGUL"]/hh:font[@face="굴림"]', NS) is not None
