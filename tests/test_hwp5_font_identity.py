"""Per-script original faces survive replacement by a common Word font."""
from types import SimpleNamespace

import hwp5_builder
from test_docx_to_hwpx import NS, main, rewrite, w, xmlpart
from hwp_docx_ai import hwp5_ooxml as word


def test_same_fallback_preserves_distinct_font_sources():
    info = SimpleNamespace(fonts=[["A", "B"]] * 7,
                           chars=[{"face": [i] * 7} for i in (0, 1, 2)])
    fmt = word.Format(info, {})
    props = word.el("w:rPr")
    word.add(props, "w:rFonts", eastAsia="Fallback")
    first = fmt.font_style(0, 0, props)
    second = fmt.font_style(1, 0, props)
    assert first != second
    assert fmt.font_style(0, 1, props) == first
    assert fmt.style_fonts[first][1]["hangul"] == "A"
    assert fmt.style_fonts[second][1]["hangul"] == "B"
    assert fmt.font_style(2, 0, props) is None


def test_hwp5_selective_edit(tmp_path, monkeypatch):
    src = tmp_path / "in.hwp"
    doc = tmp_path / "out.docx"
    edited = tmp_path / "edited.docx"
    out = tmp_path / "out.hwpx"
    hwp5_builder.hwp5_file(src, [("첫째", 0), ("둘째", 0)], bullets=(), para_shapes=((0, 0),))
    monkeypatch.setattr(word, "resolve_face", lambda *args: "Fallback")
    assert main(["convert", str(src), "-o", str(doc), "--verify", "--json"]) == 0
    styles = xmlpart(doc, "word/styles.xml")
    meta = xmlpart(doc, "customXml/hwpFreeSourceFonts.xml")
    records = {e.get("id"): e for e in meta.findall("{*}style")}

    def change(root):
        runs = root.findall(".//w:r[w:t]", NS)
        assert len(runs) == 2
        for run in runs:
            props = run.find(w("rPr"))
            style = props.find(w("rStyle")).get(w("val"))
            assert styles.find(f"w:style[@w:styleId='{style}']", NS).get(w("type")) == "character"
            assert props.find(w("rFonts")).get(w("eastAsia")) == "Fallback"
            assert records[style].get("hangul") == "Test Font"
            assert records[style].get("word") == "Fallback"
        runs[1].find("w:rPr/w:rFonts", NS).set(w("eastAsia"), "Edited")

    rewrite(doc, edited, change)
    assert main(["docx-to-hwpx", str(edited), "-o", str(out), "--verify", "--json"]) == 0
    header = xmlpart(out, "Contents/header.xml")
    section = xmlpart(out, "Contents/section0.xml")
    faces = {e.get("id"): e.get("face") for e in
             header.findall('.//hh:fontface[@lang="HANGUL"]/hh:font', NS)}
    styles = {e.get("id"): faces[e.find("hh:fontRef", NS).get("hangul")]
              for e in header.findall(".//hh:charPr", NS)}
    assert {run.find("hp:t", NS).text: styles[run.get("charPrIDRef")]
            for run in section.findall(".//hp:run[hp:t]", NS)
            if run.find("hp:t", NS).text} == {"첫째": "Test Font", "둘째": "Edited"}
