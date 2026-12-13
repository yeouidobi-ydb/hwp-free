"""A complete fallback projection permits exports made without Windows font metrics."""
import base64
import json
import zlib

from lxml import etree as ET

from test_docx_to_hwpx import SECTION, main, qn, rewrite, template_hwpx, w, xmlpart

from hwp_docx_ai import hwpx_styles
from hwp_docx_ai.hwpx_roundtrip import ITEM


def test_roundtrip_uses_no_metrics_projection_only_on_full_match(tmp_path, monkeypatch, capsys):
    def invoke(*args):
        status = main([str(arg) for arg in args] + ["--json"])
        return status, json.loads(capsys.readouterr().out)

    def add_header(root):
        paragraph = root.find(qn("hp", "p"))
        run = paragraph.find(qn("hp", "run"))
        for kind, text in (("header", "머리말"), ("footer", "꼬리말")):
            control = ET.SubElement(run, qn("hp", "ctrl"))
            story = ET.SubElement(control, qn("hp", kind), id="", applyPageType="BOTH")
            para = ET.SubElement(ET.SubElement(story, qn("hp", "subList")), qn("hp", "p"),
                                 id="1", paraPrIDRef="0", styleIDRef="0")
            ET.SubElement(ET.SubElement(para, qn("hp", "run"), charPrIDRef="0"), qn("hp", "t")).text = text

    def prepare(document):
        status, result = invoke("convert", template, "--roundtrip-anchors", "--verify", "-o", document)
        assert status == 0, result

    def restore(document, name):
        out = tmp_path / (name + ".hwpx")
        status, result = invoke("roundtrip", document, "--template", template, "--verify", "-o", out)
        assert out.exists() == (status == 0)
        return status, result, out

    def manifest(path):
        return json.loads(base64.b64decode(xmlpart(path, ITEM).text))

    draft = tmp_path / "source.hwpx"
    template_hwpx(draft)
    template = tmp_path / "template.hwpx"
    rewrite(draft, template, add_header, SECTION)
    mac, windows, edited = (tmp_path / name for name in ("mac.docx", "windows.docx", "edited.docx"))
    monkeypatch.setattr(hwpx_styles, "win_span", lambda _: 1.0)
    prepare(mac)

    def update_text(root):
        next(node for node in root.iter(w("t")) if node.text == "마지막").text = "새로운"

    rewrite(mac, edited, update_text)
    monkeypatch.setattr(hwpx_styles, "win_span", lambda _: 1.325)
    prepare(windows)

    mac_manifest, windows_manifest = manifest(mac), manifest(windows)
    assert mac_manifest["template_sha256"] == windows_manifest["template_sha256"]
    assert mac_manifest["anchors"] == windows_manifest["anchors"]
    assert mac_manifest["baseline"] != windows_manifest["baseline"]
    for part in ("word/header1.xml", "word/footer1.xml"):
        assert mac_manifest["protected"][part] != windows_manifest["protected"][part]

    status, result, out = restore(edited, "edited-result")
    assert status == 0, result
    assert not result["unapplied"]
    assert "새로운 문단" in "".join(xmlpart(out, SECTION).itertext())
    status, result, out = restore(windows, "native-result")
    assert status == 0, result
    assert out.read_bytes() == template.read_bytes()

    def change_manifest(root, change):
        value = json.loads(base64.b64decode(root.text))
        change(value)
        root.text = base64.b64encode(json.dumps(value).encode()).decode()

    def change_line(value):
        baseline = ET.fromstring(zlib.decompress(base64.b64decode(value["baseline"])))
        next(n for n in baseline.iter(w("spacing")) if n.get(w("lineRule")) == "auto").set(w("line"), "999")
        value["baseline"] = base64.b64encode(zlib.compress(ET.tostring(baseline))).decode()

    edits = {
        "protected-part": lambda value: value["protected"].update({"word/header1.xml": "0" * 64}),
        "anchor": lambda value: value["anchors"][0].update({"name": "fake_anchor"}),
        "arbitrary-line": change_line,
    }
    for name, change in edits.items():
        forged = tmp_path / (name + ".docx")
        rewrite(edited, forged, lambda root: change_manifest(root, change), ITEM)
        status, result, _ = restore(forged, name)
        assert status != 0 and result["error_code"] == "ANCHORS_LOST", result

    monkeypatch.setattr(hwpx_styles, "win_span", lambda _: 1.0)
    status, result, _ = restore(windows, "reverse-profile")
    assert status != 0 and result["error_code"] == "ANCHORS_LOST", result
