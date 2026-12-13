import json

import pymupdf
from test_docx_to_hwpx import main, template_hwpx
from hwp_docx_ai.render_check import check_printout


def test_viewer_layout(tmp_path):
    path = tmp_path / "render.pdf"
    with pymupdf.open() as doc:
        for i in range(2):
            page = doc.new_page(width=600, height=840)
            page.insert_text((30, 80), "Letter")
            page.insert_text((30, 81 if i else 130), "Table heading")
            page.draw_rect((30, 160, 500, 1100 if i else 700))
            page.insert_text((250, 800), "2 / 1" if i else "1 / 2")
        doc.save(path)
    report = check_printout(path)
    assert not report["ok"]
    assert {(x["page"], x["kind"]) for x in report["issues"]} == {
        (2, "unexpected_footer_total"), (2, "drawing_outside_page"),
        (2, "possible_header_overlap")}


def test_render_cli(tmp_path, capsys):
    src = tmp_path / "source.hwpx"
    template_hwpx(src)
    path = tmp_path / "print.pdf"
    for text in ("1 / 1", "1 / 2"):
        with pymupdf.open() as doc:
            doc.new_page().insert_text((220, 805), text)
            doc.save(path)
        code = main(["verify-hwpx", str(src), "--rendered-pdf", str(path), "--json"])
        data = json.loads(capsys.readouterr().out)
        assert data["rendered_pdf"]["pages"] == 1
        assert code == (0 if text == "1 / 1" else 1)


def test_running_text_is_not_body(tmp_path):
    path = tmp_path / "margins.pdf"
    with pymupdf.open() as doc:
        for index in range(3):
            page = doc.new_page()
            page.insert_text((30, 70), "Logo")
            page.insert_text((250, 790), "Example")
            if index == 2:
                page.insert_text((240, 795), "Table data")
        doc.save(path)
    assert check_printout(path)["issues"] == [
        {"page": 2, "kind": "possible_empty_body"},
        {"page": 3, "kind": "possible_footer_overlap"},
    ]
