"""Exercise the Finder launcher's actual CLI plans without opening dialogs."""
from pathlib import Path
import subprocess
import sys
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET

from hwp5_builder import hwp5_file
from test_docx_to_hwpx import SECTION, rewrite, template_hwpx
from hwp_docx_ai.pua_map import translate_pua
from mac_convert import plan, warning_messages

CLI = Path(__file__).resolve().parents[1] / 'scripts' / 'hwp2docx.py'


def test_linked_textbox_notice_is_distinct_from_an_ordinary_drawing():
    drawing = {'kind': 'unsupported_word_object_skipped', 'feature': 'drawing'}
    continuation = {'kind': 'degraded_word_feature', 'feature': 'linked_textbox',
                    'reason': 'TEXTBOX_LINK_NOT_APPLIED'}
    assert not any('글상자' in message for message in warning_messages([drawing]))
    messages = warning_messages([drawing, continuation, continuation])
    assert '글상자 사이의 연결' in messages[0]
    assert messages[1:] == warning_messages([drawing])


def test_legacy_conversion_warnings_explain_the_fallbacks():
    shape = {'kind': 'degraded_word_feature', 'feature': 'vml_shape_rasterized'}
    equation = {'kind': 'degraded_word_feature', 'feature': 'oMath', 'fallback': 'linear_equation_text'}
    field = {'kind': 'degraded_word_feature', 'feature': 'field', 'instruction': ' =SUM(D2:D11) '}
    messages = warning_messages([shape, equation, shape, field])
    assert len(messages) == 3
    assert '고정된 그림' in messages[0]
    assert '편집 가능한 일반 텍스트' in messages[1]
    assert '저장된 결과값' in messages[2]


def execute(source, template=None):
    target, arguments = plan(source, template)
    subprocess.run([sys.executable, CLI, *arguments], check=True)
    return target


def test_empty_cell_typed_style_and_misnamed_template(tmp_path):
    original = tmp_path / 'original.hwpx'
    template_hwpx(original)
    template = tmp_path / '신청서.hwp'

    def clear_cell(root):
        run = root.find('.//{*}tc/{*}subList/{*}p/{*}run')
        run.remove(run.find('{*}t'))

    rewrite(original, template, clear_cell, part=SECTION)
    original_bytes = template.read_bytes()
    prepared = execute(template)
    assert execute(prepared, template).read_bytes() == original_bytes
    doc = Document(prepared)
    run = doc.tables[0].cell(0, 0).paragraphs[0].runs[0]
    run.text = '홍길동'
    run.bold = True
    run.italic = True
    doc.save(prepared)
    result = execute(prepared, template)
    assert '_v2' in result.name
    assert template.read_bytes() == original_bytes
    with ZipFile(result) as z:
        section = ET.fromstring(z.read(SECTION))
        header = ET.fromstring(z.read('Contents/header.xml'))
        nodes = [t for t in section.iter('{*}t') if t.text == '홍길동']
        assert len(nodes) == 1
        style = nodes[0].getparent().get('charPrIDRef')
        prop = header.find(f'.//{{*}}charPr[@id="{style}"]')
        assert prop.find('{*}bold') is not None
        assert prop.find('{*}italic') is not None


def test_binary_route_and_new_document(tmp_path):
    source = tmp_path / 'old.hwpx'
    hwp5_file(source, [('한글 원본', 0)], bullets=(), para_shapes=((0, 0),))
    assert '--roundtrip-anchors' not in plan(source)[1]
    doc = Document()
    doc.add_paragraph('입력 확인')
    path = tmp_path / '편집.docx'
    doc.save(path)
    with ZipFile(execute(path)) as z:
        assert '입력 확인' in ''.join(ET.fromstring(z.read(SECTION)).itertext())


def test_hancom_seal_and_rounded_box():
    assert translate_pua('\U000f03c5 서명 \U000f012b') == '▢ 서명 (인)'
    assert translate_pua('\U000ffffd') == '\U000ffffd'
