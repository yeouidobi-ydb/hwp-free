"""A localized Word font name keeps the form font and genuine edits still apply."""

import json
from zipfile import ZipFile

from lxml import etree as ET
import pytest

from test_docx_to_hwpx import HEAD, MAIN, main, qn, template_hwpx, w
from test_real_word_roundtrip import package, save, xml
from hwp_docx_ai import hwpx_styles
from hwp_docx_ai.hwpx_rt_formatting import char_overrides, detect_formatting_deltas


KOREAN = '맑은 고딕'
ENGLISH = 'Malgun Gothic'
SEMILIGHT = 'Malgun Gothic Semilight'
SLOTS = ('ascii', 'hAnsi', 'eastAsia', 'cs')


@pytest.mark.parametrize('explicit_edit', [False, True])
def test_localized_font_names_roundtrip(tmp_path, capsys, monkeypatch, explicit_edit):
    monkeypatch.setattr(hwpx_styles, 'available_families',
                        lambda: {name.casefold() for name in (KOREAN, ENGLISH, SEMILIGHT)})
    base = tmp_path / 'base.hwpx'
    template = tmp_path / 'template.hwpx'
    prepared = tmp_path / 'prepared.docx'
    edited = tmp_path / 'saved.docx'
    output = tmp_path / 'filled.hwpx'
    template_hwpx(base)
    template_parts = package(base)

    def use_localized_font(header):
        for font in header.iter(qn('hh', 'font')):
            font.set('face', KOREAN)

    xml(template_parts, HEAD, use_localized_font)
    xml(template_parts, 'version.xml', lambda version: version.set('application', 'hwp-free'))
    with ZipFile(base) as before, ZipFile(template, 'w') as after:
        for entry in before.infolist():
            after.writestr(entry, template_parts[entry.filename])
    assert main(['convert', str(template), '--roundtrip-anchors', '-o', str(prepared), '--json']) == 0
    capsys.readouterr()
    parts = package(prepared)
    actual_names = set()

    def anglicize_font_names(root):
        for font in root.iter(w('rFonts')):
            for slot in SLOTS:
                if font.get(w(slot)) == KOREAN:
                    actual_names.add(KOREAN)
                    font.set(w(slot), ENGLISH)

    xml(parts, 'word/styles.xml', anglicize_font_names)
    xml(parts, MAIN, anglicize_font_names)
    assert actual_names == {KOREAN}
    if explicit_edit:
        def change_face(root):
            target = next(node for node in root.iter(w('t')) if node.text == '검토').getparent()
            props = target.find(w('rPr'))
            if props is None:
                props = ET.Element(w('rPr'))
                target.insert(0, props)
            font = props.find(w('rFonts'))
            if font is None:
                font = ET.SubElement(props, w('rFonts'))
            for slot in SLOTS:
                font.set(w(slot), SEMILIGHT)

        xml(parts, MAIN, change_face)
    save(edited, parts)
    assert main(['roundtrip', str(edited), '--template', str(template), '-o', str(output), '--json']) == 0
    result = json.loads(capsys.readouterr().out)
    assert result['published'] and result['verification']['ok']
    if explicit_edit:
        assert 'font' in result['formatting_applied'], result
        h = ET.fromstring(package(output)[HEAD])
        faces = {n.get('face') for n in h.iter(qn('hh', 'font'))}
        assert faces == {KOREAN, SEMILIGHT}
    else:
        assert 'font' not in result.get('formatting_applied', []), result
        assert output.read_bytes() == template.read_bytes()


def test_font_alias_retains_other_slot_edit():
    def paragraph(latin, korean):
        p = ET.Element(w('p'))
        run = ET.SubElement(p, w('r'))
        ET.SubElement(ET.SubElement(run, w('rPr')), w('rFonts'), {
            w('ascii'): latin, w('hAnsi'): latin, w('eastAsia'): korean, w('cs'): korean,
        })
        ET.SubElement(run, w('t')).text = '문자 Test'
        return p

    old = paragraph(KOREAN, KOREAN)
    new = paragraph('Arial', ENGLISH)
    delta = detect_formatting_deltas(old, new)
    assert char_overrides(delta['runs'][0]['changes']) == ({'font_name': {'latin': 'Arial'}}, [])
