"""Word saves external URL fragments as a separate hyperlink anchor."""

import json
from zipfile import ZipFile

from lxml import etree as ET
import pytest

from test_docx_to_hwpx import MAIN, SECTION, main, qn, template_hwpx, w
from test_real_word_roundtrip import package, save, xml
from hwp_docx_ai.hwpx_rt_formatting import build_hyperlink_runs
from hwp_docx_ai.roundtrip_opc import EXTERNAL_HYPERLINK, LINK_ANCHOR, REL_ID, validate


BASE = 'https://example.invalid/report.pdf?year=2026'
FRAGMENT = 'page=153'
TARGET = BASE + '#' + FRAGMENT
RELS = 'word/_rels/document.xml.rels'
WORD_ID = 'rIdSavedLink'


@pytest.fixture
def split_link(tmp_path, capsys):
    original = tmp_path / 'base.hwpx'
    template = tmp_path / 'template.hwpx'
    prepared = tmp_path / 'prepared.docx'
    template_hwpx(original)

    def add_link(section):
        paragraph = section.findall(qn('hp', 'p'))[-1]
        paragraph.extend(build_hyperlink_runs(TARGET, '공식 통계 원문', '0', field_id=77))

    parts = package(original)
    xml(parts, SECTION, add_link)
    # Keep the original HWPX member order and compression, including mimetype.
    with ZipFile(original) as before, ZipFile(template, 'w') as after:
        for entry in before.infolist():
            after.writestr(entry, parts[entry.filename])
    assert main(['convert', str(template), '--roundtrip-anchors', '-o', str(prepared), '--json']) == 0
    capsys.readouterr()
    parts = package(prepared)
    link = next(ET.fromstring(parts[MAIN]).iter(w('hyperlink')))
    original_id = link.get(REL_ID)
    assert validate(parts)[1][MAIN][original_id] == (EXTERNAL_HYPERLINK, TARGET, 'External')

    def split_href(root):
        relation = next(node for node in root if node.get('Id') == original_id)
        relation.set('Target', BASE)
        relation.set('Id', WORD_ID)

    def split_link_node(root):
        link = next(root.iter(w('hyperlink')))
        link.set(LINK_ANCHOR, FRAGMENT)
        link.set(REL_ID, WORD_ID)
        changed = next(t for t in root.iter(w('t')) if t.text == '검토')
        changed.text = '저장한'

    xml(parts, RELS, split_href)
    xml(parts, MAIN, split_link_node)
    return template, parts


def _apply(tmp_path, capsys, template, parts):
    edited = tmp_path / 'saved.docx'
    output = tmp_path / 'filled.hwpx'
    save(edited, parts)
    code = main(['roundtrip', str(edited), '--template', str(template), '-o', str(output), '--json'])
    return code, json.loads(capsys.readouterr().out), output


def test_split_url_updates_form_and_preserves_full_target(tmp_path, capsys, split_link):
    code, result, output = _apply(tmp_path, capsys, *split_link)
    assert code == 0 and result['published'], result
    assert result['verification']['ok']
    filled = package(output)
    assert '저장한 대상' in ''.join(ET.fromstring(filled[SECTION]).itertext())
    reexported = tmp_path / 'reexported.docx'
    assert main(['convert', str(output), '-o', str(reexported), '--json']) == 0
    reexported_parts = package(reexported)
    link = next(ET.fromstring(reexported_parts[MAIN]).iter(w('hyperlink')))
    assert link.get(LINK_ANCHOR) is None
    assert validate(reexported_parts)[1][MAIN][link.get(REL_ID)] == (EXTERNAL_HYPERLINK, TARGET, 'External')


@pytest.mark.parametrize('change', ['fragment', 'url', 'missing_anchor', 'extra_consumer', 'moved'])
def test_split_url_refuses_other_link_changes(tmp_path, capsys, split_link, change):
    template, parts = split_link
    if change == 'url':
        def retarget(root):
            next(node for node in root if node.get('Id') == WORD_ID).set('Target', BASE.replace('2026', '2027'))
        xml(parts, RELS, retarget)
    else:
        def edit(root):
            link = next(root.iter(w('hyperlink')))
            if change == 'fragment':
                link.set(LINK_ANCHOR, 'page=154')
            elif change == 'missing_anchor':
                del link.attrib[LINK_ANCHOR]
            elif change == 'extra_consumer':
                drawing_ns = 'http://schemas.openxmlformats.org/drawingml/2006/main'
                ET.SubElement(link, f'{{{drawing_ns}}}hlinkClick', {REL_ID: WORD_ID})
            else:
                # Same link and URI moved earlier within the same bookmark.
                paragraph = link.getparent()
                paragraph.find(w('r')).addprevious(link)
        xml(parts, MAIN, edit)
    code, result, output = _apply(tmp_path, capsys, template, parts)
    assert code != 0 and not result['published'] and not output.exists(), result
    assert 'UNREPRESENTED_RELATIONSHIP_CHANGE' in {item['reason'] for item in result['unapplied']}
