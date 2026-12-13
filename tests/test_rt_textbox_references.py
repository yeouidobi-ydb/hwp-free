"""Word export should disclose unsupported drawText subList references."""
from hashlib import sha256
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

import test_mode_a_objects as fixtures
from test_rt_row_objects import invoke


SECTION = 'Contents/section0.xml'
CODE = 'textbox_link_reference_not_preserved'


def template(tmp_path, refs):
    seed, bare, tpl = (tmp_path / name for name in ('s.docx', 'bare.hwpx', 'template.hwpx'))
    start = '<w:r><w:drawing><wp:anchor'
    shape = start + fixtures.BODY.split(start)[1].split('</w:drawing></w:r>')[0] + '</w:drawing></w:r>'
    other = shape.replace('id="1" name="Text Box 1"', 'id="2" name="Text Box 2"')
    body = '<w:p><w:r><w:t>start</w:t></w:r></w:p>'
    body += '<w:p>' + shape.replace('상자 안', '100') + '</w:p><w:p>' + other.replace('상자 안', '-0.25') + '</w:p>'
    body += '<w:p><w:r><w:t>end</w:t></w:r></w:p>'
    fixtures.synthetic_docx(seed, body)
    bare.write_bytes(fixtures.HW._Writer(fixtures.read_docx(seed, rich_objects=True)).build())
    with ZipFile(bare) as src, ZipFile(tpl, 'w') as dst:
        for entry in src.infolist():
            data = src.read(entry)
            if entry.filename == SECTION:
                root = ET.fromstring(data)
                a, b = root.findall('.//{*}drawText/{*}subList')
                for i, sub in enumerate((a, b)):
                    sub.set('id', str(101 + i))
                    for key in ('linkListIDRef', 'linkListNextIDRef'):
                        if refs == 'absent':
                            sub.attrib.pop(key, None)
                        else:
                            sub.set(key, '0')
                if refs in ('both', 'next'):
                    a.set('linkListNextIDRef', '102')
                if refs in ('both', 'previous'):
                    b.set('linkListIDRef', '101')
                data = ET.tostring(root)
            dst.writestr(entry, data)
    return tpl


@pytest.mark.parametrize('refs', ['both', 'next', 'previous', 'zero', 'absent'])
def test_textbox_references_warn_only_when_present(tmp_path, refs):
    tpl = template(tmp_path, refs)
    initial = sha256(tpl.read_bytes()).digest()
    prep, edit, out = (tmp_path / name for name in ('p.docx', 'e.docx', 'o.hwpx'))
    report = invoke('convert', tpl, '--roundtrip-anchors', '-o', prep)
    warnings = [i for i in report['issues'] if i['code'] == CODE and i['severity'] == 'warning']
    assert bool(warnings) == (refs not in ('zero', 'absent'))
    with ZipFile(prep) as archive:
        root = ET.fromstring(archive.read('word/document.xml'))
        assert [''.join(box.itertext('{*}t')) for box in root.iter('{*}txbxContent')] == ['100', '-0.25']
    document = Document(prep)
    document.paragraphs[-1].runs[-1].text += 'x'
    document.save(edit)
    invoke('roundtrip', edit, '--template', tpl, '-o', out)

    def boxes(path):
        with ZipFile(path) as z:
            return [ET.tostring(node, method='c14n') for node in ET.fromstring(z.read(SECTION)).iter('{*}rect')]
    assert boxes(tpl) == boxes(out)
    assert sha256(tpl.read_bytes()).digest() == initial
