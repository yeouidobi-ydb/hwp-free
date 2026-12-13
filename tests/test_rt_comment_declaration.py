"""Default restore ignores the XML declaration only, never the thread payload."""
from hashlib import sha256
from zipfile import ZipFile

from lxml import etree as ET
import pytest

from test_comment_threads import EXT, X, cli, make, replace


@pytest.fixture
def prepared(tmp_path):
    src, template, docx = (tmp_path / name for name in ('input.docx', 'form.hwpx', 'prepared.docx'))
    make(src)
    cli('docx-to-hwpx', src, '-o', template, '--preserve-comment-threads', '--verify')
    cli('convert', template, '--roundtrip-anchors', '-o', docx, '--verify')
    return template, docx


@pytest.mark.parametrize('declaration', [b'', b'<?xml version="1.0" encoding="utf-8"?>\r\n'])
def test_declaration_only_restores_identically(tmp_path, prepared, declaration):
    template, docx = prepared
    edit, output = tmp_path / 'edit.docx', tmp_path / 'output.hwpx'
    replace(docx, edit, EXT, lambda data: declaration + ET.tostring(ET.fromstring(data)))
    hashes = [sha256(p.read_bytes()).digest() for p in (template, docx, edit)]
    report = cli('roundtrip', edit, '--template', template, '-o', output, '--verify')
    assert report['verification']['ok'] and not report['unapplied']
    assert output.read_bytes() == template.read_bytes()
    assert hashes == [sha256(p.read_bytes()).digest() for p in (template, docx, edit)]


@pytest.mark.parametrize('case', ['done', 'parent', 'id', 'attribute', 'element', 'instruction', 'comment',
                                  'dtd', 'encoding', 'version', 'malformed'])
def test_other_extension_changes_remain_protected(tmp_path, prepared, case):
    template, docx = prepared
    edit, output = tmp_path / 'edit.docx', tmp_path / 'output.hwpx'

    def modify(data):
        root = ET.fromstring(data)
        if case == 'done':
            root[0].set(X + 'done', '0' if root[0].get(X + 'done') == '1' else '1')
        elif case == 'parent':
            child = next(e for e in root if e.get(X + 'paraIdParent'))
            child.set(X + 'paraIdParent', 'ABCDEF01')
        elif case == 'id':
            root[0].set(X + 'paraId', 'ABCDEF01')
        elif case == 'attribute':
            root[0].set(X + 'other', '1')
        elif case == 'element':
            ET.SubElement(root, X + 'extra')
        prefix = {'instruction': b'<?xml-stylesheet type="text/css"?>', 'comment': b'<!--changed-->',
                  'dtd': b'<!DOCTYPE w15:commentsEx>', 'encoding': b'<?xml version="1.0" encoding="ISO-8859-1"?>',
                  'version': b'<?xml version="1.1"?>', 'malformed': b'<?xml version="1.0" extra="1"?>'}
        return prefix.get(case, b'') + ET.tostring(root)

    replace(docx, edit, EXT, modify)
    with ZipFile(docx) as z, ZipFile(edit) as e:
        assert z.read(EXT) != e.read(EXT)
    cli('roundtrip', edit, '--template', template, '-o', output, '--verify', ok=False)
    assert not output.exists()
