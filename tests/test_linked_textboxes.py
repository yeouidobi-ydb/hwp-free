"""Only reconstruct a verified pair of simple Word text boxes on explicit request."""
from hashlib import sha256
import json
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

import test_mode_a_objects as fixtures
from test_rt_row_objects import invoke
from hwp_docx_ai.linked_textboxes import SIDE, SECTION, MANIFEST
from hwp_docx_ai.hwpx_xml import q


OPTION = '--preserve-linked-textboxes'


def pair(tmp_path, *, second='19', seq='1', separate=False, relationship=False):
    doc = Document()
    doc.add_paragraph('first')
    p = doc.add_paragraph('같음 ')
    shape = fixtures.BODY.split('<w:drawing>', 1)[1].split('</w:drawing>', 1)[0]
    for i in (1, 2):
        r = p.add_run()
        drawing = ET.SubElement(r._r, q('w:drawing'))
        frame = ET.fromstring(('<wp:anchor xmlns:wp="%s" xmlns:a="%s" xmlns:wps="%s" xmlns:w="%s" ' %
                               (fixtures.WP, fixtures.A, fixtures.WPS, fixtures.W)
                               + shape.split('<wp:anchor ', 1)[1]).encode())
        drawing.append(frame)
        frame.find(q('wp:docPr')).set('id', str(i))
        frame.find(q('wp:positionH') + '/' + q('wp:posOffset')).text = str(i * 900000)
        box = frame.find('.//' + q('wps:txbx'))
        if i == 1:
            box.set('id', '19')
            box.find('.//' + q('w:t')).text = '같음'
            if relationship:
                frame.find(q('wp:docPr')).set(q('r:id'), 'rId1')
            p.add_run(' 사이 ')
            if separate:
                p = doc.add_paragraph()
        elif second is not None:
            box.getparent().replace(box, ET.Element(q('wps:linkedTxbx'), id=second, seq=seq))
    p.add_run('끝')
    src, form = tmp_path/'s.docx', tmp_path/'form.hwpx'
    doc.save(src)
    digest = sha256(src.read_bytes()).digest()
    report = invoke('docx-to-hwpx', src, '-o', form, OPTION)
    assert digest == sha256(src.read_bytes()).digest()
    return form, [i.get('code') for i in report['warnings']]


def word(path):
    with ZipFile(path) as z:
        return ET.fromstring(z.read('word/document.xml'))


def test_opt_in_linked_pair(tmp_path):
    form, warnings = pair(tmp_path)
    assert 'LINKED_TEXTBOXES_EMBEDDED' in warnings
    with ZipFile(form) as z:
        info = json.loads(z.read(SIDE))
        assert info == {'paragraph': 1, 'story': 19, 'offsets': [3, 5, 9],
                        'geometry': [[900000, 127000, 1905000, 635000], [1800000, 127000, 1905000, 635000]]}
    plain, back = tmp_path/'plain.docx', tmp_path/'back.docx'
    original = sha256(form.read_bytes()).digest()
    invoke('convert', form, '-o', plain)
    assert word(plain).find('.//' + q('wps:txbx')) is None
    report = invoke('convert', form, '-o', back, OPTION)
    assert 'LINKED_TEXTBOXES_RESTORED' in [i['code'] for i in report['issues']]
    xml = word(back)
    a, b = list(xml.iter(q('wps:txbx'), q('wps:linkedTxbx')))
    assert a.get('id') == b.get('id') == '19'
    assert b.get('seq') == '1' and not len(b)
    assert ''.join(a.itertext(q('w:t'))) == '같음'
    assert ''.join(xml.itertext(q('w:t'))) == 'first같음 같음 사이 끝'
    assert [p.text for p in xml.iter(q('wp:posOffset'))] == ['900000', '127000', '1800000', '127000']
    assert sha256(form.read_bytes()).digest() == original
    refused = tmp_path/'blocked.docx'
    invoke('convert', form, '-o', refused, OPTION, '--roundtrip-anchors', success=False)
    assert not refused.exists()


@pytest.mark.parametrize('kwargs', [dict(second=None), dict(second='7'), dict(seq='0'), dict(seq='2'),
                                    dict(separate=True), dict(relationship=True)])
def test_independent_or_unsupported(tmp_path, kwargs):
    form, warnings = pair(tmp_path, **kwargs)
    with ZipFile(form) as z:
        assert SIDE not in z.namelist()
    assert ('LINKED_TEXTBOXES_UNSUPPORTED' in warnings) == (kwargs != {'second': None})


@pytest.mark.parametrize('change', ['drop', 'geometry', 'story', 'text', 'manifest'])
def test_stale_metadata_is_not_replayed(tmp_path, change):
    form, _ = pair(tmp_path)
    alt, back = tmp_path/'changed.hwpx', tmp_path/'changed.docx'
    with ZipFile(form) as z, ZipFile(alt, 'w') as out:
        for entry in z.infolist():
            data = z.read(entry)
            if entry.filename == SIDE:
                if change == 'drop':
                    continue
                if change in ('geometry', 'story'):
                    old, new = (b'900000', b'910000') if change == 'geometry' else (b'19', b'20')
                    data = data.replace(old, new, 1)
            if entry.filename == SECTION and change == 'text':
                data = data.replace(b'first', b'other')
            if entry.filename == MANIFEST and change == 'manifest':
                data = data.replace(b'<!--hwp-free-', b'<!--changed-')
            out.writestr(entry, data)
    report = invoke('convert', alt, '-o', back, OPTION)
    assert 'LINKED_TEXTBOXES_IGNORED' in [i['code'] for i in report['issues']]
    root = word(back)
    assert not list(root.iter(q('wps:txbx'), q('wps:linkedTxbx')))
    assert ''.join(root.itertext(q('w:t'))).endswith('같음 같음 사이 끝')


def test_combine_comments_and_boxes_without_moving_other_ranges(tmp_path):
    from test_comment_threads import make, replace, cli, EXT, COMMENTS

    pair(tmp_path)
    word_part = 'word/document.xml'
    original = word(tmp_path/'s.docx').find(q('w:body'))[1]
    comments, mixed, linked, docx = (tmp_path/n for n in
                                     ['comments.docx', 'mixed.docx', 'mixed.hwpx', 'mixed-out.docx'])
    make(comments)

    def insert(raw):
        doc = ET.fromstring(raw)
        doc.find(q('w:body')).insert(0, original)
        return ET.tostring(doc)

    replace(comments, mixed, word_part, insert)
    invoke('docx-to-hwpx', mixed, '-o', linked, OPTION, '--preserve-comment-threads')
    report = invoke('convert', linked, '-o', docx, OPTION)
    assert {i['code'] for i in report['issues']} >= {'LINKED_TEXTBOXES_RESTORED', 'COMMENT_THREADS_RESTORED'}
    with ZipFile(docx) as z:
        assert EXT in z.namelist() and b'REPLY_PRIVATE' in z.read(COMMENTS)
    result = cli('verify', docx, '--source', linked)
    for check in ('comment_threads', 'memo_ranges_and_contents', 'linked_textboxes'):
        assert result['checks'][check]

    def altered(raw, mode):
        root = ET.fromstring(raw)
        node = root.find('.//' + q('wps:linkedTxbx'))
        if mode == 'move':
            root.find('.//' + q('wp:posOffset')).text = '123'
        elif mode == 'drop':
            node.getparent().remove(node)
        elif mode == 'comment':
            for tag in ('w:commentRangeStart', 'w:commentRangeEnd', 'w:commentReference'):
                a, b = root.iter(q(tag))
                a.attrib[q('w:id')], b.attrib[q('w:id')] = b.get(q('w:id')), a.get(q('w:id'))
        else:
            node.set(mode, '2')
        return ET.tostring(root)

    for mode in ('move', 'seq', 'id', 'drop', 'comment'):
        bad = tmp_path/(mode + '.docx')
        replace(docx, bad, word_part, lambda raw: altered(raw, mode))
        result = cli('verify', bad, '--source', linked, ok=False)
        assert not result['checks']['comment_threads' if mode == 'comment' else 'linked_textboxes']
