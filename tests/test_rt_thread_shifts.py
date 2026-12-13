"""A plain body insertion may change a memo's absolute path, never its identity."""
from hashlib import sha256
from zipfile import ZipFile

from lxml import etree as ET
import pytest

from test_comment_threads import cli, make, replace, W, X, P, SIDE, SECTION, EXT, COMMENTS
from hwp_docx_ai.comment_threads import HP, finish_update, plan_update

MAIN = 'word/document.xml'


def paragraph(text):
    p = ET.Element(W+'p')
    ET.SubElement(ET.SubElement(p, W+'r'), W+'t').text = text
    return p


@pytest.fixture
def threaded(tmp_path):
    raw, src, base, prep = (tmp_path/n for n in ('raw.docx', 'src.docx', 'base.hwpx', 'prep.docx'))
    make(raw)

    def surround(xml):
        doc = ET.fromstring(xml)
        memo = doc.find(W+'body').findall(W+'p')[-1]
        memo.addprevious(paragraph('previous'))
        memo.addnext(paragraph('following'))
        return ET.tostring(doc)

    replace(raw, src, MAIN, surround)
    cli('docx-to-hwpx', src, '-o', base, '--preserve-comment-threads', '--verify')
    cli('convert', base, '-o', prep, '--roundtrip-anchors', '--verify')
    return base, prep


def state(path):
    with ZipFile(path) as z:
        text = ET.fromstring(z.read(MAIN))
        comments = ET.fromstring(z.read(COMMENTS))
        thread = ET.fromstring(z.read(EXT))
    marks = [(n.tag, n.get(W+'id')) for n in text.iter(W+'commentRangeStart', W+'commentRangeEnd', W+'commentReference')]
    bodies = [(c.get(W+'id'), c.findall(W+'p')[-1].get(P), ''.join(c.itertext(W+'t'))) for c in comments]
    edges = [(n.get(X+'paraId'), n.get(X+'paraIdParent'), n.get(X+'done')) for n in thread]
    return [''.join(p.itertext(W+'t')) for p in text.find(W+'body').findall(W+'p')], marks, bodies, edges


@pytest.mark.parametrize('change', ['insert', 'delete', 'delete_after'])
@pytest.mark.parametrize('opt_in', [False, True])
def test_reseal_only_shifted_body_paths(threaded, tmp_path, change, opt_in):
    base, prep = threaded
    edit, output, back, second = (tmp_path/n for n in ('edit.docx', 'out.hwpx', 'back.docx', 'second.hwpx'))

    def change_body(xml):
        doc = ET.fromstring(xml)
        body = doc.find(W+'body')
        _, before, memo, after = body.findall(W+'p')
        if change == 'insert':
            memo.addprevious(paragraph('same gap same'))
        else:
            body.remove(before if change == 'delete' else after)
        return ET.tostring(doc)

    replace(prep, edit, MAIN, change_body)
    hashes = {p: sha256(p.read_bytes()).digest() for p in (base, prep, edit)}
    flags = ['--preserve-comment-threads'] if opt_in else []
    cli('roundtrip', edit, '--template', base, '-o', output, '--verify', *flags)
    report = cli('convert', output, '-o', back, '--verify', '--roundtrip-anchors')
    assert report['verification']['checks']['comment_threads']
    assert state(back) == state(edit)
    with ZipFile(output) as dst, ZipFile(base) as src:
        assert dst.read(SIDE) == src.read(SIDE)
        def memo(z):
            p, = [p for p in ET.fromstring(z.read(SECTION)) if p.find('.//'+HP+'fieldBegin') is not None]
            p.find('.//'+HP+'fieldBegin').set('metaTag', '')
            return ET.tostring(p, with_tail=False)
        assert memo(dst) == memo(src)
    cli('roundtrip', back, '--template', output, '-o', second, '--verify', *flags)
    assert second.read_bytes() == output.read_bytes()
    assert all(sha256(p.read_bytes()).digest() == h for p, h in hashes.items())


@pytest.mark.parametrize('bad', ['host', 'order', 'duplicate', 'field', 'range', 'move', 'cloned'])
def test_tampered_host_cannot_use_shift_exception(threaded, tmp_path, bad):
    base, prep = threaded
    with ZipFile(prep) as z:
        expected = {n: z.read(n) for n in (MAIN, EXT, COMMENTS)}
    plan = plan_update(base.read_bytes(), expected, expected)

    def tamper(xml):
        root = ET.fromstring(xml)
        first, before, memo, after = root.findall(HP+'p')
        # A move across an existing sibling must change the absolute path.
        # Removing the preceding paragraph in that case would undo the shift.
        if bad != 'order':
            root.remove(before)
        if bad == 'host':
            memo.set('id', '100')
        elif bad == 'order':
            memo.addprevious(after)
        elif bad == 'duplicate':
            after.set('id', memo.get('id'))
        elif bad == 'field':
            memo.find('.//'+HP+'fieldBegin').set('id', '999')
        elif bad == 'range':
            next(memo.iter(HP+'t')).text = 'changed'
        elif bad == 'move':
            memo.insert(0, ET.Element(HP+'run'))
        elif bad == 'cloned':
            first.addprevious(ET.fromstring(ET.tostring(memo)))
        return ET.tostring(root)

    path = tmp_path/'tampered.hwpx'
    replace(base, path, SECTION, tamper)
    with pytest.raises(ValueError):
        finish_update(path.read_bytes(), plan)
