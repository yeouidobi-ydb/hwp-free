"""Verify opt-in Word reply and resolution data independently of native HWPX ranges."""
from contextlib import redirect_stdout
from hashlib import sha256
from io import StringIO
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.cli import main
from hwp_docx_ai.comment_threads import W, X, P, SIDE, EXT, REL
from hwp_docx_ai.verifier import _compare_annotations, read_doc

COMMENTS = 'word/comments.xml'
SECTION = 'Contents/section0.xml'


def cli(*args, ok=True):
    stream = StringIO()
    with redirect_stdout(stream):
        code = main([str(v) for v in args] + ['--json'])
    assert code == (0 if ok else 1), stream.getvalue()
    assert 'REPLY_PRIVATE' not in stream.getvalue()
    return json.loads(stream.getvalue())


def replace(src, target, name, modify):
    with ZipFile(src) as old, ZipFile(target, 'w') as out:
        for info in old.infolist():
            data = old.read(info)
            if name == info.filename:
                data = modify(data)
            if data is not None:
                out.writestr(info, data)


def make(path, anchored=False, cycle=False):
    doc = Document()
    doc.add_paragraph('unrelated 100')
    p = doc.add_paragraph()
    first = p.add_run('same')
    p.add_run(' gap ')
    last = p.add_run('same')
    # Definition order intentionally differs from range order.
    doc.add_comment(last, 'root text', 'Tester', None)
    doc.add_comment(first, 'root text', 'Tester', None)
    if anchored:
        doc.add_comment(last, 'REPLY_PRIVATE', 'Author', None)
    else:
        doc.comments.add_comment('REPLY_PRIVATE', 'Author', None)
    doc.save(path)
    with ZipFile(path) as z:
        parts = {k: z.read(k) for k in z.namelist()}
    comments = ET.fromstring(parts[COMMENTS])
    extension = ET.Element(X+'commentsEx')
    for i, node in enumerate(comments):
        pid = f'{i + 1:08X}'
        node.findall(W+'p')[-1].set(P, pid)
        ex = ET.SubElement(extension, X+'commentEx', {X+'paraId':pid, X+'done':'on' if not i else '0'})
        if i == 2:
            ex.set(X+'paraIdParent', '00000003' if cycle else '00000001')
    parts[COMMENTS] = ET.tostring(comments)
    parts[EXT] = ET.tostring(extension)
    rels = 'word/_rels/document.xml.rels'
    root = ET.fromstring(parts[rels])
    ET.SubElement(root, root[0].tag, Id='rExt', Type=REL, Target='commentsExtended.xml')
    parts[rels] = ET.tostring(root)
    types = '[Content_Types].xml'
    root = ET.fromstring(parts[types])
    ET.SubElement(root, root[-1].tag, PartName='/'+EXT, ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml')
    parts[types] = ET.tostring(root)
    with ZipFile(path, 'w') as z:
        for k, v in parts.items():
            z.writestr(k, v)


def project(tmp_path, anchored=False, cycle=False):
    src, out = tmp_path/'a.docx', tmp_path/'a.hwpx'
    make(src, anchored, cycle)
    original = sha256(src.read_bytes()).digest()
    report = cli('docx-to-hwpx', src, '-o', out, '--preserve-comment-threads', '--verify')
    assert sha256(src.read_bytes()).digest() == original
    assert report['warnings'][-1]['code'] == ('COMMENT_THREADS_UNSUPPORTED' if cycle else 'COMMENT_THREADS_EMBEDDED')
    return src, out


@pytest.mark.parametrize('anchored', [False, True])
def test_thread_ids_bound_to_range_not_comment_order(tmp_path, anchored):
    src, out = project(tmp_path, anchored)
    back = tmp_path/'back.docx'
    with ZipFile(out) as z:
        side = z.read(SIDE)
        assert b'root text' not in side and b'unrelated' not in side and b'same' not in side
        assert (b'REPLY_PRIVATE' in side) != anchored
    original = sha256(out.read_bytes()).digest()
    report = cli('convert', out, '-o', back, '--roundtrip-anchors', '--verify')
    assert report['verification']['checks']['comment_threads']
    assert any(x['code'] == 'COMMENT_THREADS_RESTORED' for x in report['issues'])
    assert sha256(out.read_bytes()).digest() == original
    with ZipFile(back) as z:
        comments = ET.fromstring(z.read(COMMENTS))
        extended = ET.fromstring(z.read(EXT))
        ids = [c.find(W+'p').get(P) for c in comments]
        entries = {n.get(X+'paraId'): n for n in extended}
        assert len(set(ids)) == len(entries) == 3
        assert entries[ids[2]].get(X+'paraIdParent') == ids[1]
        assert [entries[x].get(X+'done') for x in ids] == ['0', '1', '0']
        assert ''.join(comments[2].itertext(W+'t')) == 'REPLY_PRIVATE'
        assert len(list(ET.fromstring(z.read('word/document.xml')).iter(W+'commentRangeStart'))) == (3 if anchored else 2)
    cli('verify-hwpx', out, '--source-docx', src)


@pytest.mark.parametrize('anchored', [False, True])
def test_word_thread_content_type(tmp_path, anchored):
    # Independently match the declaration written and accepted by Mac Word.
    _, template = project(tmp_path, anchored=anchored)
    back, broken = tmp_path/'back.docx', tmp_path/'broken.docx'
    cli('convert', template, '-o', back, '--verify')
    types = '[Content_Types].xml'
    expected = 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml'
    with ZipFile(back) as z:
        declarations = ET.fromstring(z.read(types))
        assert [n.get('ContentType') for n in declarations if n.get('PartName') == '/' + EXT] == [expected]

    invalid = 'application/vnd.ms-word.commentsExtended+xml'

    def change(data):
        return data.replace(expected.encode(), invalid.encode())

    replace(back, broken, types, change)
    good_annotations, bad_annotations = {}, {}
    read_doc(back, annotations=good_annotations)
    read_doc(broken, annotations=bad_annotations)
    assert good_annotations['threads']
    checks, issues = {}, []
    _compare_annotations(good_annotations, bad_annotations, checks, issues)
    assert checks['comment_threads'] is False
    assert {'check': 'comment_threads'} in issues

    report = cli('verify', broken, '--source', template, ok=False)
    if 'checks' in report:
        assert not report['checks']['comment_threads']
    else:
        # The Windows SDK can reject the package before semantic checks run.
        assert report['type'] == 'RuntimeError', report
        error = report['error']
        assert error.startswith('Open XML SDK failed:'), report
        assert 'unexpected content type' in error, report
        # PowerShell can wrap long lines in a redirected error stream.
        details = ''.join(error.split())
        assert f'[PartUri=/{EXT}]' in details, report
        assert f'[ContentType={invalid}]' in details, report
        assert f'[ExpectedContentType={expected}]' in details, report


@pytest.mark.parametrize('kind', ['parent', 'done', 'body', 'missing'])
def test_reverse_verifier_compares_detached_replies_and_edges(tmp_path, kind):
    _, out = project(tmp_path)
    back, changed = tmp_path/'back.docx', tmp_path/'changed.docx'
    cli('convert', out, '-o', back)
    def change(data):
        root = ET.fromstring(data)
        if kind == 'parent':
            root[-1].set(X+'paraIdParent', '00000002')
        elif kind == 'done':
            root[0].set(X+'done', '0')
        elif kind == 'missing':
            root.remove(root[-1])
        else:
            next(root[-1].iter(W+'t')).text = 'replaced'
        return ET.tostring(root)
    replace(back, changed, COMMENTS if kind == 'body' else EXT, change)
    result = cli('verify', changed, '--source', out, ok=False)
    assert not result['checks']['comment_threads'] or not result['checks']['memo_ranges_and_contents']


@pytest.mark.parametrize('case', ['side', 'removed', 'body', 'unrelated', 'malformed'])
def test_auxiliary_data_cannot_be_reassigned_by_metadata_only(tmp_path, case):
    src, out = project(tmp_path)
    edited, back = tmp_path/'changed.hwpx', tmp_path/'back.docx'
    def change(data):
        if case == 'side':
            return data.replace(b'"parent":0', b'"parent":1')
        if case == 'removed':
            return None
        if case == 'malformed':
            return b'[{}]'
        if case == 'body':
            return data.replace(b'root text', b'new text', 1)
        return data.replace(b'unrelated 100', b'unrelated 999')
    replace(out, edited, SECTION if case in ('body', 'unrelated') else SIDE, change)
    report = cli('convert', edited, '-o', back, '--verify')
    restored = case == 'unrelated'
    code = 'COMMENT_THREADS_RESTORED' if restored else 'COMMENT_THREADS_IGNORED'
    assert any(i['code'] == code for i in report['issues'])
    with ZipFile(back) as z:
        assert (EXT in z.namelist()) == restored
        assert (b'REPLY_PRIVATE' in z.read(COMMENTS)) == restored
    if case in ('side', 'removed', 'malformed'):
        cli('verify-hwpx', edited, '--source-docx', src, ok=False)


def test_cycle_never_attached(tmp_path):
    _, out = project(tmp_path, cycle=True)
    with ZipFile(out) as z:
        assert SIDE not in z.namelist()


@pytest.mark.parametrize('change', ['none', 'reopen', 'resolve', 'reply', 'mixed', 'parent', 'body', 'author', 'swap'])
def test_threaded_template_updates_only_proved_fields(tmp_path, change):
    _, template = project(tmp_path)
    prepared, edited, out, back = [tmp_path/x for x in ('p.docx', 'e.docx', 'r.hwpx', 'b.docx')]
    cli('convert', template, '-o', prepared, '--roundtrip-anchors', '--verify')
    with ZipFile(prepared) as src, ZipFile(edited, 'w') as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == EXT and change not in ('none', 'reply'):
                root = ET.fromstring(data)
                if change == 'resolve':
                    root[1].set(X+'done', 'true')
                else:
                    root[0].set(X+'done', '0')
                if change == 'parent':
                    root[2].set(X+'paraIdParent', root[1].get(X+'paraId'))
                data = ET.tostring(root)
            if info.filename == COMMENTS and change in ('reply', 'body', 'author', 'mixed'):
                root = ET.fromstring(data)
                if change == 'author':
                    root[-1].set(W+'author', 'different author')
                else:
                    next(root[0 if change == 'body' else -1].iter(W+'t')).text = ' 새 답글 '
                data = ET.tostring(root)
            if info.filename == 'word/document.xml' and change in ('mixed', 'swap'):
                root = ET.fromstring(data)
                if change == 'mixed':
                    next(root.iter(W+'t')).text = 'unrelated 987'
                else:
                    for tag in ('commentRangeStart', 'commentRangeEnd', 'commentReference'):
                        a, b = root.iter(W+tag)
                        old = a.get(W+'id')
                        a.set(W+'id', b.get(W+'id'))
                        b.set(W+'id', old)
                data = ET.tostring(root)
            dst.writestr(info, data)
    hashes = {f: sha256(f.read_bytes()).digest() for f in [template, prepared, edited]}
    args = ('roundtrip', edited, '--template', template, '-o', out, '--verify')
    if change == 'reopen':
        cli(*args, ok=False)
        assert not out.exists()
    if change in ('parent', 'body', 'author', 'swap'):
        out.write_bytes(b'sentinel')
        result = cli(*args, '--preserve-comment-threads', '--allow-partial', '--overwrite', ok=False)
        assert result['unapplied'][0]['reason'] == 'COMMENT_THREAD_CHANGE_UNSAFE'
        assert out.read_bytes() == b'sentinel'
    else:
        result = cli(*args, '--preserve-comment-threads')
        if change == 'none':
            assert out.read_bytes() == template.read_bytes()
        else:
            assert any(w['code'] == 'COMMENT_THREADS_UPDATED' for w in result['warnings'])
        if change in ('reopen', 'resolve', 'mixed'):
            assert result['changes']['comment_states'] == 1
        if change in ('reply', 'mixed'):
            assert result['changes']['reply_texts'] == 1
        cli('convert', out, '-o', back, '--verify', '--roundtrip-anchors')
        with ZipFile(back) as z:
            comments = ET.fromstring(z.read(COMMENTS))
            extension = ET.fromstring(z.read(EXT))
            assert extension[0].get(X+'done') == ('0' if change in ('reopen', 'mixed') else '1')
            assert extension[1].get(X+'done') == ('1' if change == 'resolve' else '0')
            assert extension[2].get(X+'paraIdParent') == comments[1].find(W+'p').get(P)
            expected = ' 새 답글 ' if change in ('reply', 'mixed') else 'REPLY_PRIVATE'
            assert ''.join(comments[-1].itertext(W+'t')) == expected
            if change == 'mixed':
                assert next(ET.fromstring(z.read('word/document.xml')).iter(W+'t')).text == 'unrelated 987'
    assert all(sha256(f.read_bytes()).digest() == d for f, d in hashes.items())


@pytest.mark.parametrize('edit_state,allow_threads', [(False, False), (True, True), (True, False)])
def test_equation_inside_a_thread_keeps_reply_and_state(tmp_path, edit_state, allow_threads):
    math = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
    original, src, tpl, prep, edit, out, back = [tmp_path/n for n in (
        'a.docx', 'source.docx', 't.hwpx', 'p.docx', 'e.docx', 'o.hwpx', 'b.docx')]
    make(original)

    def add_equation(data):
        root = ET.fromstring(data)
        formula = ET.Element(math+'oMath')
        ET.SubElement(ET.SubElement(formula, math+'r'), math+'t').text = 'a+b'
        list(root.iter(W+'commentRangeEnd'))[-1].addprevious(formula)
        return ET.tostring(root)

    replace(original, src, 'word/document.xml', add_equation)
    cli('docx-to-hwpx', src, '-o', tpl, '--verify', '--editable-equations', '--preserve-comment-threads')
    cli('convert', tpl, '-o', prep, '--verify', '--roundtrip-anchors')
    with ZipFile(prep) as z, ZipFile(edit, 'w') as dst:
        for info in z.infolist():
            data = z.read(info)
            if info.filename == 'word/document.xml':
                root = ET.fromstring(data)
                text = next(n for n in root.iter(math+'t') if '+' in n.text)
                text.text = text.text.replace('+', '-')
                data = ET.tostring(root)
            if edit_state and info.filename == EXT:
                root = ET.fromstring(data)
                root[0].set(X+'done', '0')
                data = ET.tostring(root)
            dst.writestr(info, data)
    allow = not edit_state or allow_threads
    args = ['--preserve-comment-threads'] if allow_threads else []
    cli('roundtrip', edit, '--template', tpl, '-o', out, '--editable-equations', '--verify', *args, ok=allow)
    if not allow:
        assert not out.exists()
        return
    with ZipFile(out) as z:
        assert next(ET.fromstring(z.read(SECTION)).iter('{*}script')).text == 'a-b'
    report = cli('convert', out, '-o', back, '--verify', '--roundtrip-anchors')
    assert any(item.get('code') == 'COMMENT_THREADS_RESTORED' for item in report['issues'])
    with ZipFile(back) as z:
        extension = ET.fromstring(z.read(EXT))
        comments = ET.fromstring(z.read(COMMENTS))
        assert extension[0].get(X+'done') == ('0' if edit_state else '1')
        assert extension[2].get(X+'paraIdParent') == comments[1].find(W+'p').get(P)
        assert ''.join(comments[2].itertext(W+'t')) == 'REPLY_PRIVATE'


@pytest.mark.parametrize('anchored', [False, True])
def test_detached_reply_resave_warning(tmp_path, anchored):
    src, template, prepared, saved = (tmp_path / name for name in
                                      ('src.docx', 'form.hwpx', 'prepared.docx', 'saved.hwpx'))
    make(src, anchored=anchored)
    risk = 'DETACHED_REPLY_RESAVE_RISK'
    initial = cli('docx-to-hwpx', src, '-o', template, '--preserve-comment-threads', '--verify')
    forward = cli('convert', template, '-o', prepared, '--roundtrip-anchors', '--verify')
    again = cli('roundtrip', prepared, '--template', template, '-o', saved,
                '--preserve-comment-threads', '--verify')
    for entries in (initial['warnings'], forward['issues'], again['warnings']):
        hits = [item for item in entries if item.get('code') == risk]
        assert len(hits) == (0 if anchored else 1)
        if hits:
            assert 'Word may delete' in (hits[0].get('detail') or hits[0]['message'])
    assert template.read_bytes() == saved.read_bytes()
