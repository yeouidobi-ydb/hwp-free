"""Word added a detached reply to a prepared HWPX with auxiliary threads."""
from hashlib import sha256
from zipfile import ZipFile

from lxml import etree as ET
import pytest

from test_comment_threads import cli, project, W, P, X, SIDE, EXT, COMMENTS


def edit_thread(prep, edit, case):
    with ZipFile(prep) as src, ZipFile(edit, 'w') as dst:
        comments = ET.fromstring(src.read(COMMENTS))
        extension = ET.fromstring(src.read(EXT))
        document = ET.fromstring(src.read('word/document.xml'))
        parent = comments[0].findall(W+'p')[-1].get(P)
        if case == 'nested':
            parent = comments[-1].findall(W+'p')[-1].get(P)
        elif case == 'missing':
            parent = '09FFFFFF'
        elif case == 'cycle':
            parent = '0000ABCD'
        elif case == 'existing-body':
            next(comments[0].iter(W+'t')).text = 'different'
        elif case == 'existing-author':
            comments[1].set(W+'author', 'different')
        elif case == 'moved':
            for tag in ('commentRangeStart', 'commentRangeEnd', 'commentReference'):
                a, b = document.iter(W+tag)
                first = a.get(W+'id')
                a.set(W+'id', b.get(W+'id'))
                b.set(W+'id', first)
        elif case == 'anchored':
            next(document.iter(W+'commentReference')).set(W+'id', '91')
        elif case == 'mixed':
            extension[0].set(X+'done', '0')
            next(document.iter(W+'t')).text = 'unrelated 200'
        new = ET.Element(W+'comment', {W+'id': '91', W+'author': 'Reviewer', W+'initials': 'R',
                                      W+'date': '2026-01-03T01:02:03Z'})
        p = ET.SubElement(new, W+'p', {P: '0000ABCD'})
        r = ET.SubElement(p, W+'r')
        if case == 'hidden':
            ET.SubElement(ET.SubElement(r, W+'rPr'), W+'vanish')
        if case == 'field':
            ET.SubElement(r, W+'instrText').text = 'PAGE'
        if case == 'link':
            ET.SubElement(p, W+'hyperlink')
        ET.SubElement(r, W+'t').text = 'REPLY_PRIVATE 1'
        if case == 'multi':
            p = ET.SubElement(new, W+'p', {P: '0000ABCE'})
            ET.SubElement(ET.SubElement(p, W+'r'), W+'t').text = ' 둘째 줄 '
        pid = p.get(P)
        if case == 'duplicate-id':
            new.set(W+'id', comments[1].get(W+'id'))
        if case == 'duplicate-pid':
            pid = comments[1].find(W+'p').get(P)
            p.set(P, pid)
        if case == 'wrong-tag':
            ET.SubElement(r.find(W+'t'), W+'br')
        if case == 'insert':
            comments.insert(0, new)
        else:
            comments.append(new)
        more = ET.SubElement(extension, X+'commentEx', {X+'paraId': pid, X+'done': '1'})
        if case != 'orphan':
            more.set(X+'paraIdParent', parent)
        if case == 'unknown':
            more.set(X+'unknown', 'yes')
        parts = {COMMENTS: comments, EXT: extension, 'word/document.xml': document}
        for info in src.infolist():
            name = info.filename
            dst.writestr(info, ET.tostring(parts[name]) if name in parts else src.read(info))


@pytest.mark.parametrize('case', ['plain', 'nested', 'mixed', 'multi', 'insert'])
def test_reply_after_preparation(tmp_path, case):
    _, template = project(tmp_path)
    prep, edit, out, back, saved = (tmp_path/n for n in (
        'p.docx', 'e.docx', 'o.hwpx', 'b.docx', 'second.hwpx'))
    cli('convert', template, '-o', prep, '--verify', '--roundtrip-anchors')
    edit_thread(prep, edit, case)
    inputs = [template, prep, edit]
    hashes = [sha256(path.read_bytes()).digest() for path in inputs]
    args = ('roundtrip', edit, '--template', template, '-o', out, '--verify')
    cli(*args, ok=False)
    assert not out.exists()
    report = cli(*args, '--preserve-comment-threads')
    assert report['changes']['replies_added'] == 1
    assert any(w['code'] == 'COMMENT_THREADS_UPDATED' for w in report['warnings'])
    assert [sha256(path.read_bytes()).digest() for path in inputs] == hashes
    cli('convert', out, '-o', back, '--verify', '--roundtrip-anchors')
    with ZipFile(back) as z:
        comments = ET.fromstring(z.read(COMMENTS))
        extension = ET.fromstring(z.read(EXT))
        doc = ET.fromstring(z.read('word/document.xml'))
        assert len(extension) == len(comments) == 4
        assert [n.get(W+'id') for n in doc.iter(W+'commentRangeStart')] == ['0', '1']
        assert extension[-1].get(X+'done') == '1'
        parent = comments[2 if case == 'nested' else 0]
        assert extension[-1].get(X+'paraIdParent') == parent.findall(W+'p')[-1].get(P)
        assert extension[-1].get(X+'paraId') == comments[-1].findall(W+'p')[-1].get(P)
        assert comments[-1].get(W+'author') == 'Reviewer'
        assert comments[-1].get(W+'initials') == 'R'
        assert comments[-1].get(W+'date') == '2026-01-03T01:02:03Z'
        expected = ['REPLY_PRIVATE 1'] + ([' 둘째 줄 '] if case == 'multi' else [])
        assert [''.join(p.itertext(W+'t')) for p in comments[-1].findall(W+'p')] == expected
        if case == 'mixed':
            assert extension[0].get(X+'done') == '0'
            assert next(doc.iter(W+'t')).text == 'unrelated 200'
    cli('roundtrip', back, '--template', out, '-o', saved, '--verify', '--preserve-comment-threads')
    assert saved.read_bytes() == out.read_bytes()


@pytest.mark.parametrize('case', [
    'missing', 'cycle', 'existing-body', 'existing-author', 'moved', 'anchored', 'hidden',
    'field', 'link', 'duplicate-id', 'duplicate-pid', 'orphan', 'unknown', 'wrong-tag',
])
def test_bad_detached_reply_blocks_partial_publication(tmp_path, case):
    _, template = project(tmp_path)
    prep, edit, out = (tmp_path/n for n in ('p.docx', 'e.docx', 'o.hwpx'))
    cli('convert', template, '-o', prep, '--verify', '--roundtrip-anchors')
    edit_thread(prep, edit, case)
    out.write_bytes(b'existing')
    report = cli('roundtrip', edit, '--template', template, '-o', out, '--verify',
                 '--preserve-comment-threads', '--allow-partial', '--overwrite', ok=False)
    assert report['unapplied'][0]['reason'] == 'COMMENT_THREAD_CHANGE_UNSAFE'
    assert out.read_bytes() == b'existing'


@pytest.mark.parametrize('change', [
    'reply', 'metadata-only', 'parent-first', 'done-first', 'duplicate', 'missing-last',
    'changed-last', 'malformed', 'text',
])
def test_multiline_parent_only_last_paragraph_binds_replies(tmp_path, change):
    from test_comment_threads import make, replace
    raw, src, tpl, prepared, updated, edit, out, back = (tmp_path/n for n in (
        'raw.docx', 'src.docx', 'tpl.hwpx', 'prepared.docx', 'updated.docx', 'edit.docx',
        'out.hwpx', 'back.docx'))
    make(raw)

    def introduce_paragraph(data):
        root = ET.fromstring(data)
        for node in root[:2]:
            paragraph = ET.Element(W+'p')
            ET.SubElement(ET.SubElement(paragraph, W+'r'), W+'t').text = 'first line'
            node.insert(0, paragraph)
        return ET.tostring(root)

    replace(raw, src, COMMENTS, introduce_paragraph)
    cli('docx-to-hwpx', src, '-o', tpl, '--preserve-comment-threads', '--verify')
    cli('convert', tpl, '-o', prepared, '--verify', '--roundtrip-anchors')
    if change == 'metadata-only':
        updated = prepared
    else:
        edit_thread(prepared, updated, 'plain')
    with ZipFile(updated) as z, ZipFile(edit, 'w') as dst:
        root = ET.fromstring(z.read(COMMENTS))
        ext = ET.fromstring(z.read(EXT))
        first, last = root[0].findall(W+'p')
        assert first.get(P) is None
        before = last.get(P)
        first.set(P, '0000BBCC')
        if change == 'parent-first':
            ext[-1].set(X+'paraIdParent', first.get(P))
        if change == 'done-first':
            original = next(n for n in ext if n.get(X+'paraId') == before)
            original.set(X+'paraId', first.get(P))
        if change == 'duplicate':
            first.set(P, before)
        if change == 'missing-last':
            del last.attrib[P]
        if change == 'changed-last':
            last.set(P, '0000BBDD')
            for n in ext:
                for attr in (X+'paraId', X+'paraIdParent'):
                    if n.get(attr) == before:
                        n.set(attr, last.get(P))
        if change == 'malformed':
            first.set(P, 'xxxx')
        if change == 'text':
            next(first.iter(W+'t')).text = 'other'
        parts = {COMMENTS: ET.tostring(root), EXT: ET.tostring(ext)}
        for info in z.infolist():
            dst.writestr(info, parts.get(info.filename, z.read(info)))
    safe = change in ('reply', 'metadata-only')
    report = cli('roundtrip', edit, '--template', tpl, '-o', out, '--verify',
                 '--preserve-comment-threads', '--allow-partial', ok=safe)
    if not safe:
        assert report['unapplied'][0]['reason'] == 'COMMENT_THREAD_CHANGE_UNSAFE'
        assert not out.exists()
        return
    if change == 'metadata-only':
        assert out.read_bytes() == tpl.read_bytes()
    else:
        assert report['changes']['replies_added'] == 1
    result = cli('convert', out, '-o', back, '--verify', '--roundtrip-anchors')
    assert result['verification']['checks']['comment_threads']
    with ZipFile(back) as z:
        root = ET.fromstring(z.read(COMMENTS))
        ext = ET.fromstring(z.read(EXT))
        first, last = root[0].findall(W+'p')
        assert ''.join(first.itertext(W+'t')) == 'first line'
        assert last.get(P) == before
        if change == 'reply':
            assert ext[-1].get(X+'paraIdParent') == last.get(P)
