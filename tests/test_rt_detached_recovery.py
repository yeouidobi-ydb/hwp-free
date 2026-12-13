"""Recovery needs explicit consent and a proven match to the sealed replies."""
from zipfile import ZipFile

from lxml import etree as ET
import pytest

from test_comment_threads import COMMENTS, EXT, P, SIDE, W, X, cli, project
from hwp_docx_ai.comment_threads import MAIN, MARKERS, TEXT_ID, word_graph


@pytest.fixture
def prepared(tmp_path):
    _, template = project(tmp_path)
    docx = tmp_path / 'prepared.docx'
    cli('convert', template, '-o', docx, '--roundtrip-anchors', '--verify')
    return template, docx


def strip_detached(prepared, edited, change):
    with ZipFile(prepared) as src, ZipFile(edited, 'w') as out:
        roots = {part: ET.fromstring(src.read(part)) for part in (COMMENTS, EXT, MAIN)}
        comments, extension, body = roots.values()
        comments.remove(comments[-1])
        extension.remove(extension[-1])
        extension[:] = reversed(extension)
        remap = {}
        for i, comment in enumerate(comments, 10):
            remap[comment.get(W+'id')] = str(i)
            comment.set(W+'id', str(i))
            comment.set(W+'initials', '')
            comment.set(W+'date', comment.get(W+'date')[:-3]+'00Z')
            first = comment.find(W+'p')
            first.set(TEXT_ID, '77777777')
            first.set(W+'rsidRDefault', '00AAAAAA')
            label = ET.Element(W+'r')
            ET.SubElement(ET.SubElement(label, W+'rPr'), W+'rStyle', {W+'val': 'CommentReference'})
            ET.SubElement(label, W+'annotationRef')
            first.find(W+'r').addprevious(label)
        for node in body.iter(*MARKERS):
            node.set(W+'id', remap[node.get(W+'id')])

        if change == 'text':
            next(body.iter(W+'t')).text = 'unrelated 101'
        elif change == 'swap':
            for tag in MARKERS:
                a, b = body.iter(tag)
                a.set(W+'id', remap['1'])
                b.set(W+'id', remap['0'])
        elif change == 'offset':
            first, second = body.iter(W+'commentRangeStart')
            before, after = first.getnext().find(W+'t'), second.getprevious().find(W+'t')
            # Keep the paragraph's text unchanged while shifting the first end.
            after.text = before.text[-1] + after.text
            before.text = before.text[:-1]
        elif change == 'parent':
            extension[-1].set(X+'paraIdParent', extension[0].get(X+'paraId'))
        elif change == 'done':
            old = extension[0].get(X+'done')
            extension[0].set(X+'done', '0' if old == '1' else '1')
        elif change == 'root-text':
            next(comments[0].iter(W+'t')).text = 'different root text'
        elif change == 'root-author':
            comments[0].set(W+'author', 'different author')
        elif change == 'root-date':
            date = comments[0].get(W+'date')
            comments[0].set(W+'date', ('2021' if date.startswith('2020') else '2020')+date[4:])
        elif change == 'root-id':
            comments[0].set(W+'id', comments[1].get(W+'id'))
        elif change == 'deleted-root':
            removed = comments[0]
            pid = removed.find(W+'p').get(P)
            extension.remove(next(entry for entry in extension if entry.get(X+'paraId') == pid))
            comments.remove(removed)
            for node in list(body.iter(*MARKERS)):
                if node.get(W+'id') == removed.get(W+'id'):
                    node.getparent().remove(node)
        elif change == 'declaration':
            extension.addprevious(ET.ProcessingInstruction('test', 'unexpected'))
        elif change == 'fake-id':
            pid = extension[0].get(X+'paraId')
            replacement = '0000AAAA'
            next(node for node in comments.iter(W+'p') if node.get(P) == pid).set(P, replacement)
            extension[0].set(X+'paraId', replacement)

        for info in src.infolist():
            part = info.filename
            data = ET.tostring(roots[part].getroottree()) if part in roots else src.read(info)
            out.writestr(info, data)


@pytest.mark.parametrize('change', ['none', 'text'])
def test_explicit_recovery_of_word_save(tmp_path, prepared, change):
    template, docx = prepared
    edited, output, exported = (tmp_path / name for name in ('edited.docx', 'out.hwpx', 'exported.docx'))
    strip_detached(docx, edited, change)
    arguments = ('roundtrip', edited, '--template', template, '-o', output, '--verify')
    for flags in ([], ['--preserve-comment-threads'], ['--allow-partial']):
        report = cli(*arguments, *flags, ok=False)
        assert report['error_code'] == 'DETACHED_REPLY_RECOVERY_REQUIRED'
        assert report['unapplied'][0]['count'] == 1
        assert not output.exists()
    report = cli(*arguments, '--recover-detached-replies')
    assert report['verification']['ok'] and not report['unapplied']
    assert report['changes']['replies_recovered'] == 1
    assert 'DETACHED_REPLIES_RECOVERED' in [warning['code'] for warning in report['warnings']]
    if change == 'none':
        assert output.read_bytes() == template.read_bytes()
    with ZipFile(template) as original, ZipFile(output) as restored:
        assert original.read(SIDE) == restored.read(SIDE)
    cli('convert', output, '-o', exported, '--roundtrip-anchors', '--verify')
    with ZipFile(exported) as package:
        comments = ET.fromstring(package.read(COMMENTS))
        extension = ET.fromstring(package.read(EXT))
        assert word_graph(comments, extension) == {'0': (None, False), '1': (None, True), '2': ('1', False)}
        assert ''.join(comments[-1].itertext(W+'t')) == 'REPLY_PRIVATE'
        body = ET.fromstring(package.read(MAIN))
        assert [node.get(W+'id') for node in body.iter(W+'commentReference')] == ['0', '1']
        assert next(body.iter(W+'t')).text == ('unrelated 101' if change == 'text' else 'unrelated 100')


@pytest.mark.parametrize('change', [
    'swap', 'offset', 'parent', 'done', 'root-text', 'root-author', 'root-date',
    'root-id', 'deleted-root', 'declaration', 'fake-id',
])
def test_recovery_rejects_other_comment_changes(tmp_path, prepared, change):
    template, docx = prepared
    edited, output = tmp_path/'edited.docx', tmp_path/'out.hwpx'
    strip_detached(docx, edited, change)
    output.write_bytes(b'previous output')
    report = cli('roundtrip', edited, '--template', template, '-o', output, '--verify',
                 '--recover-detached-replies', '--allow-partial', '--overwrite', ok=False)
    assert report['unapplied'][0]['reason'] == 'COMMENT_THREAD_CHANGE_UNSAFE'
    assert output.read_bytes() == b'previous output'


def test_anchored_reply_deletion_cannot_be_recovered(tmp_path):
    _, template = project(tmp_path, anchored=True)
    docx, edited, output = (tmp_path / name for name in ('prepared.docx', 'edited.docx', 'out.hwpx'))
    cli('convert', template, '-o', docx, '--roundtrip-anchors', '--verify')
    unchanged = cli('roundtrip', docx, '--template', template, '-o', output, '--verify', '--recover-detached-replies')
    assert 'replies_recovered' not in unchanged['changes']
    assert output.read_bytes() == template.read_bytes()

    def delete_reply(data):
        xml = ET.fromstring(data)
        xml.remove(xml[-1])
        return ET.tostring(xml)

    with ZipFile(docx) as src, ZipFile(edited, 'w') as out:
        for info in src.infolist():
            data = src.read(info)
            if info.filename in (COMMENTS, EXT):
                data = delete_reply(data)
            if info.filename == MAIN:
                body = ET.fromstring(data)
                for node in list(body.iter(*MARKERS)):
                    if node.get(W+'id') == '2':
                        node.getparent().remove(node)
                data = ET.tostring(body)
            out.writestr(info, data)
    refused = cli('roundtrip', edited, '--template', template, '-o', output, '--verify',
                  '--recover-detached-replies', '--overwrite', ok=False)
    assert refused['unapplied'][0]['reason'] == 'COMMENT_THREAD_CHANGE_UNSAFE'
    assert output.read_bytes() == template.read_bytes()
