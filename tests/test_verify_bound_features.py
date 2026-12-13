"""Fields and drawing relationships are independent of the displayed text."""
from hashlib import sha256
import json
from zipfile import ZipFile

import pytest

from test_comment_threads import replace
from test_linked_textboxes import OPTION, pair
from test_word_sum import W, cli
from test_word_sum_bindings import FLAG, edit, project
from hwp_docx_ai.linked_textboxes import MANIFEST, MARK, SIDE, _marker


@pytest.mark.parametrize('case', ['scope', 'format', 'page', 'locked', 'removed', 'normal'])
def test_sum_formula_is_checked_even_if_cache_unchanged(tmp_path, case):
    _, hwpx, prepared = project(tmp_path)
    changed = tmp_path/'edit.docx'

    def modify(doc):
        f = next(doc.iter(W+'fldSimple'))
        if case == 'scope':
            f.set(W+'instr', '=SUM(LEFT)')
        elif case == 'format':
            f.set(W+'instr', r'=SUM(ABOVE) \# "0.000"')
        elif case == 'page':
            f.set(W+'instr', 'PAGE')
        elif case == 'locked':
            f.set(W+'fldLock', '1')
        elif case == 'removed':
            f.addprevious(f[0])
            f.getparent().remove(f)

    edit(prepared, changed, modify)
    before = [sha256(p.read_bytes()).digest() for p in (hwpx, changed)]
    args = ('verify', changed, '--source', hwpx)
    report = cli(*args, FLAG, ok=case == 'normal')
    # PAGE caches do not contribute to the accepted body text.
    assert report['checks']['accepted_body_text'] == (case != 'page')
    assert report['checks']['word_sum_fields'] == (case == 'normal')
    # A plain export is valid only when the caller has not required fields.
    cli(*args, ok=case in ('normal', 'removed'))
    assert before == [sha256(p.read_bytes()).digest() for p in (hwpx, changed)]


def test_option_requires_source(tmp_path):
    cli('verify', tmp_path/'x.docx', FLAG, ok=False)
    cli('verify-hwpx', tmp_path/'x.hwpx', OPTION, ok=False)


@pytest.mark.parametrize('case', ['no_payload', 'no_marker', 'stale', 'geometry', 'other_story', 'different_span'])
def test_linked_box_metadata_compared_with_source_even_without_flag(tmp_path, case):
    form, _ = pair(tmp_path)
    src, edited = tmp_path/'s.docx', tmp_path/'bad.hwpx'
    with ZipFile(form) as z:
        payload = z.read(SIDE)
        info = json.loads(payload)
        if case == 'geometry':
            info['geometry'][0][0] += 1
        if case == 'other_story':
            info['story'] += 1
        if case == 'different_span':
            info['offsets'][:2] = [0, 2]  # same two characters elsewhere
        if case == 'stale':
            payload += b' '
        else:
            payload = json.dumps(info, separators=(',', ':')).encode()
        manifest = z.read(MANIFEST).split(MARK, 1)[0]
        if case == 'stale':
            manifest = z.read(MANIFEST)
        elif case != 'no_marker':
            # A fresh marker proves internal consistency, not source fidelity.
            manifest += _marker(z, payload)
    marked = tmp_path/'marked.hwpx'
    replace(form, marked, MANIFEST, lambda _: manifest)
    replace(marked, edited, SIDE, lambda _: None if case == 'no_payload' else payload)
    before = [sha256(p.read_bytes()).digest() for p in (edited, src)]
    for flags in ((), (OPTION,)):
        report = cli('verify-hwpx', edited, '--source-docx', src, *flags, ok=False)
        assert 'linked_textboxes' in report['semantic_comparison']['first_difference']
    assert before == [sha256(p.read_bytes()).digest() for p in (edited, src)]


def test_explicit_linked_boxes_distinguishes_plain_projection(tmp_path):
    form, _ = pair(tmp_path)
    src, plain = tmp_path/'s.docx', tmp_path/'plain.hwpx'
    cli('verify-hwpx', form, '--source-docx', src, OPTION)
    cli('docx-to-hwpx', src, '-o', plain)
    cli('verify-hwpx', plain, '--source-docx', src)
    report = cli('verify-hwpx', plain, '--source-docx', src, OPTION, ok=False)
    assert 'linked_textboxes' in report['semantic_comparison']['first_difference']
