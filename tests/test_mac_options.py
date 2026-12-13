"""Exercise the option picker without opening a window or a user file."""
import json
import subprocess
from pathlib import Path
import sys

import pytest
from docx import Document
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import mac_convert as mac


def select(monkeypatch, response):
    def fake(args, **kwargs):
        assert args[:3] == ['/usr/bin/osascript', '-l', 'JavaScript']
        assert Path(args[3]).is_file()
        config = json.loads(args[4])
        assert '합계' in config['note']
        return subprocess.CompletedProcess(args, 0, json.dumps(response), '')
    monkeypatch.setattr(mac.subprocess, 'run', fake)


@pytest.mark.parametrize('kind,template,n,expected', [
    ('docx', None, 5, 'docx-to-hwpx'),
    ('docx', 'base.hwpx', 4, 'roundtrip'),
    ('hwpx', None, 2, 'convert'),
])
def test_picker_controls(monkeypatch, kind, template, n, expected):
    select(monkeypatch, [True] * n)
    monkeypatch.setattr(mac, '_file_kind', lambda _: 'hwpx')
    flags = mac.choose_options(kind, template)
    args = mac._arguments('source', kind, template, 'dest', flags)
    assert args[0] == expected
    assert '--verify' in args and '--recalculate-sum' in args
    assert ('--preserve-linked-textboxes' in args) == (template is None)
    assert '--roundtrip-anchors' not in args
    for option in ('--apply-picture-edits', '--advanced-equations', '--preserve-comment-threads'):
        assert (option in args) == (kind == 'docx')
    select(monkeypatch, [False] * n)
    assert not mac.choose_options(kind, template)
    if kind == 'hwpx':
        assert '--roundtrip-anchors' in mac._arguments('in', kind, None, 'out')


def test_picker_cancel_invalid(monkeypatch):
    select(monkeypatch, None)
    with pytest.raises(SystemExit):
        mac.choose_options('docx', None)
    select(monkeypatch, [1, 0])
    with pytest.raises(ValueError):
        mac.choose_options('hwpx', None)
    assert mac.choose_options('hwp5', None) == ()


def test_picker_end_to_end(monkeypatch, tmp_path):
    src = tmp_path / '신청서.docx'
    doc = Document()
    doc.add_paragraph('테스트')
    doc.save(src)
    original = src.read_bytes()
    real = subprocess.run
    def run(args, **kw):
        if args[0] == '/usr/bin/open':
            return subprocess.CompletedProcess(args, 0)
        if args[0] == '/usr/bin/osascript':
            if args[1] == '-l':
                return subprocess.CompletedProcess(args, 0, json.dumps([True]*5), '')
            return subprocess.CompletedProcess(args, 0, '', '')
        assert '--advanced-equations' in args and '--verify' in args
        return real(args, **kw)
    monkeypatch.setattr(mac.subprocess, 'run', run)
    monkeypatch.setattr(mac, 'choose', lambda prompt: src)
    monkeypatch.setattr(mac, 'dialog', lambda script, msg: '새로 만들기')
    assert mac.main(interactive_options=True).is_file()
    assert src.read_bytes() == original


def test_warning_for_static_total_and_changes():
    messages = mac.warning_messages([{'code': 'SUM_RECALCULATED', 'word_sum_preserved': False},
                                     {'code': 'SUM_STATIC_ONLY'},
                                     {'reason': 'INSERT_HISTORY_NOT_PRESERVED'},
                                     {'reason': 'DELETE_HISTORY_NOT_PRESERVED'}])
    assert len(messages) == 3
    assert any('계산식을 보존하지' in m for m in messages)
    assert any('삽입 이력' in m for m in messages)
    assert any('삭제 이력' in m for m in messages)


@pytest.mark.parametrize('code,hint', [('SUM_STATIC_EDIT_UNSAFE', '새로 만들기'),
                                       ('SUM_BINDING_UNSAFE', '복원·재계산')])
def test_sum_error_action(code, hint):
    report = {'error_code': 'PARTIAL_APPLY_BLOCKED', 'unapplied': [{'reason': code}]}
    assert hint in mac._conversion_error(report)


def test_textbox_notice_distinguishes_word_reexport_from_native_flow():
    loss = {'reason': 'TEXTBOX_LINK_NOT_APPLIED'}
    messages = mac.warning_messages([loss, {'code': 'LINKED_TEXTBOXES_EMBEDDED'}])
    assert any('자동 글 흐름' in message for message in messages)
    assert any('재출력용' in message for message in messages)
    assert not any('연결이 저장되지' in message for message in messages)
    assert '연결이 저장되지' in mac.warning_messages([loss])[0]


def test_detached_reply_warning_precedes_success_message():
    messages = mac.warning_messages([{'code': 'COMMENT_THREADS_RESTORED'},
                                     {'code': 'DETACHED_REPLY_RESAVE_RISK'}])
    assert '다시 저장' in messages[0] and '삭제' in messages[0]
    assert '삭제' not in mac.warning_messages([{'code': 'COMMENT_THREADS_RESTORED'}])[0]

def test_docx_mode_explains_what_is_saved(tmp_path, monkeypatch):
    source = tmp_path / "draft.docx"
    Document().save(source)
    before = source.read_bytes()
    monkeypatch.setattr(mac, "choose", lambda prompt: source)
    def cancel(script, message):
        assert "마지막으로 저장한 내용만" in message
        assert "취소하고 먼저 저장" in message
        raise SystemExit(0)
    monkeypatch.setattr(mac, "dialog", cancel)
    with pytest.raises(SystemExit) as exc:
        mac.main(interactive_options=True)
    assert exc.value.code == 0
    assert list(tmp_path.iterdir()) == [source]
    assert source.read_bytes() == before
