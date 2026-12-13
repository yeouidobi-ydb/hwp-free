"""Mac recovery requires an explicit choice before retrying the same input."""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import mac_convert as mac


@pytest.mark.parametrize('choice', ['취소', '답글 복원'])
def test_recovery_requires_confirmation(tmp_path, monkeypatch, choice):
    paths = iter([tmp_path / 'edited.docx', tmp_path / 'original.hwpx'])
    monkeypatch.setattr(mac, 'choose', lambda _: next(paths))
    monkeypatch.setattr(mac, '_file_kind', lambda _: 'docx')
    monkeypatch.setattr(mac, 'choose_options', lambda *args: ['--recalculate-sum'])
    monkeypatch.setattr(mac.subprocess, 'run', lambda *args, **kwargs: None)
    attempts = []

    def prompt(script, message):
        if '답글 복원' in script:
            assert 'default button "취소"' in script
            assert '직접 삭제' in message
            return choice
        return '원본 유지'

    def convert(source, kind, template, folder, options):
        attempts.append(tuple(options))
        assert template == tmp_path / 'original.hwpx'
        if len(attempts) == 1:
            raise mac.DetachedReplyRecoveryRequired()
        return tmp_path / 'output.hwpx', {}

    monkeypatch.setattr(mac, 'dialog', prompt)
    monkeypatch.setattr(mac, '_convert_to_folder', convert)
    mac.main(interactive_options=True)
    expected = [('--recalculate-sum',)]
    if choice == '답글 복원':
        expected.append(('--recalculate-sum', '--recover-detached-replies'))
    assert attempts == expected
