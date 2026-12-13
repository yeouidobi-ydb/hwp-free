"""Exercise the launcher's Finder boundaries with real, staged conversions."""
from collections import deque
import os
from pathlib import Path
import subprocess
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

from hwp5_builder import hwp5_file
from test_docx_to_hwpx import MAIN, SECTION, W, rewrite, template_hwpx, w
import mac_convert


@pytest.fixture
def finder(monkeypatch):
    class Finder:
        def __init__(self):
            self.answers = deque()
            self.dialogs = []
            self.revealed = []
            self.conversions = []
            self.reveal_fails = False

        def run(self, args, **options):
            if args[0] == '/usr/bin/osascript':
                self.dialogs.append(args)
                assert args[-2] == '--'
                if args[2].count('return'):
                    answer = self.answers.popleft()
                    if answer is None:
                        return subprocess.CompletedProcess(args, 1, '', 'execution error: User canceled. (-128)\n')
                    return subprocess.CompletedProcess(args, 0, str(answer) + '\n', '')
                return subprocess.CompletedProcess(args, 0, '', '')
            if args[0] == '/usr/bin/open':
                self.revealed.append(args[-1])
                if self.reveal_fails:
                    raise subprocess.CalledProcessError(1, args)
                return subprocess.CompletedProcess(args, 0)
            self.conversions.append(args)
            return run(args, **options)

    run = subprocess.run
    fake = Finder()
    monkeypatch.setattr(mac_convert.subprocess, 'run', fake.run)
    return fake


def _word(path, text='신청서 검증'):
    document = Document()
    document.add_paragraph(text)
    document.save(path)
    return path


def _assert_text(path, text):
    with ZipFile(path) as package:
        section = ET.fromstring(package.read(SECTION))
    assert text in ''.join(section.itertext())


@pytest.mark.parametrize('answers', [(None,), ('docx', None), ('docx', '원본 유지', None), ('docx', '취소')])
def test_selection_cancels_without_writing(tmp_path, finder, answers):
    source = _word(tmp_path / 'input.docx')
    finder.answers.extend(source if answer == 'docx' else answer for answer in answers)
    before = source.read_bytes()
    if answers[-1] is None:
        with pytest.raises(SystemExit) as exit_status:
            mac_convert.main()
        assert exit_status.value.code == 0
    else:
        assert mac_convert.main() is None
    assert not finder.conversions and not finder.revealed
    assert list(tmp_path.iterdir()) == [source]
    assert source.read_bytes() == before


@pytest.mark.parametrize('name', ['-홍길동 "첨부" \'서명\' 🧑‍💻.docx', '문서.docx\n'])
@pytest.mark.skipif(os.name == 'nt', reason='These quote and newline filenames require POSIX path semantics')
def test_unusual_paths_roundtrip_through_dialog_arguments(tmp_path, finder, name):
    source = _word(tmp_path / name)
    finder.answers.extend((source, '새로 만들기'))
    output = mac_convert.main()
    assert finder.conversions[0][3] == source
    assert finder.revealed == [output]
    assert output.name.endswith('_완성.hwpx')
    _assert_text(output, '신청서 검증')


@pytest.mark.skipif(not hasattr(os, 'pathconf'), reason='POSIX filesystem name limit')
def test_long_name_shortens_on_character_boundary_with_version_suffix(tmp_path, finder):
    limit = os.pathconf(tmp_path, 'PC_NAME_MAX')
    if not 32 <= limit <= 255:
        pytest.skip('Unexpected platform filename limit')
    source = _word(tmp_path / ('가' * ((limit - 5) // 3) + '.docx'))
    first, _ = mac_convert.plan(source)
    first.write_bytes(b'existing output')
    finder.answers.extend((source, '새로 만들기'))
    output = mac_convert.main()
    assert len(os.fsencode(output.name)) <= limit
    assert output.name.endswith('_완성_v2.hwpx')
    assert set(output.name.removesuffix('_완성_v2.hwpx')) == {'가'}
    assert first.read_bytes() == b'existing output'
    _assert_text(output, '신청서 검증')


@pytest.mark.skipif(os.name == 'nt', reason='Creating Windows symlinks may require developer mode')
def test_existing_directory_file_and_dangling_link_are_occupied(tmp_path, finder):
    source = _word(tmp_path / '지원서.docx')
    existing = tmp_path / '지원서_완성.hwpx'
    existing.write_bytes(b'approved')
    directory = tmp_path / '지원서_완성_v2.hwpx'
    directory.mkdir()
    dangling = tmp_path / '지원서_완성_v3.hwpx'
    missing = tmp_path / 'unrelated.hwpx'
    dangling.symlink_to(missing)
    finder.answers.extend((source, '새로 만들기'))
    output = mac_convert.main()
    assert output.name == '지원서_완성_v4.hwpx'
    assert existing.read_bytes() == b'approved' and directory.is_dir()
    assert dangling.is_symlink() and not missing.exists()
    _assert_text(output, '신청서 검증')


def test_target_claimed_while_verifying_retries_once_without_reconversion(tmp_path, finder, monkeypatch):
    source = _word(tmp_path / '한글.docx')
    competitor = tmp_path / '한글_완성.hwpx'
    publish = mac_convert.publish

    def race(staged, target, overwrite):
        if target == competitor:
            target.write_bytes(b'concurrent writer')
        return publish(staged, target, overwrite)

    monkeypatch.setattr(mac_convert, 'publish', race)
    finder.answers.extend((source, '새로 만들기'))
    output = mac_convert.main()
    assert output.name == '한글_완성_v2.hwpx'
    assert len(finder.conversions) == 1
    assert competitor.read_bytes() == b'concurrent writer'
    _assert_text(output, '신청서 검증')


@pytest.mark.parametrize('name,data', [('unrelated.pdf', b'%PDF-invalid'), ('broken.docx', b'PK\x03\x04')])
def test_wrong_or_damaged_input_explains_selection_error(tmp_path, finder, name, data):
    source = tmp_path / name
    source.write_bytes(data)
    finder.answers.append(source)
    with pytest.raises(ValueError, match='파일을 읽을 수 없습니다'):
        mac_convert.main()
    assert not finder.conversions and not finder.revealed
    assert list(tmp_path.iterdir()) == [source] and source.read_bytes() == data


def test_recognizable_but_invalid_package_does_not_leave_output(tmp_path, finder):
    source = tmp_path / '불완전.docx'
    with ZipFile(source, 'w') as archive:
        archive.writestr('word/document.xml', f'<w:document xmlns:w="{W}"/>')
        archive.writestr('[Content_Types].xml', '<Types/>')
    finder.answers.extend((source, '새로 만들기'))
    with pytest.raises(ValueError, match='원본은 그대로입니다'):
        mac_convert.main()
    assert len(finder.conversions) == 1 and not finder.revealed
    assert list(tmp_path.iterdir()) == [source]


def test_unrelated_compound_file_does_not_start_conversion(tmp_path, finder):
    source = tmp_path / 'old-word.doc'
    hwp5_file(source, [('한글 원본', 0)], bullets=(), para_shapes=((0, 0),))
    before = source.read_bytes().replace(b'HWP Document File', b'OLD Document File')
    source.write_bytes(before)
    finder.answers.append(source)
    with pytest.raises(ValueError, match='파일을 읽을 수 없습니다'):
        mac_convert.main()
    assert not finder.conversions and not finder.revealed
    assert source.read_bytes() == before


def test_hwp5_edit_and_return_from_launcher(tmp_path, finder):
    source = tmp_path / '구형 양식.hwp'
    hwp5_file(source, [('한글 원본', 0)], bullets=(), para_shapes=((0, 0),))
    before = source.read_bytes()
    finder.answers.append(source)
    prepared = mac_convert.main()
    assert prepared.suffix == '.docx'
    assert '--roundtrip-anchors' not in finder.conversions[0]
    edited = Document(prepared)
    edited.add_paragraph('Word 편집 확인')
    edited.save(prepared)
    finder.answers.extend((prepared, '새로 만들기'))
    output = mac_convert.main()
    _assert_text(output, '한글 원본')
    _assert_text(output, 'Word 편집 확인')
    assert source.read_bytes() == before


def test_wrong_template_can_retry_without_publishing(tmp_path, finder):
    template = tmp_path / '원본.hwpx'
    template_hwpx(template)
    finder.answers.append(template)
    prepared = mac_convert.main()
    wrong = tmp_path / '다른 원본.hwpx'

    def edit(root):
        root.find('.//{*}t').text = '다른 원본'

    rewrite(template, wrong, edit, part=SECTION)
    before = {path: path.read_bytes() for path in (template, prepared, wrong)}
    finder.answers.extend((prepared, '원본 유지', wrong))
    with pytest.raises(ValueError, match='HWPX 원본이 서로 다릅니다'):
        mac_convert.main()
    assert set(tmp_path.iterdir()) == set(before)
    finder.answers.extend((prepared, '원본 유지', template))
    output = mac_convert.main()
    assert output.read_bytes() == before[template]
    assert all(path.read_bytes() == contents for path, contents in before.items())


def test_invalid_template_type_does_not_fall_back_to_new_document(tmp_path, finder):
    source = _word(tmp_path / '편집.docx')
    wrong = _word(tmp_path / '다른 Word.docx')
    finder.answers.extend((source, '원본 유지', wrong))
    with pytest.raises(ValueError, match='처음 변환한 HWPX 원본을 선택하세요'):
        mac_convert.main()
    assert not finder.conversions
    assert set(tmp_path.iterdir()) == {source, wrong}


def test_unanchored_document_can_explicitly_retry_new_mode(tmp_path, finder):
    source = _word(tmp_path / '새 문서.docx')
    template = tmp_path / '서식.hwpx'
    template_hwpx(template)
    finder.answers.extend((source, '원본 유지', template))
    with pytest.raises(ValueError, match='원본 연결 정보를 찾을 수 없습니다'):
        mac_convert.main()
    assert set(tmp_path.iterdir()) == {source, template}
    finder.answers.extend((source, '새로 만들기'))
    _assert_text(mac_convert.main(), '신청서 검증')


def test_tracked_changes_give_word_specific_recovery_message(tmp_path, finder):
    template = tmp_path / '원본.hwpx'
    template_hwpx(template)
    finder.answers.append(template)
    prepared = mac_convert.main()
    changed = tmp_path / '추적 변경.docx'

    def edit(root):
        paragraph = root.find('.//' + w('body') + '/' + w('p'))
        paragraph.append(ET.fromstring(f'<w:ins xmlns:w="{W}" w:id="7"><w:r><w:t>추적 변경</w:t></w:r></w:ins>'))

    rewrite(prepared, changed, edit, part=MAIN)
    finder.answers.extend((changed, '원본 유지', template))
    with pytest.raises(ValueError, match='변경 내용 추적을 수락하거나 거부'):
        mac_convert.main()
    assert set(tmp_path.iterdir()) == {template, prepared, changed}


def test_reveal_failure_still_reports_saved_output(tmp_path, finder):
    source = _word(tmp_path / '입력.docx')
    finder.reveal_fails = True
    finder.answers.extend((source, '새로 만들기'))
    output = mac_convert.main()
    assert finder.revealed == [output]
    assert str(output) in finder.dialogs[-1][-1]
    _assert_text(output, '신청서 검증')


def test_recovered_shape_warning_is_in_success_dialog(tmp_path, finder):
    source = _word(tmp_path / '원본.docx')
    edited = tmp_path / '도형.docx'

    def edit(root):
        paragraph = root.find('.//' + w('body') + '/' + w('p'))
        paragraph.append(ET.fromstring(f'''
            <w:r xmlns:w="{W}" xmlns:v="urn:schemas-microsoft-com:vml"><w:pict>
              <v:line from="0,0" to="40pt,0" strokeweight="1pt"/>
            </w:pict></w:r>'''))

    rewrite(source, edited, edit)
    finder.answers.extend((edited, '새로 만들기'))
    assert mac_convert.main().is_file()
    assert '고정된 그림' in finder.dialogs[-1][-1]


def test_osascript_error_containing_1280_is_not_cancellation(monkeypatch):
    def run(args, **options):
        return subprocess.CompletedProcess(args, 1, '', 'execution error: unexpected error (-1280)\n')

    monkeypatch.setattr(mac_convert.subprocess, 'run', run)
    with pytest.raises(RuntimeError, match='-1280'):
        mac_convert.dialog('return msg', 'sample')


def test_hwpx_launcher_publishes_without_hardlinks(tmp_path, finder, monkeypatch):
    import contextlib
    import errno
    import io
    import json

    from hwp_docx_ai import cli, filesystem

    # Probe the native exclusive rename on this volume. The normal test path
    # below forces the hard-link error in both CLI stages without mocking rename.
    staged = tmp_path / 'probe-stage'
    destination = tmp_path / 'probe-target'
    staged.touch()
    try:
        filesystem.rename_exclusive(staged, destination)
    except OSError as error:
        if not filesystem.unsupported_link(error):
            raise
        pytest.skip('This filesystem cannot install an exclusive rename')
    destination.unlink()

    def run_cli(source, kind, template, target):
        args = mac_convert._arguments(source, kind, template, target)
        stdout = io.StringIO()
        with contextlib.redirect_stdout(stdout):
            status = cli.main(list(map(str, args)))
        report = json.loads(stdout.getvalue())
        assert status == 0, report
        assert report['verification']['ok']
        return report

    def unavailable(*args):
        raise OSError(errno.ENOTSUP, 'hard links unavailable')

    source = _word(tmp_path / '원본.docx')
    before = source.read_bytes()
    existing = tmp_path / '원본_완성.hwpx'
    existing.write_bytes(b'previous output')
    monkeypatch.setattr(mac_convert, '_convert', run_cli)
    monkeypatch.setattr(filesystem.os, 'link', unavailable)
    finder.answers.extend((source, '새로 만들기'))
    result = mac_convert.main()
    assert result.name == '원본_완성_v2.hwpx'
    _assert_text(result, '신청서 검증')
    assert existing.read_bytes() == b'previous output'
    assert source.read_bytes() == before
    assert {p.name for p in tmp_path.iterdir()} == {source.name, existing.name, result.name}


def test_unsupported_destination_prompts_for_explicit_local_folder(tmp_path, finder, monkeypatch):
    import errno

    external = tmp_path / 'external'
    external.mkdir()
    local = tmp_path / 'local'
    local.mkdir()
    source = _word(external / '지원서.docx')
    before = source.read_bytes()
    existing = local / '지원서_완성.hwpx'
    existing.write_bytes(b'previous local result')
    original = mac_convert.publish_exclusive

    def unsupported(staged, target):
        if staged.is_relative_to(external):
            raise OSError(errno.ENOTSUP, 'exclusive publication unavailable')
        original(staged, target)

    monkeypatch.setattr(mac_convert, 'publish_exclusive', unsupported)
    finder.answers.extend((source, '새로 만들기', local))
    output = mac_convert.main()
    assert output == local / '지원서_완성_v2.hwpx'
    assert len(finder.conversions) == 1
    assert finder.revealed == [output]
    assert any('choose folder' in args[2] for args in finder.dialogs)
    assert str(output) in finder.dialogs[-1][-1]
    assert list(external.iterdir()) == [source] and source.read_bytes() == before
    assert existing.read_bytes() == b'previous local result'
    _assert_text(output, '신청서 검증')


def test_permission_error_does_not_offer_a_different_destination(tmp_path, finder, monkeypatch):
    import errno

    source = _word(tmp_path / '지원서.docx')
    before = source.read_bytes()

    def denied(*args):
        raise PermissionError(errno.EACCES, 'permission denied')

    monkeypatch.setattr(mac_convert, 'publish_exclusive', denied)
    finder.answers.extend((source, '새로 만들기'))
    with pytest.raises(PermissionError):
        mac_convert.main()
    assert not finder.conversions and not finder.revealed
    assert list(tmp_path.iterdir()) == [source] and source.read_bytes() == before


def test_unclosed_memo_range_fallback_has_specific_warning():
    warnings = [{'kind': 'degraded_word_feature', 'feature': 'comment_range_point'},
                {'kind': 'memo_range_not_closed'}]
    assert mac_convert.warning_messages(warnings) == ['범위 끝을 찾을 수 없는 메모를 시작 위치에 남겼습니다.']


def test_memo_warnings_distinguish_reply_done_and_display():
    reply = {'kind': 'degraded_word_feature', 'feature': 'comment_reply',
             'reason': 'MEMO_REPLY_THREAD_NOT_APPLIED', 'id': '1'}
    done = {'kind': 'degraded_word_feature', 'feature': 'comment_done_state',
            'reason': 'MEMO_DONE_STATE_NOT_APPLIED', 'id': '0'}
    display = {'code': 'NEW_OBJECT_DISPLAY_UNVERIFIED'}
    messages = mac_convert.warning_messages
    thread, = messages([reply])
    state, = messages([done])
    notice, = messages([display])
    assert '답글' in thread and '연결' in thread and '본문' not in thread
    assert '해결 상태' in state and '답글' not in state
    assert '표시' in notice and '한글' in notice and '답글' not in notice and '해결' not in notice
    assert messages([display, {'code': done['reason']}, {'code': reply['reason']},
                     display, done, reply]) == [thread, state, notice]
    unanchored = {'kind': 'degraded_word_feature', 'feature': 'comment', 'id': '1',
                  'detail': 'Missing comment body or invalid anchor range'}
    for warnings in ([unanchored], [reply, dict(unanchored, id='0')],
                     [reply, dict(unanchored, detail='Nested comment anchor')]):
        assert '답글 본문' not in ' '.join(messages(warnings))
    missing = messages([unanchored, reply, unanchored, reply])
    assert thread in missing
    assert sum('답글 본문' in line for line in missing) == 1
    independent = dict(unanchored, id='2')
    loss, = messages([independent])
    assert '메모' in loss and '저장되지 않았습니다' in loss and '답글' not in loss
    assert messages([reply, independent]) == [thread, loss]
    assert messages([independent, unanchored, reply, independent]) == [*missing, loss]
    assert loss not in messages([reply, dict(unanchored, detail='Nested comment anchor')])
    assert messages([]) == []


def test_memo_loss_visible_in_long_success_dialog(tmp_path, finder, monkeypatch):
    source = _word(tmp_path / 'input.docx')
    finder.answers.extend((source, '새로 만들기'))
    report = {'warnings': ['x' * 650, {'code': 'NEW_OBJECT_DISPLAY_UNVERIFIED'}],
              'issues': [{'code': 'MEMO_DONE_STATE_NOT_APPLIED'}, {'code': 'MEMO_REPLY_THREAD_NOT_APPLIED'}]}
    monkeypatch.setattr(mac_convert, '_convert_to_folder', lambda *args: (tmp_path / 'out.hwpx', report))
    mac_convert.main()
    summary = finder.dialogs[-1][-1].split('\n\n')[-1].split('\n세부 내용')[0]
    assert len(summary) <= 600
    assert '답글' in summary and '해결 상태' in summary and '표시' in summary
    assert 'MEMO_' not in summary and 'NEW_OBJECT_' not in summary
