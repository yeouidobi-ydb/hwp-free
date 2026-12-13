"""Finder entry point. Keep the conversion and validation policy in the CLI."""
import errno
import json
from pathlib import Path
import re
import subprocess
import sys
import tempfile
from zipfile import BadZipFile

from olefile import OleFileIO

from hwp_docx_ai.ai_pack import detect, publish
from hwp_docx_ai.cli import output_name
from hwp_docx_ai.filesystem import publish_exclusive


def dialog(script, message):
    source = 'on run argv\nset msg to item 1 of argv\n' + script + '\nend run'
    result = subprocess.run(['/usr/bin/osascript', '-e', source, '--', message],
                            capture_output=True, text=True)
    if result.returncode:
        if result.stderr.rstrip().endswith('(-128)'):
            raise SystemExit(0)
        raise RuntimeError(result.stderr)
    return result.stdout.removesuffix('\n')


def choose(prompt):
    return Path(dialog('return POSIX path of (choose file with prompt msg)', prompt))


def choose_folder(prompt):
    return Path(dialog('return POSIX path of (choose folder with prompt msg)', prompt))


class DetachedReplyRecoveryRequired(ValueError):
    """A Word save can look identical to deleting a detached reply."""


class ExclusiveOutputUnavailable(OSError):
    pass


def _exclusive_or_relocate(operation, *args):
    try:
        return operation(*args)
    except OSError as exc:
        if exc.errno in (errno.ENOTSUP, errno.EOPNOTSUPP, errno.ENOSYS):
            raise ExclusiveOutputUnavailable(str(exc)) from exc
        raise


def _file_kind(path):
    try:
        kind = detect(path)
        if kind == 'hwp5':
            with path.open('rb') as stream, OleFileIO(stream) as archive, archive.openstream('FileHeader') as header:
                if not header.read(32).startswith(b'HWP Document File'):
                    raise ValueError('Invalid HWP 5 signature')
        return kind
    except (OSError, BadZipFile, ValueError) as exc:
        if str(exc).startswith('HWPML 2.x'):
            raise ValueError('HWPML 파일은 한글에서 HWP 또는 HWPX로 다시 저장해 주세요.') from exc
        raise ValueError(f'{path.name}\n파일을 읽을 수 없습니다. 한글(.hwp, .hwpx) 또는 Word(.docx)에서 열리는 파일을 선택하세요.') from exc


def _target(source, kind, *, folder=None, reserved=()):
    document = kind == 'docx'
    extension, label = ('.hwpx', '_완성') if document else ('.docx', '_편집')
    name = source.with_suffix(extension).name
    return output_name((source.parent if folder is None else folder) / name,
                       reserved=reserved, stem_suffix=label)


def choose_options(kind, template):
    if kind == 'hwp5':
        return ()
    choices = [('--recalculate-sum', '표 합계식 복원·재계산')]
    if kind == 'docx':
        choices.extend([
            ('--advanced-equations', '수식을 편집 가능한 개체로 저장 (차수근·선 없는 분수 포함)'),
            ('--apply-picture-edits', '그림 자르기·정수 각도 회전·반전 적용'),
            ('--preserve-comment-threads', 'Word 메모 답글·해결 상태 보존'),
        ])
    if template is None:
        choices.append(('--preserve-linked-textboxes', 'Word 연결 글상자 두 개 복원' if kind == 'hwpx'
                        else 'Word 연결 글상자 두 개의 재출력 정보 저장'))
    if kind == 'hwpx':
        title = 'Word 편집본 만들기'
        note = '연결 글상자를 복원하면 원본 양식 편집용 위치 표시가 빠집니다. 이 경우 Word에서 편집한 뒤 원본 유지로 저장할 수 없습니다.'
    else:
        title = '원본 양식에 반영' if template else '새 HWPX 만들기'
        note = '메모를 보존하면 한글에서 보이지 않는 답글과 작성자 정보도 파일에 남을 수 있습니다.'
    note += '\n합계를 다시 계산하려면 매 변환 단계에서 합계 옵션을 선택하세요. 아무것도 선택하지 않으면 기본 설정을 사용합니다.'
    config = dict(title=title, note=note, labels=[label for _, label in choices])
    result = subprocess.run(['/usr/bin/osascript', '-l', 'JavaScript',
                             str(Path(__file__).with_name('mac_options.js')), json.dumps(config, ensure_ascii=False)],
                            capture_output=True, text=True)
    if result.returncode:
        raise RuntimeError(result.stderr)
    selected = json.loads(result.stdout)
    if selected is None:
        raise SystemExit(0)
    if not isinstance(selected, list) or len(selected) != len(choices) or any(type(x) is not bool for x in selected):
        raise ValueError('변환 옵션을 확인할 수 없어 저장하지 않았습니다.')
    return tuple(flag for (flag, _), enabled in zip(choices, selected) if enabled)


def _arguments(source, kind, template, target, options=()):
    if kind == 'docx':
        if template is None:
            args = ['docx-to-hwpx', source]
        elif _file_kind(template) == 'hwpx':
            args = ['roundtrip', source, '--template', template]
        else:
            raise ValueError('원본 양식을 유지하려면 처음 변환한 HWPX 원본을 선택하세요.')
    else:
        args = ['convert', source]
        if kind == 'hwpx' and '--preserve-linked-textboxes' not in options:
            args.append('--roundtrip-anchors')
    return [*args, *options, '-o', target, '--verify', '--json']


def plan(source, template=None):
    kind = _file_kind(source)
    target = _target(source, kind)
    return target, _arguments(source, kind, template, target)


def warning_messages(warnings):
    # Show these before the dialog's 600-character cutoff. New conversions
    # report memo losses as reasons, template restoration as warning codes.
    priority = {
        'INSERT_HISTORY_NOT_PRESERVED': 'Word의 삽입 내용을 반영했습니다. 삽입 이력과 작성자·시각은 저장되지 않습니다.',
        'DELETE_HISTORY_NOT_PRESERVED': 'Word에서 삭제 표시한 내용과 삭제 이력은 저장되지 않습니다.',
        'SUM_STATIC_ONLY': '일부 표의 계산식을 보존하지 못했습니다. 금액 수정은 원래 Word 파일에서 하고 합계를 확인하세요.',
        'SUM_BINDING_IGNORED': '합계식을 복원하지 못해 저장된 값만 남았습니다.',
        'SUM_NOT_RECALCULATED': '일부 합계를 다시 계산하지 못했습니다. 입력값과 결과를 확인하세요.',
        'DETACHED_REPLIES_RECOVERED': '원본에서 답글을 복원했습니다. 본문에 연결되지 않은 답글은 Word에서 다시 저장하면 사라질 수 있습니다.',
        'DETACHED_REPLY_RESAVE_RISK': '본문에 연결되지 않은 답글은 Word에서 다시 저장할 때 삭제될 수 있습니다. 원본을 보관하고 답글을 확인하세요.',
        'COMMENT_THREADS_IGNORED': 'Word 답글이나 해결 상태를 복원하지 못했습니다. 원본을 확인하세요.',
        'LINKED_TEXTBOXES_IGNORED': '글상자 연결을 복원하지 못해 일반 문구로 남겼습니다.',
        'LINKED_TEXTBOXES_UNSUPPORTED': '이 글상자 연결은 보존할 수 없습니다.',
        'TEXTBOX_LINK_NOT_APPLIED': 'Word 글상자 사이의 연결이 저장되지 않았습니다. 글의 순서와 배치를 확인하세요.',
        'IMAGE_TRANSFORM_NOT_APPLIED': 'Word 그림의 회전 또는 반전이 반영되지 않았습니다. 원본과 그림 방향을 비교하세요.',
        'ROW_HISTORY_NOT_PRESERVED': '표의 행 삽입과 삭제를 반영했습니다. Word의 행 변경 이력은 저장되지 않습니다.',
        'MOVE_HISTORY_NOT_PRESERVED': 'Word의 이동 이력은 저장되지 않습니다. 이동 후 내용을 기준으로 변환했습니다.',
        'CHECKBOX_AS_TEXT': 'Word 체크박스를 일반 문자로 옮겼습니다. 클릭해서 변경할 수 없으니 체크 표시를 확인하세요.',
        'HIDDEN_TEXT_MAY_BE_VISIBLE': 'Word에서 숨김 처리한 글자가 한글 문서에 보일 수 있습니다. 공유하기 전에 내용을 확인하세요.',
        'MEMO_REPLY_THREAD_NOT_APPLIED': 'Word 답글과 원래 메모의 연결은 저장되지 않았습니다.',
        'MEMO_DONE_STATE_NOT_APPLIED': 'Word 메모의 해결 상태는 저장되지 않았습니다.',
        'NEW_OBJECT_DISPLAY_UNVERIFIED': 'Word에서 추가한 개체가 한글에서 어떻게 표시되는지는 확인하지 못했습니다.',
    }
    explanations = {
        'SUM_RECALCULATED': '표의 합계를 다시 계산했습니다.',
        'COMMENT_THREADS_EMBEDDED': '답글 본문과 작성자 정보가 파일 안에 남을 수 있습니다.',
        'COMMENT_THREADS_RESTORED': 'Word 메모의 답글과 해결 상태를 복원했습니다.',
        'COMMENT_THREADS_UPDATED': 'Word 답글과 해결 상태를 보조 정보로 저장했습니다.',
        'LINKED_TEXTBOXES_EMBEDDED': '한글에서는 본문으로 표시하고 Word 재출력용 연결 정보를 저장했습니다.',
        'LINKED_TEXTBOXES_RESTORED': 'Word 연결 글상자를 복원했습니다. 위치와 글자 흐름을 확인하세요.',
        'EQUATION_LAYOUT_UNVERIFIED': '수식 상자 크기와 글자 배치를 확인하세요.',
        'PICTURE_CROP_ROUNDED': '그림 자르기 좌표를 한글 단위로 반올림했습니다.',
        'PICTURE_EDITS_DISPLAY_UNVERIFIED': '그림 편집 결과의 위치와 방향을 확인하세요.',
        'LAYOUT_CACHE_UNVERIFIED': '편집 후 줄바꿈과 페이지 배치를 확인하세요.',
        'CELL_PREFERRED_WIDTH_NOT_APPLIED': 'Word에서 표의 열 너비는 그대로여서 셀 너비 설정 변경은 반영되지 않았습니다.',
        'FORMATTING_CHANGE_NOT_APPLIED': '일부 Word 서식 변경이 반영되지 않았을 수 있습니다.',
        'LIST_FORMAT_NOT_APPLIED': '목록의 번호나 글머리표 변경이 반영되지 않았습니다.',
        'unsupported_word_object_skipped': '지원하지 않는 개체가 일부 빠졌습니다. 그림과 도형을 확인하세요.',
        'degraded_table_appearance': '표 테두리와 셀 배치가 달라질 수 있습니다.',
        'degraded_word_feature': '일부 Word 기능이 한글에서 다르게 표시될 수 있습니다.',
        'vml_shape_rasterized': '일부 도형은 고정된 그림으로 저장했습니다. 크기와 위치를 확인하세요.',
        'linear_equation_text': '일부 수식은 편집 가능한 일반 텍스트로 저장했습니다. 수식 표기를 확인하세요.',
        'linear_equation_text_limited': '일부 수식은 기호나 구조가 달라진 일반 텍스트로 저장했습니다. Word 원본과 대조해 주세요.',
        'dynamic_hyperlink': 'Word 필드로 구성된 링크 주소를 확인할 수 없어 링크를 저장하지 않았습니다. Word 원본을 확인하세요.',
        'hyperlink_metadata': '일부 링크는 주소와 표시 텍스트만 저장했습니다. 화면 설명과 열기 위치 등은 Word 원본에서 확인하세요.',
        'comment_range_split': '구역을 가로지르는 메모는 본문과 선택 범위를 유지하도록 구역별 메모로 나눴습니다.',
        'comment_range_point': '범위 끝을 찾을 수 없는 메모를 시작 위치에 남겼습니다.',
        'cached_sum': 'SUM 필드에 저장된 결과값을 텍스트로 옮겼습니다. 합계는 재계산하지 않았습니다.',
        'missing_sum': 'SUM 필드에서 옮길 결과값을 확인하지 못했습니다. 합계는 재계산하지 않았습니다.',
        'unknown_sum': 'SUM 필드의 합계는 재계산하지 않았습니다. Word 원본의 저장된 결과값과 대조하세요.',
    }
    codes = []
    replies, invalid_ranges = set(), set()
    for warning in warnings:
        if not isinstance(warning, dict):
            codes.append(str(warning))
            continue
        code = warning.get('code') or warning.get('kind') or str(warning)
        if warning.get('reason') in priority:
            code = warning['reason']
        if code == 'SUM_RECALCULATED' and warning.get('word_sum_preserved') is False:
            code = 'SUM_STATIC_ONLY'
        ident = warning.get('id')
        if code == 'MEMO_REPLY_THREAD_NOT_APPLIED' and ident not in (None, ''):
            replies.add(ident)
        if code == 'degraded_word_feature':
            feature = warning.get('feature')
            if (feature == 'comment' and ident not in (None, '')
                    and warning.get('detail') == 'Missing comment body or invalid anchor range'):
                invalid_ranges.add(ident)
                continue
            if feature == 'image_transform':
                code = 'IMAGE_TRANSFORM_NOT_APPLIED'
            elif feature in ('vml_shape_rasterized', 'hyperlink_metadata', 'dynamic_hyperlink', 'comment_range_split',
                           'comment_range_point', 'memo_range_not_closed'):
                code = feature
            elif warning.get('fallback') == 'linear_equation_text':
                code = 'linear_equation_text_limited' if warning.get('unsupported_constructs') else 'linear_equation_text'
            elif feature in ('field', 'field_without_result') and re.match(
                    r'\s*=\s*SUM\s*\(', warning.get('instruction') or '', re.I):
                cached = warning.get('has_cached_result')
                if feature == 'field_without_result' or cached is False:
                    code = 'missing_sum'
                else:
                    code = 'cached_sum' if cached is True else 'unknown_sum'
        codes.append('comment_range_point' if code == 'memo_range_not_closed' else code)
    if 'LINKED_TEXTBOXES_EMBEDDED' in codes:
        priority['TEXTBOX_LINK_NOT_APPLIED'] = '한글에서 글상자 간 자동 글 흐름은 지원하지 않습니다.'
    messages = [message for code, message in priority.items() if code in codes]
    if replies & invalid_ranges:
        messages.append('위치를 확인할 수 없는 답글 본문은 저장되지 않았습니다. Word 원본을 확인하세요.')
    if invalid_ranges - replies:
        messages.append('본문이나 위치를 확인할 수 없는 메모는 저장되지 않았습니다. Word 원본을 확인하세요.')
    messages.extend(explanations.get(code, code) for code in dict.fromkeys(codes) if code not in priority)
    return messages


def _conversion_error(report):
    hints = {
        'TEMPLATE_MISMATCH': '편집본과 HWPX 원본이 서로 다릅니다. 처음 Word로 변환한 HWPX 원본을 선택하세요.',
        'ANCHORS_LOST': '편집본에서 원본 연결 정보를 찾을 수 없습니다. 처음 변환한 DOCX에서 편집을 이어가거나 새로 만들기를 선택하세요.',
        'TRACKED_CHANGES_PRESENT': 'Word에서 변경 내용 추적을 수락하거나 거부한 뒤 DOCX를 다시 저장하세요.',
        'PARTIAL_APPLY_BLOCKED': '편집 내용 중 원본 양식에 반영할 수 없는 변경이 있습니다. 터미널에서 상세 내역을 확인하세요.',
    }
    code = report.get('error_code')
    reasons = {item.get('reason') for item in (report.get('unapplied') or []) if isinstance(item, dict)}
    if 'SUM_STATIC_EDIT_UNSAFE' in reasons:
        hints[code] = '고정된 합계가 있어 숫자 변경을 저장하지 않았습니다. 합계식이 있는 원래 Word 문서에서 수정하고 새로 만들기를 선택하세요.'
    elif 'SUM_BINDING_UNSAFE' in reasons:
        hints[code] = '합계식이나 표의 위치를 확인하지 못했습니다. 원본에서 편집본을 만들 때와 복원할 때 모두 표 합계식 복원·재계산을 선택하세요.'
    checks = report.get('verification', {}).get('checks', {})
    failed = [key for key, value in checks.items() if value is False]
    error = report.get('error')
    if isinstance(error, dict):
        error = error.get('message')
    reason = hints.get(code) or error or ', '.join(failed) or code
    return f'변환을 완료하지 못했습니다. 원본은 그대로입니다.\n{reason or "변환 과정에서 오류가 발생했습니다."}\n자세한 내용은 터미널을 확인하세요.'


def _convert(source, kind, template, staged, options=()):
    args = _arguments(source, kind, template, staged, options)
    print('변환 및 검증 중…', source.name, flush=True)
    result = subprocess.run([sys.executable, Path(__file__).with_name('hwp2docx.py'), *args],
                            capture_output=True, text=True)
    try:
        report = json.loads(result.stdout)
        if not isinstance(report, dict):
            raise ValueError('Expected conversion report')
    except ValueError as exc:
        print(result.stdout, result.stderr, file=sys.stderr)
        raise RuntimeError('변환 프로세스가 완료되지 않았습니다. 자세한 내용은 터미널을 확인하세요.') from exc
    if result.returncode or not staged.is_file() or report.get('published') is False:
        print(json.dumps(report, ensure_ascii=False, indent=2))
        if (template is not None and report.get('error_code') == 'DETACHED_REPLY_RECOVERY_REQUIRED'
                and report.get('published') is False and not staged.exists()):
            raise DetachedReplyRecoveryRequired('편집본에 원본의 답글이 없습니다.')
        raise ValueError(_conversion_error(report))
    return report


def _convert_to_folder(source, kind, template, folder, options=()):
    reserved = set()
    target = _target(source, kind, folder=folder, reserved=reserved)
    with tempfile.TemporaryDirectory(prefix='.hwp-word-', dir=folder) as scratch:
        scratch = Path(scratch)
        if target.suffix == '.hwpx':
            probe = scratch / 'probe-stage'
            published = scratch / 'probe-target'
            probe.touch()
            _exclusive_or_relocate(publish_exclusive, probe, published)
        staged = scratch / ('result' + target.suffix)
        report = _convert(source, kind, template, staged, **({"options": options} if options else {}))
        while True:
            try:
                if target.suffix == '.hwpx':
                    _exclusive_or_relocate(publish, staged, target, False)
                else:
                    publish(staged, target, False)
                return target, report
            except FileExistsError:
                reserved.add(target)
                target = _target(source, kind, folder=folder, reserved=reserved)


def main(*, interactive_options=False):
    source = choose('한글 원본(.hwpx 또는 .hwp)이나 Word에서 저장한 편집본(.docx)을 선택하세요.')
    template = None
    kind = _file_kind(source)
    if kind == 'docx':
        mode = dialog('return button returned of (display dialog msg buttons {"취소", "새로 만들기", "원본 유지"} default button "원본 유지" cancel button "취소")',
                      'Word에서 마지막으로 저장한 내용만 변환합니다. 저장하지 않은 변경이 있으면 취소하고 먼저 저장하세요.\n\nHWPX에서 시작했다면 원본 유지를 선택하세요. 구형 HWP 또는 일반 Word 문서는 새로 만들기를 선택하세요. 새로 만들면 서식이 달라질 수 있습니다.')
        if mode == '취소':
            return
        if mode == '원본 유지':
            template = choose('처음 Word로 변환할 때 사용한 HWPX 원본을 선택하세요.')
        elif mode != '새로 만들기':
            raise ValueError('변환 방식을 선택해 주세요.')
    options = choose_options(kind, template) if interactive_options else ()
    folder = source.parent
    while True:
        try:
            target, report = _convert_to_folder(source, kind, template, folder, options)
            break
        except DetachedReplyRecoveryRequired:
            flag = '--recover-detached-replies'
            if template is None or flag in options:
                raise
            choice = dialog(
                'return button returned of (display dialog msg buttons {"취소", "답글 복원"} default button "취소" cancel button "취소")',
                '편집본에서 본문에 연결되지 않은 답글이 사라졌습니다. Word에서 저장할 때 사라졌는지 직접 삭제했는지 구분할 수 없습니다.\n\n'
                '답글 복원을 선택하면 원본 HWPX에서 빠진 답글을 모두 가져옵니다. 직접 삭제했다면 취소하세요.')
            if choice != '답글 복원':
                return
            options = (*options, flag)
        except ExclusiveOutputUnavailable:
            folder = choose_folder('이 폴더에서는 기존 파일을 보호하며 HWPX를 저장할 수 없습니다. 결과를 저장할 다른 폴더를 선택하세요.')
    note = {'hwpx': 'Word에서 편집 후 DOCX로 저장하세요. 다시 실행해 편집본과 원본 HWPX를 선택하세요.',
            'hwp5': 'Word에서 편집 후 DOCX로 저장하세요. 다시 실행해 편집본과 새로 만들기를 선택하세요.',
            'docx': '한글에서 표, 그림, 줄바꿈과 페이지 배치를 확인하세요.'}[kind]
    if kind == 'hwpx' and '--preserve-linked-textboxes' in options:
        note = '연결 글상자 내보내기를 선택해 원본 양식용 위치 표시가 없습니다. 글상자 배치를 확인하세요.'
    warnings = [*(report.get('warnings') or []), *(report.get('issues') or [])]
    if warnings or report.get("formatting_not_applied"):
        print(json.dumps(warnings, ensure_ascii=False, indent=2))
        messages = warning_messages(warnings)
        if report.get('formatting_not_applied'):
            messages.append('미반영 서식이 있습니다. ' + str(report['formatting_not_applied']))
        note += '\n\n' + '\n'.join(messages)[:600] + '\n세부 내용은 터미널을 확인하세요.'
    show_path = folder != source.parent
    try:
        subprocess.run(['/usr/bin/open', '-R', target], check=True)
    except (OSError, subprocess.CalledProcessError) as exc:
        print(exc, file=sys.stderr)
        show_path = True
    if show_path:
        note += f'\n\n결과 파일 위치\n{target}'
    dialog('display dialog msg buttons {"확인"} default button 1', target.name + '\n' + note)
    return target


if __name__ == '__main__':
    try:
        main(interactive_options=True)
    except Exception as exc:
        print(exc, file=sys.stderr)
        dialog('display alert "한글 ↔ Word" message msg as critical', str(exc)[:900])
        sys.exit(1)
