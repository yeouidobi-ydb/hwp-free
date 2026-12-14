# hwp-free

[무료 웹 변환기 바로가기](https://hwpfree.com/)

문서는 브라우저에서 처리되며, Word에서 한글로 변환한 결과는 HWPX 형식입니다.

한국의 공공·업무 문서는 아직 대부분 `.hwp`·`.hwpx`로 오갑니다. 한글 프로그램이 없으면 열기 어렵고, 다른 변환기를 거치면 병합 표와 표 안의 표가 깨지기 쉽습니다. AI 에이전트는 이 파일을 그대로 읽지 못하고, 텍스트만 뽑아 넣으면 병합 셀의 행·열 관계가 풀려 숫자가 엉뚱한 칸에 붙습니다. 체크박스(☐/☑)와 한컴 전용 특수기호는 네모 칸이나 빈 글자로 바뀝니다.

hwp-free는 한컴 HWP 5(`.hwp`)와 HWPX(`.hwpx`) 문서를 한글 프로그램 없이 편집 가능한 Word(`.docx`)로 변환합니다. 채워 넣은 DOCX를 다시 HWPX로 되돌릴 수 있고, AI 에이전트가 쪽 번호와 표 셀 단위로 내용을 읽도록 `ai-pack` / `read-page`를 제공합니다. 파이썬 CLI이며 AI 에이전트 스킬로도 쓸 수 있습니다.

공공기관 공고문, 신청서, 법정서식, 사업계획서 등 실제 한글 문서 145개(HWP·HWPX, 중복 제외)로 변환을 테스트했고, 이 중 양식 20개는 Word에서 채운 뒤 다시 한글 파일로 만드는 과정까지 확인했습니다. macOS에서도 변환과 원본 양식 복원을 자동 테스트했습니다.

<https://github.com/yeouidobi-ydb/hwp-free> · License: [BSL 1.1](LICENSE) (개인·교육·연구·내부 업무 무료, 2030-12-09에 Apache-2.0으로 전환)

## macOS에서 직접 편집하기

이 저장소에 가상 환경이 없다면 프로젝트 폴더에서 다음 명령으로 한 번 설치합니다.

```sh
python3.12 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

1. Finder에서 **한글-Word.command**를 더블클릭하고 원본을 선택합니다. 같은 폴더에 `_편집.docx`가 생깁니다.
2. Word에서 편집하고 변경 내용 추적을 사용했다면 변경을 수락하거나 거부합니다. DOCX로 저장하고 원본 한글 파일도 보관하세요.
3. **한글-Word.command**를 다시 열어 저장한 DOCX를 선택합니다.
   - **원본 유지**를 선택하고 처음 사용한 HWPX를 지정하면 원본 양식에 편집 내용을 반영합니다. 서식 복원이 중요하면 처음부터 HWPX를 사용하세요.
   - 구형 HWP나 일반 DOCX는 **새로 만들기**를 선택합니다. 문서를 재구성하므로 표 테두리와 개체 배치가 달라질 수 있습니다.
4. 같은 폴더의 `_완성.hwpx`를 한글에서 열어 확인합니다. 동일한 이름의 파일이 있으면 번호가 붙습니다. 경고가 나오면 제출 전에 해당 부분을 확인하세요.

HWPX 또는 DOCX를 선택하면 변환 방식에 맞는 선택 창이 열립니다. 아무것도 선택하지 않으면 기존 기본값을 씁니다. 합계식을 유지하려면 새로 만들기, 편집본 만들기, 원본 유지 단계마다 **표 합계식 복원·재계산**을 선택하세요. Word에서 저장한 파일에는 고급 수식, 그림 편집, 메모 보존을 선택할 수 있습니다. 보존한 답글과 작성자 정보는 한글에서 보이지 않아도 파일에 남을 수 있습니다.

**Word 연결 글상자 두 개 복원**은 원본 양식 편집용 위치 표시와 같이 쓸 수 없습니다. 이 옵션을 선택해 내보낸 편집본은 원본 유지로 저장할 수 없습니다.

구형 HWP에서 새로 만들 경우, 일부 VML 선과 도형은 고정된 그림으로 저장됩니다. 글상자 텍스트는 본문으로 옮겨집니다. 수식은 편집 가능한 일반 텍스트로, SUM 필드는 Word에 저장된 결과값으로 옮깁니다. 지원 범위를 벗어난 개체는 변환 경고에 표시됩니다.

복원에 실패하면 편집한 DOCX와 원본을 유지합니다. 새로 만들기로 자동 전환하지 않습니다. 두 방식 모두 결과는 HWPX입니다.

## 기능

### 한글 → Word (`convert`, `batch`)

- `.hwp`(HWP 5)와 `.hwpx` 파일을 Word에서 편집할 수 있는 `.docx`로 바꿉니다. 폴더 단위 일괄 변환도 됩니다.
- 병합 셀과 표 안의 표, 각주·미주, 메모, 머리말·꼬리말, 이미지, 차트, 수식, 자동 번호·글머리표, 하이퍼링크, 다단을 Word에서 그대로 고칠 수 있는 형태로 옮깁니다. 삽입 개체(OLE)는 미리보기 그림으로 들어갑니다.
- 양식의 체크박스는 ☐/☑ 문자로, 한컴 전용 특수기호(PUA)는 표준 유니코드 문자로 바꿉니다.
- `--verify`를 주면 만든 DOCX를 원본과 다시 대조합니다. 텍스트, 표의 셀 위치, 이미지, 각주, 번호가 맞지 않으면 결과 파일을 내보내지 않습니다.

### AI가 읽을 수 있게 만들기 (`ai-pack`, `read-page`)

- `ai-pack`은 Word로 실제 인쇄한 결과를 기준으로 PDF, 쪽별 이미지, 구조화한 JSON, 검색용 SQLite 색인을 한 폴더에 만듭니다. Word가 필요하고, HWP·HWPX·DOCX를 입력으로 받습니다.
- `read-page`는 이 폴더에서 원하는 쪽, 표, 차트 수치를 꺼냅니다. 결과에 쪽 번호와 표 셀 위치가 붙어 있어 AI가 출처를 댈 수 있습니다.

### Word → 한글 (`roundtrip`, `docx-to-hwpx`, `verify-hwpx`)

- `roundtrip`: HWPX 양식을 DOCX로 바꿔 빈칸을 채운 뒤, 고친 내용만 원본 양식에 넣어 HWPX로 만듭니다. 손대지 않은 부분의 서식과 표 테두리는 원본 그대로입니다. v3부터는 실제 Word에서 편집하고 저장한 파일의 서식·표 구조·그림·각주·머리말 수정까지 반영합니다.
- `docx-to-hwpx`: 원본 양식이 없는 일반 Word 문서를 새 HWPX로 만듭니다.
- `verify-hwpx`: 만든 HWPX 파일의 구조가 올바른지 검사합니다.
- `verify-hwpx 결과.hwpx --source-docx 원본.docx --rendered-pdf 뷰어출력.pdf`로 해당 파일의 한컴 뷰어 전체 인쇄본도 검사할 수 있습니다. 용지 밖으로 그려진 선, 머리말·꼬리말 근처의 글자 겹침, 본문이 비어 보이는 쪽, 꼬리말의 숫자 분모와 PDF 쪽수 차이를 보고합니다. 의도적으로 비운 쪽이나 구역별 쪽번호도 의심 항목이 될 수 있습니다. PDF와 HWPX의 동일성은 자동 판별하지 않으므로 같은 파일에서 출력한 PDF를 지정하세요.
- 세 명령 모두 Word 프로그램 없이 동작합니다.

### 처리할 수 없는 파일

- 암호가 걸린 문서, 배포용으로 보호된 문서, 옛 HWPML 2.x 파일은 변환하지 않습니다. 암호 문서는 한글에서 암호를 풀고, HWPML 2.x 파일은 한글에서 HWPX로 다시 저장한 뒤 넣으세요.
- 악성 파일을 막기 위해 압축을 푼 크기(2GB), XML 중첩 깊이, 변환 시간(30분)에 상한이 있습니다. 일반 문서는 이 상한에 닿지 않습니다.

## 요구 사항

- Python 3.12 권장
- 변환(`convert`, `batch`)에는 Word가 필요 없습니다. pywin32는 Word 렌더링 모듈(`aiview/proto_aiview.py`)에서만 쓰지만, 변환 모듈이 PyMuPDF를 쓰므로 의존성은 모두 설치해야 합니다.
- Windows + Microsoft Word 데스크톱: `ai-pack`, `--pdf`, `--engine word`
- Windows PowerShell 5.1: Open XML SDK 스키마 검사(선택)
- `--engine lo`는 WSL의 LibreOffice를 호출합니다. 기본값 `auto`는 Windows에서 Word를 씁니다.
- `ai-pack`과 `--pdf`는 Windows 전용입니다.

## 설치

```powershell
pip install -r requirements.txt
```

`requirements.txt`에는 검증에 쓴 버전을 최소 버전(`>=`)으로 적었습니다. pywin32는 `sys_platform == "win32"`에서만 설치됩니다.

### Windows에서 변환과 검증 시험하기

프로젝트 폴더의 PowerShell에서 아래 명령을 실행합니다. 테스트는 한글과 공백이 있는 임시 경로에 합성 금액표를 만들고, Word 편집본과 HWPX를 왕복하면서 합계 900, 원본 해시, 기존 파일 보호를 확인합니다.

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-dev.txt
.\.venv\Scripts\python.exe -m pytest -q -s -rs tests/test_platform_workflow.py tests/test_bundled_runtime.py tests/test_verifier_sdk_skip.py
```

실행 결과의 `Host`에서 실제 운영체제를 확인하세요. Windows의 파일 이름 충돌 시험은 다른 운영체제에서 건너뜁니다. `Open XML SDK`에 `skipped`가 표시되면 스키마 검사는 실행되지 않았습니다. 앱 화면이나 인쇄 배치를 검사하려면 Word와 한글에서 따로 열어야 합니다.

### 선택: Open XML SDK 스키마 검사

1. NuGet 패키지 `DocumentFormat.OpenXml` 2.9.1(<https://www.nuget.org/packages/DocumentFormat.OpenXml/2.9.1>)을 내려받습니다. `.nupkg`는 zip 파일입니다.
2. `lib/net46/DocumentFormat.OpenXml.dll`을 `scripts/hwp_docx_ai/sdk/`에 복사합니다. Windows PowerShell 5.1이 .NET Framework 4.x에서 돌기 때문에 `net46` 빌드를 씁니다.
3. DLL이 없으면 이 검사는 건너뜁니다. `sdk/LICENSE.txt`는 SDK 라이선스 사본입니다.

### 선택: 로컬 런타임 폴더

`scripts/hwp_docx_ai/runtime/cp312-win-amd64/`가 있으면 자동으로 `sys.path`에 추가됩니다. 이 폴더는 `.gitignore`에 들어 있습니다.

```powershell
pip install --target scripts/hwp_docx_ai/runtime/cp312-win-amd64 -r requirements.txt
```

## 사용법

```powershell
$cli = '.\scripts\hwp2docx.py'

# 단일 변환 (첫 인자가 하위 명령이 아니면 convert로 처리)
python $cli convert '.\sample.hwp' -o '.\out\sample.docx' --verify --json
python $cli '.\report.hwpx' -d '.\out' --verify --json

# 폴더 일괄 변환 (.hwp, .hwpx)
python $cli batch '.\inputs' --recursive -d '.\out' --verify --json

# Word 인쇄본 PDF까지
python $cli '.\sample.hwp' -d '.\out' --pdf '.\out\sample.pdf' --engine word --verify --json

# AI pack 생성 (Word 필요)
python $cli ai-pack '.\sample.hwp' -o '.\pack' --engine word --dpi 150 --verify --json

# 페이지, 표, 차트 읽기
python $cli read-page '.\pack' --pages 1-3 --json
python $cli read-page '.\pack' --pages 2 --tables-only --json
python $cli read-page '.\pack' --charts-only --json
python $cli read-page '.\pack' --block <블록ID> --start 0 --count 12 --json

# 검증
python $cli verify '.\pack' --source '.\sample.hwp' --json
```

DOCX → HWPX 명령은 [아래](#worddocx--한글hwpx)에 있습니다.

변환·복원 시 원본을 가리키는 다른 이름도 확인합니다. 대소문자를 구분하지 않는 볼륨에서 `원본.hwpx`와 `원본.HWPX`처럼 같은 파일을 가리키면 `--overwrite`를 사용해도 원본은 보호됩니다. 배치에서 결과 이름이 겹치면 `_v2`, `_v3`를 붙여 별도 파일로 보관합니다.

덮어쓰기 없이 HWPX를 저장할 때는 검증을 마친 임시 파일을 한 번의 파일시스템 작업으로 게시합니다. 하드 링크를 지원하지 않는 볼륨에서는 macOS, Linux, Windows의 덮어쓰기 없는 이름 변경 기능을 사용합니다. 두 작업을 모두 지원하지 않는 볼륨에서는 macOS 런처가 다른 결과 폴더를 선택하도록 안내합니다. CLI에서는 로컬 저장소에 결과를 만든 뒤 옮겨 주세요.

주요 플래그 (`--help`로 전체 확인)

| 명령 | 플래그 |
|---|---|
| convert, batch | `-o/--output`, `-d/--outdir`, `--overwrite`, `--ai-pack [경로]`, `--pdf [경로]`, `--verify`, `--strict`, `--engine {auto,word,lo}`, `--dpi`, `--json`, (batch) `--recursive` |
| convert (HWPX 입력) | `--roundtrip-anchors`, `--recalculate-sum`, `--preserve-linked-textboxes` |
| ai-pack | `-o/--output` 또는 위치 인자, `--engine`, `--dpi`, `--overwrite`, `--verify`, `--json` |
| read-page | `--page`, `--pages N-M`, `--tables-only`, `--charts-only`, `--block`, `--start`, `--count`, `--series`, `--json` |
| verify | `--source`, `--recalculate-sum`, `--json` |
| roundtrip | `--recalculate-sum`, `--editable-equations`, `--advanced-equations`, `--preserve-comment-threads`, `--apply-picture-edits`, `--template`(필수), `-o/--output`(필수), `--verify`, `--allow-partial`, `--overwrite`, `--json` |
| docx-to-hwpx | `--recalculate-sum`, `--preserve-linked-textboxes`, `--apply-picture-edits`, `--editable-equations`, `--advanced-equations`, `--preserve-comment-threads`, `-o/--output`(필수), `--verify`, `--overwrite`, `--json`, 글씨체 `--match-source-font`(기본) / `--keep-docx-fonts` / `--target-font 글꼴` |
| verify-hwpx | `--rendered-pdf`, `--preserve-linked-textboxes`, `--recalculate-sum`, `--apply-picture-edits`, `--editable-equations`, `--advanced-equations`, `--source-docx`, `--json` |

기본 출력명이 이미 있으면 `_v2`, `_v3`처럼 번호가 붙습니다. `-o`로 지정한 파일을 교체하려면 `--overwrite`가 필요합니다. 검증에 실패하면 종료 코드 1을 내고 결과를 쓰지 않습니다.

### AI pack 산출물

| 파일 | 내용 |
|---|---|
| `manifest.json` | 출력에 쓴 프로그램, 실제 쪽수, DPI, 산출물 해시, PDF 쪽과 문서 내용을 맞춘 근거 |
| `document.pdf` | 실제 Word 인쇄 출력 (PNG의 기준) |
| `pages/page_NNN.png`, `overview_grid.png` | 쪽별 이미지, 전체 쪽을 한 장에 모은 미리보기 |
| `document.md` | 전체 텍스트(마크다운) |
| `document.json` | 문단, 자동 번호, 표 셀, 그림, 차트, 머리말·꼬리말·각주 원문, PDF상 글자 위치 |
| `read_index.sqlite` | 페이지·블록 조회 색인 |
| `conversion_report.json` | HWP/HWPX 변환 이슈와 원본 해시 |
| `source.docx` | DOCX 입력으로 만든 팩의 원본 바이트 |

읽기 규약은 [references/AI_VIEW_SCHEMA.md](references/AI_VIEW_SCHEMA.md), HWP 5 검증 범위는 [references/HWP5_SPEC_SUMMARY.md](references/HWP5_SPEC_SUMMARY.md)에 있습니다.

## Word(DOCX) → 한글(HWPX)

Word 프로그램 없이 동작합니다.

### 원본 양식에 채워 넣기 (`roundtrip`)

한글 양식을 한글 프로그램 대신 Word에서 작성하고, 다시 한글 파일로 만들 수 있습니다. 한글 양식(HWPX)을 Word 파일로 바꾸고, Word에서 직접 쓰거나 AI에게 채우게 한 뒤, 한글 파일로 되돌리는 순서입니다.

되돌릴 때는 한글 파일을 새로 만들지 않고, 원본 양식 파일에 채운 내용만 옮겨 넣습니다. 그래서 서식과 표 테두리가 원본 그대로 남습니다. 내용을 제자리에 넣을 수 있도록 Word로 바꿀 때 칸마다 원래 위치를 표시(Word 책갈피)해 둡니다.

```powershell
$cli = '.\scripts\hwp2docx.py'

# 1. 양식을 편집용 DOCX로 변환 (HWPX만 가능)
python $cli convert '.\template.hwpx' --roundtrip-anchors -o '.\edit.docx'

# 2. edit.docx를 Word나 AI로 채운다

# 3. 채운 내용을 원본 양식에 넣어 HWPX로 저장하고 검증
python $cli roundtrip '.\edit.docx' --template '.\template.hwpx' -o '.\out.hwpx' --verify
```

1단계에서 이 도구로 만든 DOCX만 쓸 수 있습니다. 한글의 'Word로 저장'이나 다른 변환기로 만든 DOCX에는 위치 표시가 없어 `ANCHORS_LOST`로 멈춥니다. 3단계의 `--template`에도 1단계에 넣은 것과 같은 HWPX 파일을 지정합니다. `.hwp` 양식은 한글에서 HWPX로 저장한 뒤 씁니다.

새 HWPX를 만들면 Word 변경 추적에서 삽입한 글은 포함하고 삭제한 글은 제외합니다. 삽입·삭제 이력과 작성자·시각은 보존되지 않으며 변환 결과에 경고가 표시됩니다. 원본 유지 방식에서는 먼저 변경을 수락하거나 거부해야 합니다.

#### Word에서 직접 편집한 파일 반영 (v3)

2단계에서 Word로 파일을 열어 자유롭게 고치고 저장해도 됩니다. Word가 저장하면서 스스로 바꾸는 문서 정보, 설정, 테마 같은 부분은 고친 내용으로 보지 않습니다.

| Word에서 한 일 | 원본 양식에 |
| --- | --- |
| 글자 쓰기·지우기·붙여넣기, 셀 안에서 Enter·Shift+Enter·탭, 체크박스 표시(Word 체크박스 포함) | 반영 |
| 굵게·기울임·밑줄·취소선·형광펜, 글자색·크기·글꼴, 정렬·문단 간격·들여쓰기·탭, 글머리표·번호, 하이퍼링크 | 반영 |
| 표 행 추가·삭제·순서 변경(아래 조건 참고), 칸 추가·삭제, 칸 너비 바꾸기, 칸 합치기·나누기, 표 삭제, 새 표 | 반영 |
| 그림, 차트, 각주·미주, 메모, 글줄 안에 놓인 글상자 추가 | 반영 |
| 머리말·꼬리말 내용 수정, 쪽 나누기, 구역 나누기(원본이 한 구역일 때 한 번) | 반영 |
| 떠 있는 글상자·도형, 쪽 크기·여백 바꾸기 | 반영할 수 없어 멈춤 |

기본 설정에서 다음 변경은 원본대로 두거나 안내만 합니다.

- 다시 읽었을 때 Word와 같은 값이 나오지 않는 서식, 스타일 바꾸기: 원본 서식을 유지하고 `formatting_not_applied`에 남깁니다.
- 차트 안의 엑셀 데이터, 메모의 '완료' 표시: 옮기지 않고 안내를 표시합니다.

새 본문 문단과 새 행·열의 일반 문단에는 이웃 문단의 쪽 나누기를 복사하지 않습니다. 새 문단에서 직접 지정한 ‘문단 앞에서 페이지 나누기’는 반영합니다. 단 나누기 때문에 표의 원래 칸을 식별할 수 없으면 열 삽입을 중단할 수 있습니다.

연결된 글상자 사이에서 글이 자동으로 넘어가는 기능은 양방향 변환에서 지원하지 않습니다. Word에서 새 HWPX를 만들면 글상자 문구가 본문으로 옮겨지고 상자나 연결이 사라질 수 있습니다. 기존 HWPX 양식을 사용하면 원래 글상자의 연결 참조가 양식에 남아도 Word에서는 별도 상자로 보일 수 있습니다.

Word 원본의 같은 본문 문단에 연결된 단순 사각형 상자 두 개가 있다면 `docx-to-hwpx`와 `convert` 양쪽에 `--preserve-linked-textboxes`를 지정할 수 있습니다. HWPX에는 일반 본문과 연결·배치 보조정보를 저장하고, 다시 Word에 내보낼 때 검증된 상자만 복원합니다. 표가 있는 문서나 여러 문단에 걸친 연결은 지원 범위에서 제외됩니다. 상자의 연결과 크기·위치를 복원하더라도 원래 도형 서식과 글자 배치는 달라질 수 있습니다. `--roundtrip-anchors`와 함께 사용할 수 없습니다.

Word에서 별도 문단처럼 보이는 본문과 글상자가 실제 양식의 한 문단에 속할 수 있습니다. 둘 사이에 새 문단을 넣을 위치가 불분명하면 기본 복원은 저장을 중단합니다. 이 경우 글상자가 있는 문단 전체의 앞이나 뒤에 추가하세요.

#### 수식·메모·그림 편집 옵션

아래 옵션은 필요한 것만 골라 함께 쓸 수 있습니다. 기존 양식의 수식과 메모 해결 상태를 Word에서 고친 경우 다음과 같이 복원합니다.

```powershell
python $cli roundtrip '.\edit.docx' --template '.\template.hwpx' -o '.\out.hwpx' --editable-equations --preserve-comment-threads --verify --json
```

- `docx-to-hwpx --editable-equations`는 지원하는 Word 분수, 첨자, 제곱근과 그 조합을 한글 수식 개체로 저장합니다. 구조를 보존하기 어려운 수식은 일반 텍스트로 옮기고 경고합니다. 원본과 대조할 때도 `verify-hwpx --source-docx 원본.docx --editable-equations`를 사용합니다.
- `--advanced-equations`는 `--editable-equations`를 포함하며, 차수가 보이는 3차근과 선 없는 분수처럼 구조를 되살릴 수 있는 수식도 편집 개체로 처리합니다. `docx-to-hwpx`, `roundtrip`, `verify-hwpx --source-docx 원본.docx`에서 같은 옵션을 사용하세요. 숨겨진 차수가 있는 근호나 빗금 분수는 새 파일에 표시 문구로 저장될 수 있습니다.
- `docx-to-hwpx --preserve-comment-threads`는 Word 답글 관계와 해결 상태를 HWPX 안의 부가 파일에 보관합니다. **한글 화면에 표시되지 않는 답글 본문과 작성자 정보도 파일에 남을 수 있습니다.** 공유 전에 확인하세요. 이 도구로 다시 Word에 내보낼 때 원래 메모와 범위를 확인하고 복원합니다. 보조 데이터가 바뀌거나 원문과 맞지 않으면 복원을 생략하고 경고합니다. 한글에서 답글 계층을 직접 편집하는 기능은 아닙니다.
- `roundtrip --editable-equations`는 같은 자리에 있는 기존 수식의 내용을 바꿉니다. 수식 상자 크기는 원본을 유지하므로 식이 길어지면 한글에서 잘리지 않는지 확인하세요. 수식을 옮기거나 추가·삭제하면 복원이 제한됩니다.
- `roundtrip --preserve-comment-threads`는 위 옵션으로 답글 정보를 보관한 양식에서 해결·해제와 기존 답글의 일반 텍스트 변경을 반영합니다. 기존 메모나 답글에 새 일반 텍스트 답글도 달 수 있습니다. 본문에 독립된 범위가 없는 답글만 추가·수정할 수 있습니다. 새 답글 수는 JSON 결과의 `changes.replies_added`에 표시됩니다. 여러 문단으로 된 메모에서는 마지막 문단을 기준으로 답글을 연결합니다. 앞쪽 문단에 새로 부여된 비참조 ID는 재출력 때 생략될 수 있습니다. 부모 메모나 작성자 변경은 지원하지 않습니다.
- `docx-to-hwpx --apply-picture-edits`는 지원하는 PNG·JPEG 그림의 자르기, 정수 각도 회전과 반전을 새 파일에 적용합니다. `verify-hwpx 결과.hwpx --source-docx 원본.docx --apply-picture-edits`로 그림별 설정도 대조합니다.
- `roundtrip --apply-picture-edits`는 원본과 같은 위치·크기·이미지로 확인되는 본문 그림에 한해 자르기, 정수 각도 회전, 좌우·상하 반전을 적용합니다. 자르기 좌표는 한글의 정수 단위로 반올림됩니다. 실제 배치는 한글과 Word에서 확인하세요.
- 문서에 인라인 그림이 하나 있고 표 셀의 유일한 문단이 그림과 그 뒤의 일반 문구로 구성되면 `roundtrip --apply-picture-edits`로 제품번호 같은 문구를 다시 편집할 수 있습니다. 그림 위치와 내용, 글자 서식, 다른 문단은 유지하세요. 문구와 그림 효과를 동시에 바꾸면 복원이 제한됩니다.

#### 표의 합계 다시 계산

원본 HWPX에 `=SUM(C?:E?)`처럼 같은 행을 더하는 계산식이 있으면 Word에는 결과가 숫자로 표시됩니다. 금액을 바꿀 때는 합계 칸을 직접 덮어쓰지 말고 입력 칸을 수정한 뒤 `roundtrip --recalculate-sum --verify --json`으로 복원하세요. 입력 범위와 원래 합계를 확인할 수 있는 정수 금액에 한해 수식을 보존하고 표시값과 내부 저장값을 함께 갱신합니다. 갱신 건수는 `HWPX_SUM_RECALCULATED`에서 확인합니다. 옵션 없이 입력값을 변경하거나 계산 결과를 검증할 수 없으면 `HWPX_SUM_EDIT_UNSAFE`로 저장을 중단할 수 있습니다.

Word가 마지막으로 저장한 합계가 오래된 경우 `docx-to-hwpx` 또는 `roundtrip`에 `--recalculate-sum`을 붙입니다. 일반 표에서 숫자만 담은 칸을 대상으로 `=SUM(ABOVE)`, `=SUM(LEFT)`, `=SUM(A1:B2)` 형식을 계산합니다. 한글에서는 고정된 숫자이므로 입력값을 고쳐도 즉시 갱신되지 않습니다. 기본 변환은 저장된 표시값을 사용합니다.

`--json` 결과에서 `SUM_RECALCULATED`와 `SUM_NOT_RECALCULATED`를 확인하세요. 병합으로 범위가 불확실하거나 합계가 다른 계산 결과를 참조하면 계산하지 않습니다. 양식 복원에서 실제로 합계를 다시 계산한 경우에는 입력값과 합계가 함께 반영되도록 부분 저장을 제한합니다. 새로 만든 HWPX를 원문과 대조할 때는 `verify-hwpx 결과.hwpx --source-docx 원본.docx --recalculate-sum`을 사용합니다.

한 구역의 일반 본문 표 여러 개에 합계식을 보존할 수 있습니다. 각 표는 숫자와 지원되는 합계식으로 구성하며, 첫 열 전체에는 인건비·재료비·합계 같은 항목명을 넣어도 됩니다. 각 칸은 한 문단이어야 합니다. `SUM_STATIC_ONLY`는 다시 사용할 합계식 없이 표시값만 남는다는 의미입니다. `SUM_NOT_RECALCULATED`가 함께 있으면 기존 표시값도 오래됐을 수 있습니다. 이 표시가 있는 양식에서 표의 숫자를 변경하면 이전 합계가 남지 않도록 원본 유지 저장을 차단합니다. 처음 계산한 Word 파일에서 금액을 바꿔 다시 변환하세요. 이전 버전이 만든 파일에서 합계식과 표식이 모두 사라졌다면 정적 숫자와 구분할 수 없습니다. `SUM_RECALCULATED` 항목의 `word_sum_preserved`가 `true`이면 다음 편집에서도 합계식을 사용할 수 있습니다. 아래 세 단계에 모두 `--recalculate-sum`을 지정합니다.

```powershell
python $cli docx-to-hwpx '.\source.docx' -o '.\base.hwpx' --recalculate-sum --verify --json
python $cli convert '.\base.hwpx' -o '.\edit.docx' --roundtrip-anchors --recalculate-sum --verify
# Word에서 edit.docx의 입력값을 수정하고 저장합니다.
python $cli roundtrip '.\edit.docx' --template '.\base.hwpx' -o '.\result.hwpx' --recalculate-sum --verify
```

Word 편집본을 만든 직후 `verify 편집.docx --source 원본.hwpx --recalculate-sum`으로 합계 필드가 사라지거나 범위가 달라졌는지 검사합니다. 연결 글상자 보존은 `verify-hwpx 결과.hwpx --source-docx 원본.docx --preserve-linked-textboxes`로 확인할 수 있습니다.

#### 병합 표와 행 순서 편집

| 편집 | 원본 양식에 반영되는 조건 |
| --- | --- |
| 세로 병합이 시작되는 행 삭제 | 원래 병합 영역에서 남은 첫 행이 내용을 이어받고 다른 칸의 위치 표시로 행을 식별할 수 있으면 여러 행을 삭제할 수 있습니다. 원래 병합 칸의 책갈피가 남아 있으면 글자도 함께 고칠 수 있습니다. |
| 병합 표의 열 추가·삭제 | 모든 행에서 같은 열을 편집합니다. 가로로 합친 칸을 통과하는 열 하나를 넣거나 빼면 병합 폭도 조정됩니다. 새 열을 세로로 합칠 때는 칸 너비가 열 격자와 일치하고 각 행의 높이를 확인할 수 있어야 합니다. |
| 행 순서 변경 | 각 행의 위치 표시(책갈피)를 유지해 행 전체를 옮깁니다. 열을 추가하거나 삭제하면서 순서를 바꿀 수 있습니다. 세로 병합의 일부를 옮길 때는 원래 내용이 한 번만 남고 분리된 칸과 남은 병합의 경계가 명확해야 합니다. |

수식이 있는 행 옆에 일반 행을 추가해도 원래 수식은 원래 칸에만 남습니다. 문서에 그림이 든 한 칸짜리 표 하나만 있을 때는 원래 행을 그대로 두고 `roundtrip --apply-picture-edits`를 사용하면 일반 행 하나를 추가할 수 있습니다. 단 나누기가 있는 셀 옆에 열을 넣을 때는 다른 행에서도 삽입 위치가 확인되어야 합니다. 원본 행이나 열을 식별할 수 없으면 저장을 중단할 수 있습니다.

기존 체크박스 옆에 일반 글자로 `☐ X`나 `☑ X`를 입력하면 새 문단과 새 행에는 표시 문자만 저장합니다. 기존 체크박스의 이름과 상태는 유지합니다. 새 행에서 이웃 체크박스의 표시 문구까지 바꾸거나 비인쇄 체크박스가 섞이면 복원이 제한될 수 있습니다.

이웃에 복사할 일반 행이 있으면 새 행에 글줄 안의 PNG·JPEG 그림이나 한 단계의 텍스트 표를 넣을 수 있습니다. 새 행의 단색 음영과 테두리도 반영합니다. 병합된 한 칸의 여러 부분에 서로 충돌하는 서식을 지정하거나 패턴 채우기를 사용하면 복원이 제한됩니다.

예를 들어 첫 열의 ‘인건비’가 세 행에 걸쳐 있다면 첫 행을 삭제한 뒤 남은 두 행의 첫 열에 ‘인건비’가 유지되는지 확인하세요. 병합 내용이 사라지거나 행의 대응을 확인할 수 없으면 기본 복원은 저장을 중단합니다.

새로 넣은 그림·각주·메모 등은 한글 프로그램에서 열어 표시를 확인하세요. 결과에 `NEW_OBJECT_DISPLAY_UNVERIFIED`나 `LAYOUT_CACHE_UNVERIFIED` 안내가 붙으면 쪽 배치가 달라졌을 수 있다는 뜻입니다.

**멈추는 경우**

- 원본에 옮길 수 없는 수정이 있으면 `PARTIAL_APPLY_BLOCKED`로 멈추고, 항목마다 이유(`reason`), 위치(`where`), 글 일부(`excerpt`), 고치는 방법(`guidance`)을 알려 줍니다. 옮길 수 있는 수정만 반영하려면 `--allow-partial`을 줍니다. 이때 빠진 항목은 `unapplied`에 남습니다.
- 기존 방식으로 옮길 수 없는 수정은 내용을 비교하는 방식(결과의 `path`가 `aligned`)으로 다시 시도합니다. 이때는 저장하기 전에 결과 파일을 다시 읽어 Word 문서의 글과 대조합니다. 글이 하나라도 빠지거나 자리가 바뀌면 저장하지 않고 `TEXT_NOT_CONSERVED`로 멈춥니다.
- Word의 변경 내용 추적 기록이 남아 있으면(`TRACKED_CHANGES_PRESENT`) 멈춥니다. 변경 내용을 모두 수락한 뒤 다시 넣으세요.
- 편집하다 위치 표시가 지워지면(`ANCHORS_LOST`) 어디에 넣을지 알 수 없어 멈춥니다.

**AI로 채울 때**

문단을 통째로 지우고 다시 쓰면 위치 표시도 함께 지워집니다. 있는 글자만 그 자리에서 고치게 하세요. AI 에이전트용 세부 규칙은 [SKILL.md](SKILL.md)에 있습니다.

### 일반 DOCX를 새 HWPX로 변환 (`docx-to-hwpx`)

원본 양식이 없는 Word 문서를 새 HWPX로 만듭니다.

```powershell
python $cli docx-to-hwpx '.\input.docx' -o '.\out.hwpx' --verify
```

장평·자간, 한글·원문자 번호(`가나다`, `①②③`), Wingdings·Symbol 글머리표를 HWPX 속성으로 옮깁니다. 무늬 음영(`pct*`)은 비슷한 단색으로 바꾸고, 텍스트상자 같은 Word 전용 객체는 텍스트만 남기거나 생략하며 그 내역을 `warnings`에 남깁니다. 이중선 굵기는 단순화될 수 있어서, 기존 양식을 그대로 살려야 하면 `roundtrip`을 쓰는 편이 낫습니다.

### 한글 글꼴 옵션

`convert`로 새로 만든 DOCX에는 원본 한글의 스타일별 글꼴과 Word 변환 당시 각 언어 슬롯의 글꼴 값이 별도 파트(`customXml/hwpFreeSourceFonts.xml`)에 기록됩니다. 기본 `docx-to-hwpx` 변환은 해당 기록이 있는 문서에서 현재 Word 글꼴과 처음 변환했을 때의 Word 글꼴을 대조합니다. 값이 같을 때만 그 언어 슬롯을 원본 글꼴로 되돌리고, Word에서 편집한 글꼴은 유지합니다. 메타데이터가 없거나 이전 형식의 DOCX이면 Word의 현재 글꼴을 유지합니다.

```powershell
# 기본값: 스타일별로 변경되지 않은 언어 슬롯만 원본 글꼴로 복원
python $cli docx-to-hwpx '.\edited.docx' -o '.\out.hwpx' --verify --json
# 이전 동작: 원본 대표 글꼴 하나로 통일
python $cli docx-to-hwpx '.\edited.docx' -o '.\out.hwpx' --match-source-font --json
# Word에서 지정한 글꼴 유지
python $cli docx-to-hwpx '.\edited.docx' -o '.\out.hwpx' --keep-docx-fonts --json
# 지정한 글꼴 하나로 통일
python $cli docx-to-hwpx '.\edited.docx' -o '.\out.hwpx' --target-font 'HY신명조' --json
```

`--match-source-font`, `--keep-docx-fonts`, `--target-font`은 서로 함께 쓸 수 없습니다. `keep`과 `target`의 동작은 그대로입니다. 결과 JSON의 `source_font_restored.mode`는 선택 복원(`selective`), Word 글꼴 유지(`word`), 한 글꼴로 통일(`uniform`) 중 적용 모드를 나타내고, `font`는 통일 모드에서 적용한 글꼴(기본/선택 복원은 `null`), `source_font`는 DOCX 메타데이터의 원본 대표 글꼴(없으면 `null`)입니다.

### `verify-hwpx`

```powershell
python $cli verify-hwpx '.\out.hwpx' --json
python $cli verify-hwpx '.\out.hwpx' --source-docx '.\input.docx' --json
```

HWPX 패키지를 따로 검사합니다. mimetype 순서와 저장 방식, container·manifest, XML 적합성, 글꼴·테두리·스타일 참조와 개수, 표 격자와 병합 셀, 첨부 데이터(BinData) 목록 일치, CRC, 암호화 여부를 보고, `--source-docx`를 주면 원본 DOCX 텍스트와도 대조합니다. `docx-to-hwpx`와 `roundtrip`의 `--verify`도 같은 검사를 거칩니다. 한글 프로그램에서의 화면 배치까지 보증하지는 않습니다.

## 테스트

```powershell
pip install -r requirements-dev.txt
python -B -m unittest discover -s tests
```

단위 테스트는 테스트 코드가 직접 만든 문서만 써서 외부 파일과 Word가 필요 없습니다. Open XML SDK DLL이 없으면 해당 검사는 건너뜁니다.

개발 중에는 아래 유형의 실제 문서 145개로 HWP 5.x와 HWPX 양쪽에서 변환과 `--verify`를 반복했습니다. 이 문서들은 저장소에 없습니다.

| 문서 유형 | 주로 본 요소 |
|---|---|
| 공공기관 사업공고문 | 여러 쪽에 걸친 표, 자동 번호·글머리표, 각주, 특수기호 |
| 지원서·신청서 | 복잡한 병합 표, 체크박스, 서명·날인란, 한 쪽 양식의 쪽 나눔 |
| 별지 법정서식 | 칸 너비와 높이가 고정된 서식 표, 확인란, 중첩 표 |
| 사업계획서 | 긴 본문, 차트, 수식, 그림, 머리말·꼬리말 |

## 스킬로 설치

스킬 이름은 `hwp-to-docx`입니다. Claude Code에서는 저장소를 이 이름의 스킬 폴더로 clone 하면 `SKILL.md`를 스킬 정의로 읽습니다.

```powershell
git clone https://github.com/yeouidobi-ydb/hwp-free "$env:USERPROFILE\.claude\skills\hwp-to-docx"
pip install -r "$env:USERPROFILE\.claude\skills\hwp-to-docx\requirements.txt"
```

다른 에이전트는 각자의 스킬 폴더에 두고 `scripts/hwp2docx.py` 경로를 지정하면 됩니다.

## 한계

- 암호·배포 보호·DRM이 걸린 HWP는 처리하지 않습니다.
- 한컴 전용 글꼴이 없으면 Word가 글꼴을 대체하면서 줄바꿈과 페이지 번호가 달라집니다. 긴 문서에서는 몇 퍼센트 차이가 날 수 있으니, 인용할 때는 출력에 쓴 프로그램과 실제 쪽 번호를 함께 적으세요.
- 스캔 그림 속 숫자는 구조화 텍스트에 없으므로 이미지를 확대해 읽어야 합니다.
- `--verify`는 파일 구조와 원본 내용이 맞는지를 검사합니다. 통과해도 Word에서의 쪽 나눔과 배치가 원본 한글과 같다는 뜻은 아닙니다.

## License

`hwp-free`는 [Business Source License 1.1](LICENSE)(BSL 1.1)로 배포합니다. 오픈소스 라이선스가 아니며, 아래 조건이 적용됩니다.

| 항목 | 내용 |
|---|---|
| Licensor | yeouidobi-ydb |
| 무료 사용 | 개인, 교육, 연구, 회사·기관 내부 업무(운영 환경 포함) |
| 제한 | 이 소프트웨어나 실질적으로 유사한 파생물을 제3자에게 유료 호스팅 서비스, 상용 SaaS, 유료 API로 제공하려면 별도 상용 라이선스 필요 |
| Change Date | 2030-12-09 |
| Change License | Apache License, Version 2.0 (Change Date부터 해당 버전에 적용) |

상용 라이선스 문의는 [Issues](https://github.com/yeouidobi-ydb/hwp-free/issues)로 남겨 주세요.

### Third-party notices

- `scripts/hwp_docx_ai/sdk/LICENSE.txt`: Microsoft Open XML SDK(MIT). SDK DLL 자체는 저장소에 포함되지 않습니다.
- `scripts/hwp_docx_ai/pua_map.py`: Unicode 데이터 파일 저작권·허가 고지를 파일 안에 그대로 유지합니다.
