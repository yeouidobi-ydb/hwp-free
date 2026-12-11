# hwp-free

한국의 공공·업무 문서는 아직 대부분 `.hwp`·`.hwpx`로 오갑니다. 한글 프로그램이 없으면 열기 어렵고, 다른 변환기를 거치면 병합 표와 표 안의 표가 깨지기 쉽습니다. AI 에이전트는 이 파일을 그대로 읽지 못하고, 텍스트만 뽑아 넣으면 병합 셀의 행·열 관계가 풀려 숫자가 엉뚱한 칸에 붙습니다. 체크박스(☐/☑)와 한컴 전용 특수기호는 네모 칸이나 빈 글자로 바뀝니다.

hwp-free는 한컴 HWP 5(`.hwp`)와 HWPX(`.hwpx`) 문서를 한글 프로그램 없이 편집 가능한 Word(`.docx`)로 변환합니다. 채워 넣은 DOCX를 다시 HWPX로 되돌릴 수 있고, AI 에이전트가 쪽 번호와 표 셀 단위로 내용을 읽도록 `ai-pack` / `read-page`를 제공합니다. 파이썬 CLI이며 AI 에이전트 스킬로도 쓸 수 있습니다.

공공기관 공고문, 신청서, 법정서식, 사업계획서 등 실제 한글 문서 145개(HWP·HWPX, 중복 제외)로 변환을 테스트했고, 이 중 양식 20개는 Word에서 채운 뒤 다시 한글 파일로 만드는 과정까지 확인했습니다. 개발과 테스트는 Windows에서 했고, macOS 지원은 추후 예정입니다.

<https://github.com/yeouidobi-ydb/hwp-free> · License: [BSL 1.1](LICENSE) (개인·교육·연구·내부 업무 무료, 2030-12-09에 Apache-2.0으로 전환)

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
- 현재 Windows 기준으로 개발·테스트했습니다. `ai-pack`과 `--pdf`는 Windows 전용이며, macOS 지원은 추후 예정입니다.

## 설치

```powershell
pip install -r requirements.txt
```

`requirements.txt`에는 검증에 쓴 버전을 최소 버전(`>=`)으로 적었습니다. pywin32는 `sys_platform == "win32"`에서만 설치됩니다.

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

주요 플래그 (`--help`로 전체 확인)

| 명령 | 플래그 |
|---|---|
| convert, batch | `-o/--output`, `-d/--outdir`, `--overwrite`, `--ai-pack [경로]`, `--pdf [경로]`, `--verify`, `--strict`, `--engine {auto,word,lo}`, `--dpi`, `--json`, (batch) `--recursive` |
| convert (HWPX 입력) | `--roundtrip-anchors` |
| ai-pack | `-o/--output` 또는 위치 인자, `--engine`, `--dpi`, `--overwrite`, `--verify`, `--json` |
| read-page | `--page`, `--pages N-M`, `--tables-only`, `--charts-only`, `--block`, `--start`, `--count`, `--series`, `--json` |
| verify | `--source`, `--json` |
| roundtrip | `--template`(필수), `-o/--output`(필수), `--verify`, `--allow-partial`, `--overwrite`, `--json` |
| docx-to-hwpx | `-o/--output`(필수), `--verify`, `--overwrite`, `--json`, 글씨체 `--match-source-font`(기본) / `--keep-docx-fonts` / `--target-font 글꼴` |
| verify-hwpx | `--source-docx`, `--json` |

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

#### Word에서 직접 편집한 파일 반영 (v3)

2단계에서 Word로 파일을 열어 자유롭게 고치고 저장해도 됩니다. Word가 저장하면서 스스로 바꾸는 문서 정보, 설정, 테마 같은 부분은 고친 내용으로 보지 않습니다.

| Word에서 한 일 | 원본 양식에 |
| --- | --- |
| 글자 쓰기·지우기·붙여넣기, 셀 안에서 Enter·Shift+Enter·탭, 체크박스 표시(Word 체크박스 포함) | 반영 |
| 굵게·기울임·밑줄·취소선·형광펜, 글자색·크기·글꼴, 정렬·문단 간격·들여쓰기·탭, 글머리표·번호, 하이퍼링크 | 반영 |
| 표 행 추가·삭제(세로로 합친 칸에 걸친 행 포함), 칸 추가·삭제, 칸 너비 바꾸기, 칸 합치기·나누기, 표 삭제, 새 표 | 반영 |
| 그림, 차트, 각주·미주, 메모, 글줄 안에 놓인 글상자 추가 | 반영 |
| 머리말·꼬리말 내용 수정, 쪽 나누기, 구역 나누기(원본이 한 구역일 때 한 번) | 반영 |
| 떠 있는 글상자·도형, 쪽 크기·여백 바꾸기 | 반영할 수 없어 멈춤 |

다음은 반영하지 않고 원본대로 두거나 안내만 합니다.

- 다시 읽었을 때 Word와 같은 값이 나오지 않는 서식, 스타일 바꾸기: 원본 서식을 유지하고 `formatting_not_applied`에 남깁니다.
- 차트 안의 엑셀 데이터, 메모의 '완료' 표시: 옮기지 않고 안내를 표시합니다.
- 합친 칸이 시작되는 행 지우기, 세로로 합친 칸 옆에 칸 추가: 반영할 수 없어 멈춥니다.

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

### 원본 한글 글씨체 복원

`convert`는 원본 본문과 표에서 한글 글자 수가 가장 많은 글씨체를 DOCX 안의 별도 파트(`customXml/hwpFreeSourceFonts.xml`)에 기록합니다. Word에서 보이는 본문과 서식은 그대로입니다.

이 DOCX를 Word에서 다른 글꼴로 편집해도 `docx-to-hwpx`로 되돌리면 원본 글씨체로 통일됩니다. 적용된 글씨체는 결과 JSON의 `source_font_restored.font`에 나옵니다.

```powershell
# 기본값: 원본 한글 글씨체로 통일 (--match-source-font와 같음)
python $cli docx-to-hwpx '.\edited.docx' -o '.\out.hwpx' --verify --json
# Word에서 지정한 글꼴 유지
python $cli docx-to-hwpx '.\edited.docx' -o '.\out.hwpx' --keep-docx-fonts --json
# 지정한 글씨체 하나로 통일
python $cli docx-to-hwpx '.\edited.docx' -o '.\out.hwpx' --target-font 'HY신명조' --json
```

세 옵션은 같이 쓸 수 없습니다. 글씨체 기록이 없는 일반 DOCX는 기본값에서 자체 글꼴을 유지하고, `source_font_restored.font`는 `null`입니다.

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
