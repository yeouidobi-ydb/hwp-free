# hwp-free

**한글 문서를 한글 프로그램 없이 Word로 열고, AI가 읽게 한다.**

<https://github.com/yeouidobi-ydb/hwp-free> · License: [BSL 1.1](LICENSE) (개인·교육·연구·내부 업무 무료, 2030-12-09에 Apache-2.0으로 전환)

한국의 실무·행정 문서는 지금도 대부분 `.hwp`·`.hwpx`로 오갑니다. 그런데 이 형식은 한컴 고유 포맷이라 Word나 외부 도구와 잘 맞지 않고, LLM·AI 에이전트는 파일을 열어도 내용을 그대로 읽지 못합니다. 억지로 텍스트만 뽑으면 병합 셀의 행·열 관계가 풀려 숫자가 엉뚱한 칸에 붙고, 체크박스(☐/☑)와 한컴 전용 특수기호는 네모 칸이나 빈 글자로 바뀝니다.

`hwp-free`는 이 문제를 풉니다. 한컴 HWP 5(`.hwp`)와 HWPX(`.hwpx`) 문서를 편집 가능한 Word 문서(`.docx`)로 바꾸고, 바꾼 결과가 원본과 맞는지 스스로 검증합니다. AI 에이전트에게는 쪽 번호와 표 셀 단위의 근거가 붙은 읽기 경로(`ai-pack` / `read-page`)를 제공합니다. 파이썬 도구이자 AI 에이전트 스킬로 동작합니다.

> **실무 문서로 검증했습니다.** 손으로 만든 테스트 샘플이 아니라 공공기관 사업공고문, 지원서·신청서, 별지 법정서식, 사업계획서처럼 실무에서 변환이 가장 어려운 문서 유형을 기준으로 HWP 5.x와 HWPX 양쪽을 검증했습니다. 자세한 내용은 [실전 검증](#실전-검증)을 참고하세요.

## 왜 hwp-free인가

한글 파일을 받으면 늘 같은 문제가 반복됩니다.

| 늘 겪던 불편 | hwp-free가 하는 일 |
|---|---|
| 한글 프로그램이 없으면 열 수조차 없다. 맥 사용자나 외부 협업 상대에게 보내면 "파일이 안 열려요"가 돌아온다. | 변환은 순수 파이썬으로 동작하고 한글 프로그램이 필요 없습니다. 결과물은 표준 `.docx`라서 Word가 있는 곳이면 어디서나 열고 고칠 수 있습니다. |
| 다른 변환기를 거치면 병합 표가 깨지고, 표 안의 표가 사라지고, 각주와 메모가 본문에 뒤섞인다. | 가로·세로 병합 셀과 중첩 표를 논리 좌표 그대로 옮기고, 각주·미주는 Word 각주로, 메모는 Word 메모(comment)로 분리해 보존합니다. |
| 체크박스와 한컴 전용 특수기호(PUA)는 네모 칸(□)으로 바뀌고, 차트와 수식은 그림으로 굳거나 빠진다. | 양식의 체크박스는 ☐/☑ 문자로, 사용자 정의 영역(PUA) 기호는 표준 유니코드로 바꾸고, 차트는 Word 차트로, 수식은 Word 수식(OMML)으로 변환해 계속 편집할 수 있게 합니다. 자동 번호와 글머리표도 Word 번호 매기기로 옮깁니다. |
| AI에게 한글 파일을 주면 표의 숫자를 엉뚱한 행에 붙이거나, 몇 쪽에 있는 내용인지 근거를 대지 못한다. | `ai-pack`이 실제 Word 인쇄본(PDF·페이지 PNG)과 구조화 데이터(JSON·SQLite 색인)를 함께 만들고, `read-page`로 쪽 번호·표 셀·차트 원본 수치를 근거와 함께 조회할 수 있습니다. |
| 변환이 제대로 됐는지 사람이 한 장씩 넘겨 보며 확인해야 한다. | `--verify`가 원본을 다시 읽어 텍스트·표 좌표·이미지·각주·번호를 대조하고 DOCX 구조와 해시를 검사합니다. 실패하면 결과를 내보내지 않습니다. |
| 암호가 걸렸거나 배포용으로 보호된 문서, 옛 HWPML 파일을 넣으면 깨진 결과물이 조용히 만들어진다. | 암호화·배포용 보호 HWP/HWPX와 HWPML 2.x 단일 XML 파일은 변환 전에 감지해 명확한 메시지와 함께 중단합니다. 압축 해제 크기, XML 깊이, 처리 시간에도 상한을 둡니다. |

*English: hwp-free converts Hancom HWP 5 / HWPX documents into editable Word DOCX without the Hangul word processor, preserving merged and nested tables, footnotes, comments, Hancom private-use symbols, charts, equations and numbering. It verifies every conversion against the source, and its `ai-pack` / `read-page` workflow gives AI agents page-grounded access to the Word-rendered output (PDF, page images, structured JSON and a SQLite index).*

## v2 양방향 워크플로

v1은 한글 문서를 Word로 가져오는 한 방향이었습니다. v2는 반대 방향, 곧 채워 넣은 Word 문서를 HWPX로 되돌리는 경로를 추가합니다. 이 경로에는 Word 프로그램이 필요 없습니다.

### 지원서·신청서 작성 라운드트립 (Mode B)

HWPX 양식 → Word(DOCX) 변환 → Word 또는 AI로 빈칸·체크박스·표 행·서명란 작성 → 원본 양식과 테두리 그대로 HWPX 역변환

```powershell
$cli = '.\scripts\hwp2docx.py'

# 1. 양식을 앵커가 심어진 편집용 DOCX로 변환 (HWPX 입력만 지원)
python $cli convert '.\template.hwpx' --roundtrip-anchors -o '.\edit.docx'

# 2. edit.docx를 Word 또는 AI로 채운다 (아래 편집 규칙 참고)

# 3. 원본 HWPX를 템플릿으로 삼아 역변환하고 무결성 검증
python $cli roundtrip '.\edit.docx' --template '.\template.hwpx' -o '.\out.hwpx' --verify
```

- 반영하는 변경은 텍스트 채우기, 체크박스(☐/☑) 선택, 표 행 추가와 안전한 행 삭제, 문단 추가입니다. 서명란은 텍스트로 채웁니다.
- 새 문서를 처음부터 쓰지 않고 원본 HWPX 패키지를 템플릿으로 사용하므로 원본의 서식과 표 테두리 구조가 그대로 유지됩니다. 변경하지 않은 문서는 원본과 바이트 단위로 같게 나옵니다.
- 안전하게 반영할 수 없는 구조 변경이 있으면 조용히 넘기지 않고 `PARTIAL_APPLY_BLOCKED`로 중단하며 원인을 보고합니다. 반영 가능한 변경만 적용하려면 `--allow-partial`을 명시합니다.
- 추적 변경이 남아 있으면(`TRACKED_CHANGES_PRESENT`), 편집 중 앵커가 사라지면(`ANCHORS_LOST`) 역변환을 거부합니다.
- 템플릿은 HWPX여야 합니다. `.hwp` 양식은 한글에서 HWPX로 저장한 뒤 사용합니다.
- **AI·사람 편집 규칙**: 문단을 지우고 다시 만들지 말고 기존 run의 텍스트를 제자리에서 수정하세요. 앵커 역할을 하는 `w:bookmarkStart`/`w:bookmarkEnd`는 삭제·이동·복제하지 마세요.

### 범용 DOCX → HWPX 변환 (Mode A)

원본 양식이 없는 Word 문서를 새 HWPX로 변환합니다.

```powershell
python $cli docx-to-hwpx '.\input.docx' -o '.\out.hwpx' --verify
```

Mode A는 장평·자간, 한글·원문자 번호(`가나다`, `①②③`), Wingdings·Symbol 글머리표를 HWPX 속성으로 옮깁니다. 무늬 음영(`pct*`)은 단색으로 근사하고, 텍스트상자 같은 Word 전용 객체는 텍스트만 남기거나 생략하며 그 내역을 `warnings`에 기록합니다.

**Mode A 범용 변환에서는 이중선 굵기가 단순화될 수 있으므로, 기존 양식 보존이 중요할 때는 Mode B 라운드트립 사용 권장.**

### 원본 한글 글씨체 자동 기억·복원 (v2.2)

`convert`로 HWP/HWPX를 DOCX로 바꿀 때, 원본 본문과 표에서 한글 글자 수가 가장 많은 글씨체를 대표 글씨체로 정해 DOCX 안의 별도 파트(`customXml/hwpFreeSourceFonts.xml`)에 기록합니다. Word에서 보이는 본문과 서식은 바뀌지 않습니다.

이 DOCX를 Word에서 맑은 고딕, Calibri 등 어떤 글꼴로 편집하더라도 `docx-to-hwpx`로 되돌리면 글씨체가 원본 한글 글씨체로 자동 통일됩니다. 적용된 글씨체는 결과 JSON의 `source_font_restored.font`에서 확인합니다.

```powershell
# 기본값: 원본 한글 글씨체로 통일 (--match-source-font와 같음)
python $cli docx-to-hwpx '.\edited.docx' -o '.\out.hwpx' --verify --json
# Word에서 지정한 글꼴을 그대로 유지
python $cli docx-to-hwpx '.\edited.docx' -o '.\out.hwpx' --keep-docx-fonts --json
# 지정한 글씨체 하나로 통일
python $cli docx-to-hwpx '.\edited.docx' -o '.\out.hwpx' --target-font 'HY신명조' --json
```

세 옵션은 함께 쓸 수 없습니다. 글씨체 기록이 없는 일반 DOCX는 기본값에서 자체 글꼴을 유지하며, 이때 `source_font_restored.font`는 `null`입니다.

### `verify-hwpx` 무결성 게이트

```powershell
python $cli verify-hwpx '.\out.hwpx' --json
python $cli verify-hwpx '.\out.hwpx' --source-docx '.\input.docx' --json
```

HWPX 패키지를 독립적으로 검사합니다. mimetype 순서와 저장 방식, container·manifest, XML 적합성, 글꼴·테두리·스타일 참조와 개수, 표 격자와 병합 셀, BinData 대응, CRC, 암호화 표지를 확인하고, `--source-docx`를 주면 원본 DOCX의 텍스트와도 대조합니다. `docx-to-hwpx`와 `roundtrip`의 `--verify`는 같은 검사를 거치며 실패하면 결과를 게시하지 않습니다. 이 검사는 한글 프로그램에서 열었을 때의 화면 배치를 보증하지는 않습니다.

## 실전 검증

변환기는 쉬운 문서에서는 대부분 비슷하게 동작하고, 차이는 복잡한 서식 문서에서 드러납니다. `hwp-free`는 개발 단계부터 다음 문서 유형을 기준으로 삼았고, HWP 5.x와 HWPX 양쪽 모두에서 변환과 `--verify` 검증을 반복했습니다.

| 문서 유형 | 주로 확인한 요소 |
|---|---|
| 공공기관 사업공고문 | 여러 쪽에 걸친 표, 자동 번호·글머리표, 각주, 특수기호 |
| 지원서·신청서 | 복잡한 병합 표, 체크박스, 서명·날인란, 한 쪽 양식의 쪽 나눔 |
| 별지 법정서식 | 칸 너비와 높이가 고정된 서식 표, 확인란, 중첩 표 |
| 사업계획서 | 긴 본문, 차트, 수식, 그림, 머리말·꼬리말 |

공개 저장소의 단위 테스트는 외부 파일 없이 동작하도록 테스트 코드가 직접 만든 합성 문서만 사용합니다. 검증에 쓴 실제 문서는 저장소에 포함하지 않습니다.

## 주요 기능

- **입력**: HWP 5 바이너리, HWPX. DOCX는 AI pack 생성과 검증, 그리고 HWPX 역변환(v2)의 입력으로 쓸 수 있습니다.
- **역변환(v2)**: `roundtrip`(양식 보존 Mode B), `docx-to-hwpx`(범용 Mode A), `verify-hwpx`(HWPX 무결성 검사)
- **원본 한글 글씨체 자동 기억·복원(v2.2)**: `convert` 때 기록한 원본 대표 글씨체로 `docx-to-hwpx` 결과를 통일 (`--keep-docx-fonts`, `--target-font`로 변경)
- **보존하는 요소**: 병합·중첩 표, 체크박스, 각주·미주, 메모, 머리말·꼬리말, 이미지, OLE 미리보기, 차트, 수식(OMML), 자동 번호·글머리표, 하이퍼링크, 다단
- **검증**(`--verify`): DOCX 구조, 원본 대비 텍스트·표 좌표·이미지·각주, 해시, (선택) Open XML SDK 스키마 검사
- **AI pack**: Word 인쇄 출력 기준 PDF, 페이지 PNG, 구조화 JSON, 조회용 SQLite 색인
- **사전 차단**: 암호화·배포용 보호 문서와 HWPML 2.x는 변환 전에 거부

## 요구 사항

- Python 3.12 권장
- 변환(`convert`, `batch`)은 순수 파이썬이며 Word가 필요 없습니다. 코드상 pywin32는 Word 렌더링 모듈(`aiview/proto_aiview.py`)에서만 import 됩니다. 단, 변환 모듈이 PyMuPDF를 import 하므로 의존성은 모두 설치해야 합니다.
- Windows + Microsoft Word 데스크톱: `ai-pack`, `--pdf`, `--engine word`
- Windows PowerShell 5.1: 선택적 Open XML SDK 스키마 검사
- `--engine lo`는 WSL의 LibreOffice를 호출합니다. 기본값 `auto`는 Windows에서 Word를 사용합니다.

## 설치

```powershell
pip install -r requirements.txt
```

`requirements.txt`는 검증에 사용한 버전을 최소 버전(`>=`)으로 적어 둔 것입니다. pywin32는 `sys_platform == "win32"`에서만 설치됩니다.

### 선택: Open XML SDK 스키마 검사

1. NuGet 패키지 `DocumentFormat.OpenXml` 2.9.1(<https://www.nuget.org/packages/DocumentFormat.OpenXml/2.9.1>)을 내려받습니다. `.nupkg`는 zip 파일입니다.
2. `lib/net46/DocumentFormat.OpenXml.dll`을 `scripts/hwp_docx_ai/sdk/`에 복사합니다. Windows PowerShell 5.1은 .NET Framework 4.x에서 실행되므로 `net46` 빌드를 씁니다.
3. DLL이 없으면 검증 결과에 검사가 건너뜀(skipped)으로 표시됩니다. `sdk/LICENSE.txt`는 이 SDK의 라이선스 사본입니다.

### 선택: 로컬 런타임 폴더

`scripts/hwp_docx_ai/runtime/cp312-win-amd64/`가 존재하면 자동으로 `sys.path`에 추가됩니다. 예를 들어 다음처럼 만들 수 있습니다. 이 폴더는 `.gitignore`에 들어 있어 커밋되지 않습니다.

```powershell
pip install --target scripts/hwp_docx_ai/runtime/cp312-win-amd64 -r requirements.txt
```

## 사용법

```powershell
$cli = '.\scripts\hwp2docx.py'

# 단일 변환 (첫 인자가 하위 명령이 아니면 convert로 간주)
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

# v2: DOCX를 HWPX로 (자세한 내용은 위 "v2 양방향 워크플로")
python $cli convert '.\template.hwpx' --roundtrip-anchors -o '.\edit.docx'
python $cli roundtrip '.\edit.docx' --template '.\template.hwpx' -o '.\out.hwpx' --verify
python $cli docx-to-hwpx '.\input.docx' -o '.\out.hwpx' --verify
python $cli verify-hwpx '.\out.hwpx' --json
```

주요 플래그 (`--help`로 전체 확인)

| 명령 | 플래그 |
|---|---|
| convert, batch | `-o/--output`, `-d/--outdir`, `--overwrite`, `--ai-pack [경로]`, `--pdf [경로]`, `--verify`, `--strict`, `--engine {auto,word,lo}`, `--dpi`, `--json`, (batch) `--recursive` |
| ai-pack | `-o/--output` 또는 위치 인자, `--engine`, `--dpi`, `--overwrite`, `--verify`, `--json` |
| read-page | `--page`, `--pages N-M`, `--tables-only`, `--charts-only`, `--block`, `--start`, `--count`, `--series`, `--json` |
| verify | `--source`, `--json` |
| convert (HWPX 입력) | `--roundtrip-anchors` |
| roundtrip | `--template`(필수), `-o/--output`(필수), `--verify`, `--allow-partial`, `--overwrite`, `--json` |
| docx-to-hwpx | `-o/--output`(필수), `--verify`, `--overwrite`, `--json`, 글씨체 `--match-source-font`(기본) / `--keep-docx-fonts` / `--target-font 글꼴` |
| verify-hwpx | `--source-docx`, `--json` |

기본 출력명이 이미 있으면 `_v2`, `_v3`처럼 번호가 붙고, `-o`로 지정한 파일을 교체하려면 `--overwrite`가 필요합니다. 검증에 실패하면 종료 코드가 1이고 결과는 게시되지 않습니다.

### AI pack 산출물

| 파일 | 내용 |
|---|---|
| `manifest.json` | 렌더러, 물리 페이지 수, DPI, 산출물 해시, 페이지 동기화 근거 |
| `document.pdf` | 실제 Word 인쇄 출력 (PNG의 기준) |
| `pages/page_NNN.png`, `overview_grid.png` | 페이지 이미지와 훑어보기 격자 |
| `document.md` | 훑어보기용 텍스트 |
| `document.json` | 문단, 자동 번호, 표 셀, 그림, 차트, 각주 스토리, PDF 텍스트 좌표 |
| `read_index.sqlite` | 페이지·블록 조회 색인 |
| `conversion_report.json` | HWP/HWPX 변환 이슈와 원본 해시 |
| `source.docx` | DOCX 입력으로 만든 팩의 원본 바이트 |

읽기 규약은 [references/AI_VIEW_SCHEMA.md](references/AI_VIEW_SCHEMA.md), HWP 5 검증 범위는 [references/HWP5_SPEC_SUMMARY.md](references/HWP5_SPEC_SUMMARY.md)를 참고하세요.

## 테스트

```powershell
pip install -r requirements-dev.txt
python -B -m unittest discover -s tests
```

테스트는 테스트 코드가 직접 만든 합성 데이터로만 구성되어 있어 외부 파일과 Word가 필요 없습니다. Open XML SDK DLL이 없으면 해당 검사는 건너뜀(skipped)으로 처리됩니다.

## 스킬로 설치

스킬 이름은 `hwp-to-docx`입니다. Claude Code에서는 저장소를 이 이름의 스킬 폴더로 clone 하면 `SKILL.md`가 스킬 정의로 인식됩니다.

```powershell
git clone https://github.com/yeouidobi-ydb/hwp-free "$env:USERPROFILE\.claude\skills\hwp-to-docx"
pip install -r "$env:USERPROFILE\.claude\skills\hwp-to-docx\requirements.txt"
```
 다른 에이전트는 해당 에이전트의 스킬 폴더에 두고 `scripts/hwp2docx.py` 경로를 지정하면 됩니다.

## 한계

- 암호·배포 보호·DRM이 걸린 HWP는 처리 범위 밖입니다.
- 한컴 전용 글꼴이 없으면 Word에서 글꼴 대체로 줄바꿈과 페이지 번호가 달라집니다. 분량이 많은 문서에서는 몇 퍼센트 차이가 날 수 있으니 인용할 때 렌더러와 물리 페이지를 함께 적으세요.
- 스캔 그림 속 숫자는 구조화 텍스트에 없으므로 이미지를 확대해 읽어야 합니다.
- 스키마 적합성, 원본 값 일치, Word에서의 페이지 배치는 서로 다른 검사입니다.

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

*English: hwp-free is licensed under the Business Source License 1.1. Personal, educational, research and internal business/organizational use (including production) is free. Offering hwp-free, or a substantially similar derivative, to third parties as a paid hosted service, commercial SaaS or paid API requires a separate commercial license. On 2030-12-09 the license converts to Apache License 2.0.*

### Third-party notices

- `scripts/hwp_docx_ai/sdk/LICENSE.txt`: Microsoft Open XML SDK(MIT). SDK DLL 자체는 저장소에 포함되지 않습니다.
- `scripts/hwp_docx_ai/pua_map.py`: Unicode 데이터 파일 저작권·허가 고지를 파일 안에 그대로 유지합니다.
