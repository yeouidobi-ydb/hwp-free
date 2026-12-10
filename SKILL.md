---
name: hwp-to-docx
description: Convert Korean Hancom HWP 5 and HWPX to editable DOCX or PDF, and write DOCX back to HWPX (form round trip, DOCX to HWPX, HWPX verification). Read and analyze 한글 제안서, 표, 병합 셀, 각주, 그림, 차트 and native Word DOCX in their Word print layout. Use ai-pack and read-page when a user needs page images, exact source values, or page-specific evidence.
---

# 한글 문서 변환과 페이지 판독

편집본은 `convert`, 인쇄용 PDF는 `--pdf`, 사람이 보는 페이지를 근거로 분석할 때는 `ai-pack`을 사용한다. 모든 예시는 PowerShell 기준이다. 아래 경로는 Claude Code 설치 위치(`~/.claude/skills/hwp-to-docx/`) 기준이며, 다른 에이전트에서는 그 에이전트의 스킬 폴더에 있는 `scripts/hwp2docx.py`를 `$cli`로 지정한다.

```powershell
$cli = Join-Path $env:USERPROFILE '.claude/skills/hwp-to-docx/scripts/hwp2docx.py'
python $cli convert '.\sample.hwp' -o '.\out\sample.docx' --verify --json
python $cli '.\sample.hwpx' -d '.\out' --verify --json
python $cli batch '.\inputs' --recursive -d '.\out' --verify --json
python $cli '.\sample.hwp' -d '.\out' --pdf '.\out\sample.pdf' --engine word --verify --json
```

읽기 전용 원본 폴더를 입력으로 사용할 때는 쓰기 가능한 별도 경로를 `-o` 또는 `-d`로 항상 지정한다. PowerShell 5.1에서 JSON을 파이프로 읽기 전에는 `[Console]::OutputEncoding = [System.Text.Encoding]::UTF8`을 실행한다.

기본 출력명이 이미 있으면 버전 번호가 붙는다. `-o`로 지정한 파일을 교체하려면 `--overwrite`를 명시한다. 변환 JSON의 `issues`와 `font_substitutions`를 읽고, 종료 코드와 `verification.ok`를 함께 확인한다. `verification.ok`는 OOXML, 문서 구조, 해시, 페이지·색인 동기화 검사의 결과다. 중요한 표와 그림의 인쇄 배치는 페이지 PNG에서 확인한다.

## Word 인쇄본을 근거로 읽기

```powershell
python $cli ai-pack '.\sample.hwp' -o '.\pack' --engine word --dpi 150 --verify --json
python $cli read-page '.\pack' --pages 1-3 --json
python $cli read-page '.\pack' --pages 2 --tables-only --json
python $cli read-page '.\pack' --charts-only --json
python $cli verify '.\pack' --source '.\sample.hwp' --json
```

입력 자리에 `.hwpx` 또는 `.docx`도 쓸 수 있다. 먼저 **manifest.json**에서 렌더러, 물리 페이지 수, DPI, 진단을 확인하고 **overview_grid.png**에서 대상 페이지를 고른다. **pages/page_NNN.png**에서 작은 글자의 소속 행·열, 단위, 각주 기호와 도형 배치를 확인한다. 같은 쪽의 `read-page`로 글자와 수치를 읽고 블록 ID로 논리 셀 또는 차트 원계열을 조회한다.

```powershell
$page = python $cli read-page '.\pack' --pages 2 --tables-only --json | ConvertFrom-Json
$id = $page.objects[0].id
python $cli read-page '.\pack' --block $id --start 0 --count 12 --json
$charts = python $cli read-page '.\pack' --charts-only --json | ConvertFrom-Json
if ($charts.objects.Count) { python $cli read-page '.\pack' --block $charts.objects[0].id --series 0 --start 0 --count 10 --json }
```

**document.pdf**는 실제 Word 인쇄 출력이며 PNG의 기준이다. **document.md**는 훑어보기용 텍스트다. **document.json**에는 문단·자동 번호·표 셀·그림·차트·각주 스토리와 PDF 텍스트 좌표가 들어 있다. **read_index.sqlite**는 같은 모델의 페이지·블록 조회용 색인이다. **manifest.json**은 산출물 해시와 페이지 동기화 근거를, **conversion_report.json**은 HWP/HWPX 변환 이슈와 원본 해시를 기록한다. 원래 DOCX로 만든 팩은 `source.docx`에 원본 바이트를 보관한다. 표 스팬, 차트 캐시, 추적이 어려운 블록의 처리 방법은 [AI View schema](references/AI_VIEW_SCHEMA.md)를 참고한다.

## v2 양방향 워크플로 (DOCX를 HWPX로)

Word 인쇄 출력은 필요 없다. 아래 명령은 모두 Word를 실행하지 않는다.

```powershell
# 1. 양식(HWPX)을 앵커가 심어진 편집용 DOCX로 변환
python $cli convert '.\template.hwpx' --roundtrip-anchors -o '.\edit.docx'
# 2. Word 또는 AI가 edit.docx를 채운다
# 3. 채운 내용을 원본 HWPX 양식에 반영하고 무결성 검증
python $cli roundtrip '.\edit.docx' --template '.\template.hwpx' -o '.\out.hwpx' --verify
# 범용 DOCX를 새 HWPX로 변환 (Mode A)
python $cli docx-to-hwpx '.\input.docx' -o '.\out.hwpx' --verify
# HWPX 무결성 검사
python $cli verify-hwpx '.\out.hwpx' --json
```

- `--roundtrip-anchors`는 HWPX 입력에서만 쓸 수 있다. 원본과 대응이 분명한 문단에 `w:bookmarkStart`/`w:bookmarkEnd` 앵커가 붙고, 원본 해시 매니페스트가 DOCX에 들어간다.
- **AI 편집 규칙(중요)**: 기존 run의 텍스트를 제자리(in place)에서 수정한다. 문단·셀·행을 지우고 다시 만들거나 서식 run을 합치지 않는다. `w:bookmarkStart`/`w:bookmarkEnd`를 삭제·이동·복제하지 않는다. 앵커가 사라지면 `ANCHORS_LOST`로 거부된다.
- `roundtrip`이 적용하는 변경은 텍스트 채우기, 체크박스(☐/☑), 표 행 추가·안전한 행 삭제, 문단 추가다. 적용할 수 없는 구조 변경이 있으면 `PARTIAL_APPLY_BLOCKED`로 중단하고 원인을 `issues`에 보고한다. 적용 가능한 변경만 반영하려면 `--allow-partial`을 명시한다. 추적 변경(tracked changes)이 남아 있으면 먼저 수락하거나 거부한다. 템플릿은 HWPX여야 한다(HWP 5 양식은 한글에서 HWPX로 저장).
- 결과가 이미 있으면 `OUTPUT_EXISTS`이며 `--overwrite`로 교체한다. 출력은 새 패키지 검증을 통과한 뒤에만 게시된다.
- `docx-to-hwpx`(Mode A)는 서식을 원본 양식 없이 새로 구성한다. 장평·자간, 한글·원문자 번호(`가나다`, `①②③`), Wingdings·Symbol 글머리표는 HWPX 속성으로 옮긴다. 무늬 음영(`pct*`)은 단색으로 근사하고, 텍스트상자 같은 Word 전용 객체는 텍스트만 남기거나 생략하며 `warnings`에 기록한다. 이중선 굵기는 단순화될 수 있다. 기존 양식 보존이 중요하면 Mode B(`roundtrip`)를 쓴다.
- **원본 한글 글씨체 자동 기억·복원**: `convert`는 원본 본문과 표에서 한글 글자 수가 가장 많은 대표 글씨체를 DOCX의 `customXml/hwpFreeSourceFonts.xml`에 기록한다(Word 본문과 서식은 그대로). `docx-to-hwpx`는 Word에서 어떤 글꼴로 편집했든 기본값으로 원본 한글 글씨체로 통일한다(`--match-source-font`와 같음). Word 글꼴을 유지하려면 `--keep-docx-fonts`, 특정 글씨체로 통일하려면 `--target-font '글꼴명'`을 쓴다. 세 옵션은 함께 쓸 수 없다. 기록이 없는 일반 DOCX는 기본값에서 자체 글꼴을 유지한다. 적용 결과는 JSON의 `source_font_restored.font`로 확인한다.
- `verify-hwpx`는 mimetype, container, manifest, XML, 글꼴·테두리·스타일 참조, 표 격자, BinData, CRC, 암호화 표지를 검사한다. 필드 `ok`와 종료 코드를 함께 확인하고, `--source-docx`로 원본 DOCX와 텍스트를 대조할 수 있다.

## 실행 환경과 재현 범위

설치: 스킬 폴더에서 `pip install -r requirements.txt` (CPython 3.12 권장). 변환 자체는 순수 파이썬(olefile, python-docx, lxml, Pillow, numpy, PyMuPDF)이며 Word가 필요 없다. Word 인쇄 출력(`--engine word`, `--pdf`, `ai-pack`)에는 Windows, 설치된 Microsoft Word 데스크톱, pywin32가 필요하다. `scripts/hwp_docx_ai/runtime/cp312-win-amd64/`가 있으면 자동으로 우선 사용한다.

Open XML SDK 스키마 검사는 선택 항목이다. NuGet `DocumentFormat.OpenXml` 2.9.1의 `lib/net46/DocumentFormat.OpenXml.dll`을 `scripts/hwp_docx_ai/sdk/`에 두면 Windows PowerShell로 실행되고, 없으면 `verification`에서 skipped로 보고된다. DLL은 저장소에 포함되지 않는다. Word 렌더러는 별도 COM 하위 프로세스에서 소유권을 확인한다.

한컴 전용 글꼴의 설치 여부에 따라 글꼴, 줄바꿈, 인쇄 페이지 번호가 달라진다. 분량이 많은 문서일수록 쪽수 차이가 커질 수 있다. 같은 문서라도 변환본이 갱신되면 새 Word 팩의 manifest.json에서 물리 쪽수를 다시 확인한다. 인용할 때 렌더러와 물리 쪽 번호를 함께 명시한다. 스캔 그림 속 숫자는 그림을 확대해 판독한다. 암호·배포 보호·DRM HWP는 처리 범위 밖이다. [HWP 5 근거와 제한](references/HWP5_SPEC_SUMMARY.md)
