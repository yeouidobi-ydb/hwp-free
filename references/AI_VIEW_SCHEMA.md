# AI View 읽기 규약

물리 페이지는 1부터 시작한다. `--pages N-M`은 양쪽 끝을 포함한다. 블록의 행, 열, 차트 계열 및 데이터 포인트 인덱스는 0부터 시작한다.

| 확인할 정보 | 읽는 위치 |
|---|---|
| 렌더러, 총 페이지, DPI, Word PID 증빙, 해시 | manifest.json |
| 실제 인쇄 배치 및 색상 | document.pdf, pages/page_NNN.png, overview_grid.png |
| 한 페이지의 인쇄된 문자열과 객체 ID | read-page --pages N |
| 병합 셀, 표의 숫자와 계층 | --tables-only에서 ID를 얻고 --block ID로 rows와 cells의 col, colspan, rowspan, blocks 확인 |
| 자동번호·헤더·각주 | 페이지의 text_lines와 story_evidence, document.json의 stories, 블록 tokens와 labels |
| 차트 원문 수치·범주·공식 | --charts-only로 ID를 얻은 뒤 --block ID --series 0 --start 0 --count 20으로 channels의 points, idx, v, formula 확인 |
| 원본 경고와 대체 글꼴 | HWP/HWPX에서 생성한 conversion_report.json |

`read_index.sqlite`는 선택 범위만 읽는다. 전역 `--block`으로 페이지 위치 미확정 블록도 조회할 수 있다. `unlocated_body_ids`가 있으면 본문 블록의 페이지 대응은 일부 미확정이다. 금액을 인용하기 전에 행 제목·열 단위·각주와 페이지 이미지를 함께 확인한다. 이미지에만 있는 작은 문자는 구조화 텍스트에 없을 수 있다.

`verify PACK --source ORIGINAL --json`은 원본-구조 비교와 DOCX 스키마 검사를 수행하고, 팩의 각 PNG를 PDF 재렌더링 결과와 픽셀 단위로 대조한다. PDF 텍스트 스팬, 산출물 해시, 객체 수와 차트 캐시도 검사한다. 원래 한컴 인쇄본과의 페이지 비교에는 동일 판본의 별도 PDF가 필요하다.
