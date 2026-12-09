# HWP 5 레코드와 검증 범위

검증 기준은 한컴의 HWP 5.0 revision 1.3 명세, 원본 OLE 스트림, 구현에서 확인한 DOCX 출력이다. 각주는 별도 Word 스토리와 참조 ID로, 열·행 병합은 논리 좌표와 재시작·연속 셀로 기록된다. [한컴 공개 형식 명세](https://cdn.hancom.com/link/docs/한글문서파일형식_5.0_revision1.3.pdf)

| 원본 | 확인하는 항목 |
|---|---|
| FileHeader, DocInfo, BodyText/SectionN | 파일 형식, 보호·압축 비트, 문단·번호·글꼴 정의, 섹션 순서 |
| PARA_HEADER, PARA_TEXT, CTRL_HEADER | UTF-16LE 텍스트와 인라인 앵커 순서, 표·머리말·꼬리말·각주 범위 |
| TABLE 뒤 LIST_HEADER | 셀의 행, 열, 가로·세로 스팬과 폭 제약. 불일치하는 폭 선언은 변환 진단에 남긴다. |
| SHAPE_COMPONENT_PICTURE, SHAPE_COMPONENT_OLE, BinData | 참조한 이미지와 정적 OLE 미리보기. 벡터는 목표 크기에서 렌더링한다. 없는 스트림은 위치와 함께 보고한다. |
| 문단 모양의 heading, 번호·글머리 정의 | 번호 문단 수, 유효한 Word 번호 정의와 수준 |
| 각주·미주 컨트롤 | 참조 ID, 각주 수와 텍스트, 자동 번호 접두·접미 문자 |

`verify`는 바이너리 원본을 다시 읽고 DOCX ZIP, 관계, 본문·주석 텍스트, 표 좌표, 참조 이미지, 번호 참조, 각주 및 미주를 대조한다. 머리말과 꼬리말에는 쪽 유형별 복제 및 자동 쪽번호가 생길 수 있어 원본 문자 빈도의 누락을 검사한다. HWPX는 XML 구조·수정 채택 후 문자열·표 좌표·이미지 크롭과 차트 캐시를 대조한다. [한컴 HWPX 형식 설명](https://tech.hancom.com/hwpxformat/)

`--verify`는 Microsoft Open XML SDK 2.9.1 DLL이 `scripts/hwp_docx_ai/sdk/`에 있으면 Office 2013 스키마 검사도 실행한다. DLL은 저장소에 포함되어 있지 않은 선택 항목이며, 없으면 이 검사는 건너뜀(skipped)으로 보고된다. 스키마 적합성, 원본 표와 값, Word 안에서의 페이지 출력은 각기 다른 검사항목이다. [Microsoft Open XML SDK 패키지](https://www.nuget.org/packages/DocumentFormat.OpenXml/2.9.1)
