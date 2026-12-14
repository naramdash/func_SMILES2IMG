# 리본 · 우클릭 메뉴 · 진단 도구

Microsoft Excel 상단 **`[SMILES]`** 리본 탭의 전체 명령, 4가지 대상별 **`Chemical Structure`** 우클릭 컨텍스트 메뉴, 그리고 `#VALUE!` 원인을 찾아내는 **`Diagnostics`** 파서 로그 창 레퍼런스입니다.

<FeatureMedia id="excel-ribbon-tools" />

## 1. 상단 `[SMILES]` 리본 전체 명령표

| 리본 그룹 | 버튼 / 드롭다운 메뉴 | Excel에서의 동작 |
| :--- | :--- | :--- |
| **Insert Structure** | `Insert / Edit In-cell` | **빈 셀**에는 `=SMILES2IMG("...")`을 삽입하고(Excel 2016~2021은 자동 `.FLOAT` 폴백), `=SMILES2IMG("...")` 리터럴, `=SMILES2IMG(A2)`의 편집 가능한 원본 `A2`, 또는 평문 SMILES·`="..."` 셀은 **문자열 그대로** Ketcher 2D로 제자리 수정합니다. `INCHI2SMILES`·`NAME2SMILES`·`CAS2SMILES` 브리지나 계산 수식(참조 셀이 수식인 경우 포함)은 원본 보호를 위해 경고 후 차단하며, 비-SMILES 요소 포함 시 독립 **Freeform 2D Picture (KET)** 폴백을 안내합니다 |
| | `Insert / Edit Float` | 셀 수식에 묶이지 않는 독립 부동 2D 그림(`xlFreeFloating` KET — 반응식 배너, R-그룹 스캐폴드, 주석 포함 도식)을 시트에 삽입하거나, 기존 부동 2D 그림을 선택한 상태에서 누르면 제자리에서 바로 재편집합니다 |
| | `3D Structure (Mol*)` | Mol\* 3D 뷰어 실행 (기본 오프라인에서 로컬 `.pdb`/`.cif` 열기; `Online Lookup`이 `ON`이면 활성 셀의 4자리 PDB 코드 자동 로드) |
| | `Paste Structure` | 활성 셀 텍스트를 우선 변환하고(비어 있으면 클립보드 폴백 — SMILES, InChI, CDXML, Molfile, KET 지원), 1열 다중 행 선택 시 오른쪽 빈 열에 수식(`=SMILES2IMG`, `=SMILES2IMG(NAME2SMILES(...))`, `=SMILES2IMG(CAS2SMILES(...))`, `=SMILES2IMG(INCHI2SMILES(...))`)을 일괄 생성하며, SMILES 변환 불가한 복합 KET/CDXML 도식은 **Freeform 2D Picture (KET)** 로 삽입할지 예/아니오로 안내하고 오프라인에서 미등록 시약명 붙여넣기 시 원클릭 `Online Lookup` 전환 안내 제공 |
| **Styles** | `Customize Style` + 3×3 프리셋 그리드 | 왼쪽 대형 **`Customize Style`** 버튼으로 실시간 프리뷰 **Style Editor** 열기 (13종 `[style]` 키 + `[highlight]`; 우클릭 ➔ **`Edit Style...`** 동일); 오른쪽 3×3 아이콘 그리드에서 9종 무손실 프리셋(`Standard Color`, `ACS Journal (1996 B&W)`, `ACS Journal (1996 Color)`, `Patent (Bold B&W)`, `Textbook (All-C Color)`, `Exam / Expanded (Full H B&W)`, `Presentation (Bold Color)`, `Dark Slide (Pastel Color)`, `Dark Slide (Pure White)`)을 원클릭 적용 |
| **Structure Tools** | `Copy SMILES ∨` *(분할 버튼)* | 상단 클릭 시 선택한 수식 셀·그림의 표준 SMILES 복사; **`∨`** 드롭다운에서 **`Copy InChI`** 및 **`Copy InChIKey`**(27자리 중복 제거 키) 선택 |
| | `Copy SVG ∨` *(분할 버튼)* | 상단 클릭 시 셀의 `[style]`·`[highlight]`가 그대로 반영된 WYSIWYG 벡터 SVG + XML 복사; **`∨`** 드롭다운에서 **`Copy CDXML (ChemDraw)`** 및 **`Copy KET (Ketcher)`** 선택 |
| | `Molecule Info` | 개별 물성, 12열 TSV·요약·목록·Markdown 복사 또는 즉시 열리는 로컬 상세 물성 창 (`[Lookup Name on PubChem]` 명시적 Opt-In, 2D SVG/PNG 미리보기 복사, 다성분 염 안내 포함) |
| **Network** | `Online Lookup` *(토글, 기본 `OFF`)* | PubChem 조회, Mol\* 원격 PDB/AlphaFold 다운로드, GitHub 업데이트 확인을 **통합 문서(파일) 단위**로 온/오프합니다(`Workbook.CustomXMLParts` 저장, `ON` 파일 열기 시 `func_SMILES2IMG` 토스트 알림). `OFF ➔ ON` 전환 시 네거티브 캐시를 비우고 해당 통합 문서의 `#N/A` 이름 수식을 자동 재계산합니다 *(GPO/`SMILES2IMG_OFFLINE=1` 시 잠금 — [설정 방법](/ko/guide/enterprise-policy))* |
| **Diagnostics** | `Diagnostics` *(드롭다운 메뉴)* | **`Show Diagnostics Log`** 로 `#VALUE!` 파서·오프라인 차단 진단 로그 창을 열거나, **`Reset & Rebuild Image Cache`** 로 현재 통합 문서의 셀 내장 이미지 캐시를 초기화·재생성 |
| **About** | `Online Docs` | 웹 브라우저에서 Excel 공식 문서 카테고리 인트로(`/excel/`) 즉시 열기 |
| | `About func_SMILES2IMG` | 설치 버전, 내장 엔진 버전, 서드파티 라이선스, **`Network & Privacy`** 세부 설정 + `[Clear Local PubChem Cache]` 및 업데이트 체크 |

## 2. 우클릭 컨텍스트 메뉴 (4가지 대상 지원)

**일반 셀(`ContextMenuCell`)**, **엑셀 표(`ListRange`)**, **그림(`ContextMenuPicture`)**, 또는 **도형/3D 개체(`ContextMenuShape`)** 어디서 우클릭하든 3단계 **`Chemical Structure`** 컨텍스트 메뉴로 그리기·복사·물성 조회를 바로 실행할 수 있습니다:

![Excel 3단계 Chemical Structure 우클릭 메뉴](/images/excel-context-menu-guide.png)

## 3. `Diagnostics` 창으로 `#VALUE!` 파서 오류 진단하기

수식 결과가 `#VALUE!`로 표시될 때 상단 **`[SMILES]` ➔ `[Diagnostics]`** 버튼을 클릭하세요. 오류가 발생한 수식 함수명과 함께 닫히지 않은 고리 번호(`unclosed ring`), 괄호 불일치, 잘못된 원자가, 형식 불일치(`=SMILES2*`에 InChI/KET/CDXML 전달 등)처럼 EPAM Indigo 화학 엔진이 보고한 정확한 문법 오류 메시지(예: `SMILES2IMG: Indigo: ...`)를 즉시 확인할 수 있습니다.

<FeatureMedia id="excel-diagnostics-dialog" />

## 관련 가이드

- [**스타일 프리셋 · TSV · 3D**](/ko/excel/tools-export) — 무손실 시트 스타일 프리셋 변환, 12열 TSV 복사 및 셀 PDB 기반 3D 단백질 삽입 활용법
- [**수식 오류**](/ko/excel/troubleshooting/formula-errors) — `#NAME?`, `#VALUE!`, `#N/A` 오류 코드별 원인 및 해결 방법
