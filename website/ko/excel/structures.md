# SMILES · InChI 브리지 구조식 렌더링

**SMILES 문자열(`=SMILES2IMG`)** 또는 **`=SMILES2IMG(INCHI2SMILES(...))` 브리지**로 엑셀 셀 안에서 선명한 2D 화학 구조식 표를 자동 변환합니다. 행 높이에 맞춰 비율이 깨지지 않고 확대되며 표 정렬·필터와도 그대로 연동됩니다.

<FormulaTable
  title="SMILES · InChI 브리지 구조식 렌더링 시트"
  :columns='["화합물명", "SMILES / InChI", "수식"]'
  :rows='[
    { cells: ["Ethanol", "CCO", "=SMILES2IMG(B2)"], desc: "B열 SMILES 문자열로 인셀 2D 구조식 렌더링", out: "에탄올 2D" },
    { cells: ["Ethanol", "InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3", "=SMILES2IMG(INCHI2SMILES(B3))"], desc: "B열 IUPAC InChI 문자열을 INCHI2SMILES로 연결해 2D 렌더링", out: "에탄올 2D" }
  ]'
/>

<FeatureMedia id="excel-formula-table" />

## 1. SMILES · InChI 브리지 3인수 문법

`=SMILES2IMG`는 **3개 인수 규격 `(smiles, [style], [highlight])`** 을 사용하며 100% 로컬 오프라인으로 동작합니다:

| 입력 데이터 | Microsoft 365 / Excel 2024+ | Excel 2016~2021용 | 특징 |
| :--- | :--- | :--- | :--- |
| **SMILES / 반응식 (`>>`)** | `=SMILES2IMG(B2, [style], [highlight])` | `=SMILES2IMG.FLOAT(...)` | 단일 분자 및 단일 화살표 반응식 SMILES(`>>`, `>시약>`) 전용 (InChI·KET·CDXML 직접 입력 시 `#VALUE!`) |
| **IUPAC InChI** (`InChI=1S/...`) | `=SMILES2IMG(INCHI2SMILES(C2), [style], [highlight])` | `=SMILES2IMG.FLOAT(INCHI2SMILES(C2), ...)` | PubChem·ChEMBL·NIST 표준 InChI를 `=INCHI2SMILES()`로 변환해 통합 SMILES 파이프라인에 연결 |

## 2. 수백 행 구조식 표 만들기

1. `A`열에 화합물 이름, `B`열에 SMILES 문자열(예: 아스피린 `CC(=O)Oc1ccccc1C(=O)O`)을 입력합니다.
2. `C2` 셀에 `=SMILES2IMG(B2)` (InChI 열이면 `=SMILES2IMG(INCHI2SMILES(B2))`)를 입력하고 <kbd>Enter</kbd> 를 누릅니다 (Excel 2016~2021은 뒤에 **`.FLOAT`** 추가).
3. **행 높이**(`62~80 pt` 권장)와 열 너비를 넓히면 결합 비율이 유지된 채 확대되며, 표 정렬·필터 시 이미지도 행과 함께 정확히 이동합니다.
4. 채우기 핸들을 아래로 드래그해 전체 열을 일괄 렌더링합니다.

## 3. 직접 그리기 · 붙여넣기 변환 · 더블클릭 수정

| 작업 | 조작 방법 | 동작 결과 |
| :--- | :--- | :--- |
| **인셀 그리기 · 문자열 수정** | 셀 선택 ➔ **`[SMILES]` ➔ `[Insert / Edit In-cell]`** ➔ Ketcher 작성 후 <kbd>Ctrl</kbd> + <kbd>Enter</kbd> | **빈 셀**에는 `=SMILES2IMG("...")` 삽입; 평문 SMILES(`CCO`)나 `="CCO"` 문자열 셀은 수식으로 덮어쓰지 않고 **문자열 값 그대로 수정**; 텍스트·화살표·R-그룹 등 비-SMILES 요소 포함 시 **Freeform 2D Picture (KET)** 폴백 안내 |
| **부동 2D 그림 (KET)** | **`[SMILES]` ➔ `[Insert / Edit Float]`** (또는 셀 우클릭 ➔ `Chemical Structure` ➔ `Insert / Edit Float...`) | 셀 수식에 묶이지 않는 독립(`xlFreeFloating`) 2D 그림 삽입(ELN 반응식 배너, R-그룹 스캐폴드, 주석 포함 도식) 또는 선택한 부동 2D 그림 제자리 재편집 |
| **텍스트/클립보드 변환** | ChemDraw 데스크톱에서 <kbd>Ctrl</kbd>+<kbd>C</kbd> (바이너리 CDX·CDXML·MDLCT), SMILES/InChI/Molfile/이름/CAS 복사, 또는 텍스트 셀/열 선택 ➔ **`[SMILES]` ➔ `[Paste Structure]`** 클릭 | 단일 분자·단순 `>>` 반응식은 `=SMILES2IMG(...)` 직접 입력 또는 `=SMILES2IMG(NAME2SMILES(...))` · `=SMILES2IMG(CAS2SMILES(...))` · `=SMILES2IMG(INCHI2SMILES(...))` 브리지 수식으로 변환 (다단계 화살표·텍스트 주석·R-그룹 도식은 Freeform 2D 그림 폴백 제안, 모호한 영단어는 확인 후 삽입) |
| **더블클릭 재편집** | 렌더링된 구조식 셀, `.FLOAT` 그림, 또는 Freeform 2D 그림(KET) **더블클릭** | `=SMILES2IMG("...")`(리터럴만 교체, `[style]`·`[highlight]` 유지), `=SMILES2IMG(A2)`(평문/빈셀/`="..."` 원본 `A2` 직접 수정), Freeform KET 그림을 **Ketcher 2D**로 재편집; `INCHI2SMILES` · `NAME2SMILES` · `CAS2SMILES` 브리지나 계산 수식(참조 셀이 수식인 경우 포함)은 원본 보호를 위해 **경고 후 편집 차단** |

## 관련 가이드

- [**시약명 · 용매 · CAS**](/ko/excel/name-cas) — `=NAME2SMILES` · `=CAS2SMILES` · `=CAS2NAME` · `=NAME2CAS`로 영문 이름, `THF`/`DMSO`, `"50-78-2"` 상호 변환 및 렌더링 (내장 오프라인 사전 + PubChem 30일 로컬 캐시)
- [**반응식 SMILES**](/ko/excel/reactions) — `=SMILES2IMG` 로 `>>` · `>시약>` 단일 화살표 유기 반응식 렌더링
- [**스타일 · 하이라이트**](/ko/excel/styles-reactions) — `key=value` `[style]` (`"theme=bw"`, `"label=num,stereo"`, `"rot=90"`) 및 3번째 `[highlight]` SMARTS 활용
- [**구버전 Excel (.FLOAT)**](/ko/excel/legacy-float) — Excel 2016~2021용 셀 고정 도형 수식 안내
