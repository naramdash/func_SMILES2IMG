---
prev:
  text: 3D 단백질 뷰어 & GLB 모델
  link: /ko/editor/molstar
next:
  text: WebView2 로딩 오류
  link: /ko/editor/troubleshooting/webview2-loading
---

# 논문 투고용 ACS 흑백 일괄 변환 & 일러스트레이터(SVG) 내보내기

Excel 시트, Word 논문, PowerPoint 발표 자료 전체의 구조식을 **학술지 흑백(ACS 스타일)** 또는 **다크 모드**로 일괄 변환하고, **Adobe Illustrator용 무손실 SVG 벡터 · ChemDraw CDXML · Ketcher KET** 및 **12열 물성 표**를 복사하는 방법입니다.

## 1. 🎨 문서 전체 스타일 일괄 통일 (`Batch Style`)

논문을 투고하거나 발표 슬라이드 테마를 바꿀 때, 문서 안에 들어있는 분자 구조식을 하나씩 다시 그릴 필요가 없습니다. 상단 리본 메뉴의 **`[SMILES]`** ➔ **`[Batch Style]`** 버튼을 클릭하면 선택한 영역(또는 문서/시트/슬라이드 전체)의 구조식이 일괄 변환됩니다:

| `Batch Style` 프리셋 메뉴 | 배경 및 결합선 스타일 | 추천 활용처 | 대응하는 엑셀 수식 |
| :--- | :--- | :--- | :--- |
| **🎨 `Standard Color (Transparent)`** | 투명 배경 + 원소별 표준 컬러 | 일반 보고서, 컬러 슬라이드 | `=SMILES2IMG(A2)` |
| **✒️ `Publication B&W (ACS Monochrome)`** | 투명 배경 + 순수 흑백 선화 | 학술지 논문 투고 (ACS 스타일), 흑백 인쇄 | `=SMILES2IMG(A2, "theme=bw")` |
| **⬜ `White Background (Color)`** | 불투명 흰색 사각형 배경 + 표준 컬러 | 회색/색상 표 셀 위에서도 구조식을 뚜렷하게 분리 | `=SMILES2IMG(A2, "bg=white")` |
| **⬛ `Dark Mode (White Ink)`** | 투명 배경 + 흰색 결합선 + 헤테로원자 | 어두운 배경의 학회 발표용 PPT 슬라이드 | `=SMILES2IMG(A2, "theme=dark")` |

### 프로그램별 적용 범위
* **📗 Excel:** 현재 마우스로 드래그해 선택한 셀 영역의 구조식만 변환하거나, 단일 셀만 선택된 경우 **현재 시트 전체**의 구조식 수식을 일괄 변환합니다 (`label=`, `weight=`, `size=`, `rot=`, `align=`, `hl-color=`, 동적 표현식 및 3번째 `[highlight]` 인수는 손실 없이 유지).
* **📘 Word:** 드래그해 선택한 문단/표 안의 구조식만 변환하거나, 선택 영역이 없으면 **워드 문서 전체**의 구조식을 일괄 변환합니다.
* **📙 PowerPoint:** 선택한 슬라이드 도형들만 변환하거나, 선택된 도형이 없으면 **프레젠테이션 전체 슬라이드**의 구조식을 일괄 변환합니다.

<FeatureMedia id="word-ch6-publication-finish" />

## 2. 🖼️ Illustrator SVG · ChemDraw CDXML · Ketcher KET 복사 (`Copy SVG ∨`)

일반 화면 캡처(PNG/JPG 비트맵)는 학회 포스터처럼 크게 확대하거나 인쇄할 때 가장자리가 흐려지거나 픽셀이 깨집니다.  
**`[SMILES]` ➔ `[Copy SVG ∨]`** 상단을 클릭하면 **무손실 벡터 그래픽(`SVG`)**이 복사되며, 아래 **`∨`** 드롭다운에서 **`Copy CDXML (ChemDraw)`** 또는 **`Copy KET (Ketcher)`** 를 선택할 수 있습니다 (우클릭 ➔ **`Chemical Structure`** 메뉴에서도 동일 지원):

| 출력 포맷 & 대상 프로그램 | 활용 방법 및 장점 |
| :--- | :--- |
| **Adobe Illustrator / Inkscape (`Copy SVG`)** | <kbd>Ctrl</kbd> + <kbd>V</kbd>로 붙여넣으면 개별 결합선(Path)과 원자 텍스트가 살아있는 벡터 객체로 들어가 선 굵기·색상을 자유롭게 재편집할 수 있습니다. |
| **학회 포스터 · 웹 에디터 (`Copy SVG`)** | A0 대형 포스터로 확대해도 선명하며, `image/svg+xml`과 `<svg>` XML 텍스트가 함께 복사되어 VS Code/HTML에도 바로 붙여넣을 수 있습니다. |
| **ChemDraw 연동 (`Copy SVG ∨ ➔ Copy CDXML`)** | 내장 EPAM Indigo 엔진으로 표준 ChemDraw `<CDXML>`을 생성해 복사합니다. 반대로 복사한 CDXML을 **`Paste Structure`** 로 Excel·Word·PowerPoint에 가져올 수도 있습니다. |
| **Word / PowerPoint 캔버스 (`Copy SVG ∨ ➔ Copy KET`)** | 무손실 Ketcher JSON(`KET`)을 복사해 Word · PowerPoint · Ketcher 간 반응식과 2D 좌표를 손실 없이 옮깁니다. |

<FeatureMedia id="powerpoint-slide-svg-animation" />

## 3. 🔬 분자 정보 상세창 (`Molecule Info`) & 5가지 서식 내보내기

구조식 셀이나 그림을 **우클릭 ➔ `Chemical Structure ➔ Copy Molecule Info`** (또는 상단 리본의 **`[Molecule Info]`** 메뉴)로 선택하면 분자의 모든 물리화학적 특성을 확인하고 원하는 서식으로 즉시 복사할 수 있습니다. **`Detailed Molecule Info Window...`** 창을 열면 상단 2D 구조 미리보기 썸네일, 행별 **`[Copy]`** 버튼, 하단 서식 선택 드롭다운을 갖춘 표준 Windows 상세 창이 표시됩니다:

<FeatureMedia id="common-molecule-info" />

### 한눈에 확인 가능한 주요 물성 지표
1. **Substance Name (물질명):** 내장 115종 사전 및 30일 로컬 캐시는 오프라인으로 즉시 표시(`Aspirin`)됩니다. 미등록 물질은 창을 열 때 SMILES를 자동 전송하지 않으며, **`[SMILES]` ➔ `[Online Lookup: ON]`** 상태에서 창 안의 **`[Lookup Name on PubChem]`** 버튼을 직접 눌렀을 때만 PubChem을 조회합니다.
2. **Chemical Formula (화학식):** 표준 Hill 표기법 (`C9H8O4`)
3. **Molecular Weight (분자량):** 평균 분자량 (`180.16 g/mol`)
4. **Monoisotopic Mass (정밀 질량):** 질량분석(HRMS)용 단일동위원소 질량 (`180.0423 Da`)
5. **LogP & TPSA:** 옥탄올/물 분배계수(`1.31`) 및 위상 극성 표면적(`63.60 Å²`)
6. **고리 · 방향족성 · 3D 복잡도:** 중원자 수(`13`), 전체 고리(`1`), 방향족 고리(`1`), 3D 입체 비율(`Fsp3: 0.11`)
7. **표준 식별자 3종:** Canonical SMILES, IUPAC InChI, 27자리 InChIKey

::: tip R-그룹 · 쿼리 및 계산 불가 물성 안전 표시
R-기(`*`, `[R1]`)가 포함된 쿼리 구조, 다성분 반응식, 또는 Crippen LogP·Ertl TPSA 파라미터를 계산할 수 없는 전이금속·유기금속 착물의 경우 `Molecule Info` 창과 요약 포맷은 오해를 유발하는 `0.00` 대신 `—` (12열 TSV 복사에서는 빈 셀)로 안전하게 표시합니다.
:::

### 📋 붙여넣을 곳에 맞춰 골라 쓰는 5가지 일괄 복사 서식

우클릭 메뉴나 상세창 하단의 **`Copy All`** 버튼(드롭다운에서 서식 선택)을 눌러 아래 5가지 서식 중 하나로 복사할 수 있습니다:

#### ① 표의 첫 행을 만들 때 — 12열 헤더 + 데이터 표 복사 (`Copy All Summary (Text)`)
12가지 물성 **헤더 행**(1행)과 **데이터 행**(2행)이 탭 구분(TSV) 및 서식 있는 HTML 표로 동시에 복사됩니다. 빈 엑셀 영역이나 워드 본문에 <kbd>Ctrl</kbd> + <kbd>V</kbd>로 붙여넣으면 헤더가 달린 깔끔한 12열 표가 즉시 만들어집니다:
```text
Name	Formula	MW (g/mol)	Exact Mass	LogP	TPSA (Å²)	Heavy Atoms	Rings	Aromatic Rings	Fsp3	SMILES	InChIKey
Aspirin	C9H8O4	180.16	180.0423	1.31	63.6	13	1	1	0.11	CC(=O)Oc1ccccc1C(=O)O	BSYNRYMUTXBXSQ-UHFFFAOYSA-N
```

#### ② 기존 표 아래 행에 계속 이어 붙일 때 — 데이터 행만 복사 (`Copy as Excel Row (TSV Columns)`)
헤더 없이 **12열 데이터 값만** 복사됩니다. 이미 만들어 둔 엑셀 시트나 워드 표(Table)의 다음 빈 행에 <kbd>Ctrl</kbd> + <kbd>V</kbd>로 붙여넣으면 각 칸(열)으로 자동 분할되어 들어갑니다:
```text
Aspirin	C9H8O4	180.16	180.0423	1.31	63.6	13	1	1	0.11	CC(=O)Oc1ccccc1C(=O)O	BSYNRYMUTXBXSQ-UHFFFAOYSA-N
```

#### ③ 파워포인트 슬라이드 & 실험 섹션 요약용 (`Copy as Multi-Line List`)
슬라이드 텍스트 상자나 보고서에 붙여넣기 좋은 줄바꿈 요약 목록으로 복사됩니다:
```text
Substance Name: Aspirin
IUPAC Name: 2-acetyloxybenzoic acid
Formula: C9H8O4
Molecular Weight: 180.16 g/mol
Exact Mass: 180.0423
LogP: 1.31
TPSA: 63.6 Å²
Heavy Atoms: 13
Rings (Total / Aromatic): 1 / 1
Fraction Csp3 (Fsp3): 0.11
SMILES: CC(=O)Oc1ccccc1C(=O)O
InChI: InChI=1S/C9H8O4/c1-6(10)13-8-5-3-2-4-7(8)9(11)12/h2-5H,1H3,(H,11,12)
InChIKey: BSYNRYMUTXBXSQ-UHFFFAOYSA-N
```

#### ④ 노션(Notion) · GitHub · 전자연구노트(ELN)용 (`Copy as Markdown Table`)
```markdown
| Property | Value |
| :--- | :--- |
| **Substance Name** | Aspirin |
| **IUPAC Name** | 2-acetyloxybenzoic acid |
| **Formula** | C9H8O4 |
| **Molecular Weight** | 180.16 g/mol |
| **Exact Mass** | 180.0423 |
| **LogP** | 1.31 |
| **TPSA** | 63.6 Å² |
| **Heavy Atoms** | 13 |
| **Rings (Total / Aromatic)** | 1 / 1 |
| **Fraction Csp3 (Fsp3)** | 0.11 |
| **SMILES** | `CC(=O)Oc1ccccc1C(=O)O` |
| **InChI** | `InChI=1S/C9H8O4/c1-6(10)13-8-5-3-2-4-7(8)9(11)12/h2-5H,1H3,(H,11,12)` |
| **InChIKey** | `BSYNRYMUTXBXSQ-UHFFFAOYSA-N` |
```

#### ⑤ 파이썬(Python) · 데이터 분석 연동용 (`Export as JSON`)
상세 정보 창(`Detailed Molecule Info Window...`) 하단 드롭다운에서 **`JSON`** 항목을 고르고 **`[Copy All]`** 버튼을 클릭하면 (또는 아무 행이나 우클릭 ➔ **`Copy All (JSON)`**) 모든 물리화학 지표가 구조화된 JSON 포맷으로 복사됩니다:
```json
{
  "name": "Aspirin",
  "iupacName": "2-acetyloxybenzoic acid",
  "formula": "C9H8O4",
  "molecularWeight": 180.16,
  "exactMass": 180.0423,
  "logP": 1.31,
  "tpsa": 63.6,
  "heavyAtomCount": 13,
  "ringCount": 1,
  "aromaticRingCount": 1,
  "fsp3": 0.11,
  "smiles": "CC(=O)Oc1ccccc1C(=O)O",
  "inchi": "InChI=1S/C9H8O4/c1-6(10)13-8-5-3-2-4-7(8)9(11)12/h2-5H,1H3,(H,11,12)",
  "inchiKey": "BSYNRYMUTXBXSQ-UHFFFAOYSA-N"
}
```

::: tip 상세 정보 창의 6번째 서식: `Compact Summary` (한 줄 요약)
**`Detailed Molecule Info Window...`** 하단 서식 드롭다운에는 **`Compact Summary`** 옵션도 포함되어 있습니다. `|` 구분자로 이어진 단일 줄(`Name: Aspirin | Formula: C9H8O4 | MW: 180.16 g/mol | ...`)로 복사되어 짧은 메모나 로그 기록에 편리합니다.
:::

## 🚀 다음 단계로 이어서 보기

- [**33개 엑셀 함수 전체 개요**](/ko/excel/formulas) — 33종 전체 엑셀 화학 함수의 입력·출력 규격 및 공용 렌더링 옵션 레퍼런스
- [**자주 묻는 질문 (FAQ)**](/ko/guide/faq) — 설치·실행, 엑셀 수식, 스타일·벡터 연동, 로컬 실행 및 네트워크 보안 관련 핵심 Q&A
