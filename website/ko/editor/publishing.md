---
prev:
  text: 3D 단백질 뷰어 & GLB 모델
  link: /ko/editor/molstar
next:
  text: WebView2 로딩 오류
  link: /ko/editor/troubleshooting/webview2-loading
---

# 라이브 스타일 편집기 · 논문/교육/특허/다크 프리셋 · WYSIWYG SVG 내보내기

Excel 시트, Word 논문·시험지, PowerPoint 발표 자료 전체의 구조식을 **실시간 프리뷰 Style Editor**로 미세 조정하거나 **ACS 1996 흑백·컬러 · 특허 굵은 흑백 · 교과서(All-C) · 시험지 완전 전개(Full H) · 발표 굵은 컬러 · 다크 슬라이드** 9종 프리셋으로 일괄 변환하고, **스타일이 그대로 반영된 WYSIWYG SVG 벡터 · ChemDraw CDXML · Ketcher KET** 및 **12열 물성 표**를 복사하는 방법입니다.

## 1. 🎨 라이브 프리뷰 Style Editor & 9종 퀵 프리셋 (`Styles` 그룹)

논문 투고, 학위논문·과제 제안서, 고등학교·대학교 시험지·학습지 제작, 특허 출원 도면, 다크 테마 발표 전환 시 분자 구조식을 하나씩 다시 그릴 필요가 없습니다. Excel · Word · PowerPoint 공통 리본의 **`Structure Tools` 왼편에 독립 배치된 `[SMILES]` ➔ `Styles` 그룹**에서 모든 스타일 도구를 1-클릭으로 실행할 수 있습니다:

* **좌측 대형 `Customize Style` 버튼 클릭** 또는 **우클릭 ➔ `Chemical Structure ➔ Edit Style...`:** 실시간 EPAM Indigo 미리보기, 3×3 구성의 9종 프리셋 버튼(`Standard`, `ACS 1996`, `ACS Color`, `Patent`, `Textbook`, `Exam / Full H`, `Slide Bold`, `Dark Pastel`, `Dark White` — 수식 호환 `preset=wiley` 포함), 선 굵기·이중결합 간격·여백·회전 슬라이더, CIP 입체 라벨, **듀얼 모드 하이라이트 선택기**(**`Exact Atoms (@)`**로 클릭·결합 클릭·고리 더블클릭·드래그/`Shift+드래그`/`Alt+드래그` 시 원하는 부위만 정확히 강조, **`Pattern (SMARTS)`** 및 `Motifs ▾`로 동일 작용기·다중 분자 패턴 매칭), 양방향 `key=value` 동기화를 제공하는 **Style Editor** 창을 엽니다.
* **우측 3×3 프리셋 아이콘 그리드 클릭:** **Standard · ACS 저널**, **특허 · 교육/시험지**, **발표 · 다크 모드** 3개 열로 정리된 9종 퀵 프리셋을 드롭다운 없이 선택 영역(또는 시트/문서/발표 전체)에 즉시 1-클릭 적용합니다:

| `Styles` 3×3 퀵 프리셋 | 시각 규격 & 스타일 | 추천 활용처 | 대응하는 엑셀 수식 |
| :--- | :--- | :--- | :--- |
| **🎨 `Standard Color`** | 투명 배경 + IUPAC 표준 CPK (`weight=1.5`) | 일반 보고서, 엑셀 표, 밝은 슬라이드 | `=SMILES2IMG(A2)` |
| **✒️ `ACS Journal (1996 B&W)`** | 투명 배경 + 순수 흑백 (`weight=1.0`, `spacing=18`) | ACS · RSC · Nature 흑백 논문 투고 및 인쇄 | `=SMILES2IMG(A2, "preset=acs")` |
| **🎨 `ACS Journal (1996 Color)`** | 투명 배경 + ACS 얇은 선(`weight=1.0`, `spacing=18`) + CPK 원소 컬러 | 컬러 저널, TOC/Graphical Abstract, 석·박사 학위논문, 연구제안서 | `=SMILES2IMG(A2, "preset=acs-color")` |
| **⚖️ `Patent (Bold B&W)`** | 투명 배경 + 굵은 흑백 (`weight=1.8`, `spacing=20`, `carbon=methyl`) | USPTO · EPO · KIPO 특허 명세서 및 스캔 도면 | `=SMILES2IMG(A2, "preset=patent")` |
| **📖 `Textbook (All-C Color)`** | 투명 배경 + CPK 컬러 + 모든 탄소 명시 (`carbon=all`, `weight=1.5`) | 고교 수업 PPT, 대학 일반화학·생화학 교재·레포트 (`CH₃`/`CH₂`/`CH`) | `=SMILES2IMG(A2, "preset=textbook")` |
| **📝 `Exam / Expanded (Full H B&W)`** | 투명 배경 + 인쇄 선명 흑백 (`weight=1.4`, `carbon=all`, 모든 `-H` 결합 전개) | 고등학교 화학 내신·수능 시험지, 공유결합 학습지, 일반화학 퀴즈 | `=SMILES2IMG(A2, "preset=expanded")` |
| **📊 `Presentation (Bold Color)`** | 투명 배경 + 굵은 CPK 컬러 (`weight=2.0`) | 밝은 발표 슬라이드, 학회 포스터 | `=SMILES2IMG(A2, "preset=slide")` |
| **🌙 `Dark Slide (Pastel Color)`** | 투명 배경 + 고대비 파스텔 CPK + 흰색 탄소 (`weight=2.0`) | 어두운 학회 발표 슬라이드 (`#0F172A` / `#1E293B`) | `=SMILES2IMG(A2, "preset=dark")` |
| **⬜ `Dark Slide (Pure White)`** | 투명 배경 + 순백 단색 굵은 선 (`weight=2.0`) | 다크 슬라이드, 칠판형 강의, 저대비 빔프로젝터 | `=SMILES2IMG(A2, "preset=dark-mono")` |
| **⚙️ `Customize Style... (Preview)`** | 라이브 프리뷰 **Style Editor** 열기 (`preset=wiley`, 커스텀 `bg=`/`ink=`/`label=`/`rot=`/`align=`/`[highlight]`) | 저널 맞춤 세부 스타일링 & 실시간 확인 | 13종 `[style]` 키 + `[highlight]` 전체 |

### 프로그램별 적용 범위 & 메타데이터 보존
* **📗 Excel:** 선택한 수식 셀 영역(또는 **현재 시트 전체**)의 2번째 `[style]` 인수(Style Editor에서는 3번째 `[highlight]` 포함)를 갱신하며, 기존 `label=`, `rot=`, `align=`, 동적 표현식, `[highlight]`를 무손실 보존합니다.
* **📘 Word:** 선택한 영역(또는 **워드 문서 전체**)의 2D 구조식을 일괄 재렌더링하고 `Title`에 `STYLE:` / `HL:` 메타데이터를 함께 저장합니다. 이후 더블클릭으로 Ketcher에서 분자를 수정해도 적용해 둔 스타일과 하이라이트가 자동 유지됩니다.
* **📙 PowerPoint:** 선택한 도형(또는 **프레젠테이션 전체 슬라이드**)의 2D 구조식을 일괄 재렌더링하고 `Shape.Tags`와 `Title`에 `STYLE` / `HL`을 영구 보존해 Ketcher 재편집 시에도 슬라이드 테마가 유지됩니다.

<FeatureMedia id="word-ch6-publication-finish" />

## 2. 투명 PNG·벡터 SVG·CDXML·KET 복사

일반 화면 캡처(PNG/JPG 비트맵)는 학회 포스터처럼 크게 확대하거나 인쇄할 때 가장자리가 흐려지거나 픽셀이 깨집니다.  
구조를 선택하고 **[SMILES] → Copy PNG 화살표 → Copy Vector SVG**를 선택하세요. 선택한 구조의 스타일과 하이라이트가 반영됩니다. 투명 PNG는 **Copy PNG** 버튼으로, ChemDraw CDXML·Ketcher KET는 **Copy SMILES** 화살표에서 복사합니다. 우클릭 **Chemical Structure**에서도 지원합니다.

| 출력 포맷 & 대상 프로그램 | 활용 방법 및 장점 |
| :--- | :--- |
| **Adobe Illustrator / Inkscape (`Copy Vector SVG`)** | <kbd>Ctrl</kbd> + <kbd>V</kbd>로 붙여넣으면 개별 결합선(Path)과 원자 텍스트가 살아있는 벡터 객체로 들어가 선 굵기·색상을 자유롭게 재편집할 수 있습니다. |
| **학회 포스터 · 웹 에디터 (`Copy Vector SVG`)** | A0 대형 포스터로 확대해도 선명하며, `image/svg+xml`과 `<svg>` XML 텍스트가 함께 복사되어 VS Code/HTML에도 바로 붙여넣을 수 있습니다. |
| **Office 슬라이드와 문서 (`Copy Image (PNG)`)** | 선택한 스타일과 하이라이트를 투명 PNG로 복사합니다. PowerPoint에 붙여넣으면 슬라이드 배경이 비칩니다. 구형 비트맵 전용 앱은 흰색 대체 이미지를, Dark Slide 스타일에서는 짙은 슬레이트색 대체 이미지를 받습니다. |
| **ChemDraw 양방향 연동 (`Copy SMILES ∨ ➔ Copy CDXML`)** | 내장 EPAM Indigo 엔진으로 **바이너리 CDX (`ChemDraw Interchange Format`) · UTF-8 CDXML · MDLCT · `<CDXML>` 텍스트**를 Windows 클립보드에 동시 등록합니다. ChemDraw에서 그대로 <kbd>Ctrl</kbd> + <kbd>V</kbd> 하면 즉시 편집 가능한 구조식으로 붙으며(메모장·코드 에디터에서는 `<CDXML>` 텍스트 유지), 반대로 ChemDraw에서 <kbd>Ctrl</kbd> + <kbd>C</kbd> 한 구조도 **`Paste Structure`** 로 Excel·Word·PowerPoint에 바로 가져올 수 있습니다. |
| **Word / PowerPoint 캔버스 (`Copy SMILES ∨ ➔ Copy KET`)** | 무손실 Ketcher JSON(`KET`)을 복사해 Word · PowerPoint · Ketcher 간 반응식과 2D 좌표를 손실 없이 옮깁니다. |

<FeatureMedia id="powerpoint-slide-svg-animation" />

## 3. 분자 정보와 6가지 복사 서식

리본에서 **Molecule Info**를 클릭하거나 셀·그림을 우클릭해 **Chemical Structure → Molecule Info...**를 선택하면 속성 창이 바로 열립니다. 행별 **Copy**, 2D 미리보기 메뉴, 하단 요약 서식 선택을 사용할 수 있습니다.

<FeatureMedia id="common-molecule-info" />

### 한눈에 확인 가능한 주요 물성 지표
1. **Substance Name (물질명):** 내장 115종 사전 및 30일 로컬 캐시는 오프라인으로 즉시 표시(`Aspirin`)됩니다. 미등록 물질은 창을 열 때 SMILES를 자동 전송하지 않으며, **`[SMILES]` ➔ `[Online Lookup: ON]`** 상태에서 창 안의 **`[Lookup Name & CAS on PubChem]`** 버튼을 직접 눌렀을 때만 PubChem을 조회합니다.
2. **Chemical Formula (화학식):** 표준 Hill 표기법 (`C9H8O4`)
3. **Molecular Weight (분자량):** 평균 분자량 (`180.16 g/mol`)
4. **Monoisotopic Mass (정밀 질량):** 질량분석(HRMS)용 단일동위원소 질량 (`180.0423 Da`)
5. **LogP & TPSA:** 옥탄올/물 분배계수(`1.31`) 및 위상 극성 표면적(`63.60 Å²`)
6. **고리 · 방향족성 · 3D 복잡도:** 중원자 수(`13`), 전체 고리(`1`), 방향족 고리(`1`), 3D 입체 비율(`Fsp3: 0.11`)
7. **표준 식별자 3종:** Canonical SMILES, IUPAC InChI, 27자리 InChIKey
8. **CAS Number:** 행의 **Copy** 또는 **Copy SMILES 화살표 → Copy CAS Number**를 사용합니다. 내장 사전과 30일 로컬 캐시는 오프라인에서 동작합니다. 예를 들어 아스피린은 `50-78-2`로 복사됩니다. 로컬에 없으면 해당 파일에서 허용한 경우에만 PubChem을 조회합니다. 반응식·쿼리 구조·거대분자는 CAS 조회 대상에서 제외됩니다.

::: tip R-그룹 · 쿼리 및 계산 불가 물성 안전 표시
R-기(`*`, `[R1]`)가 포함된 쿼리 구조, 다성분 반응식, 또는 Crippen LogP·Ertl TPSA 파라미터를 계산할 수 없는 전이금속·유기금속 착물의 경우 `Molecule Info` 창과 요약 포맷은 오해를 유발하는 `0.00` 대신 `—` (12열 TSV 복사에서는 빈 셀)로 안전하게 표시합니다.
:::

### 📋 붙여넣을 곳에 맞춰 골라 쓰는 6가지 일괄 복사 서식

**Molecule Info** 하단에서 서식을 선택하고 **Copy All**을 누릅니다. CAS가 있으면 Multi-Line List, Markdown Table, JSON, Compact Summary에 포함됩니다. 두 Excel 서식은 기존 12개 열을 사용합니다.

#### ① 표의 첫 행을 만들 때 — 12열 헤더 + 데이터 표 복사 (`Excel Table (With Header)`)
12가지 물성 **헤더 행**(1행)과 **데이터 행**(2행)이 탭 구분(TSV) 및 서식 있는 HTML 표로 동시에 복사됩니다. 빈 엑셀 영역이나 워드 본문에 <kbd>Ctrl</kbd> + <kbd>V</kbd>로 붙여넣으면 헤더가 달린 깔끔한 12열 표가 즉시 만들어집니다:
```text
Name	Formula	MW (g/mol)	Exact Mass	LogP	TPSA (Å²)	Heavy Atoms	Rings	Aromatic Rings	Fsp3	SMILES	InChIKey
Aspirin	C9H8O4	180.16	180.0423	1.31	63.6	13	1	1	0.11	CC(=O)Oc1ccccc1C(=O)O	BSYNRYMUTXBXSQ-UHFFFAOYSA-N
```

#### ② 기존 표 아래 행에 계속 이어 붙일 때 — 데이터 행만 복사 (`Excel Row (TSV)`)
헤더 없이 **12열 데이터 값만** 복사됩니다. 이미 만들어 둔 엑셀 시트나 워드 표(Table)의 다음 빈 행에 <kbd>Ctrl</kbd> + <kbd>V</kbd>로 붙여넣으면 각 칸(열)으로 자동 분할되어 들어갑니다:
```text
Aspirin	C9H8O4	180.16	180.0423	1.31	63.6	13	1	1	0.11	CC(=O)Oc1ccccc1C(=O)O	BSYNRYMUTXBXSQ-UHFFFAOYSA-N
```

#### ③ 파워포인트 슬라이드 & 실험 섹션 요약용 (`Multi-Line List`)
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

#### ④ 노션(Notion) · GitHub · 전자연구노트(ELN)용 (`Markdown Table`)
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
상세 정보 창(`Molecule Info`) 하단 드롭다운에서 **`JSON`** 항목을 고르고 **`[Copy All]`** 버튼을 클릭하면 (또는 아무 행이나 우클릭 ➔ **`Copy All (JSON)`**) 모든 물리화학 지표가 구조화된 JSON 포맷으로 복사됩니다:
```json
{
  "name": "Aspirin",
  "iupacName": "2-acetyloxybenzoic acid",
  "casNumber": "50-78-2",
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
**`Molecule Info`** 하단 서식 드롭다운에는 **`Compact Summary`** 옵션도 포함되어 있습니다. `|` 구분자로 이어진 단일 줄(`Name: Aspirin | Formula: C9H8O4 | MW: 180.16 g/mol | ...`)로 복사되어 짧은 메모나 로그 기록에 편리합니다.
:::

## 🚀 다음 단계로 이어서 보기

- [**22개 엑셀 함수 전체 개요**](/ko/excel/formulas) — 22종 전체 엑셀 화학 함수의 입력·출력 규격 및 공용 렌더링 옵션 레퍼런스
- [**자주 묻는 질문 (FAQ)**](/ko/guide/faq) — 설치·실행, 엑셀 수식, 스타일·벡터 연동, 로컬 실행 및 네트워크 보안 관련 핵심 Q&A
