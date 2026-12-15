---
prev:
  text: 시작하기
  link: /ko/guide/getting-started
next:
  text: 3D 단백질 뷰어 & GLB 모델
  link: /ko/editor/molstar
---

# 2D 구조 및 합성 반응식 직접 그리기 (Ketcher)

상단 **`[SMILES]`** 리본 탭에서 분자와 다단계 합성 반응식을 새로 그리거나, **이미 문서/셀에 삽입된 구조식을 더블클릭**해 다시 열어 그 자리에서 수정하는 방법입니다.

<FeatureMedia id="common-ketcher-2d" />

::: tip 💡 Excel · Word · PowerPoint 공통 양방향(Round-Trip) 편집
* **더블클릭 제자리 수정 & 인셀 일치:** 엑셀 셀이나 워드·파워포인트에 들어간 분자 그림을 **더블클릭하면 스케처가 다시 열리며**, 인셀과 동일한 케쿨레(교대 이중결합) · 가로 레이아웃 및 적용된 스타일(`preset=acs` 흑백, `preset=textbook` 전탄소 표기 등)이 자동으로 동기화됩니다.
* **상단 바 · ChemDraw 단축키 모드 & 물성 계산:** 상단 바에서 **`Keymap: ChemDraw` / `Ketcher`** (기본값: ChemDraw 단축키), **`?`** (오프라인 단축키 치트시트), **`Background: Transparent` / `White`**, **`Cancel`**, **`Apply`** 를 선택할 수 있으며, 화학식·분자량(MW)·정밀질량은 Ketcher 내부의 **Calculated Values** 도구 또는 오피스 리본의 **`[Molecule Info]`** 에서 확인할 수 있습니다.
* **오프라인 로컬 실행:** 외부 네트워크 연결 없이 내 PC 안에서만 작동합니다.
:::

## 1. 3단계로 그리기 & 수정하기

### Step 1. 편집기 열기
* **새로 그리기:** Excel에서는 상단 **`[SMILES]`** ➔ **`[Insert / Edit In-cell]`** 또는 **`[Insert / Edit Float]`**, Word · PowerPoint에서는 **`[Insert / Edit Structure]`** 버튼을 클릭합니다.
* **기존 분자 고치기:** 엑셀 셀이나 워드·파워포인트에 들어간 분자 그림을 **마우스로 더블클릭**합니다.

### Step 2. 분자 및 합성 반응식 스케치
* **결합 & 고리 템플릿 (좌측 도구 모음):** 단일·이중·삼중 결합, 입체 결합(쐐기/점선), 벤젠·사이클로헥산 등 자주 쓰는 고리를 클릭해 배치합니다.
* **원자 선택 (우측 도구 모음):** `C`, `N`, `O`, `S`, `P`, 할로겐 원소 및 주기율표 전체 원소를 선택합니다.
* **화학 반응식 그리기:** 화살표 도구(`➔`)와 플러스(`+`), 텍스트(`T`) 도구를 사용해 시약(H₂SO₄), 온도(55 °C), 수율 등이 포함된 전체 반응 경로를 그릴 수 있습니다.

### Step 3. 배경 선택 후 문서에 반영 (`Ctrl + Enter`)
* 상단 바에서 **`[Background: White]`** (일반 문서/시트용 흰색 배경) 또는 **`[Background: Transparent]`** (다크 모드 슬라이드/색상 셀용 투명 배경)를 선택합니다.
* <kbd>Ctrl</kbd> + <kbd>Enter</kbd> (또는 우측 상단 **`Apply to Cell / Document / Slide`** 버튼)를 누르면 문서나 셀에 고해상도 구조식이 즉시 들어갑니다!

## 2. Excel vs. Word · PowerPoint 저장 방식 비교

<FeatureMedia id="excel-reactions-ket" />

호스트 Office 앱 특성에 맞춰 Excel은 깔끔한 표준 수식만 유지하고, Word · PowerPoint는 무손실 캔버스 좌표 전체를 보존합니다:

| 구분 | 단일 분자 · 단일 화살표 `>>` 반응식 | 다단계 · 주석 포함 반응식 (텍스트 · 도형 · R-그룹 · 다중 화살표) |
| :--- | :--- | :--- |
| **Excel (`Insert / Edit In-cell` / `Insert / Edit Float`)** | **`Insert / Edit In-cell`** 클릭 시 빈 셀에는 `=SMILES2IMG("...")` 저장, `=SMILES2IMG("...")`·`=SMILES2IMG(A2)` 제자리 수정, 평문·`="..."` 셀은 문자열 유지 (`INCHI2SMILES`·`NAME2SMILES`·`CAS2SMILES` 등 변환·계산 수식은 원본 보호를 위해 경고 후 차단) | 작업물을 잃지 않고 독립 **Freeform 2D Picture (KET)**(`xlFreeFloating`)로 삽입할지 예/아니오 안내 — 또는 **`Insert / Edit Float`** 버튼으로 독립 KET 그림 직접 삽입·편집 |
| **Word / PPT 저장** | 고해상도 이미지 + SMILES/KET 메타데이터 | 고해상도 이미지 + 무손실 KET JSON 메타데이터 (화살표·텍스트·좌표 전체 보존) |
| **더블클릭 재편집** | 분자 구조 및 `>>` 반응식 복원 | Excel 독립 2D 그림(KET) 및 Word · PowerPoint에서 화살표 각도, 텍스트 위치까지 원래대로 복원 |

## 3. 주요 조작 및 편집기 단축키 (`Keymap: ChemDraw` 기본값)

편집기는 기본적으로 **`Keymap: ChemDraw`** 모드로 열립니다 (상단 바 토글 버튼으로 언제든 **`ChemDraw` ↔ `Ketcher`** 전환 가능, <kbd>?</kbd> 키로 오프라인 단축키 치트시트 열기):

| 조작 / 단축키 | 적용 모드 | 설명 |
| :--- | :---: | :--- |
| **리본 `[Insert / Edit]` / 더블클릭** | 공통 | 새 구조식 그리기 또는 삽입된 분자·반응식 제자리 수정 |
| <kbd>Ctrl</kbd> + <kbd>Enter</kbd> / <kbd>Esc</kbd> | 공통 | 문서/셀에 적용 (`Ctrl+Enter`) 또는 팝업 닫기 · 취소 (`Esc`) |
| <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>K</kbd> | ChemDraw | 구조 정렬 Clean Up (2D 레이아웃; Ketcher 모드: <kbd>Ctrl</kbd>+<kbd>L</kbd>) |
| <kbd>Space</kbd> | ChemDraw | 편집기를 닫지 않고 선택 도구로 복귀 또는 전체 선택 토글 |
| <kbd>Enter</kbd> *(원자·결합 호버)* | ChemDraw | 커서 위 원자/결합 속성 편집 창 열기 (Ketcher 모드: <kbd>/</kbd>) |
| <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>F</kbd> / <kbd>V</kbd> | ChemDraw | 좌우 / 상하 반전 (Ketcher 모드: <kbd>Alt</kbd>+<kbd>H</kbd>/<kbd>V</kbd>) |
| <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>X</kbd> / <kbd>Ctrl</kbd> + <kbd>Alt</kbd> + <kbd>C</kbd> | ChemDraw | 구조 검증 (`Ctrl+Shift+X`) 또는 SMILES 즉시 복사 (`Ctrl+Alt+C`) |
| <kbd>c</kbd> <kbd>n</kbd> <kbd>o</kbd> <kbd>s</kbd> <kbd>p</kbd> <kbd>f</kbd> <kbd>l</kbd>(Cl) <kbd>b</kbd>(Br) <kbd>i</kbd> | 공통 | 원자 호버 단축키; 캔버스에 `Boc`, `Ph`, `CF3`, `OAc` 타이핑 시 약어 자동완성 |
| <kbd>1</kbd> / <kbd>2</kbd> / <kbd>3</kbd> / <kbd>4</kbd> 및 <kbd>?</kbd> | 공통 | 단일(쐐기/점선 순환)·이중·삼중·방향족 결합; <kbd>?</kbd>로 오프라인 단축키 치트시트 열기 |

## 🚀 다음 단계로 이어서 보기

- [**Mol\* 3D 단백질 · 결정 뷰어**](/ko/editor/molstar) — PDB 코드(예: 1CRN, 6LU7)로 3D 단백질 리본 및 리간드 결합 포켓 캡처하기
- [**출판 스타일 · SVG · 물성 복사**](/ko/editor/publishing) — 그린 분자나 반응식을 논문용 흑백으로 바꾸거나 `[Copy PNG ∨]`에서 SVG, `[Copy SMILES ∨]`에서 CDXML · KET 복사하기
