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
* **더블클릭 제자리 수정:** 엑셀 셀이나 워드·파워포인트에 들어간 분자 그림에는 원본 화학 좌표가 보존되어 있어, **언제든 더블클릭하면 스케처가 다시 열려 이어서 수정**할 수 있습니다.
* **배경 전환 & 물성 계산:** 상단 바에서 **`Background: Transparent` / `Background: White`**, **`Cancel`**, **`Apply`** 를 선택할 수 있으며, 화학식·분자량(MW)·정밀질량 계산은 Ketcher 내부의 **Calculated Values** 도구 또는 오피스 리본의 **`[Molecule Info]`** 에서 확인할 수 있습니다.
* **오프라인 로컬 실행:** 외부 네트워크 연결 없이 내 PC 안에서만 작동합니다.
:::

## 1. 3단계로 그리기 & 수정하기

### Step 1. 편집기 열기
* **새로 그리기:** Excel · Word · PowerPoint 모두 상단 **`[SMILES]`** ➔ **`[Insert / Edit Structure]`** 버튼을 클릭합니다.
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
| **Excel (`Insert / Edit Structure ∨`)** | 상단 클릭 시 셀에 `=SMILES2IMG("...")` 저장 | 작업물을 잃지 않고 독립 **Freeform 2D Picture (KET)**(`xlFreeFloating`)로 삽입할지 예/아니오 안내 — 또는 **`∨` ➔ `Insert Freeform 2D Picture (KET)`** 로 직접 삽입 |
| **Word / PPT 저장** | 고해상도 이미지 + SMILES/KET 메타데이터 | 고해상도 이미지 + 무손실 KET JSON 메타데이터 (화살표·텍스트·좌표 전체 보존) |
| **더블클릭 재편집** | 분자 구조 및 `>>` 반응식 복원 | Excel 독립 2D 그림(KET) 및 Word · PowerPoint에서 화살표 각도, 텍스트 위치까지 원래대로 복원 |

## 3. 주요 조작 및 편집기 단축키

| 조작 / 단축키 | 기능 | 설명 |
| :--- | :--- | :--- |
| **리본 `[Insert / Edit]`** | **편집기 열기** | 현재 선택한 셀이나 커서 위치에 새 구조식 그리기 |
| **마우스 더블클릭** | **제자리 수정** | 이미 삽입된 분자나 반응식을 다시 열어 바로 수정하기 |
| <kbd>Ctrl</kbd> + <kbd>Enter</kbd> | **문서에 적용 (Apply)** | 그린 내용을 문서/셀에 즉시 반영하고 창 닫기 |
| <kbd>Ctrl</kbd> + <kbd>Z</kbd> / <kbd>Y</kbd> | **실행 취소 / 다시 실행** | 방금 그린 결합이나 원자 되돌리기 |
| <kbd>Esc</kbd> | **취소** | 변경 사항을 반영하지 않고 편집기 닫기 |

## 🚀 다음 단계로 이어서 보기

- [**Mol\* 3D 단백질 · 결정 뷰어**](/ko/editor/molstar) — PDB 코드(예: 1CRN, 6LU7)로 3D 단백질 리본 및 리간드 결합 포켓 캡처하기
- [**출판 스타일 · SVG · 물성 복사**](/ko/editor/publishing) — 그린 분자나 반응식을 논문용 흑백으로 바꾸거나 `[Copy SVG ∨]`로 SVG · CDXML · KET 복사하기
