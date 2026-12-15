# 반응식 (`>>` · `>촉매>` Reaction SMILES)

표준 Daylight 반응식 SMILES(`반응물>>생성물` 또는 `반응물>시약>생성물`)를 **`=SMILES2IMG`** (Excel 2016~2021은 **`=SMILES2IMG.FLOAT`**)로 엑셀 셀 안에 바로 렌더링하고, 오프라인 **Ketcher 2D**로 편집하거나 학술지 흑백·하이라이트 스타일을 적용할 수 있습니다.

<FormulaTable
  title="반응식 SMILES 시트"
  :columns='["반응식 SMILES", "수식"]'
  :rows='[
    { input: "O=C(O)c1ccccc1O.CC(=O)OC(=O)C>>CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A2)", desc: "아스피린 아세틸화 반응식(>>) 표준 컬러 렌더링", out: "컬러 반응식" },
    { input: "CC(=O)O.OCC>[H+]>CC(=O)OCC.O", formula: "=SMILES2IMG(A3, \"theme=bw\")", desc: "화살표 위 촉매 포함 ACS 흑백 반응식 렌더링", out: "흑백 반응식" }
  ]'
/>

<FeatureMedia id="excel-reactions-ket" />

## 1. Excel에서 반응식 SMILES 그리기 및 편집하기

1. 대상 셀을 선택하고 상단 리본에서 **`[SMILES]` ➔ `[Insert / Edit In-cell]`** 을 클릭합니다(또는 `A2` 셀에 `CC(=O)O.OCC>[H+]>CC(=O)OCC.O`를 적고 `B2`에 `=SMILES2IMG(A2)` 입력).
2. 오프라인 **Ketcher 2D 편집기**에서 반응물, `+`, 단일 반응 화살표(`➔`), 생성물을 그립니다.
3. <kbd>Ctrl</kbd> + <kbd>Enter</kbd> 를 누르면 깔끔한 반응식 SMILES가 `=SMILES2IMG("...")` (Excel 2016~2021은 `=SMILES2IMG.FLOAT("...")`) 수식으로 삽입됩니다.
4. 추후 해당 셀을 **더블클릭**하면 Ketcher 2D가 다시 열려 반응물·생성물을 바로 수정할 수 있습니다.

::: tip 셀 수식(`=SMILES2IMG`) vs. 독립 Freeform 2D Picture (KET)
Excel 셀 수식은 표 정렬·필터와 가벼운 수식 호환성을 위해 **SMILES로 변환 가능한 구조**(단일 분자 및 단순 단일 화살표 `>>` 반응식)만 허용합니다.

엑셀 시트 위에서 **촉매·온도 텍스트 주석, 다단계 반응 화살표, R-그룹 스캐폴드(`R1`/`R2`), 고분자 괄호, 자유 2D 레이아웃**이 필요할 때는 독립 2D 그림(KET)을 사용하세요:
* **직접 삽입·편집:** **`[SMILES]` ➔ `[Insert / Edit Float]`** (또는 셀 우클릭 ➔ **`Chemical Structure` ➔ `Insert / Edit Float...`**)를 클릭하면 표의 열 너비·행 높이 조절에도 비율이 찌그러지지 않는 셀 비귀속(`xlFreeFloating`) KET 그림으로 삽입됩니다(기존 부동 2D 그림 선택 시 제자리 재편집).
* **자동 폴백 구제:** 일반 인셀 모드(`Insert / Edit In-cell`)나 `Paste Structure`에서 비-SMILES 요소를 그리거나 붙여넣어도 작업 내용을 잃지 않고 **Freeform 2D Picture (KET)** 로 삽입할지(기존 셀 수식 보존) 또는 Ketcher로 돌아갈지 예/아니오로 안내합니다.
* 삽입된 독립 2D 그림에서도 [**Word**](/ko/word/structures) · [**PowerPoint**](/ko/powerpoint/slides-structures)와 똑같이 **더블클릭 재편집**, **`Copy SMILES / SVG / CDXML / KET`**, **`Molecule Info`**, **`Style Editor / Style Presets`** 를 모두 사용할 수 있습니다.
:::

## 2. 반응식에도 공용 `[style]` · `[highlight]` 바로 적용

`=SMILES2IMG` 와 `=SMILES2IMG.FLOAT` 의 모든 `key=value` 스타일 옵션과 3번째 `[highlight]` 인수는 반응물·화살표·시약·생성물 전체에 일괄 적용됩니다:

| 활용 상황 | 엑셀 수식 | 결과 |
| :--- | :--- | :--- |
| **표준 컬러 (투명 배경)** | `=SMILES2IMG(A2)` | 원소별 색상 (`O` 빨강, `N` 파랑) + 투명 배경 기본 렌더링 |
| **논문 투고용 ACS 흑백** | `=SMILES2IMG(A2, "theme=bw")` | 학술지 투고 및 특허 명세서용 순수 흑백 반응식 |
| **부분구조 하이라이트** | `=SMILES2IMG(A2, , "c1ccccc1")` | 반응물과 생성물 양쪽의 일치 골격을 동시 강조 |
| **다크 슬라이드 / 대시보드용 흰색** | `=SMILES2IMG(A2, "theme=dark bg=#0F172A")` | 어두운 배경 위 선명한 흰색 화살표·결합선 + 헤테로원자 |
| **구버전 Excel (2016~2021)** | `=SMILES2IMG.FLOAT(A2, "theme=bw")` | 셀 크기 연동 부동 반응식 그림 (`xlMoveAndSize`) |

## 3. SVG · ChemDraw (CDXML) · Ketcher (KET) 내보내기

렌더링된 반응식 셀을 선택하고 **SMILES** 탭을 여세요.

* **Copy PNG** 버튼으로 투명 이미지를 복사할 수 있습니다. 화살표에서는 Illustrator·Inkscape·PowerPoint용 **Copy Vector SVG**를 선택합니다.
* **`Copy SMILES ∨` ➔ `Copy CDXML (ChemDraw)`**: ChemDraw에서 편집하거나 **`Paste Structure`**로 다시 붙여넣을 수 있는 `<CDXML>` 복사
* **`Copy SMILES ∨` ➔ `Copy KET (Ketcher)`**: Word·PowerPoint 또는 웹 Ketcher로 옮길 수 있는 KET JSON 복사

## 관련 가이드

- [**스타일 · 하이라이트**](/ko/excel/styles-reactions) — `SMILES2IMG` · `SMILES2IMG.FLOAT` 공용 13종 `[style]` 키 및 `[highlight]` 전체 정리
- [**SMILES · InChI**](/ko/excel/structures) — 대량 SMILES/InChI 구조식 표 및 엄격 표기법 분리 안내
- [**Ketcher 2D 편집기 상세 매뉴얼**](/ko/editor/) — 반응 화살표, 원자 매핑, 입체 중심 그리기 단축키 안내
