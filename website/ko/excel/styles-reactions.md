# 스타일 · 부분구조 하이라이트

**`=SMILES2IMG`**, **`=NAME2IMG`**, **`=INCHI2IMG`** (및 각 `.FLOAT` 변형)까지 **6개 이미지 함수 전체가 동일한 3인수 규격** `(입력, [style], [highlight])` 을 공유합니다. 공백으로 구분하는 단일 `key=value` 스타일 문법과 전용 3번째 `[highlight]` 인수로 논문용 흑백, 다크 모드, 부분구조 강조, 원자 번호, 회전을 모든 수식에 일관되게 적용할 수 있습니다.

<FormulaTable
  title="스타일 · 하이라이트 시트"
  :columns='["SMILES", "수식"]'
  :rows='[
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A2, \"theme=bw\")", desc: "논문 투고용 ACS 흑백 선화 렌더링", out: "흑백 선화" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A3, \"theme=dark bg=#1E293B\")", desc: "어두운 셀 배경 위 선명한 흰색 결합선 + 헤테로원자 컬러", out: "다크 모드" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A4, , \"c1ccccc1\")", desc: "3번째 [highlight] 인수로 벤젠 부분구조 컬러 강조", out: "컬러 강조" }
  ]'
/>

## 1. 6개 이미지 함수 공용 3인수 구조

| 인수 | 위치 | 기본값 | 입력 가능한 값 |
| :--- | :---: | :--- | :--- |
| `입력` | 1번째 | *(필수)* | 순수 SMILES(반응식 `>>` 포함), 시약명/CAS, 또는 순수 InChI 셀 참조·문자열 |
| `[style]` | 2번째 | `""` | 아래 **표준 9종 키**의 공백 구분 `key=value` 옵션 (`theme=`, `bg=`, `ink=`, `hl-color=`, `label=`, `weight=`, `size=`, `rot=`, `align=`) |
| `[highlight]` | 3번째 | `""` | SMARTS/SMILES 부분구조 쿼리 또는 셀 참조(예: `$B$3`); 공백으로 여러 패턴 합집합 강조 (`"c1ccccc1 C(=O)[OH]"`) |

::: tip 순수 `key=value` · 공백 구분 규칙 (엄격한 `#VALUE!` 검증)
* `[style]` 인수의 모든 토큰은 **공백으로 구분된 `key=value`** 형식이어야 합니다(`"bw"` 같은 단독 플래그, `,`/`|`/`;`/`+` 구분자, 논리값/숫자 인수는 허용하지 않음).
* 알 수 없는 키, 잘못된 색상·각도·프리셋, 또는 `[highlight]` / `align=`의 잘못된 SMARTS 문법은 조용히 무시하지 않고 즉시 **`#VALUE!`**를 반환하며 **`[SMILES]` ➔ `[Diagnostics]`**에 원인을 기록합니다.
* **`theme=`와 `bg=`는 완전 직교(순서 무관):** `"theme=dark bg=#1E293B"`과 `"bg=#1E293B theme=dark"`은 정확히 동일합니다. 같은 키를 중복 지정하면 CSS처럼 **마지막 값이 우선**하며, **`label=`**만 예외적으로 **합집합 누적**됩니다(`"label=num label=stereo"` ≡ `"label=num,stereo"`).
:::

## 2. 실전 스타일 · 하이라이트 · 변형 매트릭스

<FeatureMedia id="excel-style-matrix" />

| 원하는 스타일 | 수식 예시 | 시각적 효과 |
| :--- | :--- | :--- |
| **표준 IUPAC 컬러** | `=SMILES2IMG(A2)` | 원소별 색상 (`O` 빨강, `N` 파랑) + 투명 배경 기본값 (`theme=color bg=trans`) |
| **논문용 ACS 흑백** | `=SMILES2IMG(A2, "theme=bw")` | 학술지 투고 및 특허 명세서용 순수 흑백 선화 (투명 배경) |
| **불투명 흰색 카드 배경** | `=SMILES2IMG(A2, "bg=white")` | 셀 배경색이나 눈금선 비침을 막는 순백 불투명 박스 |
| **흰색 카드 + ACS 흑백** | `=SMILES2IMG(A2, "theme=bw bg=white")` | 불투명 흰색 배경 위의 논문 투고용 흑백 선화 |
| **다크 모드 (흰색 선화 + IUPAC)** | `=SMILES2IMG(A2, "theme=dark bg=#1E293B")` | 어두운 셀 위 흰색 탄소 결합선 + 헤테로원자 컬러 *(완전 단색 흰색은 `"theme=bw ink=white"`)* |
| **커스텀 브랜드 선 색상** | `=SMILES2IMG(A2, "ink=#1E40AF")` | 원하는 `#RGB`/`#RRGGBB` 또는 CSS 색상명 결합선 (`bg=aliceblue ink=#1E40AF`) |
| **부분구조 하이라이트** | `=SMILES2IMG(A2, , "c1ccccc1")` | 3번째 인수로 일치하는 SMILES/SMARTS 원자·결합을 기본 빨강으로 강조 |
| **다중 쿼리 · 커스텀 강조색** | `=SMILES2IMG(A2, "theme=bw hl-color=#2563EB", "c1ccccc1 C(=O)O")` | 공백 구분 다중 SMARTS 합집합을 원하는 `#hex`/CSS 색상으로 강조 |
| **쿼리 셀 연동 하이라이트** | `=SMILES2IMG(A6, , $B$3)` | 상단 셀(`$B$3`)을 바로 참조 — `$B$3`만 바꾸면 표 전체 강조 갱신 *(빈 셀이면 강조 없음)* |
| **SAR 공통 골격 정렬** | `=SMILES2IMG(A2, "align=c1ccccc1C(=O)O")` | SAR 유도체 표 전체를 기준 골격 방향으로 2D 강체 정렬 (*R/S* 입체 보존) |
| **선 굵기 · 고해상도(HD)** | `=SMILES2IMG(A2, "weight=bold size=hd")` | 결합선 두께(`weight=thin\|normal\|bold`) 및 해상도(`size=compact\|normal\|hd`) 제어 |
| **NMR 원자 번호 · 입체** | `=SMILES2IMG(A2, "label=num,stereo")` | 1번부터 원자 번호(`1, 2, 3...`) 및 CIP `R/S`, `E/Z` 표시 |
| **수소 펼침 · 탄소 `C` 표기** | `=SMILES2IMG(A2, "label=h,all-c")` | 생략된 수소(`-H`)와 모든 탄소 꼭짓점(`C`) 표시 |
| **2D 평면 회전** | `=SMILES2IMG(A2, "rot=90")` / `"rot=-45"` | 시계 방향 평면 회전(`-3600`~`3600`도; 카이랄 입체 왜곡 없음) |

## 3. 표준 9종 키 · 무손실 일괄 변환

* **엄격한 색상 형식:** `bg=`는 `trans`, 표준 CSS 색상명(`white`, `aliceblue`, `black` 등), 또는 `#`이 붙은 `#RGB`/`#RRGGBB`만 허용합니다. `ink=`와 `hl-color=`는 CSS 색상명 또는 `#RGB`/`#RRGGBB`를 허용합니다.
* **순수 EPAM Indigo 원소 표기 규칙:** 별도 `label=h`·`label=all-c` 옵션이 없으면 중원자 4개 이하는 Indigo `terminal-hetero`, 5개 이상은 `hetero` 표준 라벨 규칙만 사용합니다(임의 휴리스틱 변형 없음).
* **입체화학 보존:** 평면 회전(`rot=<각도>`) 및 강체 골격 정렬(`align=<SMARTS>`)은 *R/S* 절대 배열을 보존합니다. 카이랄 반전 위험이 있는 거울 반전(flip)은 의도적으로 지원하지 않습니다.
* **무손실 시트 일괄 변환 (`Batch Style`):** 기존 수식 수백 행을 ACS 흑백이나 다크 모드로 일괄 변환하려면 **`[SMILES]` ➔ `[Batch Style]`**을 사용하세요. `theme=`·`bg=`·`ink=`만 교체하며(`Standard Color`는 기본값 축약형 `=SMILES2IMG(A2)` / `=SMILES2IMG(A2, , $B$3)`으로 깔끔하게 정리), 기존 `label=`, `weight=`, `size=`, `rot=`, `align=`, `hl-color=` 및 3번째 `[highlight]` 인수는 그대로 보존됩니다 ([일괄 스타일 · TSV · 3D](/ko/excel/tools-export)).

## 관련 가이드

- [**33개 함수 전체 개요**](/ko/excel/formulas) — 모든 수식 규격 및 표준 9종 `[style]` 키 전체 표
- [**부분구조 검색 (SMARTS)**](/ko/excel/sar) — `[highlight]` 인수와 `=SMILES.MATCH`를 결합한 12종 작용기 사전
- [**일괄 스타일 · TSV · 3D**](/ko/excel/tools-export) — 시트 전체 기존 수식 스타일 한 번에 통일하기
