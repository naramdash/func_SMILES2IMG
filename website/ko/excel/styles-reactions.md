# 스타일 · 부분구조 하이라이트

**`=SMILES2IMG`** 와 **`=SMILES2IMG.FLOAT`** 두 이미지 함수는 동일한 **3인수 규격** `(smiles, [style], [highlight])` 을 공유합니다. 공백으로 구분하는 단일 `key=value` 스타일 문법과 전용 3번째 `[highlight]` 인수로 논문용 흑백, 다크 모드, 부분구조 강조, 원자 번호, 회전을 일관되게 적용할 수 있습니다.

<FormulaTable
  title="스타일 · 하이라이트 시트"
  :columns='["SMILES", "수식"]'
  :rows='[
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A2, \"preset=acs\")", desc: "ACS Document 1996 흑백 선화 (thin 1.0, 간격 18%)", out: "ACS 흑백" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A3, \"preset=dark bg=#1E293B\")", desc: "어두운 셀 배경 위 파스텔 CPK + 선명한 흰색 탄소 결합선", out: "다크 파스텔" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A4, , \"c1ccccc1\")", desc: "3번째 [highlight] 인수로 벤젠 부분구조 컬러 강조", out: "컬러 강조" }
  ]'
/>

## 1. 이미지 함수 공용 3인수 구조

| 인수 | 위치 | 기본값 | 입력 가능한 값 |
| :--- | :---: | :--- | :--- |
| `smiles` | 1번째 | *(필수)* | 순수 SMILES(반응식 `>>` 포함), 또는 중첩 `NAME2SMILES(...)` · `CAS2SMILES(...)` · `INCHI2SMILES(...)` 브리지 수식 |
| `[style]` | 2번째 | `""` | 아래 **표준 13종 키**의 공백 구분 `key=value` 옵션 (`preset=`, `theme=`, `bg=`, `ink=`, `hl-color=`, `weight=`, `size=`, `spacing=`, `margin=`, `carbon=`, `label=`, `rot=`, `align=`) |
| `[highlight]` | 3번째 | `""` | SMARTS/SMILES 부분구조 쿼리, 정확한 1-based 원자 지정(`@1-6,12`, `label=num` 번호와 일치), 또는 셀 참조(예: `$B$3`); 공백으로 여러 패턴 합집합 강조 (`"c1ccccc1 @13-15"`) |

::: tip 순수 `key=value` · 공백 구분 규칙 (엄격한 `#VALUE!` 검증)
* `[style]` 인수의 모든 토큰은 **공백으로 구분된 `key=value`** 형식이어야 합니다(`"bw"` 같은 단독 플래그, `,`/`|`/`;`/`+` 구분자, 논리값/숫자 인수는 허용하지 않음).
* 알 수 없는 키, 잘못된 색상·각도·프리셋, 또는 `[highlight]` / `align=`의 잘못된 SMARTS 문법은 조용히 무시하지 않고 즉시 **`#VALUE!`**를 반환하며 **`[SMILES]` ➔ `[Diagnostics]`**에 원인을 기록합니다.
* **`preset=`과 개별 키의 CSS 마지막 값 우선(last-wins) 조합:** `"preset=acs weight=1.5 label=stereo"`는 ACS 1996 프리셋을 먼저 적용한 뒤 선 굵기만 `1.5`로 덮어쓰고 CIP 입체 라벨을 추가합니다. **`label=`**만 예외적으로 **합집합 누적**되며(`"label=num label=stereo"` ≡ `"label=num,stereo"`), `label=none`으로 초기화할 수 있습니다.
* **문자열을 직접 타이핑하기 번거롭다면?** 수식 셀을 선택한 채 **`[SMILES]` ➔ `[Style Presets]`** (또는 우클릭 ➔ **`Edit Style...`**)을 클릭해 실시간 미리보기 창에서 클릭·슬라이더만으로 `[style]`과 `[highlight]`를 편집하세요!
:::

## 2. 실전 스타일 · 하이라이트 · 변형 매트릭스

<FeatureMedia id="excel-style-matrix" />

| 원하는 스타일 | 수식 예시 | 시각적 효과 |
| :--- | :--- | :--- |
| **표준 IUPAC 컬러** | `=SMILES2IMG(A2)` | 원소별 색상 (`O` 빨강, `N` 파랑) + 투명 배경 기본값 (`theme=color bg=trans`) |
| **ACS 1996 논문 흑백** | `=SMILES2IMG(A2, "preset=acs")` | ACS Document 1996 순수 흑백 선화 (`theme=bw weight=1.0 spacing=18`) |
| **ACS 1996 논문 컬러** | `=SMILES2IMG(A2, "preset=acs-color")` | ACS 얇은 비율(`weight=1.0 spacing=18`) + CPK 원소 컬러 — 컬러 저널·TOC·학위논문·과제 제안서 |
| **Wiley / Angewandte 흑백** | `=SMILES2IMG(A2, "preset=wiley")` | Wiley 계열 저널용 중간 굵기 흑백 (`theme=bw weight=1.25 spacing=18`) |
| **특허 명세서 (굵은 흑백)** | `=SMILES2IMG(A2, "preset=patent")` | USPTO/EPO/KIPO 출원용 굵은 흑백 + 말단 CH₃ (`theme=bw weight=1.8 spacing=20 carbon=methyl`) |
| **교과서 시성식 (전탄소 컬러)** | `=SMILES2IMG(A2, "preset=textbook")` | 고교 수업·대학 일반화학/생화학용 CPK 컬러 + 모든 `CH₃`/`CH₂`/`CH` 표기 (`carbon=all weight=1.5`) |
| **시험지 · 완전 전개 (전탄소+H 흑백)** | `=SMILES2IMG(A2, "preset=expanded")` | 고등학교 화학 내신·수능 시험지·학습지용 완전 전개 흑백 (`theme=bw weight=1.4 carbon=all` + 모든 `-H` 전개) |
| **발표용 굵은 컬러** | `=SMILES2IMG(A2, "preset=slide")` | 밝은 슬라이드·포스터용 굵은 CPK 선화 (`weight=2.0`) |
| **다크 슬라이드 (파스텔 CPK)** | `=SMILES2IMG(A2, "preset=dark bg=#1E293B")` | 어두운 셀·슬라이드 위 고대비 파스텔 헤테로원자 + 흰색 탄소 결합선 (`weight=2.0`) |
| **다크 슬라이드 (순백 단색)** | `=SMILES2IMG(A2, "preset=dark-mono bg=#0F172A")` | 저대비 빔프로젝터·다크 UI용 순백 단색 굵은 결합선 |
| **불투명 흰색 카드 배경** | `=SMILES2IMG(A2, "bg=white")` | 셀 배경색이나 눈금선 비침을 막는 순백 불투명 박스 |
| **커스텀 브랜드 선 색상** | `=SMILES2IMG(A2, "bg=aliceblue ink=#1E40AF")` | 원하는 `#RGB`/`#RRGGBB` 또는 CSS 색상명 배경 및 결합선 |
| **부분구조 하이라이트** | `=SMILES2IMG(A2, , "c1ccccc1")` | 3번째 인수로 일치하는 SMILES/SMARTS 원자·결합을 기본 빨강으로 강조 |
| **정확한 원자 지정 (`@`)** | `=SMILES2IMG(A2, "label=num", "@1-6,13")` | `label=num`과 동일한 1-based 번호로 **지정한 원자와 그 사이 결합선만** 강조 (대칭·중복 구조 오매칭 없음) |
| **다중 쿼리 · 커스텀 강조색** | `=SMILES2IMG(A2, "preset=acs hl-color=#2563EB", "c1ccccc1 C(=O)O")` | 공백 구분 다중 SMARTS 합집합을 원하는 `#hex`/CSS 색상으로 강조 |
| **쿼리 셀 연동 하이라이트** | `=SMILES2IMG(A6, , $B$3)` | 상단 셀(`$B$3`)을 바로 참조 — `$B$3`만 바꾸면 표 전체 강조 갱신 *(빈 셀이면 강조 없음)* |
| **SAR 공통 골격 정렬** | `=SMILES2IMG(A2, "align=c1ccccc1C(=O)O")` | SAR 유도체 표 전체를 기준 골격 방향으로 2D 강체 정렬 (*R/S* 입체 보존) |
| **선 굵기 · 간격 · 크기 · 여백** | `=SMILES2IMG(A2, "weight=1.8 spacing=22 size=hd margin=40")` | 세밀한 수치 제어: `weight=0.5..3.0` (`thin\|normal\|bold`), `spacing=10..35` (%), `size=30..200` (`compact\|normal\|hd`), `margin=0..80` (px) |
| **NMR 원자 번호 · CIP 입체** | `=SMILES2IMG(A2, "label=num,stereo")` | 1번부터 원자 번호(`1, 2, 3...`) 및 실제 CIP *(R)/(S)* · *(E)/(Z)* 표기 *(확장 입체는 `abs` 추가)* |
| **탄소 표기 · 수소 펼침** | `=SMILES2IMG(A2, "carbon=methyl")` / `"carbon=all label=h"` | `carbon=skeletal\|methyl\|all`로 골격·말단 `CH3`·모든 탄소 `C` 제어, `label=h`로 명시적 `-H` 펼침 |
| **2D 평면 회전** | `=SMILES2IMG(A2, "rot=90")` / `"rot=-45"` | 시계 방향 평면 회전(`-3600`~`3600`도; 카이랄 입체 왜곡 없음) |

## 3. 표준 13종 키 · 라이브 Style Editor · 무손실 일괄 변환

* **엄격한 색상 형식:** `bg=`는 `trans`, 표준 CSS 색상명(`white`, `aliceblue`, `black` 등), 또는 `#`이 붙은 `#RGB`/`#RRGGBB`만 허용합니다. `ink=`와 `hl-color=`는 CSS 색상명 또는 `#RGB`/`#RRGGBB`를 허용합니다.
* **순수 EPAM Indigo 원소 표기 & CIP 입체:** 별도 `carbon=`·`label=h` 옵션이 없으면 중원자 4개 이하는 Indigo `terminal-hetero`, 5개 이상은 `hetero` 표준 라벨 규칙만 사용합니다. `label=stereo`는 실제 Cahn-Ingold-Prelog *(R)/(S)* 사면체 및 *(E)/(Z)* 이중결합 입체 표기를 겹침 없이 렌더링합니다.
* **입체화학 보존:** 평면 회전(`rot=<각도>`) 및 강체 골격 정렬(`align=<SMARTS>`)은 *R/S* 절대 배열을 보존합니다. 카이랄 반전 위험이 있는 거울 반전(flip)은 의도적으로 지원하지 않습니다.
* **라이브 Style Editor & 무손실 시트 변환 (`Style Presets ∨`):** **`[SMILES]` ➔ `[Style Presets]`** 상단(또는 우클릭 ➔ **`Edit Style...`**)으로 13종 키와 `[highlight]`를 실시간 미리보기로 편집하거나, **`Style Presets ∨`** 드롭다운에서 9종 퀵 프리셋을 원클릭 적용하세요. 프리셋 시각 토큰만 깔끔하게 교체하며(`Standard Color`는 기본값 축약형 `=SMILES2IMG(A2)` / `=SMILES2IMG(A2, , $B$3)`으로 정리), 셀별 `label=`, `rot=`, `align=`, `hl-color=` 및 3번째 `[highlight]` 인수는 그대로 보존됩니다 ([스타일 프리셋 · TSV · 3D](/ko/excel/tools-export)).

## 관련 가이드

- [**22개 함수 전체 개요**](/ko/excel/formulas) — 모든 수식 규격 및 표준 13종 `[style]` 키 전체 표
- [**부분구조 검색 (SMARTS)**](/ko/excel/sar) — `[highlight]` 인수와 `=SMILES.MATCH`를 결합한 12종 작용기 사전
- [**스타일 프리셋 · TSV · 3D**](/ko/excel/tools-export) — 라이브 Style Editor 및 시트 전체 9종 프리셋 일괄 변환
