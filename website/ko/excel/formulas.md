# 33개 엑셀 함수 전체 개요

**`func_SMILES2IMG`** 의 33개 엑셀 함수는 **`=<입력>2<출력>`** 통합 규칙과 **엄격한 표기법 분리 원칙**으로 설계되었습니다. 입력 셀 형식(`SMILES`, `INCHI`, `NAME`)에 맞춰 접두어를 고르면 **구조식 이미지, 물성, 3D 지표, 부분구조 검색까지 `SMILES` · `InChI` 두 표준 표기법 모두 동일한 대칭 함수 세트**를 바로 사용할 수 있습니다.

::: tip 33개 함수를 지배하는 2가지 공용 파이프라인
* **2D 구조식 이미지 출력 (`6종`):** `=SMILES2IMG`, `=INCHI2IMG`, `=NAME2IMG` (및 `.FLOAT` 3종)는 모두 동일한 **3인수 규격** `(입력, [style], [highlight])`과 순수 EPAM Indigo 렌더러를 사용합니다. `SMILES2*`는 순수 SMILES(및 `>>` 반응식)만, `INCHI2*`는 표준 `InChI=1S/...`만 엄격히 허용하며, 표기법 불일치나 잘못된 `[style]`/`[highlight]` 문법 시 `#VALUE!`를 반환합니다.
* **단일 값 출력 (`27종`):** 물성·3D 지표·입체화학 인식 SMARTS 검색·식별자 변환 함수는 네이티브 Clang 빌드 **RDKit `2026.09.3`** + **IUPAC InChI `1.07.3`** 엔진에서 실행되어 엑셀 기본 실수·정수·`TRUE`/`FALSE`·문자열을 반환하므로 `IF`, `FILTER`, `SORT`, `XLOOKUP`, 당량 계산(`MW × mmol`)에 바로 결합됩니다.
:::

## ⭐ 실무 필수 수식 Top 5

**전체 복사** 를 클릭해 엑셀 **`A1`** 셀에 붙여넣으면 입력값(`A2:A5`)과 수식(`B2:B6`)이 한 번에 채워지며, 행별로 복사할 수도 있습니다 (구버전 Excel 2016~2021에서는 `...2IMG` 뒤에 **`.FLOAT`** 를 붙이세요):

<FormulaTable
  title="실무 필수 수식 Top 5 시트"
  :columns='["SMILES / 입력값", "수식"]'
  :rows='[
    { input: "CCO", formula: "=SMILES2IMG(A2)", desc: "A2 SMILES로 표준 컬러 구조식 렌더링", out: "에탄올 2D" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A3, \"theme=bw\")", desc: "A3 기준 논문 투고용 ACS 흑백 선화", out: "흑백 아스피린" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2MW(A4)", desc: "평균 분자량 (오프라인 계산)", out: "180.16" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2TPSA(A5)", desc: "위상 극성 표면적 TPSA (오프라인 계산)", out: "63.60" },
    { input: "", formula: "=NAME2IMG(\"Aspirin\")", desc: "화합물 이름·CAS 단독 2D 구조식", out: "아스피린 2D" }
  ]'
/>

## 🗺️ 사이드바 섹션별 안내

| 사이드바 섹션 | 포함 함수 (`33개`) | 세부 가이드 |
| :--- | :--- | :--- |
| **구조식 이미지 (`6`)** | `SMILES2IMG`, `INCHI2IMG`, `NAME2IMG` (+ `.FLOAT` 3종) | [SMILES · InChI](/ko/excel/structures) · [시약명 · 용매 · CAS](/ko/excel/name-cas) · [반응식 (Reaction SMILES)](/ko/excel/reactions) · [스타일 · 하이라이트](/ko/excel/styles-reactions) |
| **기본 물성 · 물질명 (`8`)** | `SMILES2*`, `INCHI2*` × (`NAME`, `FORMULA`, `MW`, `EXACTMASS`) | [화학식 · 분자량 · 정밀질량](/ko/excel/properties) |
| **LogP · TPSA · 3D (`12`)** | `SMILES2*`, `INCHI2*` × (`LOGP`, `TPSA`, `HEAVY`, `RINGS`, `AROMATIC`, `FSP3`) | [LogP · TPSA · 3D](/ko/excel/lipinski-adme) |
| **SAR 부분구조 (`2`)** | `SMILES.MATCH`, `INCHI.MATCH` | [부분구조 검색 (SMARTS)](/ko/excel/sar) |
| **표기법 변환 (`5`)** | `NAME2SMILES`, `INCHI2SMILES`, `SMILES2INCHI`, `SMILES2INCHIKEY`, `INCHI2INCHIKEY` | [표기법 변환 · InChIKey](/ko/excel/data-sdf) |

## 1. 구조식 이미지 함수 (`6종`)

3가지 입력 형식 모두 `(입력, [style], [highlight])` 3인수를 똑같이 사용합니다 ([SMILES · InChI](/ko/excel/structures) · [시약명 · 용매 · CAS](/ko/excel/name-cas) · [반응식 (Reaction SMILES)](/ko/excel/reactions)):

| 입력 형식 (`1번째 인수`) | Microsoft 365 / Excel 2024+ | Excel 2016~2021용 | 예시 |
| :--- | :--- | :--- | :--- |
| **순수 SMILES / 반응식 (`>>`)** | `=SMILES2IMG(셀, [style], [highlight])` | `=SMILES2IMG.FLOAT(...)` | `=SMILES2IMG(A2)` |
| **순수 IUPAC InChI** | `=INCHI2IMG(셀, [style], [highlight])` | `=INCHI2IMG.FLOAT(...)` | `=INCHI2IMG(A2)` |
| **물질명 · CAS 번호** | `=NAME2IMG(이름_또는_CAS, [style], [highlight])` | `=NAME2IMG.FLOAT(...)` | `=NAME2IMG("Aspirin")` |

::: tip 빠른 문법 요약
* **최소 입력:** 첫 번째 인수만 입력하면 투명 배경 + 표준 컬러로 렌더링됩니다 (`=SMILES2IMG(A2)`).
* **순수 `key=value` `[style]` (2번째 인수):** 공백으로 구분된 표준 9종 키만 사용합니다(예: `=SMILES2IMG(A2, "theme=bw label=stereo rot=90")`). 단독 플래그나 오타 옵션은 `#VALUE!`를 반환합니다.
* **전용 `[highlight]` (3번째 인수):** `"hl:" &` 문자열 결합 없이 SMARTS 문자열이나 셀 참조를 바로 넣습니다(`=SMILES2IMG(A2, , $B$3)`, `=SMILES2IMG(A2, "theme=bw", "c1ccccc1 C(=O)O")`).
* **복합 반응 도식 안내:** Excel 수식은 SMILES/InChI 표준 표기만 엄격히 허용합니다. 텍스트 주석·촉매/온도 라벨·다단계 화살표가 필요한 반응 도식은 문서 메타데이터에 무손실 저장되는 **Word** 또는 **PowerPoint**에서 작성하세요.
:::

## 2. 화학식 · 분자량 · 정밀질량 · 물질명 (`8종`)

화학식·분자량·정밀질량은 네이티브 RDKit `2026.09.3` 엔진에서 **100% 로컬 오프라인**으로 계산됩니다. `*2NAME`(`=SMILES2NAME`, `=INCHI2NAME`)은 내장 115종 사전·30일 로컬 캐시를 오프라인 조회하며, 미등록 물질은 **`[SMILES]` ➔ `[Online Lookup]`**이 **`ON`**일 때만 PubChem에서 조회합니다 ([화학식 · 분자량 · 정밀질량](/ko/excel/properties)):

| 출력값 | SMILES 입력 | InChI 입력 | 반환 타입 | 아스피린 (`A2`) |
| :--- | :--- | :--- | :---: | :--- |
| **물질 일반명** | `=SMILES2NAME(A2)` | `=INCHI2NAME(A2)` | `String` | `"Aspirin"` |
| **화학식 (Hill)** | `=SMILES2FORMULA(A2)` | `=INCHI2FORMULA(A2)` | `String` | `"C9H8O4"` |
| **분자량 (MW)** | `=SMILES2MW(A2)` | `=INCHI2MW(A2)` | `Double` | `180.16` |
| **정밀 질량 (Exact Mass)** | `=SMILES2EXACTMASS(A2)` | `=INCHI2EXACTMASS(A2)` | `Double` | `180.0423` |

## 3. LogP · TPSA · 3D 복잡도 지표 (`12종`)

`SMILES`와 `InChI` 두 포맷 모두 동일한 6종 지표를 직접 지원합니다 ([LogP · TPSA · 3D](/ko/excel/lipinski-adme)):

| 지표 | SMILES 수식 | InChI 수식 | 반환 타입 | 아스피린 |
| :--- | :--- | :--- | :---: | :---: |
| **지용성 (LogP)** | `=SMILES2LOGP(A2)` | `=INCHI2LOGP(A2)` | `Double` | `1.31` |
| **극성 표면적 (TPSA)** | `=SMILES2TPSA(A2, [S/P])` | `=INCHI2TPSA(A2, [S/P])` | `Double` | `63.60` |
| **중원자 수** | `=SMILES2HEAVY(A2)` | `=INCHI2HEAVY(A2)` | `Integer` | `13` |
| **전체 고리 수 (SymmSSSR)** | `=SMILES2RINGS(A2)` | `=INCHI2RINGS(A2)` | `Integer` | `1` |
| **방향족 고리 수** | `=SMILES2AROMATIC(A2)` | `=INCHI2AROMATIC(A2)` | `Integer` | `1` |
| **입체 탄소 비율 (Fsp³)** | `=SMILES2FSP3(A2)` | `=INCHI2FSP3(A2)` | `Double` | `0.11` |

## 4. 부분구조 검색 (`2종`)

SMILES와 InChI 모두 입체화학 인식 SMILES 및 SMARTS 부분구조 쿼리를 지원합니다 ([부분구조 검색 (SMARTS)](/ko/excel/sar)):

| 출력값 | SMILES 수식 | InChI 수식 | 반환 타입 | 결과 |
| :--- | :--- | :--- | :---: | :---: |
| **부분구조 포함 여부** | `=SMILES.MATCH(대상, "쿼리")` | `=INCHI.MATCH(inchi, "쿼리")` | `Boolean` | `TRUE` / `FALSE` |

## 5. 표기법 변환 (`5종`)

시약명, CAS 번호, 표준 SMILES, InChI, 27자리 InChIKey 간 상호 변환 함수입니다 ([표기법 변환 · InChIKey](/ko/excel/data-sdf)):

| 변환 방향 | 수식 | 반환 타입 | 결과 예시 |
| :--- | :--- | :---: | :--- |
| **시약명 / CAS ➔ SMILES** | `=NAME2SMILES("50-78-2")` / `=NAME2SMILES("Aspirin")` | `String` | `"CC(=O)Oc1ccccc1C(=O)O"` |
| **InChI ➔ 표준 SMILES** | `=INCHI2SMILES(A2)` | `String` | `"CC(=O)Oc1ccccc1C(=O)O"` |
| **SMILES ➔ 표준 InChI** | `=SMILES2INCHI(A2)` | `String` | `"InChI=1S/C9H8O4/..."` |
| **SMILES / InChI ➔ InChIKey** | `=SMILES2INCHIKEY(A2)` · `=INCHI2INCHIKEY(A2)` | `String` | `"BSYNRYMUTXBXSQ-UHFFFAOYSA-N"` |

## 6. 공용 `[style]` (표준 9종 키) · `[highlight]` 규격

6개 `...2IMG` 및 `.FLOAT` 함수가 모두 동일하게 해석하는 2번째 `[style]`(`key=value`, 공백 구분) 및 3번째 `[highlight]`(SMARTS) 규격입니다 ([스타일 · 하이라이트](/ko/excel/styles-reactions)):

<FeatureMedia id="excel-style-matrix" />

| 키 / 인수 | 허용 값 | 기본값 | 효과 |
| :--- | :--- | :--- | :--- |
| **`theme=`** | `color` \| `bw` \| `dark` | `color` | IUPAC 컬러, 논문용 ACS 흑백, 다크 모드(흰색 결합선 + 헤테로원자; 완전 단색 흰색은 `theme=bw ink=white`) |
| **`bg=`** | `trans` \| CSS 색상 \| `#RGB`/`#RRGGBB` | `trans` | 투명 캔버스 또는 단색 배경 (`bg=white`, `bg=#1E293B`) |
| **`ink=`** | CSS 색상 \| `#RGB`/`#RRGGBB` | *(테마 따름)* | 결합선·탄소 잉크 색상 (`ink=#1E40AF`, `ink=white`) |
| **`hl-color=`** | CSS 색상 \| `#RGB`/`#RRGGBB` | Indigo 빨강 | `[highlight]` 일치 부분 강조색 (`hl-color=#2563EB`) |
| **`label=`** | `num`, `stereo`, `h`, `all-c` 쉼표 조합 | *(없음)* | 원자 번호, CIP *R/S*/*E/Z*, 수소 펼침, 탄소 `C` (중복 `label=`은 합집합 누적) |
| **`weight=`** | `thin` \| `normal` \| `bold` | `normal` | 결합선 두께 |
| **`size=`** | `compact` \| `normal` \| `hd` | `normal` | 출력 해상도 배율 (`48` / `80` / `120` px 결합 길이) |
| **`rot=`** | 각도 `-3600`~`3600` (예: `90`, `-45`) | `0` | 2D 평면 시계 방향 회전 (카이랄 *R/S* 입체 보존) |
| **`align=`** | SMILES / SMARTS 골격 | *(없음)* | SAR 유도체 공통 골격 2D 강체 정렬 (대소문자 엄격, *R/S* 보존) |
| **3인수 `[highlight]`** | 공백 구분 SMARTS / 셀 참조 | *(없음)* | 일치 원자·결합을 단일·다중 합집합으로 강조 (`=SMILES2IMG(A2, , $B$3)`) |

## 7. 상태 및 오류 코드 안내

| 코드 | 원인 | 해결 방법 |
| :---: | :--- | :--- |
| **`#N/A`** | 미등록 화합물명인데 `Online Lookup`이 `OFF`(기본값)이거나, PubChem 미등록(`*2NAME`, `NAME2*`), 전이금속·유기금속 착물의 `LogP`/`TPSA` 가드, 또는 R-그룹(`*`)/반응식을 단일 분자 물성에 입력했습니다. | 미등록 물질명은 **`[SMILES]` ➔ `[Online Lookup]`**(`ON`)을 켜면 `#N/A` 이름 셀이 자동 재계산됩니다. 그 외에는 철자나 입력 형식을 확인하세요. *(`...2IMG` 함수는 대기열 렌더링 완료 전 잠시 빈 셀로 표시된 뒤 자동 갱신됩니다.)* |
| **`#VALUE!`** | 화학 문법 오류, 잘못된 `[style]`/`[highlight]`/`align=` 옵션, `SMILES2*`/`SMILES.MATCH`에 비-SMILES(InChI·KET·CDXML) 입력, `INCHI2*`/`INCHI.MATCH`에 비-InChI 입력, `*2TPSA`에 비논리값 `include_sp` 입력, 또는 빈 셀입니다. | `[style]`에는 공백 구분 `key=value`만 사용하고, 입력 표기법에 맞는 접두어(`=SMILES2*` / `=INCHI2*`)를 맞추거나 **`[SMILES]` ➔ `[Diagnostics]` ➔ `Show Diagnostics Log`**에서 정확한 원인을 확인하세요. |
