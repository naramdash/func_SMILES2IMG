# 22개 엑셀 함수 전체 개요

**`func_SMILES2IMG`** 의 22개 엑셀 함수는 **SMILES를 단일 표준 렌더링·계산 엔진**으로 두고, 외부 **이름(`=NAME2SMILES`, `=SMILES2NAME`)** · **CAS 등록번호(`=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`)** · **IUPAC InChI(`=INCHI2SMILES`, `=INCHI2INCHIKEY`)** 를 간결한 브리지 함수로 연결하는 **`=<입력>2<출력>`** 구조로 설계되었습니다.

::: tip 22개 함수를 지배하는 2가지 공용 파이프라인
* **2D 구조식 이미지 출력 (`2종`):** `=SMILES2IMG`와 `=SMILES2IMG.FLOAT` (Excel 2016~2021용)는 동일한 **3인수 규격** `(smiles, [style], [highlight])`과 순수 EPAM Indigo 렌더러를 사용합니다. 순수 SMILES(및 `>>` 반응식)만 엄격히 허용하며, 외부 이름·CAS·InChI 열은 `=SMILES2IMG(NAME2SMILES(A2))` · `=SMILES2IMG(CAS2SMILES(A2))` · `=SMILES2IMG(INCHI2SMILES(A2))`로 투명하게 연결합니다.
* **단일 값 출력 (`20종`):** 물성·3D 지표·입체화학 인식 SMARTS 검색·이름/CAS/InChI 식별자 브리지 함수는 네이티브 Clang 빌드 **RDKit `2026.09.3`** + **IUPAC InChI `1.07.3`** 엔진(및 `NAME*`·`CAS*` 내장 115종 사전 / Opt-In PubChem)에서 실행되어 엑셀 기본 실수·정수·`TRUE`/`FALSE`·문자열을 반환하므로 `IF`, `FILTER`, `SORT`, `XLOOKUP`, 당량 계산(`MW × mmol`)에 바로 결합됩니다.
:::

## ⭐ 실무 필수 수식 Top 5

**전체 복사** 를 클릭해 엑셀 **`A1`** 셀에 붙여넣으면 입력값(`A2:A5`)과 수식(`B2:B6`)이 한 번에 채워지며, 행별로 복사할 수도 있습니다 (구버전 Excel 2016~2021에서는 `=SMILES2IMG` 뒤에 **`.FLOAT`** 를 붙이세요):

<FormulaTable
  title="실무 필수 수식 Top 5 시트"
  :columns='["SMILES / 입력값", "수식"]'
  :rows='[
    { input: "CCO", formula: "=SMILES2IMG(A2)", desc: "A2 SMILES로 표준 컬러 구조식 렌더링", out: "에탄올 2D" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A3, \"theme=bw\")", desc: "A3 기준 논문 투고용 ACS 흑백 선화", out: "흑백 아스피린" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2MW(A4)", desc: "평균 분자량 (오프라인 계산)", out: "180.16" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2TPSA(A5)", desc: "위상 극성 표면적 TPSA (오프라인 계산)", out: "63.60" },
    { input: "", formula: "=SMILES2IMG(NAME2SMILES(\"Aspirin\"))", desc: "화합물 이름·CAS 단독 2D 구조식 (브리지 연결)", out: "아스피린 2D" }
  ]'
/>

## 🗺️ 사이드바 섹션별 안내

| 사이드바 섹션 | 포함 함수 (`22개`) | 세부 가이드 |
| :--- | :--- | :--- |
| **구조식 이미지 (`2`)** | `SMILES2IMG`, `SMILES2IMG.FLOAT` | [SMILES · InChI 브리지](/ko/excel/structures) · [시약명 · 용매 · CAS](/ko/excel/name-cas) · [반응식 (Reaction SMILES)](/ko/excel/reactions) · [스타일 · 하이라이트](/ko/excel/styles-reactions) |
| **기본 물성 · 물질명 (`4`)** | `SMILES2NAME`, `SMILES2FORMULA`, `SMILES2MW`, `SMILES2EXACTMASS` | [화학식 · 분자량 · 정밀질량](/ko/excel/properties) |
| **LogP · TPSA · 3D (`6`)** | `SMILES2LOGP`, `SMILES2TPSA`, `SMILES2HEAVY`, `SMILES2RINGS`, `SMILES2AROMATIC`, `SMILES2FSP3` | [LogP · TPSA · 3D](/ko/excel/lipinski-adme) |
| **SAR 부분구조 (`1`)** | `SMILES.MATCH` | [부분구조 검색 (SMARTS)](/ko/excel/sar) |
| **표기법 변환 · 브리지 (`9`)** | `NAME2SMILES`, `CAS2SMILES`, `SMILES2CAS`, `CAS2NAME`, `NAME2CAS`, `SMILES2INCHI`, `SMILES2INCHIKEY`, `INCHI2SMILES`, `INCHI2INCHIKEY` | [표기법 변환 · InChIKey](/ko/excel/data-sdf) |

## 1. 구조식 이미지 함수 (`2종`)

두 구조식 이미지 수식은 `(smiles, [style], [highlight])` 3인수를 똑같이 사용합니다 ([SMILES · InChI 브리지](/ko/excel/structures) · [시약명 · 용매 · CAS](/ko/excel/name-cas) · [반응식 (Reaction SMILES)](/ko/excel/reactions)):

| 입력 형식 (`1번째 인수`) | Microsoft 365 / Excel 2024+ | Excel 2016~2021용 | 예시 |
| :--- | :--- | :--- | :--- |
| **순수 SMILES / 반응식 (`>>`)** | `=SMILES2IMG(셀, [style], [highlight])` | `=SMILES2IMG.FLOAT(...)` | `=SMILES2IMG(A2)` |
| **물질명 (브리지 연결)** | `=SMILES2IMG(NAME2SMILES(셀), [style], [highlight])` | `=SMILES2IMG.FLOAT(NAME2SMILES(셀), ...)` | `=SMILES2IMG(NAME2SMILES("Aspirin"))` |
| **CAS 번호 (브리지 연결)** | `=SMILES2IMG(CAS2SMILES(셀), [style], [highlight])` | `=SMILES2IMG.FLOAT(CAS2SMILES(셀), ...)` | `=SMILES2IMG(CAS2SMILES("50-78-2"))` |
| **IUPAC InChI (브리지 연결)** | `=SMILES2IMG(INCHI2SMILES(셀), [style], [highlight])` | `=SMILES2IMG.FLOAT(INCHI2SMILES(셀), ...)` | `=SMILES2IMG(INCHI2SMILES(A2))` |

::: tip 빠른 문법 요약
* **최소 입력:** 첫 번째 인수만 입력하면 투명 배경 + 표준 컬러로 렌더링됩니다 (`=SMILES2IMG(A2)`).
* **순수 `key=value` `[style]` (2번째 인수):** 공백으로 구분된 표준 13종 키만 사용합니다(예: `=SMILES2IMG(A2, "preset=acs label=stereo rot=90")`). 단독 플래그나 오타 옵션은 `#VALUE!`를 반환합니다.
* **전용 `[highlight]` (3번째 인수):** `"hl:" &` 문자열 결합 없이 SMARTS 문자열, 1-based 원자 지정(`@1-6,12`), 또는 셀 참조를 바로 넣습니다(`=SMILES2IMG(A2, , $B$3)`, `=SMILES2IMG(A2, "theme=bw", "c1ccccc1 C(=O)O")`, `=SMILES2IMG(A2, , "@5-10")`).
* **시약명·CAS와 InChI를 `NAME2SMILES` / `INCHI2SMILES`로 연결하는 이유:** 시약명/CAS는 외부 PubChem 매핑(염·이성질체 해석)에 의존하고, 표준 `InChI=1S/...`는 mobile-H 정규화 과정에서 2차 아마이드가 이미드산 호변이성질체로 복원될 수 있습니다. 두 표기 모두 `=NAME2SMILES(A2)` · `=INCHI2SMILES(A2)`로 SMILES를 명시적으로 변환·검수한 뒤 `=SMILES2*` 파이프라인에 연결하고, InChI 중복 제거 키는 `=INCHI2INCHIKEY(A2)`로 직접 추출하세요.
* **복합 반응 도식 안내:** Excel 수식은 SMILES 표준 표기만 엄격히 허용합니다. 텍스트 주석·촉매/온도 라벨·다단계 화살표가 필요한 반응 도식은 Excel의 **`Insert / Edit Float`**(독립 2D KET 그림) 또는 **Word** / **PowerPoint**에서 작성하세요.
:::

## 2. 화학식 · 분자량 · 정밀질량 · 물질명 (`4종`)

화학식·분자량·정밀질량은 네이티브 RDKit `2026.09.3` 엔진에서 **100% 로컬 오프라인**으로 계산됩니다. `=SMILES2NAME`은 내장 115종 사전·30일 로컬 캐시를 오프라인 조회하며, 미등록 물질은 **`[SMILES]` ➔ `[Online Lookup]`**이 **`ON`**일 때만 PubChem에서 조회합니다 ([화학식 · 분자량 · 정밀질량](/ko/excel/properties)):

| 출력값 | SMILES 수식 | 반환 타입 | 아스피린 (`A2`) |
| :--- | :--- | :---: | :--- |
| **물질 일반명** | `=SMILES2NAME(A2)` | `String` | `"Aspirin"` |
| **화학식 (Hill)** | `=SMILES2FORMULA(A2)` | `String` | `"C9H8O4"` |
| **분자량 (MW)** | `=SMILES2MW(A2)` | `Double` | `180.16` |
| **정밀 질량 (Exact Mass)** | `=SMILES2EXACTMASS(A2)` | `Double` | `180.0423` |

## 3. LogP · TPSA · 3D 복잡도 지표 (`6종`)

6종 의약화학·3D 복잡도 지표는 네이티브 RDKit `2026.09.3`에서 100% 오프라인으로 계산됩니다 ([LogP · TPSA · 3D](/ko/excel/lipinski-adme)):

| 지표 | SMILES 수식 | 반환 타입 | 아스피린 |
| :--- | :--- | :---: | :--- |
| **지용성 (LogP)** | `=SMILES2LOGP(A2)` | `Double` | `1.31` |
| **극성 표면적 (TPSA)** | `=SMILES2TPSA(A2, [S/P])` | `Double` | `63.60` |
| **중원자 수** | `=SMILES2HEAVY(A2)` | `Integer` | `13` |
| **전체 고리 수 (SymmSSSR)** | `=SMILES2RINGS(A2)` | `Integer` | `1` |
| **방향족 고리 수** | `=SMILES2AROMATIC(A2)` | `Integer` | `1` |
| **입체 탄소 비율 (Fsp³)** | `=SMILES2FSP3(A2)` | `Double` | `0.11` |

## 4. 부분구조 검색 (`1종`)

입체화학(*R/S* 및 *E/Z*)을 인식하는 Daylight SMARTS 및 SMILES 부분구조 검색 수식입니다 ([부분구조 검색 (SMARTS)](/ko/excel/sar)):

| 출력값 | 수식 | 반환 타입 | 결과 |
| :--- | :--- | :---: | :--- |
| **부분구조 포함 여부** | `=SMILES.MATCH(대상, "쿼리")` | `Boolean` | `TRUE` / `FALSE` |

## 5. 표기법 변환 · 브리지 (`9종`)

시약명, CAS 등록번호, 표준 SMILES, IUPAC InChI, 27자리 InChIKey 간 상호 변환 및 브리지 함수입니다 ([표기법 변환 · InChIKey](/ko/excel/data-sdf)):

| 변환 방향 | 수식 | 반환 타입 | 결과 예시 |
| :--- | :--- | :---: | :--- |
| **시약명 / CAS ➔ SMILES** | `=NAME2SMILES("Aspirin")` | `String` | `"CC(=O)Oc1ccccc1C(=O)O"` |
| **엄격 CAS 번호 ➔ SMILES** | `=CAS2SMILES("50-78-2")` | `String` | `"CC(=O)Oc1ccccc1C(=O)O"` |
| **엄격 SMILES ➔ CAS 번호** | `=SMILES2CAS(A2)` | `String` | `"50-78-2"` |
| **엄격 CAS 번호 ➔ 물질명** | `=CAS2NAME("50-78-2")` | `String` | `"Aspirin"` |
| **시약명 / 별칭 ➔ CAS 번호** | `=NAME2CAS("Aspirin")` | `String` | `"50-78-2"` |
| **InChI ➔ 표준 SMILES** | `=INCHI2SMILES(A2)` | `String` | `"CC(=O)Oc1ccccc1C(=O)O"` |
| **SMILES ➔ 표준 InChI** | `=SMILES2INCHI(A2)` | `String` | `"InChI=1S/C9H8O4/..."` |
| **SMILES ➔ InChIKey** | `=SMILES2INCHIKEY(A2)` | `String` | `"BSYNRYMUTXBXSQ-UHFFFAOYSA-N"` |
| **InChI ➔ InChIKey (직접)** | `=INCHI2INCHIKEY(A2)` | `String` | `"BSYNRYMUTXBXSQ-UHFFFAOYSA-N"` |

## 6. 공용 `[style]` (표준 13종 키) · `[highlight]` 규격

`=SMILES2IMG`와 `=SMILES2IMG.FLOAT` 두 함수가 동일하게 해석하는 2번째 `[style]`(`key=value`, 공백 구분) 및 3번째 `[highlight]`(SMARTS) 규격입니다 ([스타일 · 하이라이트](/ko/excel/styles-reactions)). 직접 타이핑하는 대신 **`[SMILES]` ➔ `[Style Presets]`** (우클릭 ➔ **`Edit Style...`**)로 실시간 미리보기 창에서 편집할 수도 있습니다:

<FeatureMedia id="excel-style-matrix" />

| 키 / 인수 | 허용 값 | 기본값 | 효과 |
| :--- | :--- | :--- | :--- |
| **`preset=`** | `default` \| `acs` \| `acs-color` \| `wiley` \| `patent` \| `textbook` \| `expanded` \| `slide` \| `dark` \| `dark-mono` | `default` | 1급 논문·교육·특허·발표 번들 (`acs`: B&W 1.0/18%; `acs-color`: 컬러 1.0/18%; `wiley`: B&W 1.25/18%; `patent`: B&W 1.8/20%/CH₃; `textbook`: 컬러 1.5/전탄소; `expanded`: B&W 1.4/전탄소+전개수소; `slide`: 컬러 2.0; `dark`: 파스텔 CPK 2.0; `dark-mono`: 순백 2.0); 후속 키가 CSS 마지막 값 우선으로 덮어씀 |
| **`theme=`** | `color` \| `bw` \| `dark` \| `dark-mono` | `color` | IUPAC CPK 컬러, 흑백 단색, 다크 파스텔 CPK(흰색 탄소), 다크 순백 단색 |
| **`bg=`** | `trans` \| CSS 색상 \| `#RGB`/`#RRGGBB` | `trans` | 투명 캔버스 또는 단색 배경 (`bg=white`, `bg=#1E293B`) |
| **`ink=`** | CSS 색상 \| `#RGB`/`#RRGGBB` | *(테마 따름)* | 결합선·탄소 잉크 색상 (`ink=#1E40AF`, `ink=white`) |
| **`hl-color=`** | CSS 색상 \| `#RGB`/`#RRGGBB` | Indigo 빨강 | `[highlight]` 일치 부분 강조색 (`hl-color=#2563EB`) |
| **`weight=`** | `thin` (`1.0`) \| `normal` (`1.5`) \| `bold` (`2.0`) \| `0.5`..`3.0` | `normal` (`1.5`) | 결합선 두께 배수 |
| **`size=`** | `compact` (`48`) \| `normal` (`80`) \| `hd` (`120`) \| `30`..`200` | `normal` (`80`) | 출력 결합 길이 (픽셀) |
| **`spacing=`** | `10`..`35` (%) | `18` | 이중·삼중 결합선 간격 비율 (`render-bond-spacing`) |
| **`margin=`** | `0`..`80` (px) | `30` | 외곽 여백 픽셀 (`render-margins`) |
| **`carbon=`** | `skeletal` \| `methyl` \| `all` | *(자동)* | 탄소 표시 모드: 골격 생략, 말단 `CH3`, 모든 탄소 `C` *(미지정 시 중원자 4개 이하는 말단 `CH3` 자동 표시)* |
| **`label=`** | `none` 또는 `num`, `stereo`, `h`, `abs` 쉼표 조합 | *(없음)* | 원자 번호, 실제 CIP *(R)/(S)* · *(E)/(Z)*, 수소 펼침, 확장 입체(`abs`/`&1`/`or1`); 중복 `label=`은 합집합 누적 |
| **`rot=`** | 각도 `-3600`~`3600` (예: `90`, `-45`) | `0` | 2D 평면 시계 방향 회전 (카이랄 *R/S* 입체 보존) |
| **`align=`** | SMILES / SMARTS 골격 | *(없음)* | SAR 유도체 공통 골격 2D 강체 정렬 (대소문자 엄격, *R/S* 보존) |
| **3인수 `[highlight]`** | 공백 구분 SMARTS / `@1-6,12` / 셀 참조 | *(없음)* | 일치 SMARTS 부분구조 및/또는 정확한 1-based `@` 원자·결합 강조 (`=SMILES2IMG(A2, , $B$3)`, `"@5-10"`) |

## 7. 상태 및 오류 코드 안내

| 코드 | 원인 | 해결 방법 |
| :---: | :--- | :--- |
| **`#N/A`** | 미등록 화합물명/CAS인데 `Online Lookup`이 `OFF`(기본값)이거나, PubChem 미등록(`SMILES2NAME`, `NAME2SMILES`, `CAS2*`, `*2CAS`), 전이금속·유기금속 착물의 `LogP`/`TPSA` 가드, 또는 R-그룹(`*`)/반응식을 단일 분자 물성에 입력했습니다. | 미등록 물질명·CAS는 **`[SMILES]` ➔ `[Online Lookup]`**(`ON`)을 켜면 `#N/A` 셀이 자동 재계산됩니다. 그 외에는 철자나 입력 형식을 확인하세요. *(`=SMILES2IMG`는 대기열 렌더링 완료 전 잠시 빈 셀로 표시된 뒤 자동 갱신됩니다.)* |
| **`#VALUE!`** | 화학 문법 오류, 잘못된 `[style]`/`[highlight]`/`align=` 옵션, `CAS2SMILES`/`CAS2NAME`의 잘못된 CAS 형식·체크 디지트, `SMILES2*`/`SMILES.MATCH`에 비-SMILES 입력, `INCHI2SMILES`/`INCHI2INCHIKEY`에 비-InChI 입력, `SMILES2TPSA`에 비논리값 `include_sp` 입력, 또는 빈 셀입니다. | `[style]`에는 공백 구분 `key=value`만 사용하고, 이름·CAS·InChI는 `=NAME2SMILES(A2)` · `=CAS2SMILES(A2)` · `=INCHI2SMILES(A2)`로 변환해 `=SMILES2*`에 연결하거나 **`[SMILES]` ➔ `[Diagnostics]` ➔ `Show Diagnostics Log`**에서 정확한 원인을 확인하세요. |
