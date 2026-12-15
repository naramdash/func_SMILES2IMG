# 시약명 · 용매 · CAS 구조식 렌더링

SMILES 문자열을 따로 찾지 않아도 **영문 화합물 이름**, **실험실 용매 약어**(`THF`, `DMF`, `DMSO`, `DCM`), **시약**, **CAS 등록번호**(`"50-78-2"`)를 **`=NAME2SMILES`**, **`=CAS2SMILES`**, **`=CAS2NAME`**, **`=NAME2CAS`**, **`=SMILES2CAS`** 로 상호 변환하고, **`=SMILES2IMG(NAME2SMILES(A2))`** · **`=SMILES2IMG(CAS2SMILES(A2))`** 로 2D 화학 구조식을 즉시 렌더링할 수 있습니다.

<FormulaTable
  title="시약명 · 용매 · CAS 시트"
  :columns='["시약명 / CAS", "수식"]'
  :rows='[
    { input: "Aspirin", formula: "=SMILES2IMG(NAME2SMILES(A2))", desc: "영문 시약명·의약품 이름을 NAME2SMILES 브리지로 렌더링", out: "아스피린 2D" },
    { input: "50-78-2", formula: "=SMILES2IMG(CAS2SMILES(A3))", desc: "엄격 CAS 등록번호(체크 디지트 검증)를 CAS2SMILES 브리지로 렌더링", out: "아스피린 2D" },
    { input: "", formula: "=CAS2NAME(\"50-78-2\")", desc: "CAS 등록번호에서 물질명 직접 조회", out: "Aspirin" },
    { input: "", formula: "=NAME2CAS(\"THF\")", desc: "실험실 용매 약어·물질명에서 대표 CAS 번호 직접 조회", out: "109-99-9" }
  ]'
/>

<FeatureMedia id="excel-name-cas" />

## 1. 내장 오프라인 사전 + Opt-In PubChem 캐시 (`Online Lookup`)

`=NAME2SMILES(이름)`, `=CAS2SMILES(CAS)`, `=CAS2NAME(CAS)`, `=NAME2CAS(이름)`, `=SMILES2CAS(SMILES)` — 단독 호출 또는 `=SMILES2IMG(NAME2SMILES(A2), ...)` · `=SMILES2IMG(CAS2SMILES(A2), ...)` (Excel 2016~2021용 `=SMILES2IMG.FLOAT`) 중첩 호출 — 는 먼저 **내장 115종 오프라인 사전**과 **30일 로컬 디스크 캐시**(`%LOCALAPPDATA%\Smiles2Img`)를 조회하므로, 주요 의약품·용매·아미노산·CAS 번호는 외부 통신 없이 **100% 오프라인**으로 즉시 변환·렌더링됩니다.

::: info 기본 오프라인(`Online Lookup: OFF`), 파일 단위 저장 및 `#N/A` 자동 재계산
기밀 연구 보호를 위해 모든 새 파일·미설정 파일의 **`[SMILES]` ➔ `[Online Lookup]`은 기본 `OFF`** 상태입니다:
* 내장 사전·로컬 캐시에 없는 화합물을 입력하면 외부 요청 없이 **`#N/A`**를 반환하고(비침해 `func_SMILES2IMG` 토스트 1회 + `Diagnostics Log` 기록), 네거티브 캐시를 오염시키지 않습니다.
* 리본 **`[SMILES]` ➔ `[Online Lookup]`**을 클릭해 현재 통합 문서를 **`ON`**으로 켜면(`Workbook.CustomXMLParts`에 저장), 해당 통합 문서의 `#N/A` 이름·CAS 조회 수식(`=NAME2SMILES`, `=SMILES2NAME`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, 중첩 `=SMILES2IMG(...)` 포함)이 **자동으로 재계산**되며(동시에 열린 다른 `OFF` 통합 문서는 엄격히 격리), 내장 **초당 4회 스로틀링**과 **`503`/`429` 재시도 백오프**로 대량 행을 안정적으로 조회한 뒤 **30일간 로컬 캐시**합니다. `ON`이 저장된 파일을 다시 열 때는 `func_SMILES2IMG` 플로팅 토스트로 즉시 안내합니다.
* CAS 번호는 로컬에서 체크 디지트를 먼저 검증해 잘못된 번호(`"50-78-3"` 등)는 네트워크 요청 없이 `CAS2SMILES`/`CAS2NAME`에서는 `#VALUE!`, `NAME2SMILES`/`NAME2CAS`에서는 `#N/A`를 반환합니다.
:::

| 분류 | 내장 오프라인 지원 항목 (주요 예시) | 수식 예시 |
| :--- | :--- | :--- |
| **실험실 용매** | `THF` (`109-99-9`), `DMSO` (`67-68-5`), `DMF` (`68-12-2`), `DCM` (`75-09-2`), `Acetonitrile` (`75-05-8`), `Ethyl Acetate` (`141-78-6`), `Acetone`, `Ethanol`, `Methanol`, `Pyridine`, `Toluene`, `Benzene`, `Chloroform`, `Diethyl Ether`, `Hexane`, `Cyclohexane` | `=SMILES2IMG(NAME2SMILES("THF"))` |
| **커플링 시약 · 염기 *(PubChem ➔ 30일 로컬 캐시)*** | `HATU`, `DIPEA`, `DMAP`, `EDCI`, `HOBt`, `mCPBA`, `TFA` *(최초 1회 PubChem 조회 후 로컬 디스크 30일 캐시)* | `=SMILES2IMG(NAME2SMILES("HATU"))` |
| **주요 의약품** | `Aspirin` (`50-78-2`), `Caffeine` (`58-08-2`), `Acetaminophen` (`Paracetamol`, `103-90-2`), `Ibuprofen` (`15687-27-1`), `Naproxen`, `Penicillin G`, `Amoxicillin`, `Artemisinin`, `Paclitaxel` | `=SMILES2IMG(CAS2SMILES("50-78-2"))` |
| **생체분자 · 아미노산** | `Glucose`, `Vitamin C`, `Citric Acid`, `Glycine`, `Alanine`, `Dopamine`, `Serotonin`, `Epinephrine`, `Cholesterol` | `=SMILES2IMG(NAME2SMILES("Caffeine"))` |

::: tip 공용 `[style]` · `[highlight]` 옵션과 리본 도구를 그대로 지원합니다
`=SMILES2IMG(NAME2SMILES(...))` 역시 동일한 `[style]` · `[highlight]` 인수와 무손실 `Style Presets` 재작성, `Copy SMILES`, `Copy Vector SVG`, `Molecule Info`를 그대로 지원합니다:
* ACS 1996 흑백 선화: `=SMILES2IMG(NAME2SMILES(A2), "preset=acs")`
* 다크 슬라이드 파스텔 CPK: `=SMILES2IMG(NAME2SMILES(A2), "preset=dark bg=#1E293B")`
* 카복실산 작용기 강조: `=SMILES2IMG(NAME2SMILES(A2), , "C(=O)[OH]")`

표준 13종 키 전체 규격은 [**스타일 · 하이라이트**](/ko/excel/styles-reactions) 페이지에서 확인하세요.
:::

## 2. 권장 패턴: 명시적 `=NAME2SMILES` 열 + `=SMILES2IMG` · 분자량(`MW`) 연동

실험실 시약 재고표나 합성 노트(ELN)에서는 B열에 `=NAME2SMILES(A2)`를 한 번만 계산해 해석된 SMILES(염·이성질체)를 눈으로 검수하고, C열 구조식(`=SMILES2IMG(B2)`)과 D열 분자량(`=SMILES2MW(B2)`)이 모두 B열을 참조하도록 구성하면 가장 깔끔하고 빠릅니다:

| A열 (시약명 / CAS 입력) | B열 (`=NAME2SMILES(A2)`) | C열 (`=SMILES2IMG(B2)`) | D열 (`=SMILES2MW(B2)`) |
| :--- | :--- | :---: | :---: |
| `Salicylic Acid` | `O=C(O)c1ccccc1O` | *(2D 구조식)* | `138.12` |
| `50-78-2` *(Aspirin)* | `CC(=O)Oc1ccccc1C(=O)O` | *(2D 구조식)* | `180.16` |
| `DIPEA` *(PubChem ➔ 30일 캐시)* | `CCN(C(C)C)C(C)C` | *(2D 구조식)* | `129.24` |

## 관련 가이드

- [**SMILES · InChI**](/ko/excel/structures) — 공용 3인수 구조 및 대량 SMILES/InChI 구조식 표 만들기
- [**스타일 · 하이라이트**](/ko/excel/styles-reactions) — 배경색, ACS 흑백, SMARTS 강조, 회전 키워드 전체 규격
- [**표기법 변환 · InChIKey**](/ko/excel/data-sdf) — 시약명·CAS를 표준 SMILES(`=NAME2SMILES`) 및 InChIKey로 변환하기
