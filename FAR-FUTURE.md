# FAR-FUTURE.md — Long-Term Chemistry & Cheminformatics Roadmap

이 문서는 **func_SMILES2IMG** (`v2.0.0-preview.3` 이후 **RDKit + Indigo 듀얼 엔진 아키텍처** 기준)에서 장기 로드맵으로 보류한 **의약화학(Medicinal Chemistry) 고급 디스크립터, 염(Salt) 정규화, SDF 입출력, 그리고 듀얼 엔진 경계·한계 대응**을 정리합니다.  
특히 **Git 이력 전수 대조를 통해 "과거에 구현했다가 의도적으로 제거한 기능"과 "신규 제안 기능", "이미 완료된 항목"을 명확히 구분**하고, **RDKit과 Indigo를 동시에 운용하는 현재 아키텍처**에서 각 엔진의 강점을 어떻게 분담할지와 실제로 도달 가능한 신뢰도 상한·한계를 기록합니다.

---

## 0. 현재 듀얼 엔진 베이스라인 (`v2.0.0-preview.3` · `4d6d1df`)

`func_SMILES2IMG`는 단일 화학 엔진으로 치우치지 않고, **네이티브 Clang RDKit `2026.09.3`**과 **EPAM Indigo `1.49.0`**을 각자의 강점에 맞춰 동시에 운용합니다.

| 엔진 | 현재 탑재 구성 | 현재 담당 역할 | 향후 로드맵에서의 강점 영역 |
| :--- | :--- | :--- | :--- |
| **RDKit `2026.09.3`** *(Clang 네이티브 `smiles2img_rdkit.dll`, x64/x86 정적 링크 + IUPAC InChI `1.07.3`)* | `Descriptors`, `Fingerprints`, `DataStructs`, `CIPLabeler`, `FileParsers`, `SubstructMatch`, `ChemTransforms`, `RDInchiLib` 등 정적 `.lib` 이미 빌드됨 *(필요 시 `MolStandardize` 타깃만 추가 가능)* | • 소분자 물성 계산 (`MW`, `ExactMass`, `Formula`, `LogP`, `TPSA`, `HeavyAtoms`, `Rings`, `AromaticRings`, `Fsp3`)<br>• 전이금속 `LogP`/`TPSA` `#N/A` 가드<br>• Canonical SMILES · InChI · InChIKey 변환<br>• Daylight SMARTS 부분구조 매칭 (`*.MATCH`) 및 검증 (`ISSMILES`, `ISINCHI`) | • 업계 표준 의약화학 디스크립터 (`HBD`, `HBA`, `RotBonds`)<br>• **Morgan(ECFP4) + Tanimoto** 유사도<br>• **CIP 기반 카이랄 중심** (`includeUnassigned=true`, 메소 판별)<br>• `MolStandardize` 기반 염 제거·중화<br>• `SDMolSupplier`/`SDWriter` 동적 `<SD_TAG>` 스트리밍 |
| **EPAM Indigo `1.49.0`** *(`Indigo.Net` + `indigo.dll` / `indigo-renderer.dll`)* | x64/x86 네이티브 런타임 내장 *(렌더링·KET 핵심 엔진으로 상시 운용)* | • **2D 구조식 렌더링 전체** (PNG/SVG, `*2IMG`, `*.FLOAT`, Word/PowerPoint 삽입, 출판 품질 레이아웃, `rot90`/`rot180`/`rot270`, 컬러/흑백/다크 프리셋)<br>• **`hl:` 부분구조 강조 · `align:` 스캐폴드 정렬**<br>• **KET(Ketcher JSON) 네이티브 브리지** (`KET ↔ Molblock/SMILES/InChI`, `KET2*`, `KET.MATCH` 입력 변환)<br>• 반응식(Reaction) · 거대분자 · 쿼리/R-그룹 구조 렌더링 | • SDF Import/Export 시 **2D 좌표 보존 및 배치 2D 렌더링·KET 변환** 연계<br>• 유사도/부분구조 분석 결과의 **스캐폴드 `align:`·`hl:` 시각화**<br>• 반응식 렌더링·레이아웃·원자 매핑(AAM) 및 Ketcher KET 생태계 왕복 호환성<br>• 쿼리/R-그룹/비표준 스케치 구조의 유연한 2D 표현 |

> **원칙**: 향후 기능을 확장할 때도 **계산·표준 지문·CIP·SDF 태그 파싱은 RDKit**, **2D 시각화·스캐폴드 정렬/강조·KET·반응식/쿼리 표현은 Indigo**를 우선 조합하는 **듀얼 엔진 협업**을 기본 전제로 삼습니다.

---

## 1. Git 이력 대조 & 현재 상태 총괄표

> **역사적 맥락**: 아래 논의 항목 중 **대부분(`HBD`, `HBA`, `RotBonds`, `Lipinski`, `Chiral`, `Similarity`, `SDF`)은 과거 Indigo 단독 시절 `v1.7.0-preview.1`(`8b8e6cc`)·`v1.8.0`(`b2ce117`)에 존재했다가 정확도·표준 불일치 문제로 `v1.9.0`(`c959be4`)에서 의도적으로 제거된 기능들**입니다. `v2.0.0-preview.3`(`4d6d1df`)에서 RDKit이 합류하며 기술적 제약은 크게 해소되었으나, **업계 정의 불일치나 화학 도메인 본질 모호성이 남는 항목들은 여전히 보류** 상태입니다.

| 기능 / 항목 | 현재 상태 | Git 이력 (도입 → 제거/완료) | 과거(Indigo 단독) 한계 | 현재(RDKit + Indigo) 도달 신뢰도 | 향후 판단 & 역할 분담 |
| :--- | :---: | :--- | :--- | :---: | :--- |
| **전이금속 LogP/TPSA `#N/A` 가드 & Cisplatin 교정** | **✅ 완료** | `4d6d1df` (`v2.0.0-preview.3`) | 표기법별 LogP/TPSA 비물리적 변동 | **완료 (99%+)** | RDKit 브리지(`smiles2img_rdkit.cpp`) 및 유닛 테스트 반영 완료 *(2D 렌더링은 Indigo 정상 유지)* |
| **Indigo `generic` 방향족성 모델 고리/물성 괴리** | **✅ 해소** | `4d6d1df` (`v2.0.0-preview.3`) | 비벤젠계 고리 수 집계 차이 | **해소 (RDKit 일치)** | 계산·SMARTS는 RDKit 이관 완료 *(2D 렌더링은 Indigo 유지)* |
| **`SMILES2HBD`** (수소결합 주개) | **⏳ 보류** *(과거 제거)* | `8b8e6cc` → `c959be4` (`v1.9.0`) | 방향족 N 예외→`0` 오반환, 개별 H 합 | **높음 (95~98%)** *(RDKit `calcNumHBD` / `calcNumLipinskiHBD`)* | 조건부 검토 *(RDKit 담당 · 정의/호변이성질체 옵션 명시 시)* |
| **`SMILES2ROTBONDS`** (회전 가능 결합) | **⏳ 보류** *(과거 제거)* | `8b8e6cc` → `c959be4` (`v1.9.0`) | 아마이드·니트로 오포함 | **높음 (95%+)** *(RDKit `calcNumRotatableBonds`)* | 조건부 검토 *(RDKit 담당 · `Strict`/`NonStrict` 기준 명시 시)* |
| **`SMILES2HBA`** (수소결합 받개) | **⏳ 보류** *(과거 제거)* | `8b8e6cc` → `c959be4` (`v1.9.0`) | 단순 `N+O` 합 (`NOCount`) | **RDKit 일치 100% / 업계 교차 80~90%** | 신중 보류 *(RDKit vs PubChem `F` 포함 vs Lipinski 정의 불일치 잔존)* |
| **`SMILES.SIMILARITY`** (2D Tanimoto) | **⏳ 보류** *(과거 제거)* | `8b8e6cc` → `c959be4` (`v1.9.0`) | Indigo 독자 지문 → ECFP4 비교 불가(`<50%`) | **매우 높음 (99%+ vs 표준 ECFP4)** *(RDKit `Fingerprints.lib`)* | 검토 가능 *(RDKit Morgan/ECFP4 계산 + Indigo `align:`/`hl:` 2D 비교 연계)* |
| **`SMILES2CHIRAL`** (카이랄 중심 수) | **⏳ 보류** *(과거 제거)* | `b2ce117` → `c959be4` (`v1.9.0`) | 라세미 SMILES → `0` 오반환 | **높음 (95%+)** *(RDKit `CIPLabeler` + `includeUnassigned`)* | 조건부 검토 *(RDKit 담당 · E/Z 및 미지정 중심 카운트 스펙 정의 필요)* |
| **`SMILES2PARENT` / `DESALT`** (염 제거) | **⏳ 보류** *(신규)* | 이력 없음 | 단순 최대 프래그먼트의 전하 잔존·대형 카운터이온 오탐 | **중~높음 (85~92%)** *(RDKit `MolStandardize` 추가 시)* | 조건부 검토 *(RDKit 정규화 + Indigo 2D/KET 호환 · 복합제/공결정 8~15% 본질 한계)* |
| **`Import SDF` / `Export SDF`** | **⏳ 보류** *(과거 제거)* | `8b8e6cc` → `c959be4`(Export) → 이후 Import 제거 | 고정열, `<SD_TAG>` 누락, 500행 제한 | **높음 (~95%)** *(RDKit + Indigo 협업)* | v2.0 안정화 후 검토 *(RDKit `FileParsers` 동적 태그/스트리밍 + Indigo 2D 좌표/렌더링/KET)* |
| **`SMILES2LIPINSKI`** (`"PASS"`/`"FAIL"`) | **🚫 영구 제외** | `8b8e6cc` → `c959be4` (`v1.9.0`) | 0-위반 하드코딩 + 연쇄 오차 | — | **복원 금지** *(Excel `=IF(AND(...))` 수식이 투명·정확)* |
| **`flip` / `flipy`** (2D 거울상 반전) | **🚫 영구 제외** | `4852c5b` (`v1.2.0`) → `c959be4` (`v1.9.0`) | 쐐기/점선 입체화학 *R*↔*S* 반전 | — | **영구 복원 금지** *(평면 회전 `rot90`/`180`/`270`만 유지)* |

---

## 2. 이미 완료된 항목 기록 (`v2.0.0-preview.3` · `4d6d1df`)

### 2.1 전이금속·유기금속 착물 LogP / TPSA `#N/A` 가드 및 Cisplatin 교정
- **배경 문제**: 시스플라틴(Cisplatin) 같은 전이금속 착물은 동일한 화학종이라도 SMILES 전하 표기법에 따라 Wildman-Crippen LogP와 Ertl TPSA가 비물리적으로 크게 변동합니다(예: `[NH3][Pt]([NH3])(Cl)Cl` vs `[NH3+][Pt-2]([NH3+])(Cl)Cl`, 실험값 LogP ≈ `-2.19`).
- **적용 결과**:
  - [office-addin/native/rdkit-bridge/smiles2img_rdkit.cpp](office-addin/native/rdkit-bridge/smiles2img_rdkit.cpp)에서 전이금속(`Z = 21..30, 39..48, 72..80, 104..112`), 란탄족(`57..71`), 악티늄족(`89..103`) 원자 포함 시 `has_transition_metal = 1`로 판별해 **Formula·MW·ExactMass·HeavyAtoms·InChIKey 및 Indigo 2D 렌더링은 정상 유지**하면서 `HasLogP = false`, `HasTpsa = false` → Excel UDF `#N/A`를 반환하도록 구현 완료. *(의약화학 약물에 정상 등장하는 `B`, `Si`, `Se` 등 준금속은 차단 제외.)*
  - [tests/Unit/RealSubstanceEdgeCaseTests.cs](tests/Unit/RealSubstanceEdgeCaseTests.cs)의 Cisplatin 테스트 SMILES를 실제 시스플라틴(`[NH3+][Pt-2]([NH3+])(Cl)Cl`, `H6Cl2N2Pt`, MW `300.05`)으로 교정 및 회귀 검증 완료.

### 2.2 방향족성 모델 고리/디스크립터 집계 괴리 해소
- 과거 Indigo `generic` 방향족성 모델로 인해 일부 비벤젠계 방향족(아줄렌·포르피린 등)에서 RDKit/Daylight 기준과 고리·방향족 고리 수가 어긋나던 문제는, 모든 계산·고리·SMARTS 경로를 RDKit `2026.09.3` 정식 엔진으로 이관하면서 해소되었습니다. *(2D 구조식 렌더링은 Indigo의 시각 품질과 레이아웃을 그대로 유지합니다.)*

---

## 3. 보류 중인 의약화학 UDF 상세 분석 (과거 Indigo 단독 실측 vs 듀얼 엔진 재평가)

### 3.1 역사적 참고: `v1.9.0` 제거 근거가 된 Indigo 단독 실측 벤치마크 (17종)

`v1.9.0`(`c959be4`) 이전 코드처럼 `Indigo.Net 1.49.0` 디스크립터 메서드를 그대로 호출했을 때(`Ind*`)의 오차를 보존용으로 기록합니다. 향후 어떤 경로에서도 Indigo 디스크립터 API를 직접 재노출하지 않도록 하는 근거 자료입니다:

| 화합물 | `IndHBD`(과거) | `PubHBD` | `IndHBA`(과거) | `IndRot`(과거) | `PubRot` | 과거 Indigo 단독 호출 시 핵심 괴리 원인 |
| :--- | :---: | :---: | :---: | :---: | :---: | :--- |
| Water | `2` | `1` | `1` | `0` | `0` | 개별 H 수(2) vs 주개 중원자 수(1) |
| Aniline | `2` | `1` | `1` | `0` | `0` | `-NH2` H 개수(2) vs 주개 N 원자(1) |
| Pyrrole | `1` | `1` | `1` | `0` | `0` | 방향족 `[nH]`(비공유전자쌍 비가용)를 HBA 포함 |
| **Pyridine** | **`ERR` → `0`** | `0` | `1` | `0` | `0` | `dearomatize()` 미호출 시 방향족 N 예외 |
| DMF | `0` | `0` | `2` | **`1`** | `0` | 아마이드 `C(=O)-N`을 회전결합 포함 |
| N-Me-Acetamide | `1` | `1` | `2` | **`1`** | `0` | 아마이드 `C(=O)-N` 포함 + 아마이드 N을 HBA 집계 |
| Nitrobenzene | `0` | `0` | `3` | **`1`** | `0` | 니트로 `[N+]` HBA 집계 + `Ar-NO2` 회전결합 집계 |
| Acetylcholine | `0` | `0` | `3` | `4` | `4` | 4차 암모늄 `[N+]`(비공유전자쌍 없음)을 HBA 집계 |
| Glycine (zwitterion) | `3` | `1` | `3` | `1` | `1` | `[NH3+]`의 3개 H를 3 HBD로, `[NH3+]`를 HBA로 집계 |
| **Caffeine** | **`ERR` → `0`** | `0` | **`6`** | `0` | `0` | 방향족 N 예외 + 아마이드/피롤 N까지 HBA 6개(PubChem 3) |
| Paracetamol | `2` | `2` | `3` | **`2`** | `1` | 아마이드 `C(=O)-N` 회전결합 오포함 |
| **Sulfamethoxazole** | **`ERR` → `0`** | `2` | `6` | `3` | `3` | 무음 `catch`로 실제 `2`인데 `0` 오반환 |
| Amoxicillin | `5` | `4` | `8` | **`5`** | `4` | 개별 H 수(5) + 아마이드 `C(=O)-N` 오포함 |
| **Metformin** | `5` | `3` | `5` | **`3`** | `2` | **호변이성질체 의존** + 구아니딘 C-N |
| Atorvastatin | `4` | `4` | `7` | **`13`** | `12` | 아마이드 `C(=O)-N` 오포함 + PubChem `F` HBA 기준 차이 |
| **Bortezomib** | **`ERR` → `0`** | `4` | `8` | **`11`** | `9` | 무음 `catch`로 `0` 오반환 + 아마이드 2개 오포함 |

---

### 3.2 항목별 듀얼 엔진(`RDKit` + `Indigo`) 기반 재평가 및 설계 조건

#### ① 수소결합 주개 (`SMILES2HBD`) — *과거 제거됨 · 현재 도달 신뢰도 높음 (95~98%)*
- **현재 구현 여건 (RDKit)**: 이미 링크된 `Descriptors.lib`에 `RDKit::Descriptors::calcNumHBD` (RDKit 기본, 주개 중원자 수)와 `calcNumLipinskiHBD` (Lipinski `OH+NH` 합)가 모두 내장되어 있어 과거 Indigo 방향족 N 예외·무음 `0` 오반환 문제가 완전히 해소됨. `KET2HBD` 등이 필요하면 기존 Indigo `KET → Molblock → RDKit` 브리지를 그대로 재사용 가능.
- **남은 본질 한계 (~2~5%)**: 입력 SMILES의 **호변이성질체 형태**(예: Metformin 4 vs 3), `-SH`(티올) 포함 여부, Lipinski 원논문 정의(`OH+NH` 합) vs RDKit/PubChem 정의(주개 중원자 수) 간 혼용. 도입 시 기본값(`"rdkit"`)과 선택 옵션(`"lipinski"`)을 툴팁·문서에 명시해야 함.

#### ② 수소결합 받개 (`SMILES2HBA`) — *과거 제거됨 · RDKit 일치 100% / 업계 교차 신뢰도 중간 (80~90%)*
- **현재 구현 여건 (RDKit)**: `Descriptors.lib`의 `calcNumHBA` (RDKit SMARTS 기반, 아마이드·피롤·4차 `[N+]` 제외)와 `calcNumLipinskiHBA` (`NOCount`)를 즉시 호출 가능.
- **여전히 보류하는 근본 이유**: 엔진 결함은 해소되었지만 **업계 자체에 단일 HBA 표준이 존재하지 않음**:
  - **Lipinski 1997 (`NOCount`)**: 단순 `N + O` 합 (`Caffeine = 6`, `Atorvastatin = 7`).
  - **RDKit `calcNumHBA`**: SMARTS 기반(`F` 미포함, 아마이드/피롤/4차 `[N+]` 제외, 에스터·설폰아마이드·아닐린 세부 예외).
  - **PubChem (Cactvs)**: **불소(`F`)를 HBA로 집계하는 경우**가 있고 황(`S`) 처리도 RDKit과 상이.
- RDKit 공식을 그대로 노출하더라도 연구자가 PubChem·ChemDraw 값과 비교할 때 10~20% 화합물에서 ±1~2 차이가 불가피하므로, 정의 모드 명시 및 문서화 없이 도입하지 않음.

#### ③ 회전 가능 결합 수 (`SMILES2ROTBONDS`) — *과거 제거됨 · 현재 도달 신뢰도 높음 (95%+)*
- **현재 구현 여건 (RDKit)**: `Descriptors.lib`의 `calcNumRotatableBonds(*mol, NumRotatableBondsOptions::Default | Strict | NonStrict)`를 바로 노출 가능해 과거 Indigo의 아마이드 `C(=O)-N`·니트로 `Ar-NO2` 오포함 문제가 완전히 해결됨.
- **남은 미세 차이 (~3~5%)**: RDKit 내부의 `Strict`(에스터·설폰아마이드·공액 결합 추가 제외) vs `NonStrict`(기본값) 선택과 PubChem Cactvs의 설폰아마이드·카바메이트·포스페이트 사슬(`ATP`) 처리 차이. 도입 시 기본 모드(`NonStrict`/Veber 기준)와 선택 옵션을 명확히 문서화해야 함.

#### ④ 2D 구조 유사도 (`SMILES.SIMILARITY` / `TANIMOTO`) — *과거 제거됨 · 현재 도달 신뢰도 매우 높음 (99%+ vs 표준 ECFP4)*
- **과거 제거 원인 (`c959be4`)**: Indigo `mol.fingerprint("sim")`은 독자 2D 경로 지문이라 논문·사내 DB의 표준 **ECFP4(Morgan radius=2, 2048-bit)** Tanimoto와 절대 수치가 호환되지 않았음(`<50%`).
- **현재 구현 여건 (RDKit + Indigo 시너지)**:
  - `Fingerprints.lib`과 `DataStructs.lib`가 **이미 현재 빌드 타깃에 포함**되어 있어, 업계 표준 **RDKit Morgan(ECFP4, radius=2, 2048-bit) + Tanimoto** (및 선택적 MACCS 166-bit, `useChirality` 옵션)를 C-ABI 함수 1~2개로 정밀하게 노출 가능.
  - **Indigo 연계 활용**: 유사도 상위 히트 화합물을 엑셀에서 나란히 비교할 때 기존 **Indigo 2D 렌더링의 `align:<기준 스캐폴드>` 및 `hl:<공통 부분구조>`** 옵션과 결합하면, 수치 계산(RDKit)과 직관적 SAR 시각화(Indigo)가 자연스럽게 이어짐.
- **도입 시 필수 조건**: 기본 지문 규격(`ECFP4 / Morgan r=2, 2048-bit, Tanimoto`)과 입체 반영 여부(`useChirality`)를 함수 툴팁과 문서에 명시해야 함.

#### ⑤ 카이랄 중심 수 (`SMILES2CHIRAL`) — *과거 제거됨(`b2ce117` → `c959be4`) · 현재 도달 신뢰도 높음 (95%+)*
- **과거 제거 원인**: Indigo `countStereocenters()`는 `@`/`@@`가 명시된 중심만 세어 라세미/2D 평면 SMILES(예: 입체 미표기 Ibuprofen)를 `0`으로 오반환.
- **현재 구현 여건 (RDKit)**: `CIPLabeler.lib`가 **이미 컴파일되어 있음**. RDKit의 `Chirality::findPotentialStereo` / `FindMolChiralCenters(..., includeUnassigned=true, useLegacyImplementation=false)`를 사용하면 **명시된 중심 + 미지정 잠재 카이랄 중심 + 메소(meso) 대칭 판별**까지 정교하게 계산 가능.
- **도입 시 설계 조건**: 반환 대상을 (a) 전체 사면체 카이랄 중심(지정+미지정), (b) 지정된 중심만, (c) 미지정 중심만, (d) 이중결합 *E*/*Z* 입체 중심 포함 여부 중 어떻게 정의·옵션화할지 명확한 스펙이 필요(축/면 카이랄성·아트로프이성질체 예외는 문서에 명시).

#### ⑥ 염 제거 / 모화합물 추출 (`SMILES2PARENT` / `SMILES2DESALT`) — *신규 · 도달 신뢰도 중~높음 (85~92%)*
- **단순 최대 프래그먼트 추출의 한계**:
  1. **전하 잔존**: `[Na+].CC(=O)[O-]` → `CC(=O)[O-]`(`-1`), `CC[NH3+].[Cl-]` → `CC[NH3+]`(`+1`)로 남아 후속 `LogP`/`TPSA`가 중성 모분자와 달라짐.
  2. **대형 유기 카운터이온 오탐**: 저분자 API(MW 180) + Pamoate(MW 388) 조합에서 카운터이온을 모분자로 오인.
- **현재 구현 여건 (RDKit + Indigo)**:
  - RDKit `2026.09.3` 소스에 포함된 `MolStandardize` (`LargestFragmentChooser`, `Uncharger`, `Cleanup`, `Salts.txt` 기반 SaltRemover) 타깃을 [scripts/Build-RdkitNative.ps1](scripts/Build-RdkitNative.ps1)에 추가하면 정규화 파이프라인을 구현할 수 있으며, `KET` 입력이나 결과의 2D 구조식 표시는 기존 Indigo 브리지·렌더러와 그대로 연동 가능.
  - **남은 본질 한계 (8~15%)**: **복합제(2-API), 공결정(Co-crystal), 4차 암모늄(중화 불가), 양쪽성이온, 금속 착물**은 엔진과 무관하게 자동 판별에 화학적 모호성이 남으므로, 사전 기반 제거 + `neutralize` 선택 옵션을 명시적으로 설계해야 함.

---

## 4. 영구 비복원 결정 항목 (Do Not Restore)

과거 `v1.9.0`(`c959be4`) 및 `v2.0.0` 리팩터링에서 제거된 아래 4개 항목은 엔진과 무관한 구조적·화학적 이유로 **향후에도 복원하지 않습니다**:

1. **`flip` / `flipy` (2D 거울상 좌우·상하 반전 — `4852c5b` 도입 → `c959be4` 제거)**
   - 2D 좌표만 반전하면 쐐기(wedge)/점선(hash) 결합의 입체화학(*R* ↔ *S*)이 반전되어 **전혀 다른 거울상 이성질체(enantiomer)를 잘못 표시하는 치명적 화학 오류**를 유발합니다. 입체화학이 보존되는 평면 회전(`rot90`, `rot180`, `rot270`)만 유지합니다.
2. **`SMILES2LIPINSKI` (블랙박스 `"PASS"`/`"FAIL"` 판정 — `8b8e6cc` 도입 → `c959be4` 제거)**
   - Lipinski 1997 원논문은 *"4개 중 2개 이상 위반 시 위험"*이나 과거 구현은 0-위반(`&&`)을 하드코딩했고, 기관별 기준(Ro5 / Ro3 / Veber / CNS MPO)이 모두 다릅니다. 개별 디스크립터를 Excel 기본 수식(`=IF(AND(MW<=500, LogP<=5, ...), "PASS", "FAIL")`)으로 투명하게 조합하는 편이 훨씬 정확합니다.
3. **중복 `INCHI2*` 직접 렌더링·물성·매칭 13종 (`INCHI2IMG`, `INCHI2IMG.FLOAT`, `INCHI2NAME`, `INCHI2FORMULA`, `INCHI2MW`, `INCHI2EXACTMASS`, `INCHI2LOGP`, `INCHI2TPSA`, `INCHI2HEAVY`, `INCHI2RINGS`, `INCHI2AROMATIC`, `INCHI2FSP3`, `INCHI.MATCH`)**
   - 표준 `InChI=1S`는 고정 수소층(`/f`)을 생략해 `InchiToMol` 복원 시 2차 아마이드(Paracetamol, Penicillin G, Atorvastatin 등)가 이미드산(imidic acid) 호변이성질체로 복원되어 `LogP`·`TPSA` 등 물성이 왜곡되며, `libinchi` 전역 뮤텍스 직렬화 병목도 유발합니다. 따라서 Excel UDF는 **2개 브리지 함수(`INCHI2SMILES`, `INCHI2INCHIKEY`)만 유지**하고, InChI 기반 렌더링·물성·매칭은 명시적 SMILES 변환(`=SMILES2IMG(INCHI2SMILES(A2))`) 후 투명하게 검증·계산합니다.
4. **중복 `NAME2IMG` / `NAME2IMG.FLOAT` 직접 렌더링 2종**
   - 이름·CAS 조회는 외부 PubChem 매핑(염/이성질체/동명이인 해석)에 의존하므로, 중간 SMILES 없이 그림만 직접 띄우면 해석된 구조를 검수하기 어렵고 렌더링 파이프라인(`CellImageUpdates`, `FloatingPictures`, `ExcelFormulaRewriter`)의 이중 분기만 늘립니다. `INCHI`와 완전 대칭을 이뤄 **2개 브리지 함수(`NAME2SMILES`, `SMILES2NAME`)만 유지**하고, 이름/CAS 렌더링은 명시적 브리지 합성(`=SMILES2IMG(NAME2SMILES(A2))`, 구버전 `.FLOAT`)으로 통일합니다.

---

## 5. 듀얼 엔진(`RDKit` + `Indigo`) 공존 시 본질 한계·경계 과제 및 SDF 협업 조건

### 5.1 모델·표준의 본질적 한계 (양 엔진 공통)
- **Wildman-Crippen LogP 모델 한계**: RDKit·Indigo 모두 동일한 Wildman-Crippen 원자 기여 모델을 사용하므로 실험값·XLogP3·pH 의존적 LogD와 차이가 날 수 있으며, 이온화 상태(pKa) 기반 분배계수 계산은 별도 pKa 모델 없이는 불가능합니다.

### 5.2 RDKit ↔ Indigo 경계에서 장기적으로 관리할 사항
두 엔진을 함께 운용하므로 아래 두 경계 지점은 의식적으로 일관성을 관리해야 합니다:
1. **SMARTS 파서 경계 (계산 = RDKit vs 2D 하이라이트/정렬 = Indigo)**:
   - `SMILES.MATCH`는 **RDKit Daylight SMARTS**(`Z`/`z` 이종원자 결합 수, 정밀 입체 SMARTS 등 지원)를 사용합니다.
   - 반면 `*2IMG` / `.FLOAT`의 `[highlight]` 강조 및 `align=` 정렬은 현재 [MoleculeRenderer.cs](office-addin/Smiles2Img.Core/Rendering/MoleculeRenderer.cs)의 **Indigo `loadSmarts`**를 사용합니다.
   - 향후 고도화 아이디어: RDKit `SubstructMatch`로 구한 매칭 원자·결합 인덱스를 Indigo 2D 렌더러의 `highlight()` API로 직접 전달하면, **Daylight SMARTS 매칭 일관성(RDKit) + 출판 품질 2D 강조 렌더링(Indigo)**을 100% 일치시킬 수 있습니다.
2. **배위 결합(`->`, `<-`) 및 유기금속 표기 호환성**:
   - RDKit은 확장 SMILES의 배위 화살표(`->`, `<-`)를 지원하지만, **2D 렌더링을 담당하는 Indigo 및 외부 표준 SMILES 호환성**까지 함께 만족하려면 `[Fe]([C-]#[O+])5`, `[NH3+][Pt-2]([NH3+])(Cl)Cl` 같은 전하 분리 SMILES 표기가 양쪽 엔진 모두에서 가장 안전하게 일치합니다.
3. **Indigo의 지속적 강점 영역 (향후 확장 시 적극 활용)**:
   - 반응식(Reaction) 2D 레이아웃·렌더링 및 반응물/생성물 비교 시각화
   - 스캐폴드 정렬(`align:`), 부분구조 강조(`hl:`), R-그룹/쿼리/거대분자 2D 표현
   - Ketcher 2D 에디터와의 네이티브 **KET JSON** 무손실 왕복 호환

### 5.3 향후 `Import SDF` / `Export SDF` 재도입 시 듀얼 엔진 협업 조건
*(`8b8e6cc` 도입 → `c959be4` Export 제거 → 이후 Import 제거)*

SDF 기능은 **RDKit과 Indigo를 함께 쓸 때 가장 큰 시너지**가 나는 장기 후보입니다. 아래 조건을 모두 갖출 때 재도입을 검토합니다(도달 가능 신뢰도 ~95%):
1. **RDKit `FileParsers` (`SDMolSupplier` / `SDWriter`) 담당**:
   - 고정 11~12컬럼이 아닌 **SDF 내 모든 사용자 정의 `<SD_TAG>` 속성**(IC50, DockingScore, Catalog_ID 등) 동적 컬럼 매핑
   - **V2000 / V3000** 포맷 호환, **대용량 스트리밍**(과거 500건 제한 해제), 양방향 `Export SDF` 및 표준 Canonical SMILES / InChIKey / 물성 추출
2. **Indigo 2D 렌더러 & v2.0 배치 엔진 담당**:
   - SDF에 이미 들어있는 **원본 2D 좌표(Molblock coordinates)를 존중한 2D 구조식 렌더링** 및 `v2.0` 배치 렌더링 엔진 연계
   - 필요 시 Ketcher 편집용 **KET JSON 변환** 및 Word/PowerPoint/Excel 시트 내 즉시 시각화

---

## 6. 장기 출판 렌더링 고도화 (후속 마일스톤)

1. **Word / PowerPoint 균일 결합 길이 (`Normalize Bond Scale`)**:
   - 서로 크기가 다른 여러 분자 그림을 논문/슬라이드에 나란히 배치할 때 물리적 결합 길이가 일정하도록 $\text{TargetWidth}_{\text{pt}} = \text{ImgWidth}_{\text{px}} \times (B_{\text{pt}} / L_{\text{px}})$ 공식으로 자동 크기 정규화(ACS `14.4 pt` · Wiley `17.0 pt` · Slide `30 pt` + Word 표 셀 너비 클램프).
2. **Word / PowerPoint 네이티브 벡터 SVG 삽입 모드 PoC**:
   - PNG 대신 Office 네이티브 SVG 도형으로 직접 삽입하는 옵션의 Office 2019+/365 호환성 및 `AlternativeText`/`Title`/`Tags` 메타데이터 영속성 검증.
