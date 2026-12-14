# 표기법 변환 · InChIKey 중복 제거

**물질명**, **CAS 등록번호**, **표준 SMILES**, **IUPAC InChI**, **27자리 고정 길이 `InChIKey` 해시** 간 상호 변환 함수를 제공해, 시약 업체나 문헌마다 달라지는 분자 문자열을 표준화하고 `XLOOKUP` 병합 및 중복 화합물 제거를 자동화합니다.

<FormulaTable
  title="화학 식별자 상호 변환 시트"
  :columns='["입력값 (이름 / CAS / SMILES / InChI)", "수식"]'
  :rows='[
    { input: "", formula: "=CAS2SMILES(\"50-78-2\")", desc: "엄격 CAS 번호(체크 디지트 검증) ➔ 표준 SMILES", out: "CC(=O)Oc1ccccc1C(=O)O" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2CAS(A3)", desc: "엄격 SMILES ➔ 대표 CAS 등록번호", out: "50-78-2" },
    { input: "", formula: "=CAS2NAME(\"50-78-2\")", desc: "엄격 CAS 번호 ➔ 물질명 직접 조회", out: "Aspirin" },
    { input: "", formula: "=NAME2CAS(\"THF\")", desc: "시약명·용매 약어 ➔ 대표 CAS 등록번호", out: "109-99-9" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2INCHIKEY(A6)", desc: "중복 제거용 27자리 고정 InChIKey 생성", out: "BSYNRYMUTXBXSQ-..." },
    { input: "InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3", formula: "=INCHI2SMILES(A7)", desc: "IUPAC InChI를 표준 SMILES로 역변환", out: "CCO" }
  ]'
/>

<FeatureMedia id="excel-conversions" />

## 1. 화학 표기법 상호 변환 함수 목록

모든 변환 함수는 엑셀 텍스트(`String`)를 반환합니다(SMILES · InChI · InChIKey 구조 변환은 **100% 오프라인** 계산, `NAME2SMILES` · `SMILES2NAME` · `CAS2SMILES` · `SMILES2CAS` · `CAS2NAME` · `NAME2CAS`는 내장 115종 사전 + 30일 로컬 캐시 오프라인 조회 후 **`[SMILES]` ➔ `[Online Lookup]`** `ON` 시 PubChem 조회):

| 변환 방향 | 엑셀 수식 | 결과 예시 (`Aspirin`) |
| :--- | :--- | :--- |
| **시약 이름 / CAS 번호 ➔ 표준 SMILES** | `=NAME2SMILES("Aspirin")` | `CC(=O)Oc1ccccc1C(=O)O` |
| **엄격 CAS 번호 ➔ 표준 SMILES** | `=CAS2SMILES("50-78-2")` | `CC(=O)Oc1ccccc1C(=O)O` |
| **엄격 SMILES ➔ 대표 CAS 번호** | `=SMILES2CAS(A2)` | `50-78-2` |
| **엄격 CAS 번호 ➔ 물질명** | `=CAS2NAME("50-78-2")` | `Aspirin` |
| **시약 이름 / 별칭 ➔ 대표 CAS 번호** | `=NAME2CAS("Aspirin")` | `50-78-2` |
| **SMILES ➔ 물질명** | `=SMILES2NAME(A2)` | `Aspirin` |
| **SMILES ➔ IUPAC InChI** | `=SMILES2INCHI(A2)` | `InChI=1S/C9H8O4/c1-6(10)...` |
| **InChI ➔ 표준 SMILES** | `=INCHI2SMILES(A2)` | `CC(=O)Oc1ccccc1C(=O)O` |
| **SMILES ➔ InChIKey** | `=SMILES2INCHIKEY(A2)` | `BSYNRYMUTXBXSQ-UHFFFAOYSA-N` |
| **InChI ➔ InChIKey (직접)** | `=INCHI2INCHIKEY(A2)` | `BSYNRYMUTXBXSQ-UHFFFAOYSA-N` |

::: info CAS 체크 디지트 검증 및 규제 제출 시 주의사항
* **로컬 체크 디지트 즉시 차단 (`#VALUE!`):** `=CAS2SMILES`와 `=CAS2NAME`은 조회 전 CAS 형식(`^\d{2,7}-\d{2}-\d$`)과 수학적 체크 디지트를 로컬에서 검증하므로, 오타 CAS(`"50-78-3"`)나 일반 텍스트는 외부 요청 없이 즉시 `#VALUE!`를 반환합니다.
* **역조회 CAS (`=SMILES2CAS`, `=NAME2CAS`):** 내장 115종은 큐레이션된 CAS 번호를 오프라인 즉시 반환하며, 미등록 물질은 `Online Lookup: ON`일 때 PubChem `/synonyms/JSON`에서 최상위 유효 CAS 동의어를 반환합니다. 단일 분자에 구(deleted) CAS·염·수화물 CAS가 여러 개 얽힐 수 있으므로, 인허가·MSDS 제출 전에는 공식 자료와 대조해 확인하세요.
:::

## 2. `InChIKey` 로 서로 다른 DB 간 중복 화합물 정리하기

같은 분자라도 시약 공급처나 문헌에 따라 SMILES 원자 나열 순서가 다를 수 있어(`c1ccccc1C(=O)O` vs `O=C(O)c1ccccc1`) 일반 텍스트 비교로는 중복을 놓치기 쉽습니다.

보조 열에 원자 순서와 무관한 27자리 고정 해시 `=SMILES2INCHIKEY(B2)` 를 생성해 두면 엑셀 기본 도구로 중복 제거와 시트 병합을 처리할 수 있습니다:

| 실무 작업 | 바로 쓰는 엑셀 레시피 (`D`열 = `=SMILES2INCHIKEY(B2)`) | 동작 결과 |
| :--- | :--- | :--- |
| **중복 화합물 표시** | `=IF(COUNTIF($D$2:$D$500, D2)>1, "중복", "고유")` | 서로 다른 표기의 동일 화합물을 판별 |
| **다른 공급처 시트 정확한 조회** | `=XLOOKUP(D2, VendorB!$D:$D, VendorB!$E:$E, "없음")` | SMILES 문자열이 달라도 같은 분자 기준으로 활성·단가 매칭 |
| **마스터 라이브러리 중복 제거** | 표 선택 ➔ Excel **`[데이터]` ➔ `[중복된 항목 제거]`** 에서 `InChIKey` 열 선택 | 화학적으로 동일한 중복 행을 일괄 정리 |

## 관련 가이드

- [**부분구조 검색 (SAR)**](/ko/excel/sar) — `=SMILES.MATCH` 골격 필터링
- [**22개 함수 전체 개요**](/ko/excel/formulas) — 전체 22개 엑셀 수식 규격 및 반환 타입 한눈에 보기
