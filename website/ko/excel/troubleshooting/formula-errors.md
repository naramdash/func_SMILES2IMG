# 수식 오류 (`#NAME?`, `#VALUE!`, `#N/A`)

Microsoft Excel에서 `func_SMILES2IMG` 수식이 반환하는 오류·상태 코드별 원인과 해결 방법입니다.

## 1. `#NAME?` 오류 및 구버전 Excel 안내

엑셀이 함수 이름을 인식하지 못할 때 `#NAME?`가 나타나며, 구버전 Excel 2016~2021에서는 `.FLOAT` 안내 메시지가 표시됩니다:

| 증상 | 원인 | 해결 방법 |
| :--- | :--- | :--- |
| **모든 수식에 `#NAME?` 표시** | 추가 기능이 로드되지 않았거나 보안 차단됨, 또는 `func_SMILES2IMG`가 없는 PC에서 재계산됨 (`=SMILES2MW("CCO")`도 `#NAME?`이 뜨거나 `[SMILES]` 탭이 안 보임). | [설치 보안 차단](/ko/guide/troubleshooting/install) 및 [리본 탭 미표시](/ko/guide/troubleshooting/ribbon-tab)를 확인하세요. |
| **`"Needs Excel 2024/365: use SMILES2IMG.FLOAT"`** | 인셀 이미지 수식(`=SMILES2IMG`)은 Microsoft 365 및 Excel 2024 이상 전용입니다. | 이미지 수식 뒤에 `.FLOAT`를 붙이세요: `=SMILES2IMG.FLOAT(A2)`, `=SMILES2IMG.FLOAT(NAME2SMILES("Aspirin"))`, `=SMILES2IMG.FLOAT(INCHI2SMILES(A2))` (물성·SAR 수식은 `.FLOAT` 없이 동작). |

## 2. `#VALUE!` 오류

수식은 실행되었지만 입력값을 유효한 화학 구조로 파싱할 수 없을 때 나타납니다.

1. **빈 셀 또는 글자 수 제한 초과:** 비어 있거나 공백만 있는 셀, 그리고 **16,384자**를 넘는 입력은 `#VALUE!`를 반환합니다.
2. **화학 문법 · 원자가 · 엄격한 포맷 · `[style]`/`[highlight]` 옵션 확인:** 닫히지 않은 고리 번호(예: 끝 `1`이 빠진 `c1ccccc`), 괄호 불일치·빈 괄호(`CC(=O`), 잘못된 원자가(예: 중성 5가 탄소 `C(C)(C)(C)(C)C`), `SMILES2*`에 InChI/KET/CDXML 직접 전달(InChI는 먼저 `=INCHI2SMILES(A2)`로 변환하거나 `=INCHI2INCHIKEY(A2)` 사용), `INCHI2SMILES` / `INCHI2INCHIKEY`에 일반 SMILES 전달, `SMILES.MATCH` · `[highlight]` · `align=`의 잘못된 SMARTS 패턴, 잘못된 `[style]` 옵션(공백 구분 `key=value`만 허용, 예: `"theme=bw bg=white label=num,stereo rot=90"` — `"bw"` 같은 단독 플래그나 숫자/논리값은 `#VALUE!` 반환), 또는 `SMILES2TPSA`의 2번째 `include_sp` 인자에 문자열 등 비논리값 전달(`TRUE`/`FALSE` 또는 `1`/`0`만 허용)을 점검하세요.
3. **병합된 셀:** 병합된 셀을 참조할 때는 반드시 **가장 왼쪽 위(좌상단) 셀**을 지정하세요.
4. **정확한 파서 오류 확인 (`Diagnostics`):** 리본 **`[SMILES]` ➔ `[Diagnostics]`** 메뉴를 클릭하면 오류가 발생한 수식 함수명과 RDKit / EPAM Indigo 파서가 보고한 정확한 문법 오류 메시지(예: `SMILES2IMG: Indigo: ...`)를 확인할 수 있습니다.

<FeatureMedia id="excel-diagnostics-dialog" />

## 3. `#N/A` 상태, 일시 빈 셀 표시 및 가드레일

* **비동기 렌더링 중 잠시 빈 셀 표시 (`=SMILES2IMG`):** 캐시되지 않은 구조식을 처음 렌더링하는 동안 `=SMILES2IMG`는 대기열 작업이 끝날 때까지 잠시 빈 셀(`""`)로 표시된 뒤 **최종 이미지로 자동 갱신**됩니다.
* **미등록 이름·CAS에서 `Online Lookup: OFF` (기본값) 차단 (`#N/A`):** `func_SMILES2IMG`는 모든 새 파일·미설정 파일에서 기본 오프라인 모드(`[SMILES]` ➔ `[Online Lookup: OFF]`)로 동작합니다. 내장 115종(`Aspirin`, `Caffeine`, `THF`, `50-78-2` 등)과 로컬 캐시 항목은 오프라인에서도 렌더링되지만, 미등록 화합물은 `#N/A`를 반환하며 비침해 `func_SMILES2IMG` 토스트 1회와 `Diagnostics Log` 기록을 남깁니다. 리본 **`[SMILES]` ➔ `[Online Lookup]`**을 **`ON`**으로 켜면 해당 통합 문서(`Workbook.CustomXMLParts`)의 `#N/A` 이름·CAS 조회 수식(`=NAME2SMILES`, `=SMILES2NAME`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, 중첩 `=SMILES2IMG(...)` 포함)이 **자동으로 재계산**되며, 동시에 열린 다른 `OFF` 통합 문서는 엄격히 격리됩니다! *(환경 변수 `SMILES2IMG_OFFLINE=1` 또는 GPO 잠금 시 `Online Lookup (Locked)`로 표시됩니다 — [기업 오프라인 잠금](/ko/guide/enterprise-policy) 참고.)*
* **알 수 없는 이름 · 잘못된 CAS 체크 디지트 (`#VALUE!` / `#N/A`):** `CAS2SMILES`와 `CAS2NAME`은 CAS 형식 또는 체크 디지트가 틀린 값(예: `"50-78-3"`)을 네트워크 요청 없이 로컬에서 즉시 `#VALUE!`로 차단합니다. `Online Lookup`이 `ON`이어도 PubChem에 없는 오타 이름이나 `NAME2SMILES`/`NAME2CAS`의 잘못된 CAS는 `#N/A`를 반환합니다.
* **쿼리 · 반응식 · 유기금속 착물 가드레일 (`#N/A`):** R-기(`*`, `[R1]`)나 반응식(`>>`)을 `=SMILES2MW`, `=SMILES2LOGP`, `=SMILES2FSP3` 같은 단일 분자 물성 함수에 전달하면 엉뚱한 숫자 대신 `#N/A`를 반환합니다. 또한 전이금속·란탄족·악티늄족이 포함된 착물(예: Cisplatin, Ferrocene)은 Crippen `LogP`와 Ertl `TPSA`에서 의도적으로 `#N/A`를 반환하며(`MW`·`Formula`·`ExactMass`는 정상 계산), 부정확한 추정치를 방지합니다.

## 관련 가이드

- [**이미지 크기 · .FLOAT**](/ko/excel/troubleshooting/image-sizing) — 작아 보이는 구조식 셀 크기 조절 및 Excel 2016~2021 `.FLOAT` 도형 관리
- [**22개 함수 전체 개요**](/ko/excel/formulas) — 정확한 수식 인자, 반환 데이터 형식 및 공용 스타일 키워드 확인
