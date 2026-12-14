# 구버전 Excel (`.FLOAT`)

네이티브 인셀 이미지 수식(`=SMILES2IMG`)은 **Microsoft 365 및 Excel 2024 이상** 전용입니다. **Excel 2016, 2019, 2021**에서는 **`=SMILES2IMG.FLOAT`** 를 사용해 셀에 고정되는 부동 그림 도형으로 렌더링하세요.

<FormulaTable
  title="Excel 2016~2021 (.FLOAT) 시트"
  :columns='["SMILES / 입력값", "수식"]'
  :rows='[
    { input: "CCO", formula: "=SMILES2IMG.FLOAT(A2)", desc: "SMILES 셀로 셀 고정 부동 그림 생성", out: "xlMoveAndSize" },
    { input: "", formula: "=SMILES2IMG.FLOAT(NAME2SMILES(\"Caffeine\"))", desc: "화합물명 단독 부동 구조식 도형 생성 (브리지 연결)", out: "xlMoveAndSize" }
  ]'
/>

<FeatureMedia id="excel-legacy-float" />

## 1. `.FLOAT` 수식 대응표

| 최신 Excel (365 / 2024+) | 구버전 Excel (2016 / 2019 / 2021) | 사용 예시 |
| :--- | :--- | :--- |
| `=SMILES2IMG(A2, [style], [highlight])` | `=SMILES2IMG.FLOAT(A2, [style], [highlight])` | `=SMILES2IMG.FLOAT(A2)` |
| `=SMILES2IMG(NAME2SMILES(A2), ...)` | `=SMILES2IMG.FLOAT(NAME2SMILES(A2), ...)` | `=SMILES2IMG.FLOAT(NAME2SMILES("Caffeine"))` |
| `=SMILES2IMG(CAS2SMILES(A2), ...)` | `=SMILES2IMG.FLOAT(CAS2SMILES(A2), ...)` | `=SMILES2IMG.FLOAT(CAS2SMILES("58-08-2"))` |
| `=SMILES2IMG(INCHI2SMILES(A2), ...)` | `=SMILES2IMG.FLOAT(INCHI2SMILES(A2), ...)` | `=SMILES2IMG.FLOAT(INCHI2SMILES(A2))` |

## 2. `.FLOAT` 도형 동작 특징

* 생성된 그림 도형은 대상 셀에 고정(`xlMoveAndSize`)되어 행 높이·열 너비를 조절하면 비율을 유지하며 함께 확대·축소됩니다.
* `"theme=bw"`, `"theme=dark bg=#1E293B"`, `"label=num,stereo"`, `"ink=#1E40AF"`, `"rot=90"` 등 공용 `key=value` `[style]` 옵션과 3번째 `[highlight]` 인수가 인셀 수식과 동일하게 적용됩니다.
* 20종의 스칼라 물성·부분구조 검색·브리지 변환 수식(`=SMILES2MW`, `=SMILES2LOGP`, `=SMILES2TPSA`, `=SMILES.MATCH`, `=NAME2SMILES`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, `=INCHI2SMILES`, `=INCHI2INCHIKEY` 등)은 일반 숫자/텍스트를 반환하므로 **2016~365 모든 Excel 버전**에서 `.FLOAT` 없이 그대로 작동합니다.
* **셀 수식이 아닌 셀 비귀속 독립 2D 그림이 필요하신가요?** Excel 2016~365 어디서나 리본의 **`[SMILES]` ➔ `[Insert / Edit Float]`** 버튼을 클릭하면 열 너비·행 높이에 영향받지 않는 `xlFreeFloating` 독립 2D 그림(ELN 반응식 배너, R-그룹 스캐폴드, 주석 포함 다단계 반응식)을 바로 삽입·재편집할 수 있습니다.

## 관련 가이드

- [**SMILES · InChI**](/ko/excel/structures) — 대량 구조식 표 만들기 및 더블클릭 Ketcher 2D 재편집
- [**스타일 · 하이라이트**](/ko/excel/styles-reactions) — 모든 `...2IMG` 및 `.FLOAT` 공용 스타일 옵션 매트릭스
- [**이미지 크기 · .FLOAT**](/ko/excel/troubleshooting/image-sizing) — 셀 크기 조절 및 `.xlsx` 파일 외부 공유 시 주의사항
