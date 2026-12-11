# 일괄 스타일 · 12열 TSV · 3D (`Mol*`)

선택 범위 또는 활성 엑셀 시트 전체의 구조식 수식을 무손실로 일괄 재작성하고, 분자 1개를 인접 12개 열의 물성 데이터(TSV)로 펼치며, 셀에 적힌 4자리 PDB 코드를 인식해 360° 회전 3D 단백질(`Mol*`)을 시트 위에 배치합니다.

## 1. 무손실 수식 일괄 스타일 변환 (`Batch Style`)

상단 **`[SMILES]`** ➔ **`[Batch Style]`** 을 클릭하면 선택한 범위나 시트 전체 구조식의 배경과 결합선 색상을 한 번에 통일할 수 있습니다:

<FeatureMedia id="excel-ribbon-tools" />

* **무손실 수식 인자 재작성:** 모든 단독 `=SMILES2IMG`, `=NAME2IMG`, `=INCHI2IMG` 및 `.FLOAT` 수식에서 첫 번째 입력 인수(중첩 수식 포함)와 **구조 옵션(`label=`, `weight=`, `size=`, `rot=`, `align=`, `hl-color=`) 및 3번째 `[highlight]` 인수를 손실 없이 그대로 보존**한 채 `theme=`·`bg=`·`ink=`만 새 프리셋으로 교체합니다. `Standard Color`를 적용하면 기본 스타일 인수를 생략한 축약형(`=SMILES2IMG(A2)` 또는 `=SMILES2IMG(A2, , $B$3)`)으로 깔끔하게 정리됩니다.
* **동적 수식 연동 & 복합 수식 보호:** `=SMILES2IMG(C5, $D$1, $B$3)` 같은 동적 수식도 여러 번 `Batch Style`을 바꿔도 중첩 없이 `$D$1`·`$B$3` 참조를 유지하며, `=IF(..., SMILES2IMG(...))` 같은 복합 수식은 임의로 덮어쓰지 않고 안전하게 건너뜁니다.
* **적용 범위 선택:** 특정 표 범위만 변환하려면 2개 이상의 셀을 드래그하고, 단일 셀만 선택한 상태에서는 **현재 시트의 모든 수식 셀**(`SpecialCells`)이, 2D 그림 도형을 선택한 상태에서는 해당 도형만 변환됩니다.

| `Batch Style` 프리셋 | 자동 기록되는 Excel 수식 | 추천 시트 활용처 |
| :--- | :--- | :--- |
| **`Standard Color (Transparent)`** | `=SMILES2IMG(A2)` *(하이라이트 시 `=SMILES2IMG(A2, , $B$3)`)* | 투명 배경 + IUPAC 표준 원소 컬러 기본 표 |
| **`Publication B&W (ACS Monochrome)`** | `=SMILES2IMG(A2, "theme=bw")` | 학술지 투고 요약표, 특허 명세서, 흑백 인쇄 |
| **`White Background (Color)`** | `=SMILES2IMG(A2, "bg=white")` | 음영·조건부 서식이 칠해진 행 위 구조식 분리 |
| **`Dark Mode (White Ink)`** | `=SMILES2IMG(A2, "theme=dark")` | 어두운 배경의 대시보드 시트 위 흰색 결합선 + 헤테로원자 |

## 2. 12열 TSV 행 확장 & 수식 식별자 역추출

수식 구조식 셀(`=NAME2IMG`, `=SMILES2IMG`, `=INCHI2IMG`) 또는 삽입된 그림 도형을 선택한 상태에서 **`[SMILES]`** 리본(또는 우클릭 ➔ **`Chemical Structure`**)으로 물성 표를 확장하거나 원본 데이터를 추출합니다:

<FeatureMedia id="common-molecule-info" />

* **`Copy as Excel Row (TSV Columns)` (`Molecule Info`):** `Name`, `Formula`, `MW`, `Exact Mass`, `LogP`, `TPSA`, `Heavy Atoms`, `Rings`, `Aromatic Rings`, `Fsp3`, `Canonical SMILES`, `InChIKey`까지 **12개 지표를 탭으로 구분해 복사**합니다. 수식 12개를 일일이 쓰지 않고 <kbd>Ctrl</kbd> + <kbd>V</kbd> 한 번으로 옆 열에 고정값으로 채울 때 유용합니다 ([5종 복사 서식 규격 →](/ko/editor/publishing)).
* **`Copy SMILES` / `Copy InChI`:** `=NAME2IMG("Aspirin")` 이나 CAS 번호 수식 셀, `.FLOAT` 도형에서도 해석된 표준 SMILES·InChI를 즉시 추출합니다.
* **`Copy SVG ∨` (`Copy SVG`, `Copy CDXML`, `Copy KET`):** 상단 클릭 시 벡터 그래픽(`image/svg+xml` 및 `<svg>` XML)으로 복사해 Adobe Illustrator · Inkscape로 깨짐 없이 옮기며, **`∨`** 드롭다운에서 **`Copy CDXML (ChemDraw)`** 또는 **`Copy KET (Ketcher)`** 를 선택해 ChemDraw나 Word/PowerPoint 캔버스와 구조를 주고받을 수 있습니다.

## 3. 셀 PDB 코드 연동 3D 단백질 (`Mol*`)

내장 **Mol\*** 3D 뷰어를 통해 엑셀 시트 위에 마우스로 360° 회전하는 3D 단백질(`.glb`) 또는 투명 2D 그림(`.png`)을 바로 올릴 수 있습니다:

<FeatureMedia id="common-molstar-3d" />

1. **오프라인 로컬 파일 또는 온라인 셀 PDB 코드 자동 로드:** 기본 **`[Online Lookup: OFF]`**에서는 원격 다운로드 없이 오프라인으로 열려 로컬 `.pdb` · `.cif` · `.sdf` 파일을 안전하게 불러올 수 있습니다. 리본 **`[SMILES]` ➔ `[Online Lookup]`**을 **`ON`**으로 켜면 활성 셀에 적힌 4자리 PDB 코드(`1CRN`, `4HHB`, `6LU7`, `1BNA`)를 선택 후 실행할 때 해당 단백질이 자동으로 로드됩니다.
2. **표현 스타일 및 출력 형식 선택:** **Cartoon**, **Surface**, **Ball & Stick** 등을 설정하고 **`3D Model (GLB)`** (시트 위 3D 회전 개체) 또는 **`2D Picture`** (고해상도 투명 PNG)를 고릅니다.
3. **동일 각도로 언제든 재편집:** <kbd>Ctrl</kbd> + <kbd>Enter</kbd>로 시트에 배치한 뒤, 나중에 단백질 개체를 **더블클릭**하면 마지막 카메라 시점과 표현 그대로 Mol\*이 다시 열립니다.

## 관련 가이드

- [**리본 · 우클릭 메뉴**](/ko/excel/ribbon) — Excel `[SMILES]` 리본 전체 명령, 3종 우클릭 메뉴 및 Indigo 파서 진단 로그
- [**Mol\* 3D 뷰어 상세 매뉴얼**](/ko/editor/molstar) — 단백질 표현 방식, 리간드 포켓 강조 및 오프라인 로컬 PDB 파일 활용
