# 스타일 프리셋 · 12열 TSV · 3D (`Mol*`)

선택 범위 또는 활성 엑셀 시트 전체의 구조식 수식을 무손실로 일괄 재작성하고, 분자 1개를 인접 12개 열의 물성 데이터(TSV)로 펼치며, 셀에 적힌 4자리 PDB 코드를 인식해 360° 회전 3D 단백질(`Mol*`)을 시트 위에 배치합니다.

## 1. 라이브 Style Editor & 무손실 수식 스타일 전환 (`Style Presets ∨`)

상단 **`[SMILES]` ➔ `[Style Presets ∨]`** 상단 버튼(또는 우클릭 ➔ **`Chemical Structure ➔ Edit Style...`**)을 클릭하면 13종 `[style]` 키와 `[highlight]`를 실시간 미리보기로 편집하는 **Style Editor**가 열리며, **`∨`** 드롭다운에서 9종 퀵 프리셋을 원클릭 적용할 수 있습니다:

<FeatureMedia id="excel-ribbon-tools" />

* **무손실 수식 인자 재작성:** 퀵 프리셋은 모든 단독 `=SMILES2IMG` 및 `=SMILES2IMG.FLOAT` 수식(`=SMILES2IMG(NAME2SMILES(A2))`, `=SMILES2IMG(CAS2SMILES(A2))`, `=SMILES2IMG(INCHI2SMILES(A2))` 같은 중첩 브릿지 수식 포함)에서 첫 번째 입력 인수와 **셀별 구조 옵션(`label=`, `size=`, `margin=`, `rot=`, `align=`, `hl-color=`) 및 3번째 `[highlight]` 인수를 보존**한 채 프리셋 시각 토큰(`preset=`, `theme=`, `bg=`, `ink=`, `weight=`, `spacing=`, `carbon=`)만 교체합니다. `Standard Color`를 적용하면 기본 스타일 인수를 생략한 축약형(`=SMILES2IMG(A2)` 또는 `=SMILES2IMG(A2, , $B$3)`)으로 깔끔하게 정리됩니다.
* **라이브 프리뷰 Style Editor (`Customize Style...`):** 3×3 구성의 9종 프리셋(`Standard`, `ACS 1996`, `ACS Color`, `Patent`, `Textbook`, `Exam / Full H`, `Slide Bold`, `Dark Pastel`, `Dark White` — 수식 호환 `preset=wiley` 포함), 커스텀 색상, 선 굵기·간격·크기·여백·회전, CIP 입체 라벨, 듀얼 모드 하이라이트(**`Exact Atoms (@)`** 정밀 클릭·결합·고리·드래그 선택 + **`Pattern (SMARTS)`** 및 `Motifs ▾` 일괄 패턴 매칭)를 양방향 `key=value` 동기화로 편집하며, 다중 셀 일괄 적용 시 **`Keep per-item rot / align / highlight`** 보호 옵션을 제공합니다.
* **동적 수식 연동 & 복합 수식 보호:** `=SMILES2IMG(C5, $D$1, $B$3)` 같은 동적 수식도 여러 번 `Style Presets`를 바꿔도 중첩 없이 `$D$1`·`$B$3` 참조를 유지하며, `=IF(..., SMILES2IMG(...))` 같은 복합 수식은 임의로 덮어쓰지 않고 안전하게 건너뜁니다.
* **적용 범위 선택:** 특정 표 범위만 변환하려면 2개 이상의 셀을 드래그하고, 단일 셀만 선택한 상태에서는 **현재 시트의 모든 수식 셀**(`SpecialCells`)이, 2D 그림 도형을 선택한 상태에서는 해당 도형만 변환됩니다(`STYLE:`/`HL:` 메타데이터 저장).

| `Style Presets ∨` 항목 | 자동 기록되는 Excel 수식 | 추천 시트 활용처 |
| :--- | :--- | :--- |
| **`Standard Color`** | `=SMILES2IMG(A2)` *(하이라이트 시 `=SMILES2IMG(A2, , $B$3)`)* | 투명 배경 + IUPAC 표준 원소 컬러 기본 표 |
| **`ACS Journal (1996 B&W)`** | `=SMILES2IMG(A2, "preset=acs")` | ACS · RSC · Nature 학술지 투고 요약표 및 흑백 인쇄 |
| **`ACS Journal (1996 Color)`** | `=SMILES2IMG(A2, "preset=acs-color")` | 컬러 저널·학위논문·TOC·연구제안서용 ACS 얇은 선 + CPK 컬러 |
| **`Patent (Bold B&W)`** | `=SMILES2IMG(A2, "preset=patent")` | USPTO · EPO · KIPO 특허 명세서 (굵은 선 + 말단 `CH3`) |
| **`Textbook (All-C Color)`** | `=SMILES2IMG(A2, "preset=textbook")` | 고교 수업·대학 일반화학/생화학 교재용 모든 탄소(`CH3`/`CH2`/`CH`) 컬러 표기 |
| **`Exam / Expanded (Full H B&W)`** | `=SMILES2IMG(A2, "preset=expanded")` | 고등학교 시험지·학습지용 인쇄 선명 흑백 완전 전개 구조식(모든 `C` + `-H`) |
| **`Presentation (Bold Color)`** | `=SMILES2IMG(A2, "preset=slide")` | 밝은 발표 슬라이드 및 학회 포스터용 굵은 컬러 |
| **`Dark Slide (Pure White)`** | `=SMILES2IMG(A2, "preset=dark-mono")` | 어두운 대시보드·프로젝터용 순백 단색 굵은 결합선 |
| **`Dark Slide (Pastel Color)`** | `=SMILES2IMG(A2, "preset=dark")` | 어두운 셀·슬라이드 위 고대비 파스텔 CPK + 흰색 탄소 |
| **`Customize Style... (Preview)`** | 최소 정규화된 13종 `[style]` + `[highlight]` | 라이브 프리뷰로 `Wiley`, `bg=white`, `ink=`, `label=`, `rot=`, `align=` 세부 조정 |

## 2. 12열 TSV 행 확장 & WYSIWYG 식별자 · SVG 내보내기

수식 구조식 셀(`=SMILES2IMG`, `=SMILES2IMG(NAME2SMILES(A2))`, `=SMILES2IMG(CAS2SMILES(A2))`, `=SMILES2IMG(INCHI2SMILES(A2))` 포함) 또는 삽입된 그림 도형을 선택한 상태에서 **`[SMILES]`** 리본(또는 우클릭 ➔ **`Chemical Structure`**)으로 물성 표를 확장하거나 원본 데이터를 추출합니다:

<FeatureMedia id="common-molecule-info" />

* **`Copy as Excel Row (TSV Columns)` (`Molecule Info`):** `Name`, `Formula`, `MW`, `Exact Mass`, `LogP`, `TPSA`, `Heavy Atoms`, `Rings`, `Aromatic Rings`, `Fsp3`, `Canonical SMILES`, `InChIKey`까지 **12개 지표를 탭으로 구분해 복사**합니다. 수식 12개를 일일이 쓰지 않고 <kbd>Ctrl</kbd> + <kbd>V</kbd> 한 번으로 옆 열에 고정값으로 채울 때 유용합니다 ([5종 복사 서식 규격 →](/ko/editor/publishing)).
* **`Copy SMILES ∨` (`Copy SMILES`, `Copy InChI`, `Copy InChIKey`):** 상단 클릭 시 `=SMILES2IMG(NAME2SMILES("Aspirin"))`, `=SMILES2IMG(INCHI2SMILES(A2))`, CAS 번호 수식 셀, `.FLOAT` 도형에서도 해석된 표준 SMILES를 즉시 복사하며, **`∨`** 드롭다운에서 **`Copy InChI`** 또는 **`Copy InChIKey`**를 선택할 수 있습니다.
* **`Copy SVG ∨` (`Copy SVG`, `Copy CDXML`, `Copy KET`):** 상단 클릭 시 현재 셀의 `[style]`·`[highlight]`(셀 참조 `$D$1`·`$B$3` 포함)가 그대로 반영된 **WYSIWYG 벡터 그래픽(`image/svg+xml` 및 `<svg>` XML)**을 복사해 Adobe Illustrator · Inkscape로 깨짐 없이 옮기며, **`∨`** 드롭다운에서 **`Copy CDXML (ChemDraw)`**(바이너리 CDX + CDXML + 텍스트를 동시 등록해 ChemDraw 데스크톱에서 그대로 <kbd>Ctrl</kbd> + <kbd>V</kbd> 가능) 또는 **`Copy KET (Ketcher)`**를 선택할 수 있습니다.

## 3. 셀 PDB 코드 연동 3D 단백질 (`Mol*`)

내장 **Mol\*** 3D 뷰어를 통해 엑셀 시트 위에 마우스로 360° 회전하는 3D 단백질(`.glb`) 또는 투명 2D 그림(`.png`)을 바로 올릴 수 있습니다:

<FeatureMedia id="common-molstar-3d" />

1. **오프라인 로컬 파일 또는 온라인 셀 PDB 코드 자동 로드:** 기본 **`[Online Lookup: OFF]`**에서는 원격 다운로드 없이 오프라인으로 열려 로컬 `.pdb` · `.cif` · `.sdf` 파일을 안전하게 불러올 수 있습니다. 리본 **`[SMILES]` ➔ `[Online Lookup]`**을 **`ON`**으로 켜면 활성 셀에 적힌 4자리 PDB 코드(`1CRN`, `4HHB`, `6LU7`, `1BNA`)를 선택 후 실행할 때 해당 단백질이 자동으로 로드됩니다.
2. **표현 스타일 및 출력 형식 선택:** **Cartoon**, **Surface**, **Ball & Stick** 등을 설정하고 **`3D Model (GLB)`** (시트 위 3D 회전 개체) 또는 **`2D Picture`** (고해상도 투명 PNG)를 고릅니다.
3. **동일 각도로 언제든 재편집:** <kbd>Ctrl</kbd> + <kbd>Enter</kbd>로 시트에 배치한 뒤, 나중에 단백질 개체를 **더블클릭**하면 마지막 카메라 시점과 표현 그대로 Mol\*이 다시 열립니다.

## 관련 가이드

- [**리본 · 우클릭 메뉴**](/ko/excel/ribbon) — Excel `[SMILES]` 리본 전체 명령, 3종 우클릭 메뉴 및 Indigo 파서 진단 로그
- [**Mol\* 3D 뷰어 상세 매뉴얼**](/ko/editor/molstar) — 단백질 표현 방식, 리간드 포켓 강조 및 오프라인 로컬 PDB 파일 활용
