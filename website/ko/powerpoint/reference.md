# PowerPoint 리본 · 우클릭 메뉴

Microsoft PowerPoint 상단 **`[SMILES]`** 리본 탭 전체 명령표와 5가지 슬라이드 상황별 **`Chemical Structure`** 우클릭 컨텍스트 메뉴 레퍼런스입니다.

<FeatureMedia id="powerpoint-slide-batch-style" />

## 1. 상단 `[SMILES]` 리본 전체 명령표

| 리본 그룹 | 버튼 / 드롭다운 메뉴 | PowerPoint에서의 동작 |
| :--- | :--- | :--- |
| **Insert Structure** | `Insert / Edit Structure` | Ketcher 2D를 열어 슬라이드에 새 2D 구조식을 삽입하거나(텍스트 상자 선택 시 자동 로드) 선택한 구조식 도형을 재편집 |
| | `3D Structure (Mol*)` | Mol\* 3D를 열어 360° 회전 `3D Model (GLB)` 또는 투명 `2D Picture` 삽입(기본 오프라인 로컬 파일; `Online Lookup: ON`이면 선택한 PDB 코드 자동 로드) 및 재편집 |
| | `Paste Structure` | 선택한 텍스트 상자(SMILES·InChI·CDXML·KET·화합물명/CAS)를 그 위치에서 구조식으로 치환 (클립보드 변환 지원; 오프라인 미등록 시약명은 원클릭 `Online Lookup` 안내 제공) |
| **Styles** | `Customize Style` + 3×3 프리셋 그리드 | 왼쪽 대형 **`Customize Style`** 버튼으로 실시간 프리뷰 **Style Editor** 열기 (우클릭 ➔ **`Edit Style...`** 동일); 오른쪽 3×3 아이콘 그리드에서 선택한 도형(또는 **프레젠테이션 전체 슬라이드**의 비그룹 2D 구조식)에 9종 퀵 프리셋을 원클릭 적용 (`Tags["STYLE"]`/`HL` 보존) |
| **Structure Tools** | `Copy SMILES ∨` *(분할 버튼)* | 상단 클릭 시 선택한 슬라이드 구조식(또는 텍스트)에서 표준 SMILES 복사; **`∨`** 드롭다운에서 **`Copy InChI`** 또는 **`Copy InChIKey`** 선택 |
| | `Copy SVG ∨` *(분할 버튼)* | 상단 클릭 시 저장된 `Tags["STYLE"]`/`HL` 스타일이 반영된 **WYSIWYG 벡터 SVG** 복사; **`∨`** 드롭다운에서 **`Copy CDXML (ChemDraw)`** 및 **`Copy KET (Ketcher)`** 선택 |
| | `Molecule Info` | 개별 물성, Q&A/카드용 줄바꿈 목록(`Multi-Line`), 12열 요약표 복사 및 즉시 열리는 로컬 상세 물성 창 (`[Lookup Name on PubChem]` Opt-In) |
| **Network** | `Online Lookup` *(토글, 기본 `OFF`)* | PubChem 조회, Mol\* 원격 PDB/AlphaFold 다운로드, GitHub 업데이트 확인을 **프레젠테이션(파일) 단위**로 온/오프 (`Presentation.CustomXMLParts` 저장, `ON` 파일 열기 시 `func_SMILES2IMG` 토스트 알림; GPO/`SMILES2IMG_OFFLINE=1` 시 잠금 — [설정 방법](/ko/guide/enterprise-policy)) |
| **About** | `Online Docs` | 웹 브라우저에서 PowerPoint 공식 문서 카테고리 인트로(`/powerpoint/`) 열기 |
| | `About func_SMILES2IMG` | 설치 버전, 내장 엔진 버전, 서드파티 라이선스, **`Network & Privacy`** 세부 설정 + `[Clear Local PubChem Cache]` 및 업데이트 체크 |

## 2. 우클릭 컨텍스트 메뉴 (5가지 슬라이드 상황)

슬라이드의 **그림 개체(`ContextMenuPicture`)**, **도형(`ContextMenuShape`)**, **텍스트 상자 편집 상태(`ContextMenuText`)**, **표(`ContextMenuTable`)** 에서 우클릭하면 3단계 **`Chemical Structure`** 전체 메뉴가 나타나며, **빈 슬라이드 여백(`ContextMenuFrame`)** 에서는 빠른 삽입 3종 메뉴(`Insert / Edit`, `3D Structure (Mol*)`, `Paste Structure`)가 표시됩니다:

![PowerPoint 3단계 Chemical Structure 우클릭 메뉴](/images/powerpoint-context-menu-guide.png)

## 관련 가이드

- [**다크 슬라이드 · 그룹 도형 문제 해결**](/ko/powerpoint/troubleshooting/dark-slides) — 하얀 네모 배경, 어두운 선화, 그룹화(`Ctrl+G`) 누락 해결
- [**3D 모델 · 더블클릭 · 발표장 호환성**](/ko/powerpoint/troubleshooting/3d-editing) — `.glb` 지원·용량 제한, 더블클릭 미작동, 학회장 PC/Mac 점검
- [**1. 2D 구조식 · 반응식 슬라이드**](/ko/powerpoint/slides-structures) · [**2. 다크 모드 · 후보 카드 · 덱 테마 전환**](/ko/powerpoint/dark-mode) — 슬라이드 작성 및 테마 변환 가이드
- [**오프라인 PDB 파일 (Mol\*)**](/ko/editor/troubleshooting/offline-pdb) — 방화벽 환경에서 로컬 `.pdb` / `.cif` 파일 열기
