# Word 리본 · 우클릭 메뉴

Microsoft Word 상단 **`[SMILES]`** 리본 탭 전체 명령표와 5가지 영역별 **`Chemical Structure`** 우클릭 컨텍스트 메뉴 레퍼런스입니다.

<FeatureMedia id="word-ribbon-tools" />

## 1. 상단 `[SMILES]` 리본 전체 명령표

| 리본 그룹 | 버튼 / 드롭다운 메뉴 | Word에서의 동작 |
| :--- | :--- | :--- |
| **Insert Structure** | `Insert / Edit Structure` | Ketcher 2D를 열어 커서 위치에 새 구조식을 삽입하거나(텍스트 선택 시 자동 프리로드) 선택한 2D 그림을 재편집 |
| | `3D Structure (Mol*)` | Mol\* 3D를 열어 `2D Picture`(`.png`) 또는 회전 `3D Model (GLB)` 삽입(기본 오프라인 로컬 파일; `Online Lookup: ON`이면 선택한 PDB 코드 자동 로드) 및 재편집 |
| | `Paste Structure` | 드래그 선택한 SMILES·InChI·CDXML·KET·화합물명/CAS 텍스트를 인라인 구조식으로 치환 (선택 없으면 클립보드 변환; 오프라인 미등록 시약명은 원클릭 `Online Lookup` 안내 제공) |
| **Styles** | `Customize Style` + 3×3 프리셋 그리드 | 왼쪽 대형 **`Customize Style`** 버튼으로 실시간 프리뷰 **Style Editor** 열기 (우클릭 ➔ **`Edit Style...`** 동일); 오른쪽 3×3 아이콘 그리드에서 선택 영역(또는 **Word 문서 전체**)에 9종 퀵 프리셋(일반/논문, 특허/교과서·시험지, 발표/다크)을 원클릭 적용 (`STYLE:`/`HL:` 보존, `Mol*` 제외) |
| **Structure Tools** | `Copy SMILES ∨` *(분할 버튼)* | 상단 클릭 시 선택한 구조식 그림(또는 드래그한 텍스트)에서 표준 SMILES 복사; **`∨`** 드롭다운에서 **`Copy InChI`** 또는 **`Copy InChIKey`** 선택 |
| | `Copy SVG ∨` *(분할 버튼)* | 상단 클릭 시 저장된 `STYLE:`/`HL:` 스타일이 반영된 **WYSIWYG 벡터 SVG** 복사; **`∨`** 드롭다운에서 **`Copy CDXML (ChemDraw)`** 및 **`Copy KET (Ketcher)`** 선택 |
| | `Molecule Info` | 개별 물성, 12열 요약표, TSV 행, SI용 줄바꿈 목록, Markdown 복사 및 즉시 열리는 로컬 상세 물성 창 (`[Lookup Name on PubChem]` Opt-In) |
| **Network** | `Online Lookup` *(토글, 기본 `OFF`)* | PubChem 조회, Mol\* 원격 PDB/AlphaFold 다운로드, GitHub 업데이트 확인을 **문서(파일) 단위**로 온/오프 (`Document.CustomXMLParts` 저장, `ON` 파일 열기 시 `func_SMILES2IMG` 토스트 알림; GPO/`SMILES2IMG_OFFLINE=1` 시 잠금 — [설정 방법](/ko/guide/enterprise-policy)) |
| **About** | `Online Docs` | 웹 브라우저에서 Word 공식 문서 카테고리 인트로(`/word/`) 열기 |
| | `About func_SMILES2IMG` | 설치 버전, 내장 엔진 버전, 서드파티 라이선스, **`Network & Privacy`** 세부 설정 + `[Clear Local PubChem Cache]` 및 업데이트 체크 |

## 2. 우클릭 컨텍스트 메뉴 (5가지 영역 지원)

Word의 **인라인 그림(`InlinePicture`)**, **부동 그림(`Picture`)**, **도형/3D 개체(`Shape`)**, **본문 텍스트(`Text`)**, **표 셀 내부(`Table`)** 어디서 우클릭하든 3단계 **`Chemical Structure`** 메뉴가 표시됩니다:

![Microsoft Word 3단계 Chemical Structure 우클릭 메뉴](/images/word-context-menu-guide.png)

## 관련 가이드

- [**더블클릭 · 재편집 문제 해결**](/ko/word/troubleshooting/double-click) — 그림 서식 창이 열릴 때 Alt Text 태그 점검 및 공동저자 공유 안내
- [**표 잘림 · 스타일 프리셋 문제 해결**](/ko/word/troubleshooting/table-layout) — 표 셀 상단 그림 잘림, 줄 간격 `고정값` 해제, `Style Presets` 범위 안내
- [**1. 2D 구조식 · 반응식 작성**](/ko/word/structures) · [**2. 화합물 표(SAR) & 실험 물성(SI)**](/ko/word/tables-properties) — 입력 방식 및 표 레이아웃 가이드
- [**리본 탭 미표시 해결**](/ko/guide/troubleshooting/ribbon-tab) — Word COM 추가 기능 격리 해제 방법
