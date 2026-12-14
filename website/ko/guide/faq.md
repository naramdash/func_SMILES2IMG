# 자주 묻는 질문 (FAQ)

스타일 변환, 벡터 SVG 복사, 물성 표 복사, 업데이트 등 자주 묻는 활용 질문 모음입니다. 공통 오류는 [설치 보안 차단](/ko/guide/troubleshooting/install), [리본 탭 미표시](/ko/guide/troubleshooting/ribbon-tab), [문서 공유](/ko/guide/troubleshooting/document-sharing)에서, 앱별 오류는 [Excel](/ko/excel/troubleshooting/formula-errors), [Word](/ko/word/troubleshooting/double-click), [PowerPoint](/ko/powerpoint/troubleshooting/dark-slides), [편집기](/ko/editor/troubleshooting/webview2-loading) 트러블슈팅에서 확인하세요.

## 1. 논문용 스타일 · 벡터(SVG)

### Q. 논문 투고용 흑백(ACS 스타일), 특허 흑백, 다크 모드, 또는 원하는 선 색상으로 바꿀 수 있나요?
* **라이브 Style Editor & 9종 퀵 프리셋:** Excel, Word, PowerPoint 상단 리본에서 **`[SMILES]` ➔ `[Style Presets]`** (또는 우클릭 ➔ **`Edit Style...`**)를 클릭하면 13종 키와 SMARTS 하이라이트를 실시간 미리보기로 조정하는 **Style Editor**가 열립니다. 아래 **`∨`** 드롭다운에서 **Standard Color**, **ACS Journal (1996 B&W / Color)**, **Patent (Bold B&W)**, **Textbook (All-C Color)**, **Exam / Expanded (Full H B&W)**, **Presentation (Bold Color)**, **Dark Slide (Pastel Color)**, **Dark Slide (Pure White)** 9종 프리셋을 선택 영역이나 문서 전체에 즉시 적용할 수 있습니다.
* **엑셀 수식에서 개별 지정 (커스텀 선 색상 포함):**
  - ACS 1996 흑백 / 특허 흑백: `=SMILES2IMG(A2, "preset=acs")` · `=SMILES2IMG(A2, "preset=patent")`
  - ACS 컬러 / 교과서 / 시험지(완전 전개): `=SMILES2IMG(A2, "preset=acs-color")` · `=SMILES2IMG(A2, "preset=textbook")` · `=SMILES2IMG(A2, "preset=expanded")`
  - 다크 슬라이드 (파스텔 CPK / 순백): `=SMILES2IMG(A2, "preset=dark")` · `=SMILES2IMG(A2, "preset=dark-mono")`
  - 원하는 배경·선 색상 지정: `=SMILES2IMG(A2, "bg=white ink=#1E40AF")`

### Q. Adobe Illustrator/Inkscape용 벡터(`.svg`)나 ChemDraw용 CDXML로 복사할 수 있나요?
네! 분자 셀이나 그림을 선택하고 상단 리본 **`[SMILES]` ➔ `[Copy SVG ∨]`** 상단을 클릭하면 현재 스타일과 하이라이트가 그대로 반영된 **WYSIWYG 벡터 SVG**로 복사되며, 아래 **`∨`** 드롭다운에서 **`Copy CDXML (ChemDraw)`** 또는 **`Copy KET (Ketcher)`** 도 선택할 수 있습니다(우클릭 ➔ **`Chemical Structure`** 메뉴에서도 동일 지원).

## 2. 분자 물성 표 복사

### Q. 분자량, 화학식, LogP, TPSA 정보를 표로 한 번에 복사하려면?
분자 셀이나 그림을 **우클릭 ➔ `Chemical Structure` ➔ `Copy Molecule Info`** 메뉴에서 원하는 서식을 고르세요:
* **`Copy All Summary (Text)`:** **머리글(Header) + 데이터** 2줄 표로 복사되어 새 표를 만들 때 적합합니다.
* **`Copy as Excel Row (TSV Columns)`:** **데이터 행만** 12개 칸으로 복사되어 기존 표 아래에 이어 붙일 때 씁니다.
* **`Copy as Multi-Line List`:** PowerPoint 슬라이드 텍스트 상자에 글머리 기호로 붙여넣기 좋습니다.
* **`Copy as Markdown Table` / JSON:** Notion, GitHub, 연구노트용 (`Detailed Molecule Info Window...` 하단 드롭다운에서 서식 선택 후 **`[Copy All]`** 또는 개별 행 더블클릭 복사 가능).

## 3. 보안 · 호환성 · 업데이트

### Q. 그린 구조식이 외부 서버로 전송되나요?
**아니요. `func_SMILES2IMG`는 기본 오프라인 모드(`Online Lookup: OFF`)로 동작합니다.** 모든 RDKit `2026.09.3` 물성·SAR·InChI 계산, 2D Indigo 렌더링, Ketcher 편집, 내장 115종 화합물 사전, 30일 로컬 캐시, Mol\* 로컬 `.pdb`/`.cif` 파일은 외부 통신 0건(Chromium WebView2 `403` 방화벽 포함)으로 실행됩니다. PubChem·RCSB/AlphaFold·GitHub 업데이트 조회는 현재 파일의 리본 **`[SMILES]` ➔ `[Online Lookup]`**을 직접 **`ON`**으로 켤 때만 허용되며, 기업 IT는 `SMILES2IMG_OFFLINE=1` 또는 GPO(`OfflineOnly=1`)로 영구 잠글 수 있습니다([설정 방법](/ko/guide/enterprise-policy)). 자세한 내용은 [로컬 우선 기본 오프라인 보안](/ko/guide/#privacy)을 참고하세요.

### Q. `Online Lookup` 설정은 파일 단위인가요, PC 전체 단위인가요?
**파일 단위입니다.** Excel(`.xlsx`), Word(`.docx`), PowerPoint(`.pptx`) 3종 모두 각 문서 내부의 표준 OOXML **`CustomXMLParts`**에 저장됩니다:
* 모든 새 파일 및 미설정 파일은 항상 **`OFF`**로 열리며, 다른 `ON` 파일이 동시에 열려 있어도 엄격히 격리됩니다(Excel 다중 통합 문서 격리 포함).
* 특정 파일에서 **`[SMILES]` ➔ `[Online Lookup]`**을 `ON`으로 켜고 저장하면 다른 PC로 파일을 전달해도 설정이 유지되며, `OFF`로 끄면 해당 XML 파트가 깔끔하게 제거됩니다.
* `Online Lookup: ON`이 저장된 파일을 열 때는 비침해 **`func_SMILES2IMG`** 플로팅 토스트로 즉시 알려 주어 기밀 구조식을 실수로 입력하는 일을 방지합니다 *(기업 잠금 `SMILES2IMG_OFFLINE=1` / GPO 설정 시 파일의 `ON`보다 항상 우선 차단됨)*.
* **`About func_SMILES2IMG` ➔ `Network & Privacy`**의 세부 서비스 3종(PubChem · Mol\* 원격 · 업데이트 체크)은 사용자별 `%LOCALAPPDATA%\Smiles2Img\settings.json`에 저장됩니다.

### Q. `=SMILES2IMG`와 `=SMILES2IMG.FLOAT` 중 무엇을 써야 하나요?
* **Microsoft 365 / Excel 2024 이상:** 셀 안 네이티브 이미지로 정렬·필터와 연동되는 `=SMILES2IMG(A2)`를 사용하세요.
* **Excel 2016 / 2019 / 2021:** 뒤에 `.FLOAT`를 붙인 `=SMILES2IMG.FLOAT(A2)`를 사용하면 셀 크기에 맞춰 움직이는 그림 도형으로 생성됩니다.

### Q. 새 버전 업데이트는 어떻게 하나요?
상단 리본 **`[SMILES]` ➔ `[Online Lookup]`**을 켠 뒤 **`[About func_SMILES2IMG]`** 창에서 **`[Check for Updates]`** 버튼을 누르거나, [PowerShell 설치 명령](/ko/guide/install)을 다시 실행하면 최신 버전으로 업그레이드됩니다:

<FeatureMedia id="common-about-dialog" />

## 관련 가이드

- [**설치 가이드**](/ko/guide/install) — PowerShell 1줄 자동 설치, 오프라인 기업망 수동 설치 및 업데이트/제거 방법
- [**22개 엑셀 함수 전체 개요**](/ko/excel/formulas) — 전체 22종 함수 규격, 반환 데이터 형식 및 공용 스타일 키워드 사전
