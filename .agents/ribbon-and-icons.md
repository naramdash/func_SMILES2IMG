# Ribbon UI, `imageMso` Catalog & Vector Icons Reference

이 문서는 Excel, Word, PowerPoint의 리본·우클릭 컨텍스트 메뉴(`RibbonXmlBuilder`) 및 `MoleculeInfoDialog`의 벡터 아이콘을 추가·수정할 때 반드시 준수해야 하는 상세 규격입니다.

---

## 1. Office Fluent Ribbon UI & `imageMso` 동작 원리 및 아이콘 누락 방지 규칙

### ⚠️ 아이콘이 사라지거나 빈 공간으로 나오는 원인 (Root Cause)

Office Fluent UI (RibbonX XML)에서 아이콘(`imageMso`)을 변경할 때 아이콘이 아예 표시되지 않고 **투명한 빈 사각형(16×16 또는 32×32 공백)**으로 렌더링되는 현상은 Microsoft Office의 의도된 설계 동작입니다:

1. **무음 실패(Silent Failure) 설계**:
   - Office 리본 파서는 `imageMso`에 잘못되거나 존재하지 않는 이름이 지정되어도 **절대 오류 대화상자나 예외를 발생시키지 않고 조용히 투명 처리**합니다.
   - Excel 옵션의 *"추가 기능 사용자 인터페이스 오류 표시"*를 켜도 `imageMso` 누락은 XML 문법 오류가 아니므로 경고창이 뜨지 않습니다.
2. **컨트롤 타입 불일치 (Control Type Mismatch)**:
   - Microsoft Office 컨트롤 ID 목록에는 버튼(`button`) 외에도 갤러리(`gallery`), 콤보박스(`comboBox`), 분할 버튼(`splitButton`) 등이 섞여 있습니다.
   - 예: `FontName`, `ShapesGallery`, `StylesGallery` 등은 드롭다운 콤보박스나 갤러리 ID이므로 `<button imageMso="..." />`의 단독 아이콘 면(face)으로 사용할 수 없어 빈칸이 됩니다.
3. **호스트 애플리케이션 불일치 (Host Application Mismatch)**:
   - Microsoft가 배포하는 ID 목록은 Access, Outlook, Word, Excel, PowerPoint 통합 목록입니다.
   - 예: `Key`(열쇠 아이콘)는 **Microsoft Access 테이블 디자인 전용** 명령어로, Excel/Word/PowerPoint 리본에서는 지원되지 않아 완전히 누락됩니다.
4. **추측된 영단어 (Non-Existent Guessed Names)**:
   - 개발자/에이전트가 영어 단어를 직관적으로 추측하여 넣으면 100% 누락됩니다.
   - 예: `HighContrast`(다크모드용 추측), `DocumentSummary`(요약용 추측), `TableCustom`(마크다운 표 추측), `SourceCodeInsert`(JSON용 추측), `FormatBullet`(목록용 추측), `ShapeFillColorPicker`(배경용 추측), `Tag` 등은 Office 버튼 아이콘으로 존재하지 않습니다.
5. **COM Automation out-of-process 제약**:
   - `Application.CommandBars.GetImageMso`는 현대 Office 365 Click-to-Run 환경에서 out-of-process COM으로 호출 시 Ribbon UI가 초기화되지 않아 `0x8000FFFF (E_UNEXPECTED)` 예외를 발생시킵니다. 따라서 유닛 테스트는 정적 검증과 검증된 카탈로그를 사용해야 합니다.

---

### 🛡️ 에이전트 필수 준수 규칙 (Mandatory Rules)

1. **절대로 `imageMso` 이름을 임의로 추측하지 마십시오.**
   - 사전에 실제 Office(Excel/Word/PowerPoint)에서 정상 렌더링이 확인된 `VerifiedValidOfficeImageMsos` 목록에 있는 ID만 사용하십시오.
2. **리본/컨텍스트 메뉴 XML은 `RibbonXmlBuilder`를 통해 공통 관리하십시오.**
   - `SmilesRibbon.cs`, `WordAddIn.cs`, `PowerPointAddIn.cs`에 중복 XML을 복붙하지 말고 [RibbonXmlBuilder.cs](../office-addin/Smiles2Img.Core/UI/RibbonXmlBuilder.cs) 헬퍼를 사용하십시오.
3. **모든 리본 변경 시 `dotnet run --project office-addin/Smiles2Img.Tests -c Release`를 반드시 실행하십시오.**
   - [UiAndRibbonUnitTests.cs](../office-addin/Smiles2Img.Tests/Unit/UiAndRibbonUnitTests.cs)의 `ValidateRibbonXml` 메서드는 Excel, Word, PowerPoint의 리본 및 컨텍스트 메뉴 XML을 파싱하여:
     - `KnownInvalidImageMsos` (블랙리스트)에 포함된 아이콘이 있는지 검사합니다.
     - `VerifiedValidOfficeImageMsos` (화이트리스트)에 등록되지 않은 임의의 아이콘이 있는지 검사하여 즉시 테스트를 중단시킵니다.
4. **새로운 `imageMso`를 추가할 때의 절차**:
   - 먼저 해당 ID가 Excel 2016~365의 표준 `<button>`에서 실제로 표시되는지 확인하십시오.
   - [UiAndRibbonUnitTests.cs](../office-addin/Smiles2Img.Tests/Unit/UiAndRibbonUnitTests.cs)의 `VerifiedValidOfficeImageMsos`와 본 문서의 목록에 등록하십시오.

---

### 🎨 Style Presets (`<splitButton>` + 6종 퀵 프리셋 + `StyleEditorDialog`) 아이콘 규격

사용자의 혼란을 방지하기 위해 `Style Presets` 스플릿 버튼 및 드롭다운 메뉴의 아이콘은 아래와 같이 **검증된 표준 `imageMso` 아이콘**으로 고정합니다:

| 메뉴 항목 | `imageMso` | 시각적 형상 및 의미 |
| :--- | :--- | :--- |
| **Style Presets (메인 클릭)** | `PictureRecolorGallery` | 라이브 프리뷰 `StyleEditorDialog` 열기 (`OnOpenStyleEditor`) |
| **Standard Color** | `ColorMenu` | 표준 CPK 컬러 + 투명 배경 (`""`, `OnStylePresetStandard`) |
| **ACS Journal (1996 B&W)** | `BlackAndWhiteGrayscale` | ACS 1996 학술 논문 흑백 (`preset=acs`, `OnStylePresetAcs`) |
| **Patent (Bold B&W)** | `BlackAndWhiteLightGrayscale` | 특허 명세서 굵은 흑백 + 말단 CH₃ (`preset=patent`, `OnStylePresetPatent`) |
| **Presentation (Bold Color)** | `PensGallery` | 밝은 슬라이드·포스터 굵은 컬러 (`preset=slide`, `OnStylePresetSlide`) |
| **Dark Slide (Pure White)** | `BlackAndWhiteBlack` | 어두운 슬라이드 순백 흑백 (`preset=dark-mono`, `OnStylePresetDarkMono`) |
| **Dark Slide (Pastel Color)** | `PictureRecolorGallery` | 어두운 슬라이드 파스텔 CPK + 흰색 탄소 (`preset=dark`, `OnStylePresetDark`) |
| **Customize Style... (Preview)** | `PropertySheet` | 세부 `key=value` 실시간 프리뷰 편집창 (`StyleEditorDialog`) |
| **Edit Style... (우클릭)** | `PictureRecolorGallery` | 우클릭 컨텍스트 메뉴에서 바로 `StyleEditorDialog` 열기 |

---

### 📋 프로젝트에서 100% 검증된 `imageMso` 카탈로그 (31종)

| 분류 | `imageMso` | 적용 위치 및 용도 |
| :--- | :--- | :--- |
| **구조 삽입** | `PensGallery` | `btnInsertMolecule` (Word·PowerPoint 기본 버튼 및 Excel `Insert / Edit Structure ∨` 스플릿 버튼 기본 동작) |
| | `EquationInsertNew` | `btnInsertCellFormula` (Excel `Insert / Edit Structure ∨` 드롭다운 `Insert / Edit Cell Formula (=SMILES2IMG)` 및 우클릭 수식 삽입 메뉴) |
| | `SmartArtInsert` | `btnInsertFloating2D` (Excel `Insert / Edit Structure ∨` 드롭다운 & 셀 우클릭 `Insert Freeform 2D Picture (KET)`), `btn*CopyKet` (`Copy SVG ∨` 드롭다운 `Copy KET`) |
| | `TextBoxInsert` | *(검증 보유 ID — 텍스트 입력용)* |
| | `Insert3DModelFromFile` | `btnInsertMolstar` (Mol* 3D 거대분자 뷰어) |
| | `Paste` | `btnPasteStructure` (클립보드/셀 구조 즉시 붙여넣기 — SMILES/InChI/CDXML/Name) |
| **복사 도구** | `Copy` | `btnCopySmiles` (`Copy SMILES ∨` 스플릿 버튼 기본 동작), `btn*CopyCdxml` (`Copy SVG ∨` 드롭다운 `Copy CDXML`) |
| | `SignatureLineInsert` | `btn*CopyInchi` (`Copy SMILES ∨` 드롭다운 `Copy InChI` — 공식 표준 식별자) |
| | `CopyPicture` | `btnCopySvg` (`Copy SVG ∨` 스플릿 버튼 기본 동작 — 벡터 그래픽 SVG 복사) |
| **분자 정보** | `FileProperties` | `menuRibbonExcelMoleculeInfo` (분자 물성 드롭다운 & 상세창) |
| | `FontSize` | `btnRibbonExcelCopyName` (화합물 명칭 텍스트 복사) |
| | `Subscript` | `btnRibbonExcelCopyFormula` (화학식 아래첨자 복사) |
| | `Calculator` | `btnRibbonExcelCopyMW` (분자량 계산값 복사) |
| | `FilePermission` | `btn*CopyInchiKey` (`Copy SMILES ∨` 드롭다운 & `Molecule Info` 내 27자리 InChIKey 복사) |
| **네트워크** | `GetExternalDataFromWeb` | `tglOnlineLookup` (Network 그룹 `Online Lookup` 리본 토글 — 지구본 + 웹 데이터) |
| | `FileDocumentInspect` | `btnRibbonExcelCopyAllSummary` (전체 요약 검사/복사) |
| | `TableInsert` | `btnRibbonExcelCopyTsv` (TSV 엑셀 행 복사) |
| | `Bullets` | `btnRibbonExcelCopyMultiLine` (글머리 기호 목록 복사) |
| | `TableOfContentsGallery` | `btnRibbonExcelCopyMarkdown` (마크다운 표 복사) |
| **스타일 변환** | `PictureRecolorGallery` | `split*StylePresets` (`Style Presets` 스플릿 버튼, `btn*StylePresetDark`, 우클릭 `Edit Style...`) |
| | `ColorMenu` | `btn*StylePresetStandard` (Standard Color) |
| | `BlackAndWhiteGrayscale` | `btn*StylePresetAcs` (ACS Journal 1996 B&W) |
| | `BlackAndWhiteLightGrayscale` | `btn*StylePresetPatent` (Patent Bold B&W) |
| | `PensGallery` | `btn*StylePresetSlide` (Presentation Bold Color) |
| | `BlackAndWhiteBlack` | `btn*StylePresetDarkMono` (Dark Slide Pure White) |
| **진단 & 정보** | `WatchWindow` | `btnRibbonExcelDiagnostics` (시스템 상태 모니터링 안경) |
| | `Info` | `btnRibbonExcelAbout` (버전 및 정보창) |
| **컨텍스트 메뉴** | `DesignMode` | 우클릭 분자 편집 메뉴 |
| | `EquationInsertNew` | 우클릭 수식 삽입 메뉴 |
| | `FunctionWizard` | 우클릭 함수 지원 메뉴 |
| | `GroupTaskProperties` | 우클릭 속성 정보 메뉴 |
| | `PropertySheet` | 우클릭 그리드 시트 메뉴 |

---

## 2. Molecule Info 창 그리드 행별 벡터 아이콘 규칙

`MoleculeInfoDialog`의 `DataGridView`는 외부 이미지 파일에 의존하지 않고 [UiIcons.cs](../office-addin/Smiles2Img.Core/UI/UiIcons.cs)의 **GDI+ 벡터 렌더러**를 통해 20×20 비트맵을 인메모리로 생성하여 사용합니다.

- **DPI 인식**: 시스템 배율(100%, 125%, 150%, 200%)에 맞춰 선 두께와 패딩을 자동 계산합니다.
- **아이콘 매핑**:
  - Substance Name / IUPAC Name: 파란색 문서 & 이름표
  - Molecular Weight: 보라색 저울 / 추
  - Chemical Formula: 오렌지색 원자 핵과 전자 궤도
  - Monoisotopic Mass: 초록색 질량 스펙트럼 피크
  - LogP / TPSA: 파란색 수용성 물방울
  - Rings & Aromaticity: 청록색 벤젠 방향족 육각 고리
  - 3D Complexity (Fsp3): 보라색 3D 사면체 입체 결합
  - Canonical SMILES: 연두색 화학 결합 노드
  - InChI / InChIKey: 황금색 열쇠 & 보안 자물쇠
