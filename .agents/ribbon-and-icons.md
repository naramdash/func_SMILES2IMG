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

### 🎨 `Styles` 리본 그룹 (`Customize Style` 대형 버튼 + 3×3 9종 퀵 프리셋 커스텀 벡터 아이콘) 규격

Excel · Word · PowerPoint 리본에서 `Styles` 그룹(`id="grpStyles"`, `label="Styles"`)은 **`Insert Structure`와 `Structure Tools` 사이(`Structure Tools` 왼편)**에 독립 배치됩니다:

- **좌측 대형 버튼**: `btn{AppTag}OpenStyleEditor` (`label="Customize Style"`, `size="large"`, `tag="style-customize-32"`, `getImage="GetStructureRibbonImage"`, `onAction="OnOpenStyleEditor"`) — 라이브 프리뷰 `StyleEditorDialog` 즉시 열기. 우클릭 `Edit Style...`은 `tag="style-customize-16"`.
- **우측 3열 × 3행 아이콘 전용 그리드**: 3개의 `<box boxStyle="vertical">` 안에 `showLabel="false"`, `size` 속성 미지정(`CT_ButtonRegular` 스키마 규칙), `getImage="GetStylePresetImage"`로 9종 퀵 프리셋을 1-클릭 노출합니다. 각 버튼은 `tag`, `screentip`, `supertip`을 필수로 제공합니다.
- **아이콘 리소스 (SSOT)**: 디자인 원본은 [`assets/icons/styles/svg/`](../office-addin/Smiles2Img.Core/assets/icons/styles/svg) (11종), 멀티 DPI PNG는 `assets/icons/styles/png/` (프리셋 9종 × 16/20/24/32px, Customize Style 16~64px)이며 `Smiles2Img.Core.csproj`가 `Smiles2Img.StyleIcons.{name}-{px}.png`로 임베드합니다. 프리셋 메타데이터·토큰·아이콘 키는 [StylePresetRegistry.cs](../office-addin/Smiles2Img.Core/Rendering/StylePresetRegistry.cs)에서 단일 관리하며, [UiIcons.cs](../office-addin/Smiles2Img.Core/UI/UiIcons.cs)의 `CreateStylePresetRibbonBitmap(StylePresetId, size)`가 정확한 크기(없으면 가장 가까운 큰 크기를 리샘플링)의 32bpp `Format32bppPArgb` 비트맵을 캐시·로드하고, [RibbonPictureHelper.cs](../office-addin/Smiles2Img.Core/Office/Com/RibbonPictureHelper.cs)가 32-bit `CreateDIBSection` + `OleCreatePictureIndirect(PICTYPE_BITMAP)`로 COM `IPictureDisp`로 변환해 Excel · Word · PowerPoint 3개 호스트에서 알파 투명도를 보존합니다. 아이콘을 바꿀 때는 SVG를 수정한 뒤 `node scripts/media/Rasterize-StyleIcons.mjs`로 PNG를 다시 생성하십시오.
- **디자인 규칙**: 상징 기호 대신 프리셋이 실제로 만드는 결과물을 직접 그립니다. 컨텍스트별 타일 모양(정사각 = 기본/교육, 접힌 모서리 문서 = ACS 저널, 가로 슬라이드 화면 = Presentation/Dark)으로 16px에서도 구분되게 합니다.

| 위치 (열·행) | 버튼 ID / `tag` | 프리셋 및 `onAction` | 시각적 아이콘 형상 (GDI+ 벡터) |
| :--- | :--- | :--- | :--- |
| **메인 (대형)** | `btn{AppTag}OpenStyleEditor` | **Customize Style** (`OnOpenStyleEditor`) | 슬레이트/파랑 반반 벤젠 고리 + 슬라이더 배지 (`style-customize-32`) |
| **1열 1행** | `btn{AppTag}StylePresetStandard` / `standard` | **Standard Color** (`""`, `OnStylePresetStandard`) | 정사각 흰 타일 + 중간 굵기 검정 벤젠 + 빨강 O 원 · 파랑 N 결합 |
| **1열 2행** | `btn{AppTag}StylePresetAcs` / `acs` | **ACS Journal (1996 B&W)** (`preset=acs`, `OnStylePresetAcs`) | 접힌 모서리 문서 타일 + 가는 순흑 켈레 고리 + 검정 O |
| **1열 3행** | `btn{AppTag}StylePresetAcsColor` / `acs-color` | **ACS Journal (1996 Color)** (`preset=acs-color`, `OnStylePresetAcsColor`) | 문서 타일 + 가는 고리(검정 C) + 빨강 O |
| **2열 1행** | `btn{AppTag}StylePresetPatent` / `patent` | **Patent (Bold B&W)** (`preset=patent`, `OnStylePresetPatent`) | 굵은 순흑 결합선 + 말단 `CH₃` 글자 |
| **2열 2행** | `btn{AppTag}StylePresetTextbook` / `textbook` | **Textbook (All-C Color)** (`preset=textbook`, `OnStylePresetTextbook`) | 명시적 `C`에 빨강 `=O` (`>C=O`) |
| **2열 3행** | `btn{AppTag}StylePresetExpanded` / `expanded` | **Exam / Expanded (Full H B&W)** (`preset=expanded`, `OnStylePresetExpanded`) | 흑백 `-C-H`와 사방 결합선 (모든 H 명시) |
| **3열 1행** | `btn{AppTag}StylePresetSlide` / `slide` | **Presentation (Bold Color)** (`preset=slide`, `OnStylePresetSlide`) | 가로 슬라이드 화면 타일 + 굵은 컬러 벤젠(빨강 O · 파랑 N) |
| **3열 2행** | `btn{AppTag}StylePresetDark` / `dark` | **Dark Slide (Pastel Color)** (`preset=dark`, `OnStylePresetDark`) | 네이비 슬라이드 타일 + 흰 고리 + 파스텔 코랄 O · 스카이 N |
| **3열 3행** | `btn{AppTag}StylePresetDarkMono` / `dark-mono` | **Dark Slide (Pure White)** (`preset=dark-mono`, `OnStylePresetDarkMono`) | 네이비 슬라이드 타일 + 순백 단색 고리 · 치환기 |
| **우클릭** | `btnContext*EditStyle*` | **Edit Style...** (`OnOpenStyleEditor`) | 컴팩트 `style-customize-16` (`getImage="GetStructureRibbonImage"`) |

---

### 🧪 구조 삽입 · 우클릭 컨텍스트 메뉴 커스텀 벤젠 벡터 아이콘 (`GetStructureRibbonImage`) 규격

Excel · Word · PowerPoint의 구조 삽입 버튼과 우클릭 컨텍스트 메뉴의 `Chemical Structure` 플라이아웃은 Office 버전별 `imageMso` 차이와 직관성 한계를 해결하기 위해 [UiIcons.cs](../office-addin/Smiles2Img.Core/UI/UiIcons.cs)의 `CreateStructureRibbonBitmap(StructureRibbonIconKind, size)` + [RibbonPictureHelper.cs](../office-addin/Smiles2Img.Core/Office/Com/RibbonPictureHelper.cs)의 `GetStructureRibbonPicture`(`getImage="GetStructureRibbonImage"`)로 통합 렌더링합니다:

| `tag` | 대상 컨트롤 및 위치 | 시각적 형상 (GDI+ 벡터) |
| :--- | :--- | :--- |
| `struct-incell-32` | Excel 리본 `btnInsertCellFormula` (`Insert / Edit In-cell`, 32 DIP) | 3×3 엑셀 셀 격자 + 강조된 중앙 셀 안 Fluent Blue 방향족 벤젠 고리 |
| `struct-incell-16` | Excel 셀/표 우클릭 `Insert / Edit In-cell...` (16 DIP) | 16px 최적화 셀 격자 + 중앙 셀 안 벤젠 고리 |
| `struct-float-32` | Excel 리본 `btnInsertFloating2D` (`Insert / Edit Float`), Word·PowerPoint 리본 `btnInsertMolecule` (`Insert / Edit Structure`, 32 DIP) | 시트 위로 떠 있는 2D 카드 + 파란 모서리 조절점(핸들) 4개 + 벤젠 고리 & 치환기 결합선 |
| `struct-float-16` | Excel 셀 우클릭 `Insert / Edit Float...`, Excel/Word/PowerPoint 개체·텍스트·프레임 우클릭 `Insert / Edit Structure...` (16 DIP) | 16px 최적화 부동 2D 카드 + 모서리 핸들 + 벤젠 고리 |
| `struct-menu-16` | Excel · Word · PowerPoint 모든 우클릭 최상위 `Chemical Structure` 메뉴 (16 DIP) | 연하늘 채움 + Fluent Blue 방향족 벤젠 고리 + 치환기 CPK 빨강(O) 포인트 |

---

### 📋 프로젝트에서 100% 검증된 `imageMso` 카탈로그 (32종)

`Structure Tools`에는 `split{AppTag}CopySmiles`와 `split{AppTag}CopyPng` 분할 버튼, `btnRibbon{AppTag}MoleculeInfo` 단일 버튼을 배치합니다. 각 분할 버튼의 기본 동작은 `OnCopySmiles`와 `OnCopyImage`이며, `Copy SMILES` 화살표는 식별자·구조 데이터(InChI, InChIKey, CAS, CDXML, KET), `Copy PNG` 화살표는 벡터 SVG를 제공합니다. 우클릭 `Chemical Structure`에는 복사 명령과 `Molecule Info...` 버튼을 직접 배치합니다.

| 분류 | `imageMso` | 적용 위치 및 용도 |
| :--- | :--- | :--- |
| **구조 삽입** | `SmartArtEditIn2D` | `btn*CopyKet` (`Copy SMILES ∨` 드롭다운 `Copy KET (Ketcher)`) 및 우클릭 `Copy Canvas Data (KET)` |
| | `PensGallery` | *(검증 보유 ID — 기존 호환용)* |
| | `EquationInsertNew` | 검증된 수식 아이콘 |
| | `SmartArtInsert` | *(검증 보유 ID — 기존 호환용)* |
| | `TextBoxInsert` | *(검증 보유 ID — 텍스트 입력용)* |
| | `Insert3DModelFromFile` | `btnInsertMolstar` (Mol* 3D 거대분자 뷰어) |
| | `Paste` | `btnPasteStructure` (클립보드/셀 구조 즉시 붙여넣기 — SMILES/InChI/CDXML/Name) |
| **복사 도구** | `Copy` | `btnCopySmiles` (분할 버튼 기본 동작), `btn*CopyCdxml` (`Copy SMILES ∨` 드롭다운과 우클릭) |
| | `SignatureLineInsert` | `btn*CopyInchi` (`Copy SMILES ∨` 드롭다운 `Copy InChI` — 공식 표준 식별자) |
| | `CopyPicture` | `Copy PNG` 기본 동작 `btn*CopyImage` (`OnCopyImage`) 및 드롭다운 `btn*CopySvg` (`OnCopySvg`). 우클릭에서도 두 명령을 제공 |
| **분자 정보** | `FileProperties` | `btnRibbon{AppTag}MoleculeInfo` 및 `btnContext*MoleculeInfo*` (`OnCopyMoleculeInfo`) |
| | `FontSize` | `btnRibbonExcelCopyName` (화합물 명칭 텍스트 복사) |
| | `Subscript` | `btnRibbonExcelCopyFormula` (화학식 아래첨자 복사) |
| | `Calculator` | `btnRibbonExcelCopyMW` (분자량 계산값 복사) |
| | `FilePermission` | `btn*CopyInchiKey` (`Copy SMILES ∨` 드롭다운 & `Molecule Info` 내 27자리 InChIKey 복사) |
| **네트워크** | `GetExternalDataFromWeb` | `tglOnlineLookup` (Network 그룹 `Online Lookup` 리본 토글 — 지구본 + 웹 데이터) |
| | `FileDocumentInspect` | `btnRibbonExcelCopyAllSummary` (전체 요약 검사/복사) |
| | `TableInsert` | `btnRibbonExcelCopyTsv` (TSV 엑셀 행 복사) |
| | `Bullets` | `btnRibbonExcelCopyMultiLine` (글머리 기호 목록 복사) |
| | `TableOfContentsGallery` | `btnRibbonExcelCopyMarkdown` (마크다운 표 복사) |
| **스타일 변환** | `PictureRecolorGallery` | *(검증 보유 ID — 기존 호환용. Customize Style / Edit Style...은 커스텀 아이콘으로 대체됨)* |
| | `ColorMenu` | *(검증 보유 ID — 컬러 스타일용)* |
| | `BlackAndWhiteGrayscale` | *(검증 보유 ID — 흑백 스타일용)* |
| | `BlackAndWhiteLightGrayscale` | *(검증 보유 ID — 특허 흑백용)* |
| | `BlackAndWhiteBlack` | *(검증 보유 ID — 다크 단색용)* |
| **진단 & 정보** | `WatchWindow` | `btnRibbonExcelDiagnostics` (시스템 상태 모니터링 안경) |
| | `Info` | `btnRibbonExcelAbout` (버전 및 정보창) |
| **컨텍스트 메뉴** | `DesignMode` | 우클릭 분자 편집 메뉴 |
| | `EquationInsertNew` | 우클릭 수식 삽입 메뉴 |
| | `FunctionWizard` | 우클릭 함수 지원 메뉴 |
| | `GroupTaskProperties` | `btn*CopyCas` (`OnCopyCas`), 리본 드롭다운과 우클릭 |
| | `PropertySheet` | 우클릭 그리드 시트 메뉴 |

---

## 2. Molecule Info 창 그리드 행별 벡터 아이콘 규칙

`MoleculeInfoDialog`의 `DataGridView`는 외부 이미지 파일에 의존하지 않고 [UiIcons.cs](../office-addin/Smiles2Img.Core/UI/UiIcons.cs)의 **GDI+ 벡터 렌더러**를 통해 20×20 비트맵을 인메모리로 생성하여 사용합니다.

- **DPI 인식**: 시스템 배율(100%, 125%, 150%, 200%)에 맞춰 선 두께와 패딩을 자동 계산합니다.
- **아이콘 매핑**:
  - Substance Name / IUPAC Name: 파란색 문서 & 이름표
  - CAS Number: 청록색 번호 카드
  - Molecular Weight: 보라색 저울 / 추
  - Chemical Formula: 오렌지색 원자 핵과 전자 궤도
  - Monoisotopic Mass: 초록색 질량 스펙트럼 피크
  - LogP / TPSA: 파란색 수용성 물방울
  - Rings & Aromaticity: 청록색 벤젠 방향족 육각 고리
  - 3D Complexity (Fsp3): 보라색 3D 사면체 입체 결합
  - Canonical SMILES: 연두색 화학 결합 노드
  - InChI / InChIKey: 황금색 열쇠 & 보안 자물쇠
