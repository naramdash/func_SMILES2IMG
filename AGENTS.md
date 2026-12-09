# AGENTS.md — func_SMILES2IMG Developer & Agent Guidelines

이 문서는 **func_SMILES2IMG** (Excel, Word, PowerPoint) 프로젝트를 개발하거나 유지보수하는 모든 AI 어시스턴트(Agent) 및 개발자가 반드시 준수해야 하는 핵심 아키텍처 규칙과 주의사항을 정의합니다.

---

## 0. 공식 제품명 단일 통일 규칙 (Mandatory Product Naming Rule)

- 본 프로젝트는 Excel, Word, PowerPoint 전 제품을 통틀어 공식 명칭을 **`func_SMILES2IMG`** 하나로 통일합니다.
- **절대 혼용 금지 명칭**: `SMILES for Office`, `SMILES for Microsoft Office Suite`, `SMILES for Excel`, `SMILES for Word`, `SMILES for PowerPoint` 등의 임의 브랜드명을 문서, UI, 설치 스크립트, 릴리스 노트, 빌드 아티팩트에 사용하지 마십시오.
- **적용 범위**:
  1. **제품 UI 및 코드 (`office-addin/src/`)**: 리본 메뉴(`About func_SMILES2IMG`), `AboutDialog`, 메시지 박스 타이틀(`func_SMILES2IMG`), COM Add-in 레지스트리 `FriendlyName`(`func_SMILES2IMG`), UI 컨텍스트 라벨(`Word` / `PowerPoint` / `Excel`).
  2. **문서 사이트 (`website/`, `README.md`, `THIRD_PARTY_NOTICES.md`)**: VitePress 사이트 타이틀, 히어로 타이틀, 본문, 이미지 대체 텍스트(`alt`), 메타데이터 전체에서 **`func_SMILES2IMG`**로 표기합니다.
  3. **빌드 아티팩트 및 GitHub Release (`gh release`, `.github/workflows/release.yml`, `scripts/build/Package-Release.ps1`)**:
     - 원클릭 설치/제거 스크립트: `install.ps1`, `uninstall.ps1`
     - 배포 패키지 아카이브: `func_SMILES2IMG-x64.zip`, `func_SMILES2IMG-x86.zip`
     - GitHub Release 제목 및 본문 헤더: `func_SMILES2IMG vX.Y.Z` (또는 프리뷰 태그 `vX.Y.Z-preview.N`)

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
   - `SmilesRibbon.cs`, `WordAddIn.cs`, `PowerPointAddIn.cs`에 중복 XML을 복붙하지 말고 [RibbonXmlBuilder.cs](office-addin/src/Smiles2Img.Core/UI/RibbonXmlBuilder.cs) 헬퍼를 사용하십시오.
3. **모든 리본 변경 시 `dotnet run --project office-addin/tests/Smiles2Img.Tests -c Release`를 반드시 실행하십시오.**
   - [office-addin/tests/Smiles2Img.Tests/Unit/UiAndRibbonUnitTests.cs](office-addin/tests/Smiles2Img.Tests/Unit/UiAndRibbonUnitTests.cs)의 `ValidateRibbonXml` 메서드는 Excel, Word, PowerPoint의 리본 및 컨텍스트 메뉴 XML을 파싱하여:
     - `KnownInvalidImageMsos` (블랙리스트)에 포함된 아이콘이 있는지 검사합니다.
     - `VerifiedValidOfficeImageMsos` (화이트리스트)에 등록되지 않은 임의의 아이콘이 있는지 검사하여 즉시 테스트를 중단시킵니다.
4. **새로운 `imageMso`를 추가할 때의 절차**:
   - 먼저 해당 ID가 Excel 2016~365의 표준 `<button>`에서 실제로 표시되는지 확인하십시오.
   - [office-addin/tests/Smiles2Img.Tests/Unit/UiAndRibbonUnitTests.cs](office-addin/tests/Smiles2Img.Tests/Unit/UiAndRibbonUnitTests.cs)의 `VerifiedValidOfficeImageMsos`와 본 문서의 목록에 등록하십시오.

---

### 🎨 Batch Style (배경 및 스타일 프리셋) 사각형 아이콘 규격

사용자의 혼란을 방지하기 위해 일괄 스타일(Batch Style) 메뉴의 아이콘은 아래와 같이 **직관적인 사각형/팔레트 표준 아이콘**으로 고정합니다:

| 메뉴 항목 | `imageMso` | 시각적 형상 및 의미 |
| :--- | :--- | :--- |
| **Standard Color** | `ColorMenu` | 표준 색상 팔레트 (컬러 렌더링) |
| **Publication B/W** | `BlackAndWhiteGrayscale` | 반반 흑백/그레이스케일 사각형 (흑백 논문용) |
| **White Background** | `BlackAndWhiteLightGrayscale` | **밝은 흰색 사각형** (흰색 불투명 배경) |
| **Dark Mode** | `BlackAndWhiteBlack` | **순수 검은색 사각형** (다크모드 / 흰색 잉크) |

---

### 📋 프로젝트에서 100% 검증된 `imageMso` 카탈로그 (31종)

| 분류 | `imageMso` | 적용 위치 및 용도 |
| :--- | :--- | :--- |
| **구조 삽입** | `PensGallery` | `btnInsertMolecule` (SMILES 구조 그리기 / 편집) |
| | `TextBoxInsert` | `btnInsertInchiMolecule` (InChI 텍스트 구조 입력) |
| | `Insert3DModelFromFile` | `btnInsertMolstar` (Mol* 3D 거대분자 뷰어) |
| | `Paste` | `btnQuickInsert` (클립보드/셀 구조 즉시 붙여넣기 — SMILES/InChI/CDXML/Name) |
| **복사 도구** | `Copy` | `btnCopySmiles`, `btn*CopyCdxml` (`Copy SVG ∨` 드롭다운 `Copy CDXML`) |
| | `SignatureLineInsert` | `btnCopyInchi` (공식 표준 인증 식별자 InChI 서명 복사) |
| | `CopyPicture` | `btnCopySvg` (`Copy SVG ∨` 스플릿 버튼 기본 동작 — 벡터 그래픽 SVG 복사) |
| | `SmartArtInsert` | `btn*CopyKet` (`Copy SVG ∨` 드롭다운 `Copy KET` — Ketcher 캔버스/반응식 데이터 복사) |
| **분자 정보** | `FileProperties` | `menuRibbonExcelMoleculeInfo` (분자 물성 드롭다운 & 상세창) |
| | `FontSize` | `btnRibbonExcelCopyName` (화합물 명칭 텍스트 복사) |
| | `Subscript` | `btnRibbonExcelCopyFormula` (화학식 $X_2$ 아래첨자 복사) |
| | `Calculator` | `btnRibbonExcelCopyMW` (분자량 계산값 복사) |
| | `FilePermission` | `btnRibbonExcelSubCopyInchiKey` (InChIKey 보안 키 복사) |
| **네트워크** | `GetExternalDataFromWeb` | `tglOnlineLookup` (Network 그룹 `Online Lookup` 리본 토글 — 지구본 + 웹 데이터) |
| | `FileDocumentInspect` | `btnRibbonExcelCopyAllSummary` (전체 요약 검사/복사) |
| | `TableInsert` | `btnRibbonExcelCopyTsv` (TSV 엑셀 행 복사) |
| | `Bullets` | `btnRibbonExcelCopyMultiLine` (글머리 기호 목록 복사) |
| | `TableOfContentsGallery` | `btnRibbonExcelCopyMarkdown` (마크다운 표 복사) |
| **스타일 변환** | `PictureRecolorGallery` | `menuRibbonExcelBatchStyle` (배치 스타일 드롭다운) |
| | `ColorMenu` | `btnBatchStyleColorTrans` (표준 컬러) |
| | `BlackAndWhiteGrayscale` | `btnBatchStyleBw` (학술 논문용 흑백) |
| | `BlackAndWhiteLightGrayscale` | `btnBatchStyleWhiteBg` (흰색 사각형 - 흰색 배경) |
| | `BlackAndWhiteBlack` | `btnBatchStyleDark` (검은색 사각형 - 다크모드) |
| **진단 & 정보** | `WatchWindow` | `btnRibbonExcelDiagnostics` (시스템 상태 모니터링 안경) |
| | `Info` | `btnRibbonExcelAbout` (버전 및 정보창) |
| **컨텍스트 메뉴** | `DesignMode` | 우클릭 분자 편집 메뉴 |
| | `EquationInsertNew` | 우클릭 수식 삽입 메뉴 |
| | `FunctionWizard` | 우클릭 함수 지원 메뉴 |
| | `GroupTaskProperties` | 우클릭 속성 정보 메뉴 |
| | `PropertySheet` | 우클릭 그리드 시트 메뉴 |

---

## 2. Molecule Info 창 그리드 행별 벡터 아이콘 규칙

`MoleculeInfoDialog`의 `DataGridView`는 외부 이미지 파일에 의존하지 않고 `office-addin/src/Smiles2Img.Core/UI/UiIcons.cs`의 **GDI+ 벡터 렌더러**를 통해 20×20 비트맵을 인메모리로 생성하여 사용합니다.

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

---

## 3. 공용 아키텍처 & 설치 스크립트 인코딩 규칙

### 아키텍처 공통화 원칙
- **WebView2 폼**: `KetcherForm`과 `MolstarForm`의 DPI 창 크기 조정, WebView2 초기화/락 폴백, 뷰포트 PNG 캡처, JS 이스케이프는 `office-addin/src/Smiles2Img.Core/Editors/EmbeddedAssetExtractor.cs`의 `WebView2HostHelper`를 사용합니다.
- **크로스 호스트 액션 / 세션**: Excel, Word, PowerPoint의 클립보드·SVG·물성 복사·Mol\* 메타데이터 영속화는 `MoleculeActionHelper` 및 `MolstarSessionManager.BuildAndPersistMetadata`를 공통 호출합니다.
- **Word / PowerPoint 구조 관리자**: 2D 로직(`.cs`)과 3D Mol\* 로직(`.Molstar.cs`)을 `partial class`로 분리해 유지합니다.

### 설치/제거 스크립트 (`install.ps1`, `uninstall.ps1`) 인코딩 규칙
- 원클릭 실행(`irm ... | iex`)은 Windows PowerShell 5.1 환경에서 UTF-8 BOM(`EF BB BF`)이나 UTF-8 비-ASCII 문자가 섞이면 파싱 오류를 일으킵니다.
- `.editorconfig` 및 `.vscode/settings.json`으로 UTF-8 무-BOM·CRLF를 강제하고, `install.ps1` / `uninstall.ps1`의 한글 출력 및 설명 문자열은 순수 7-bit ASCII(`$([char]0xXXXX)`)로만 작성하십시오.
- `scripts/build/Package-Release.ps1`은 패키징 전 BOM 헤더 3바이트를 자동 제거하며, `.github/workflows/release.yml`의 `Verify Installer Scripts (Encoding & Syntax)` 단계가 BOM 유무·비-ASCII 문자·PowerShell AST 구문을 CI에서 검증합니다.

---

## 4. 기능 추가·변경 시 문서 및 Office 예제 파일(Playbook) 필수 동기화 규칙

기능(Excel 수식, 리본/우클릭 메뉴, Ketcher 2D / Mol\* 3D 옵션, Batch Style 프리셋, Molecule Info 복사 서식 등)을 추가하거나 변경할 때는 **코드만 수정하고 끝내지 말고, 웹 문서와 3종 공식 오피스 예제 파일(Playbook)을 반드시 함께 동기화**하십시오.

### 필수 동기화 대상
1. **웹 문서 (영문·한국어 쌍)**: `website/` 및 `website/ko/` 하위 해당 가이드 페이지, `README.md`
2. **자체 완결형(Self-Contained) Office Playbook 3종** *(웹 문서를 별도로 열지 않아도 파일 단독으로 핵심 기능과 실전 활용 사례를 학습·실습할 수 있어야 함)*:
   - **Excel (10개 탭)**: `examples/func_SMILES2IMG_Excel_Playbook.xlsx` ← [Generate-Excel-Playbook.ps1](scripts/playbooks/Generate-Excel-Playbook.ps1)
   - **Word (6페이지 실습 원고)**: `examples/func_SMILES2IMG_Word_Playbook.docx` ← [Generate-Word-Playbook.ps1](scripts/playbooks/Generate-Word-Playbook.ps1)
   - **PowerPoint (8슬라이드 실습 덱)**: `examples/func_SMILES2IMG_PowerPoint_Playbook.pptx` ← [Generate-PowerPoint-Playbook.ps1](scripts/playbooks/Generate-PowerPoint-Playbook.ps1)
   - 위 3개 파일은 `examples/`만 Git에서 단일 원본(SSOT)으로 추적하며, `website/public/examples/`에는 `website/scripts/sync-playbooks.js`(또는 `npm --prefix website run dev/build`)가 빌드 시 자동 동기화합니다.

### 재생성 및 검증 커맨드
```powershell
# Excel · Word · PowerPoint 3종 공식 Playbook 일괄 재생성, 수식 0오류/메타데이터 검증 및 website/public/examples/ 동기화
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/playbooks/Generate-All-Playbooks.ps1
```

- **검증 기준**:
  - Excel Playbook: 전체 10개 시트 셀 전수 검사 기준 수식 오류(`#REF!`, `#NAME?`, `#VALUE!`, `#N/A`, `#DIV/0!`) **0건**, `.FLOAT` 도형 및 임베드 PNG 포함.
  - Word / PowerPoint Playbook: 실제 COM 애드인으로 삽입된 `SMILES:` / `KET:` / `MOLSTAR:` 메타데이터(`AlternativeText`, `Shape.Tags`, `CustomXMLParts`)가 포함되어 더블클릭 편집과 `Batch Style`이 즉시 동작해야 함.

---

## 5. 라이브 문서 동영상·스크린샷·Playbook 프리뷰 녹화 배율 및 뷰포트 규격 (Mandatory 3:2 Media Capture Scale & Framing Rule)

문서 사이트와 README용 모든 라이브 동영상·스크린샷·Playbook 프리뷰(`scripts/media/Capture-LiveDocsMedia.ps1`, `scripts/media/Capture-InteractiveMenus.ps1`, `scripts/playbooks/Generate-Playbook-Previews.ps1`, `scripts/media/Capture-InstallWalkthrough.ps1`)는 **3:2 종횡비(`1230 × 820` DIPs)의 일관된 논리 뷰포트(Logical DIPs)**로 촬영하여, 상단 리본 UI가 과도하게 비대해지지 않으면서 하단 본문(엑셀 구조식 행, 워드 표·본문, 파워포인트 슬라이드 캔버스)이 충분히 노출되어야 합니다.

### ⚠️ UI만 거대해지거나 반대로 깨알같이 작아지는 원인 (Root Cause)
1. **Per-Monitor-V2 DPI Awareness와 물리 픽셀 하드코딩 문제**:
   - [LiveCaptureEngine.cs](scripts/media/LiveCaptureEngine.cs)의 `InitDpi()`와 [Capture-InteractiveMenus.ps1](scripts/media/Capture-InteractiveMenus.ps1)은 `SetProcessDpiAwarenessContext(-4)`를 활성화하므로 Win32 `SetWindowPos`에 **물리 픽셀(Physical px)**이 전달됩니다.
   - `1920×1080` 물리 픽셀을 하드코딩한 채 **225% DPI(216 DPI)** 환경에서 캡처하면 논리 창이 `853×480 DIPs`로 쪼그라들어 리본 그룹(`Structure Tools`, `About`)이 접히고 본문이 잘립니다. 반대로 `2768×1556` 물리 픽셀을 **100% DPI(96 DPI)** 환경에서 캡처하면 논리 창이 2.25배 커져 깨알 그리드가 됩니다.
2. **16:9 종횡비의 세로 본문 부족 문제**:
   - Office 앱의 상단 고정 UI(제목 표시줄 + 리본 + 수식 입력줄 + 하단 상태 표시줄)는 세로 높이가 약 `220~250 DIPs`로 고정되어 있습니다.
   - `16:9`(`1230×692 DIPs`)에서는 상하단 고정 UI를 제외한 본문 세로 높이가 부족해 표 헤더만 보이고 구조식 데이터 행이 잘리기 쉽습니다. 가로 폭(`1230 DIPs`)을 유지한 채 세로 높이를 **`3:2`(`1230×820 DIPs`, `+128 DIPs`)**로 늘리면 늘어나는 세로 공간이 100% 본문 영역에 할당됩니다.

### 📐 필수 표준 논리 창 크기 (3:2 Baseline Standard: `1230 × 820` DIPs)
- **절대로 물리 픽셀을 `SetMainWindowSize`에 직접 넘기지 마십시오.**
- 항상 **`[LiveCaptureEngine]::SetMainWindowSizeLogical($hwnd, 4, 4, 1230, 820)`**(또는 `Capture-InteractiveMenus.ps1`의 `[LiveMenuCapture]::SetMainWindowSizeLogical($hwnd, 4, 4, 1230, 820)`)를 사용해 현재 창 DPI(`GetDpiForWindow(hwnd) / 96.0`)에 비례한 3:2 물리 픽셀로 자동 변환하십시오.

| 디스플레이 배율 | `GetDpiForWindow` | 적용 물리 창 크기 (`1230×820` DIPs, 3:2 기준) | 비고 |
| :--- | :--- | :--- | :--- |
| **100%** | `96 DPI` | `1230 × 820 px` | 3:2 논리 뷰포트 원본 |
| **125%** | `120 DPI` | `1538 × 1024 px` | 짝수 픽셀 정렬 (3:2) |
| **150%** | `144 DPI` | `1844 × 1230 px` | 짝수 픽셀 정렬 (3:2) |
| **200%** | `192 DPI` | `2460 × 1640 px` | 4K/HiDPI 3:2 기준 |
| **225%** *(표준)* | `216 DPI` | **`2766 × 1844 px`** | 3:2 표준 클로즈업 + 본문 확장 프레이밍 |

- **`1230 × 820` DIPs (3:2) 선정 이유**:
  1. **가로 `1230 DIPs`**: Excel `SMILES` 리본의 전체 버튼(`Online Docs` 포함)이 접히지 않고 한 줄에 펼쳐지며, 10~12열(`A–L`) 전체가 가로 잘림 없이 들어옵니다.
  2. **세로 `820 DIPs` (3:2)**: 상단 고정 리본 UI 비율은 컴팩트하게 유지하면서 본문 세로 노출 영역을 16:9 대비 30~50% 확장하여 Excel 구조식 행 4~8개, Word 본문 표·구조식, PowerPoint 슬라이드(`~73%` 줌)가 한눈에 들어옵니다.

### 🔍 호스트 애플리케이션별 필수 Zoom 및 UI 스케일 규격 (`1230 × 820` DIPs 기준)
1. **Excel**:
   - 라이브 문서 미디어(`Capture-LiveDocsMedia.ps1`, `Capture-InteractiveMenus.ps1`): `ActiveWindow.Zoom = 85` (`excel-overview` 기준 **약 10~14열 `A–L` / `1–18행`** 노출, 25열 이상 축소 금지).
   - Playbook 프리뷰(`Generate-Playbook-Previews.ps1`): 탭별 열 폭(6~14열)에 맞춰 `ActiveWindow.Zoom = 70~82` 적용하여 `Col E` 실제 인셀 2D 구조식 행들이 4행 이상 온전히 보이도록 촬영.
2. **Word**:
   - 라이브 문서 미디어(`Capture-LiveDocsMedia.ps1`): `ActiveWindow.View.Zoom.Percentage = 85` (단일 페이지 원고가 뷰포트 가로 폭의 **50% 이상(~65%)** 차지). Common 백드롭 Word 창에도 동일하게 85% 적용.
   - Playbook 프리뷰(`Generate-Playbook-Previews.ps1`): `PageColumns = 1`, `Zoom.Percentage = 86`으로 6페이지 전체(`word-01`~`word-06.webp`)를 단일 페이지 뷰로 촬영.
3. **PowerPoint**:
   - `SlideWidth = 960`, `SlideHeight = 540` + `ActiveWindow.View.ZoomToFit = -1` (Playbook 프리뷰는 `SplitHorizontal = 15`, `SplitVertical = 88`로 슬라이드 편집 캔버스가 약 `73%` 배율로 큼직하게 표시되어야 함).
4. **제목 표시줄 계정 마스킹 & 커서**:
   - `SanitizeTitleBar(bmp, dpiScale)`는 DPI 스케일에 비례해 우측 상단 계정/`plan` 배지/프로필 아이콘 영역(`w - 380*s` ~ `w - 150*s`, `y = 2*s`, `h = 38*s`)만 덮어 창 최소화/최대화/닫기(`_ □ X`)와 아래 리본 탭(`File..SMILES`)을 건드리지 않습니다.
   - `DrawCursor(..., scale)`와 클릭 캔버스 fallback 좌표(`Scale-RefX`/`Scale-RefY`), `Show-LiveAboutOverHost` 중앙 정렬도 실제 창 가로 DPI 스케일(`$sz.Width / 2766.0`)에 비례해 스케일링합니다.
5. **3:2 출력 인코딩 해상도 및 뷰포트 규격**:
   - 기능 클립(`clip.mp4`, `clip.webm`, `shot.webp`) 및 설치 가이드(`Capture-InstallWalkthrough.ps1`): **`1920 × 1280` (3:2)** (`scale=1920:1280:flags=lanczos`, `12~15fps`, 3.0초 이상, 정지컷은 `libwebp -quality 86`).
   - 랜딩 Hero(`website/public/hero-demo.webm`, `website/public/hero-demo-poster.webp`, `website/public/hero-demo.webp`, `HeroDemoVideo.vue`): **`1280 × 854` (3:2)** (`aspect-ratio: 3 / 2`, `VP9 crf 34` / `WebP`).
   - Playbook 프리뷰(`website/public/examples/previews/*.webp`, `PlaybookPreview.vue`): **`1380 × 920` (3:2)** (`aspect-ratio: 3 / 2`, `libwebp -quality 86`).
   - `Capture-LiveDocsMedia.ps1 -Section All` 실행 시 `Capture-InstallWalkthrough.ps1`이 관리하는 `common-install-walkthrough` 항목을 `manifest.json` / `mediaManifest.json`에서 삭제하지 말고 반드시 보존하십시오.

### ✅ 녹화 후 필수 시각 검증 게이트 (Post-Capture Visual Verification)
라이브 미디어 또는 Playbook 프리뷰를 재촬영한 뒤에는 **반드시 아래 대표 이미지를 직접 열어 눈으로 3:2 프레이밍과 본문 노출을 확인**한 뒤 완료 처리하십시오:
- `website/public/media/excel-overview/shot.webp` & `website/public/hero-demo-poster.webp`: **3:2 비율(`1920×1280` / `1280×854`), 10~14열(`A–L`), `1–18행` 본문 및 `SMILES` 리본 전체 버튼 노출** 여부
- `website/public/examples/previews/excel-01.webp`, `word-01.webp`, `ppt-01.webp`: **3:2 비율(`1380×920`), 리본 미접힘 및 본문 구조식·표·슬라이드(`~73%` 줌)가 시원하게 보이는지** 확인
- `website/public/media/word-overview/shot.webp`: 원고 페이지 폭이 전체 창 폭의 **50% 이상**이며 3:2 세로 공간에 본문과 요약 표가 함께 노출되는지 여부
- `website/public/media/powerpoint-overview/shot.webp`: 3:2 창에서 리본과 슬라이드 비율 균형 여부
- 우측 상단 제목 표시줄 마스킹: 계정 배지/`plan`/초록 아이콘 노출 0건 & 리본 탭 행 무침범 확인
- 문서 무결성 검증: `node website/scripts/sync-playbooks.js`, `node website/scripts/audit-docs-links.js`, `node website/scripts/audit-docs-media.js`, `npm.cmd --prefix website run build` 모두 오류 0건

---

## 6. 릴리스 및 배포 절차 (Release Checklist)

버전을 올리거나 미리보기(preview) 릴리스를 발행할 때는 다음 파일들을 **동시에** 수정해야 합니다:

1. `office-addin/Directory.Build.props`: `<Version>X.Y.Z-preview.N</Version>`
2. `website/package.json`: `"version": "X.Y.Z-preview.N"`
3. `README.md`: 설치 가이드, Playbook 다운로드 링크 및 버전 번호
4. `website/.vitepress/config.mts`: 최신 버전 뱃지 및 릴리스 노트 링크
5. `website/index.md` & `website/ko/index.md`
6. (프리뷰 릴리스 시에만) `website/guide/install.md` & `website/ko/guide/install.md`에 프리뷰 안내 추가, 설치 영상 변경 시 `scripts/media/Capture-InstallWalkthrough.ps1` 재실행
7. `install.ps1` & `uninstall.ps1`: 기본 폴백 버전(`"vX.Y.Z-preview.N"`), COM 어셈블리 폴백(`Version=X.Y.Z.0`), `Get-InstalledFileVersion` 프리뷰 파싱
8. (`Indigo.Net`, `Microsoft.Web.WebView2` 등 의존성 변경 시) `office-addin/src/Smiles2Img.Core/UI/AboutDialog.cs`, `THIRD_PARTY_NOTICES.md`, `README.md` 동기화
9. **공식 Office Playbook 3종 및 3:2 프리뷰 재생성**: `scripts/playbooks/Generate-All-Playbooks.ps1` 실행하여 새 버전 번호와 신규 기능을 `examples/`, `website/public/examples/previews/`(3:2 WebP)에 반영
10. **라이브 미디어 재촬영 및 3:2 배율·프레이밍 검증** *(UI·기능·버전 표시 변경 시)*: `scripts/media/Capture-LiveDocsMedia.ps1 -Section All`, `scripts/media/Capture-InteractiveMenus.ps1`, `scripts/media/Capture-InstallWalkthrough.ps1` (`1230×820` DIPs 3:2 논리 창 기준) 실행 후 §5 시각 검증 게이트 확인

### 검증 및 배포 커맨드:
```powershell
# 1. Release 빌드·패키징 + 3종 Office Playbook 재생성 + Unit/WebView2 테스트 + 문서 링크/미디어 검증
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/build/Package-Release.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/playbooks/Generate-All-Playbooks.ps1
# (UI/기능/버전 화면 변경 시) 라이브 문서 미디어 재촬영 -> §5 시각 검증 게이트 확인 필수
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/media/Capture-LiveDocsMedia.ps1 -Section All
dotnet run --project office-addin/tests/Smiles2Img.Tests -c Release
node website/scripts/sync-playbooks.js
node website/scripts/audit-docs-links.js
node website/scripts/audit-docs-media.js

# (선택) 로컬 Office(Word/PowerPoint/Excel)까지 포함한 전체 50개 스위트 E2E 검증
dotnet run --project office-addin/tests/Smiles2Img.Tests -c Release -- --full

# 2. 커밋 및 태그 푸시 -> GitHub Actions 자동 빌드 및 릴리스 생성
git add -A
git commit -m "chore(release): bump version to vX.Y.Z-preview.N"
git tag -a vX.Y.Z-preview.N -m "func_SMILES2IMG vX.Y.Z-preview.N"
git push origin dev --tags
```
