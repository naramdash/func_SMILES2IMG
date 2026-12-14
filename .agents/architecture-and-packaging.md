# Shared Architecture, Installer Encoding & Playbook Sync Rules

이 문서는 공통 코드 구조 원칙, PowerShell 5.1 설치 스크립트 인코딩 규칙, 그리고 기능 변경 시 웹 문서·Office Playbook 동기화 절차를 정의합니다.

---

## 1. 아키텍처 공통화 원칙

- **WebView2 폼**: `KetcherForm`과 `MolstarForm`의 DPI 창 크기 조정, WebView2 초기화/락 폴백, 뷰포트 PNG 캡처, JS 이스케이프는 [WebView2HostHelper.cs](../office-addin/Smiles2Img.Core/Editors/WebView2HostHelper.cs)를, 임베드 자산 추출은 [EmbeddedAssetExtractor.cs](../office-addin/Smiles2Img.Core/Editors/EmbeddedAssetExtractor.cs)를 사용합니다.
- **크로스 호스트 COM 베이스 · 액션 · 정책 동기화 · 종료**: Word / PowerPoint COM Add-in 생명주기·리본 공통 콜백은 [OfficeComAddInBase.cs](../office-addin/Smiles2Img.Core/Office/Com/OfficeComAddInBase.cs)를 상속합니다. Excel, Word, PowerPoint의 클립보드·SVG·CDXML·물성 복사·Mol\* 메타데이터 영속화는 `MoleculeActionHelper`, `KetcherResultHelper`, `MolstarSessionManager.BuildAndPersistMetadata`를, 문서별 정책 동기화와 공통 종료 정리는 [HostRuntimeHelpers.cs](../office-addin/Smiles2Img.Core/Office/HostRuntimeHelpers.cs)의 `DocumentPolicySyncHelper` 및 `OfficeRuntimeShutdown.CleanupCommon()`을 공통 호출합니다.
- **호스트 구조 관리자 & UI 모듈 분리**:
  - Word / PowerPoint: 2D 코어(`.cs`), 복사/물성(`.CopyAndInfo.cs`), Style Presets(`.StylePresets.cs`), 3D Mol\*(`.Molstar.cs`) 4개 `partial class` 파일로 분리 유지합니다.
  - Excel: `ExcelStructureManager`는 책임별 `partial` 파일(`.cs`, `.CopyAndInfo.cs`, `.Paste.cs`, `.StylePresets.cs`, `.Shapes.cs`, `.CellEditor.cs`, `.CellResolution.cs`)로, 수식 파싱/리라이트는 `ExcelFormulaModels.cs` / `ExcelFormulaParser.cs` / `ExcelFormulaRewriter.cs` / `ExcelInCellEditPlanner.cs`로, 비동기 이미지 갱신은 `ExcelCallerResolver` + `CoalescedExcelMacroQueue<T>`(`CellImageUpdates`, `FloatingPictureUpdates`)로 유지합니다.
  - `StyleEditorDialog`: `Smiles2Img.Core/UI/StyleEditor/` 하위 5개 파일(`StyleEditorModels.cs`, `StyleEditorControls.cs`, `StyleEditorDialog.Layout.cs`, `StyleEditorDialog.Interaction.cs`, `StyleEditorDialog.HighlightSelection.cs`)로 분리 유지합니다.
  - `AboutDialog`: `Smiles2Img.Core/UI/About/` 하위 4개 파일(`AboutDialog.cs`, `AboutDialog.Tabs.cs`, `ReleaseUpdateService.cs`, `ThirdPartyComponentCatalog.cs`)로 분리 유지합니다.

### 1.1 Excel UDF 1함수-1파일 구조 유지 규칙 (Mandatory)

사람과 에이전트가 파일 트리만 보고 등록된 전체 Excel 수식 목록을 즉시 파악하고 함수 단위로 독립 유지보수할 수 있도록, **`office-addin/Smiles2Img.Excel/Formulas/Functions/` 아래 4개 목적 폴더 + 1함수 1파일 구조**를 영구 유지합니다:

```text
office-addin/Smiles2Img.Excel/Formulas/
├── ExcelFormulaModels.cs
├── ExcelFormulaParser.cs
├── ExcelFormulaRewriter.cs
├── ExcelInCellEditPlanner.cs
└── Functions/
    ├── _Common/
    │   ├── UdfDescriptions.cs     # Arg*Desc 상수, ShowDiagnostics, RefitFloatingImages
    │   ├── UdfOptionParser.cs     # TryParseOptions, ParseOptions, TryParseIncludeSp
    │   └── UdfRuntime.cs          # IsWizard, 워크북 키, Evaluate* 코어, TryResolveNameToSmilesAsyncAware
    ├── Rendering/                 # 2D 구조식 렌더링 (SMILES2IMG, SMILES2IMG.FLOAT)
    ├── Properties/                # RDKit 스칼라 물성 (SMILES2FORMULA, MW, EXACTMASS, LOGP, TPSA, HEAVY, RINGS, AROMATIC, FSP3)
    ├── Conversions/               # 식별자·이름·CAS 변환 & 브리지 (NAME2SMILES, SMILES2NAME, CAS2SMILES, SMILES2CAS, CAS2NAME, NAME2CAS, SMILES2INCHI, SMILES2INCHIKEY, INCHI2SMILES, INCHI2INCHIKEY)
    └── Search/                    # 부분구조 검색 (SMILES.MATCH)
```

- **파일명 규약**: 파일명은 Excel에 노출되는 `[ExcelFunction(Name = "...")]` 이름과 **1:1 동일**하게 대문자로 작성합니다(예: `SMILES2IMG.cs`, `SMILES2IMG.FLOAT.cs`, `SMILES.MATCH.cs`).
- **클래스 규약**: 기존 호출부·테스트 호환을 위해 `namespace Smiles2Img.Excel.Formulas` 아래 `public static partial class Functions`(일반/인셀/스칼라 UDF) 또는 `public static partial class FloatFunctions`(`.FLOAT` UDF)를 사용합니다.
- **재병합 금지**: 여러 Excel UDF를 다시 하나의 거대 `Functions.cs` / `FloatFunctions.cs`로 합치지 마십시오. 공통 실행·파싱·비동기 조회 헬퍼만 `_Common/`에 두고, 각 함수 파일은 `[ExcelFunction]` 선언과 해당 함수 고유 검증만 간결하게 유지합니다.
- **신규 수식 추가 시**: 위 4개 목적 폴더 중 해당하는 폴더(또는 새 도메인 폴더)에 `{UDF이름}.cs` 파일을 새로 추가하고, `AGENTS.md` 규칙 3에 따라 `website/`(EN/KO)와 Excel Playbook을 함께 갱신합니다.

---

## 2. 설치/제거 스크립트 (`install.ps1`, `uninstall.ps1`) 인코딩 규칙

- 원클릭 실행(`irm ... | iex`)은 Windows PowerShell 5.1 환경에서 UTF-8 BOM(`EF BB BF`)이나 UTF-8 비-ASCII 문자가 섞이면 파싱 오류를 일으킵니다.
- `.editorconfig` 및 `.vscode/settings.json`으로 UTF-8 무-BOM·CRLF를 강제하고, `install.ps1` / `uninstall.ps1`의 한글 출력 및 설명 문자열은 순수 7-bit ASCII(`$([char]0xXXXX)`)로만 작성하십시오.
- [Package-Release.ps1](../scripts/build/Package-Release.ps1)은 [Verify-ReleaseConsistency.ps1](../scripts/build/Verify-ReleaseConsistency.ps1)을 실행해 BOM, ASCII 범위, PowerShell AST 구문 및 버전 일치를 로컬과 [릴리스 CI](../.github/workflows/release.yml)에서 검사합니다.
- **외부 URL 계약 유지**: `install.ps1`, `uninstall.ps1`, `examples/`는 외부 배포 URL이 직접 참조하므로 루트 위치를 유지하십시오.

---

## 3. 기능 추가·변경 시 문서 및 Office 예제 파일(Playbook) 필수 동기화 규칙

기능(Excel 수식, 리본/우클릭 메뉴, Ketcher 2D / Mol\* 3D 옵션, Style Presets, Molecule Info 복사 서식 등)을 추가하거나 변경할 때는 **코드만 수정하고 끝내지 말고, 웹 문서와 3종 공식 오피스 예제 파일(Playbook)을 반드시 함께 동기화**하십시오.

### 필수 동기화 대상
1. **웹 문서 (영문·한국어 쌍)**: `website/` 및 `website/ko/` 하위 해당 가이드 페이지, `README.md`
2. **자체 완결형(Self-Contained) Office Playbook 3종** *(웹 문서를 별도로 열지 않아도 파일 단독으로 핵심 기능과 실전 활용 사례를 학습·실습할 수 있어야 함)*:
   - **Excel (10개 탭)**: `examples/func_SMILES2IMG_Excel_Playbook.xlsx` ← [Generate-Excel-Playbook.ps1](../scripts/playbooks/Generate-Excel-Playbook.ps1)
   - **Word (6페이지 실습 원고)**: `examples/func_SMILES2IMG_Word_Playbook.docx` ← [Generate-Word-Playbook.ps1](../scripts/playbooks/Generate-Word-Playbook.ps1)
   - **PowerPoint (8슬라이드 실습 덱)**: `examples/func_SMILES2IMG_PowerPoint_Playbook.pptx` ← [Generate-PowerPoint-Playbook.ps1](../scripts/playbooks/Generate-PowerPoint-Playbook.ps1)
   - 위 3개 파일은 `examples/`만 Git에서 단일 원본(SSOT)으로 추적하며, `website/public/examples/`에는 [sync-playbooks.js](../website/scripts/sync-playbooks.js)(또는 `npm --prefix website run dev/build`)가 빌드 시 자동 동기화합니다.

### 재생성 및 검증 커맨드
```powershell
# Excel · Word · PowerPoint 3종 공식 Playbook 일괄 재생성, 수식 0오류/메타데이터 검증 및 website/public/examples/ 동기화
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/playbooks/Generate-All-Playbooks.ps1
```

### 검증 기준
- **Excel Playbook**: 전체 10개 시트 셀 전수 검사 기준 수식 오류(`#REF!`, `#NAME?`, `#VALUE!`, `#N/A`, `#DIV/0!`) **0건**, `.FLOAT` 도형 및 임베드 PNG 포함.
- **Word / PowerPoint Playbook**: 실제 COM 애드인으로 삽입된 `SMILES:` / `KET:` / `MOLSTAR:` 메타데이터(`AlternativeText`, `Shape.Tags`, `CustomXMLParts`)가 포함되어 더블클릭 편집과 `Style Presets`가 즉시 동작해야 함.
