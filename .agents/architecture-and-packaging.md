# Shared Architecture, Installer Encoding & Playbook Sync Rules

이 문서는 공통 코드 구조 원칙, PowerShell 5.1 설치 스크립트 인코딩 규칙, 그리고 기능 변경 시 웹 문서·Office Playbook 동기화 절차를 정의합니다.

---

## 1. 아키텍처 공통화 원칙

- **WebView2 폼**: `KetcherForm`과 `MolstarForm`의 DPI 창 크기 조정, WebView2 초기화/락 폴백, 뷰포트 PNG 캡처, JS 이스케이프는 [EmbeddedAssetExtractor.cs](../office-addin/src/Smiles2Img.Core/Editors/EmbeddedAssetExtractor.cs)의 `WebView2HostHelper`를 사용합니다.
- **크로스 호스트 액션 / 세션**: Excel, Word, PowerPoint의 클립보드·SVG·CDXML·물성 복사·Mol\* 메타데이터 영속화는 `MoleculeActionHelper` 및 `MolstarSessionManager.BuildAndPersistMetadata`를 공통 호출합니다.
- **Word / PowerPoint 구조 관리자**: 2D 로직(`.cs`)과 3D Mol\* 로직(`.Molstar.cs`)을 `partial class`로 분리해 유지합니다.

---

## 2. 설치/제거 스크립트 (`install.ps1`, `uninstall.ps1`) 인코딩 규칙

- 원클릭 실행(`irm ... | iex`)은 Windows PowerShell 5.1 환경에서 UTF-8 BOM(`EF BB BF`)이나 UTF-8 비-ASCII 문자가 섞이면 파싱 오류를 일으킵니다.
- `.editorconfig` 및 `.vscode/settings.json`으로 UTF-8 무-BOM·CRLF를 강제하고, `install.ps1` / `uninstall.ps1`의 한글 출력 및 설명 문자열은 순수 7-bit ASCII(`$([char]0xXXXX)`)로만 작성하십시오.
- [Package-Release.ps1](../scripts/build/Package-Release.ps1)은 패키징 전 BOM 헤더 3바이트를 자동 제거하며, [release.yml](../.github/workflows/release.yml)의 `Verify Installer Scripts (Encoding & Syntax)` 단계가 BOM 유무·비-ASCII 문자·PowerShell AST 구문을 CI에서 검증합니다.
- **외부 URL 계약 유지**: `install.ps1`, `uninstall.ps1`, `examples/`는 외부 배포 URL이 직접 참조하므로 루트 위치를 유지하십시오.

---

## 3. 기능 추가·변경 시 문서 및 Office 예제 파일(Playbook) 필수 동기화 규칙

기능(Excel 수식, 리본/우클릭 메뉴, Ketcher 2D / Mol\* 3D 옵션, Batch Style 프리셋, Molecule Info 복사 서식 등)을 추가하거나 변경할 때는 **코드만 수정하고 끝내지 말고, 웹 문서와 3종 공식 오피스 예제 파일(Playbook)을 반드시 함께 동기화**하십시오.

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
- **Word / PowerPoint Playbook**: 실제 COM 애드인으로 삽입된 `SMILES:` / `KET:` / `MOLSTAR:` 메타데이터(`AlternativeText`, `Shape.Tags`, `CustomXMLParts`)가 포함되어 더블클릭 편집과 `Batch Style`이 즉시 동작해야 함.
