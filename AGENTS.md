# AGENTS.md — func_SMILES2IMG Developer & Agent Guidelines

이 문서는 **func_SMILES2IMG** (Excel, Word, PowerPoint) 저장소의 핵심 불변 규칙과 작업별 상세 가이드 진입점을 정의합니다.

---

## 0. 공식 제품명 단일 통일 규칙 (Mandatory Product Naming Rule)

- Excel, Word, PowerPoint 전 제품을 통틀어 공식 명칭은 **`func_SMILES2IMG`** 하나로 통일합니다.
- **절대 혼용 금지 명칭**: `SMILES for Office`, `SMILES for Microsoft Office Suite`, `SMILES for Excel`, `SMILES for Word`, `SMILES for PowerPoint`, `About SMILES`.
- **적용 범위**:
  1. **제품 UI 및 코드 (`office-addin/`)**: 리본 메뉴(`About func_SMILES2IMG`), `AboutDialog`, 메시지 박스 타이틀(`func_SMILES2IMG`), COM Add-in `FriendlyName`(`func_SMILES2IMG`).
  2. **문서 사이트 (`website/`, `README.md`, `office-addin/THIRD_PARTY_NOTICES.md`)**: 타이틀, 본문, 이미지 `alt`, 메타데이터 전체.
  3. **릴리스 및 아티팩트 (`.github/workflows/release.yml`, `scripts/build/Package-Release.ps1`)**: `install.ps1`, `uninstall.ps1`, `func_SMILES2IMG-x64.zip`, `func_SMILES2IMG-x86.zip`, 릴리스 헤더 `func_SMILES2IMG vX.Y.Z`.

---

## 1. 핵심 불변 규칙 (Always-On Invariants)

1. **`imageMso` 임의 추측 금지**: 리본/우클릭 XML은 반드시 `RibbonXmlBuilder.cs`에서 공통 관리하고 `VerifiedValidOfficeImageMsos`에 검증된 ID만 사용합니다. 변경 후 `Smiles2Img.Tests` 실행 필수.
2. **설치 스크립트 인코딩 & URL 계약**: `install.ps1`, `uninstall.ps1`, `examples/`는 외부 raw URL 호환성을 위해 루트 위치를 유지합니다. `install.ps1` / `uninstall.ps1`은 Windows PowerShell 5.1(`irm ... | iex`) 호환을 위해 **UTF-8 무-BOM + 순수 7-bit ASCII(`$([char]0xXXXX)`)**만 사용합니다.
3. **코드 · 문서 · Playbook 동시 동기화**: 사용자 기능(수식, 리본/우클릭 메뉴, Ketcher/Mol\*, Style Presets 등) 변경 시 `website/`(EN/KO)와 `examples/` 3종 Playbook을 함께 갱신합니다.
4. **3:2 미디어 규격 & 시각 검증 게이트**: 라이브 동영상·스크린샷·Playbook 프리뷰 촬영 시 항상 `1230 × 820` DIPs (3:2) 논리 창 크기를 사용하고, 촬영 후 대표 WebP를 직접 열어 프레이밍·계정 마스킹을 확인합니다.
5. **Excel UDF 1함수-1파일 구조 유지**: 모든 Excel 수식(UDF)은 `office-addin/Smiles2Img.Excel/Formulas/Functions/` 아래 **목적별 4폴더(`Rendering/`, `Properties/`, `Conversions/`, `Search/`) + 함수명과 동일한 개별 파일(`{UDF명}.cs`, `partial class Functions` / `FloatFunctions`)** 및 공통 모듈(`_Common/`) 구조를 유지합니다. 단일 `Functions.cs`로 재병합하지 않으며, 신규 수식 추가 시에도 반드시 해당 목적 폴더에 1함수 1파일로 추가합니다.

---

## 2. 저장소 구조 & 필수 검증 커맨드

- `office-addin/` — `.sln`, `Directory.Build.props`, `Smiles2Img.*` (`Core`, `Excel`, `Word`, `PowerPoint`, `Tests`), `native/rdkit-bridge/`, `dist/`(빌드 산출물), `output/`(테스트 산출물)
- `website/` — VitePress 문서 사이트, `scripts/` (`sync-playbooks.js`, `audit-docs-links.js`, `audit-docs-media.js`), `public/`
- `examples/` — 3종 공식 Playbook 단일 원본(SSOT); `scripts/` — `build/`, `playbooks/`, `media/` 자동화

```powershell
# 애드인 빌드·패키징 (x86 & x64 -> office-addin/dist/)
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/build/Package-Release.ps1

# 테스트 실행 (51개 단위·엄격·WebView2/WinForms 스위트 / --full은 실 Office COM/XLL 포함 52개)
dotnet run --project office-addin/Smiles2Img.Tests -c Release
dotnet run --project office-addin/Smiles2Img.Tests -c Release -- --full

# 문서 동기화 · 링크/미디어 감사 · VitePress 빌드
node website/scripts/sync-playbooks.js
node website/scripts/audit-docs-links.js
node website/scripts/audit-docs-media.js
npm.cmd --prefix website run build
```

---

## 3. 작업별 필수 참조 문서 (`.agents/`)

해당 영역을 수정할 때는 작업 전 아래 상세 문서를 **반드시 읽고** 규격을 따르십시오:

| 작업 영역 | 참조 문서 |
| :--- | :--- |
| 리본/컨텍스트 메뉴 XML, `imageMso` 31종 카탈로그, Style Presets 아이콘, `MoleculeInfoDialog` GDI+ 벡터 아이콘 | [`.agents/ribbon-and-icons.md`](.agents/ribbon-and-icons.md) |
| Excel UDF 1함수-1파일 구조, WebView2/크로스호스트 공통 아키텍처, `install.ps1` 인코딩, 3종 Playbook 검증 기준 | [`.agents/architecture-and-packaging.md`](.agents/architecture-and-packaging.md) |
| 라이브 문서 동영상·스크린샷·Playbook 프리뷰 촬영(3:2 DPI 스케일, 앱별 Zoom, 마스킹, 시각 검증 게이트) | [`.agents/media-capture-3x2.md`](.agents/media-capture-3x2.md) |
| 버전 업, 프리뷰/정식 릴리스 동시 수정 10개 체크리스트 및 태그 배포 절차 | [`.agents/release-checklist.md`](.agents/release-checklist.md) |
| *(참고)* 장기 아키텍처 구상 및 보류 과제 메모 | [`FAR-FUTURE.md`](FAR-FUTURE.md) |
