# 3:2 Live Media Capture Scale, Framing & Visual Verification Spec

문서 사이트와 README용 모든 라이브 동영상·스크린샷·Playbook 프리뷰([Capture-LiveDocsMedia.ps1](../scripts/media/Capture-LiveDocsMedia.ps1), [Capture-InteractiveMenus.ps1](../scripts/media/Capture-InteractiveMenus.ps1), [Generate-Playbook-Previews.ps1](../scripts/playbooks/Generate-Playbook-Previews.ps1), [Capture-InstallWalkthrough.ps1](../scripts/media/Capture-InstallWalkthrough.ps1))는 **3:2 종횡비(`1230 × 820` DIPs)의 일관된 논리 뷰포트(Logical DIPs)**로 촬영하여, 상단 리본 UI가 과도하게 비대해지지 않으면서 하단 본문(엑셀 구조식 행, 워드 표·본문, 파워포인트 슬라이드 캔버스)이 충분히 노출되어야 합니다.

---

## 1. UI만 거대해지거나 깨알같이 작아지는 원인 (Root Cause)

1. **Per-Monitor-V2 DPI Awareness와 물리 픽셀 하드코딩 문제**:
   - [LiveCaptureEngine.cs](../scripts/media/LiveCaptureEngine.cs)의 `InitDpi()`와 [Capture-InteractiveMenus.ps1](../scripts/media/Capture-InteractiveMenus.ps1)은 `SetProcessDpiAwarenessContext(-4)`를 활성화하므로 Win32 `SetWindowPos`에 **물리 픽셀(Physical px)**이 전달됩니다.
   - `1920×1080` 물리 픽셀을 하드코딩한 채 **225% DPI(216 DPI)** 환경에서 캡처하면 논리 창이 `853×480 DIPs`로 쪼그라들어 리본 그룹(`Structure Tools`, `About`)이 접히고 본문이 잘립니다. 반대로 `2768×1556` 물리 픽셀을 **100% DPI(96 DPI)** 환경에서 캡처하면 논리 창이 2.25배 커져 깨알 그리드가 됩니다.
2. **16:9 종횡비의 세로 본문 부족 문제**:
   - Office 앱의 상단 고정 UI(제목 표시줄 + 리본 + 수식 입력줄 + 하단 상태 표시줄)는 세로 높이가 약 `220~250 DIPs`로 고정되어 있습니다.
   - `16:9`(`1230×692 DIPs`)에서는 상하단 고정 UI를 제외한 본문 세로 높이가 부족해 표 헤더만 보이고 구조식 데이터 행이 잘리기 쉽습니다. 가로 폭(`1230 DIPs`)을 유지한 채 세로 높이를 **`3:2`(`1230×820 DIPs`, `+128 DIPs`)**로 늘리면 늘어나는 세로 공간이 100% 본문 영역에 할당됩니다.

---

## 2. 필수 표준 논리 창 크기 (3:2 Baseline Standard: `1230 × 820` DIPs)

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

---

## 3. 호스트 애플리케이션별 필수 Zoom 및 UI 스케일 규격 (`1230 × 820` DIPs 기준)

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

---

## 4. 녹화 후 필수 시각 검증 게이트 (Post-Capture Visual Verification)

라이브 미디어 또는 Playbook 프리뷰를 재촬영한 뒤에는 **반드시 아래 대표 이미지를 직접 열어 눈으로 3:2 프레이밍과 본문 노출을 확인**한 뒤 완료 처리하십시오:

- `website/public/media/excel-overview/shot.webp` & `website/public/hero-demo-poster.webp`: **3:2 비율(`1920×1280` / `1280×854`), 10~14열(`A–L`), `1–18행` 본문 및 `SMILES` 리본 전체 버튼 노출** 여부
- `website/public/examples/previews/excel-01.webp`, `word-01.webp`, `ppt-01.webp`: **3:2 비율(`1380×920`), 리본 미접힘 및 본문 구조식·표·슬라이드(`~73%` 줌)가 시원하게 보이는지** 확인
- `website/public/media/word-overview/shot.webp`: 원고 페이지 폭이 전체 창 폭의 **50% 이상**이며 3:2 세로 공간에 본문과 요약 표가 함께 노출되는지 여부
- `website/public/media/powerpoint-overview/shot.webp`: 3:2 창에서 리본과 슬라이드 비율 균형 여부
- 우측 상단 제목 표시줄 마스킹: 계정 배지/`plan`/초록 아이콘 노출 0건 & 리본 탭 행 무침범 확인
- 문서 무결성 검증: `node website/scripts/sync-playbooks.js`, `node website/scripts/audit-docs-links.js`, `node website/scripts/audit-docs-media.js`, `npm.cmd --prefix website run build` 모두 오류 0건
