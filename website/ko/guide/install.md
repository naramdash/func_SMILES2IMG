# 설치

**관리자 권한 없이** Microsoft Excel, Word, PowerPoint 전체에 `func_SMILES2IMG`를 설치합니다.

## 1. PowerShell 자동 설치

1. 실행 중인 **Excel**, **Word**, **PowerPoint** 창을 모두 닫습니다.
2. 아래 명령어 상자 오른쪽의 청록색 **복사** 버튼을 클릭합니다 *(직접 입력할 필요 없음)*:

<QuickInstallBox inline />

<span id="preview-install"></span>

::: tip 프리뷰 릴리스 (`v2.0.0-preview.5`)
**Copy SMILES** 화살표에서 ChemDraw CDXML과 Ketcher KET 등 구조 데이터를 복사합니다. **Copy PNG**는 투명 PNG를, 화살표는 벡터 SVG를 복사합니다. **Molecule Info**는 버튼을 누르면 바로 열립니다.
네이티브 Clang 빌드 **RDKit `2026.09.3`** 물성·SMARTS·InChI 계산 엔진(엄격한 22종 Excel 함수), **Copy SMILES** 및 **Copy PNG** 분할 버튼과 CDXML 붙여넣기, 파일 단위 기본 오프라인 보안(`Online Lookup: OFF`, `CustomXMLParts` 저장 + `func_SMILES2IMG` 열기 토스트 알림), 오프라인 ZIP 설치 개선이 반영된 최신 프리뷰를 바로 설치하려면 아래 명령어를 실행하세요:
```powershell
$v='v2.0.0-preview.5'; irm https://raw.githubusercontent.com/naramdash/func_SMILES2IMG/v2.0.0-preview.5/install.ps1 | iex
```
:::

3. 작업표시줄의 **Windows 시작 버튼(`⊞`)을 마우스 우클릭**한 뒤, **`터미널(Terminal)`** *(Windows 11)* 또는 **`Windows PowerShell`** *(Windows 10 — 일반 모드, **관리자 권한 불필요**)*을 클릭합니다.
4. 열린 PowerShell 창 **안쪽을 마우스로 우클릭**하면 복사한 명령어가 자동으로 붙여넣어집니다.
5. <kbd>Enter</kbd>를 누르고 **`[SUCCESS]`** 메시지가 나오면 설치가 완료됩니다.

<FeatureMedia id="common-install-walkthrough" />

## 2. 오피스 재시작 & `[SMILES]` 리본 탭 확인

1. 열려 있던 Excel, Word, PowerPoint를 **모두 닫고 다시 실행**합니다(추가 기능은 오피스 시작 시 로드됩니다).
2. 상단 리본에 **`[SMILES]`** 탭이 나타났는지 확인합니다.
3. 언제든 **`[About func_SMILES2IMG]`** 버튼을 클릭해 설치된 버전, 서드파티 라이선스 고지, 업데이트 여부를 확인할 수 있습니다.

<FeatureMedia id="common-about-dialog" />

## 3. 사내 보안망(오프라인) 수동 ZIP 설치 {#offline-zip}

사내 방화벽 등으로 PowerShell 온라인 다운로드가 제한된 경우 수동으로 설치할 수 있습니다:

1. [GitHub Releases](https://github.com/naramdash/func_SMILES2IMG/releases/latest)에서 `func_SMILES2IMG-x64.zip` (32비트 오피스는 `x86`)을 내려받습니다.
2. `.zip` 파일 우클릭 ➔ **속성** ➔ 하단 **[차단 해제]** 체크 ➔ **[확인]** 클릭.
3. 압축을 푼 폴더에서 PowerShell을 열고 아래 명령어를 실행합니다:
   ```powershell
   powershell -ExecutionPolicy Bypass -File install.ps1
   ```

## 4. 설치 시 보안 경고 해결

::: details 🛡️ Windows 11 스마트 앱 컨트롤(SAC) 차단 또는 설치 후 `#NAME?` 오류
Windows 11의 **스마트 앱 컨트롤**이 강제 켜짐 상태면 서명되지 않은 오픈소스 `.xll` 추가 기능 실행을 차단할 수 있습니다. 이를 꺼도 **Microsoft Defender 백신(실시간 바이러스 감시)은 그대로 유지**됩니다.
1. Windows **설정** (<kbd>Win</kbd> + <kbd>I</kbd>) ➔ **개인 정보 및 보안** ➔ **Windows 보안**
2. **앱 및 브라우저 컨트롤** ➔ **스마트 앱 컨트롤 설정**
3. **꺼짐(Off)** 상태로 변경한 뒤 오피스를 다시 시작합니다.
:::

::: details 🔓 수동 다운로드한 `.xll` 파일이 엑셀에서 차단될 때
`.xll` 파일 우클릭 ➔ **속성** ➔ 하단 **[차단 해제]**(Unblock) 체크 후 **[확인]** 버튼을 누르거나, 차단 해제를 자동으로 처리하는 상단 PowerShell 1줄 설치 명령어를 실행하세요.
:::

## 5. 업데이트 및 깔끔한 제거

* **최신 버전으로 업데이트:** 리본 **`[SMILES]` ➔ `[Online Lookup]`**을 `ON`으로 켠 뒤 **`[About func_SMILES2IMG]` ➔ `[Check for Updates]`** 버튼을 누르거나, 상단 설치 명령어를 다시 실행하세요.
* **완전 제거 (파일 및 레지스트리 항목 모두 정리):**
  ```powershell
  irm https://raw.githubusercontent.com/naramdash/func_SMILES2IMG/main/uninstall.ps1 | iex
  ```

## 다음 단계

- [**시작하기: 첫 분자 그리기**](/ko/guide/getting-started) — Excel 첫 수식 입력, Word 인라인 삽입, PowerPoint 3D 슬라이드를 순서대로 따라 해보세요.
- [**자주 묻는 질문 (FAQ)**](/ko/guide/faq) — #NAME? · #VALUE! 해결, 구형 Excel(.FLOAT), 문서 공유, SVG 내보내기 안내
