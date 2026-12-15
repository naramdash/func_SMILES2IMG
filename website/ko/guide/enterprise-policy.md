# 기업 오프라인 잠금 (환경 변수 & GPO)

IT 관리자는 Excel, Word, PowerPoint 전체에서 `func_SMILES2IMG`의 **`Online Lookup`을 영구적으로 `OFF` 잠금**할 수 있습니다. 잠금이 활성화되면 일반 사용자는 리본 버튼, `About func_SMILES2IMG` ➔ `Network & Privacy` 탭, 또는 `Online Lookup: ON`이 저장된 파일을 여는 방법으로도 외부 조회를 다시 켤 수 없습니다.

이 페이지는 잠금 설정 위치와 배포 방법을 안내합니다. 일반 사용자가 Office 안에서 잠금을 해제할 수 없도록 **앱 내부 스위치는 물론 `install.ps1` 옵션도 의도적으로 제공하지 않으며**, Windows 환경 변수와 정책 레지스트리에서만 잠금 상태를 읽습니다.

## 잠금 시 차단 범위

| 차단 항목 (외부 네트워크) | 계속 사용 가능 (100% 로컬 실행) |
| :--- | :--- |
| PubChem 이름 / CAS 조회 (`=NAME2SMILES`, `=SMILES2NAME`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, `Molecule Info` ➔ `[Lookup Name & CAS on PubChem]`) | RDKit 물성 계산, SMARTS 검색, InChI/InChIKey 변환 |
| RCSB PDB / PDBe / AlphaFold에서의 Mol\* 원격 다운로드 | Indigo 2D 렌더링, Ketcher 2D 편집, Style Presets, 벡터 SVG · CDXML · KET 복사 |
| GitHub 업데이트 확인 (`About` ➔ `[Check for Updates]`) | 내장 115종 화합물 사전 & 30일 로컬 캐시 |
| | 내 PC의 로컬 Mol\* `.pdb` / `.cif` / `.sdf` 파일 열기 |

기업 잠금은 `.xlsx` / `.docx` / `.pptx` 문서 내부 `CustomXMLParts`에 저장된 **파일별 `Online Lookup: ON` 설정보다 항상 최우선**하며, Ketcher와 Mol\* 내부의 Chromium WebView2 `403` 방화벽도 외부 요청을 계속 차단합니다.

## 잠금 소스 및 우선순위

`func_SMILES2IMG`는 아래 순서로 잠금 여부를 확인하며, **하나라도 설정되어 있으면 즉시 잠금 상태가 됩니다.**

| 순서 | 설정 소스 | 잠금 활성화 값 | 사용자에게 표시되는 사유 |
| :--- | :--- | :--- | :--- |
| 1 | 환경 변수 `SMILES2IMG_OFFLINE` | `1`, `true`, `yes`, `on` (대소문자 무관) | `Environment variable SMILES2IMG_OFFLINE=1` |
| 2 | `HKLM\SOFTWARE\Policies\func_SMILES2IMG` ➔ `OfflineOnly` | `REG_DWORD` / `REG_QWORD` 0 이외 값, 또는 `REG_SZ` `1`/`true`/`yes`/`on` | `Administrator Policy (HKLM GPO)` |
| 3 | `HKCU\SOFTWARE\Policies\func_SMILES2IMG` ➔ `OfflineOnly` | 위와 동일 | `Administrator Policy (HKCU GPO)` |

::: tip 어떤 방식을 선택할까요?
* **조직 전체 강제 적용:** 도메인 GPO 또는 Intune으로 **HKLM**에 배포하세요(방법 3·4). 일반 사용자 계정은 `HKLM\SOFTWARE\Policies`를 수정할 수 없습니다.
* **특정 사용자 대상:** GPO의 *사용자 구성(User Configuration)*으로 **HKCU**에 배포하세요.
* **개인 PC / 빠른 테스트:** 환경 변수(방법 1)를 사용하세요. 사용자 환경 변수는 본인이 지울 수 있으므로 변조 방지용은 아닙니다.
:::

::: info 32비트 및 64비트 Office 공통 적용
`HKLM\SOFTWARE\Policies`는 WOW64 공유 레지스트리 키이므로 하나의 값으로 `func_SMILES2IMG-x64`와 `func_SMILES2IMG-x86` 모두에 적용됩니다. `WOW6432Node` 아래에 별도로 추가할 필요가 없습니다.
:::

## 방법 1: 환경 변수 설정

**Windows 설정 UI 사용**
1. **시작(Start)** ➔ **"시스템 환경 변수 편집"** 검색 ➔ **환경 변수(N)...** 클릭
2. **사용자 변수**(현재 계정만) 또는 **시스템 변수**(PC 전체, 관리자 권한 필요)에서 **새로 만들기...** 클릭
3. 변수 이름: `SMILES2IMG_OFFLINE`, 변수 값: `1` 입력 후 **확인**

**PowerShell 사용**
```powershell
# 현재 사용자만 적용
[Environment]::SetEnvironmentVariable("SMILES2IMG_OFFLINE", "1", "User")

# 이 PC의 모든 사용자에게 적용 (관리자 권한 PowerShell)
[Environment]::SetEnvironmentVariable("SMILES2IMG_OFFLINE", "1", "Machine")
```

## 방법 2: 단일 PC 레지스트리 설정

**관리자 권한 PowerShell**에서 실행:
```powershell
New-Item -Path "HKLM:\SOFTWARE\Policies\func_SMILES2IMG" -Force | Out-Null
New-ItemProperty -Path "HKLM:\SOFTWARE\Policies\func_SMILES2IMG" `
  -Name "OfflineOnly" -PropertyType DWord -Value 1 -Force | Out-Null
```

또는 관리자 명령 프롬프트(CMD)에서 실행:
```bat
reg add "HKLM\SOFTWARE\Policies\func_SMILES2IMG" /v OfflineOnly /t REG_DWORD /d 1 /f
```

## 방법 3: 도메인 그룹 정책 (GPO)

`func_SMILES2IMG`는 별도의 ADMX 템플릿을 요구하지 않으며, **그룹 정책 기본 설정(Group Policy Preferences) 레지스트리 항목**으로 바로 배포할 수 있습니다:

1. **그룹 정책 관리**(`gpmc.msc`)를 열고 대상 GPO 우클릭 ➔ **편집**.
2. **컴퓨터 구성** ➔ **기본 설정** ➔ **Windows 설정** ➔ **레지스트리**로 이동합니다.
   *(특정 사용자만 적용하려면 **사용자 구성** ➔ … ➔ **레지스트리**에서 하이브를 `HKEY_CURRENT_USER`로 선택하세요.)*
3. 우클릭 ➔ **새로 만들기** ➔ **레지스트리 항목**에서 아래 값을 입력합니다:

   | 항목 | 값 |
   | :--- | :--- |
   | 작업 (Action) | `업데이트 (Update)` |
   | 하이브 (Hive) | `HKEY_LOCAL_MACHINE` |
   | 키 경로 (Key Path) | `SOFTWARE\Policies\func_SMILES2IMG` |
   | 값 이름 (Value name) | `OfflineOnly` |
   | 값 종류 (Value type) | `REG_DWORD` |
   | 값 데이터 (Value data) | `1` |

4. GPO를 대상 OU에 연결한 뒤 클라이언트 PC에서 `gpupdate /force`를 실행하거나 다음 정책 갱신을 기다립니다.

## 방법 4: Microsoft Intune

Intune **PowerShell 스크립트**(시스템 컨텍스트, 64비트 PowerShell)로 동일한 레지스트리 값을 배포합니다:
```powershell
$key = "HKLM:\SOFTWARE\Policies\func_SMILES2IMG"
New-Item -Path $key -Force | Out-Null
New-ItemProperty -Path $key -Name "OfflineOnly" -PropertyType DWord -Value 1 -Force | Out-Null
```

## 변경 사항 적용

::: warning 정책 변경 후 Office 완전 재시작 필요
Office는 프로세스 시작 시에만 환경 변수를 읽으며, 리본 컨트롤 상태도 추가 기능이 다시 로드될 때 갱신됩니다. **열려 있는 모든 Excel, Word, PowerPoint 창을 완전히 닫고**(작업 관리자에서 잔류 `EXCEL.EXE` / `WINWORD.EXE` / `POWERPNT.EXE`가 없는지 확인) 다시 실행하세요. 환경 변수가 즉시 반영되지 않으면 Windows에서 로그아웃 후 다시 로그인하세요.
:::

## 잠금 동작 확인

Office를 다시 실행했을 때 아래 항목이 확인되면 잠금이 정상 적용된 것입니다:
* 리본 **`[SMILES]` ➔ `Network`** 그룹에 **`Online Lookup (Locked)`**이 표시되고 토글이 비활성화(회색)되며, 툴팁에 `Online Lookup Disabled (Administrator Policy)`가 표시됩니다.
* **`About func_SMILES2IMG` ➔ `Network & Privacy`** 상단에 **`Locked Offline by …`** 배너가 표시되고 모든 외부 서비스 체크박스가 비활성화됩니다.
* Excel에서 미등록 화합물명을 입력하면 `#N/A`를 반환하며 **`func_SMILES2IMG | Offline Policy Active`** 토스트(`Blocked by …`)와 `Diagnostics Log` 기록이 남습니다.

<FeatureMedia id="common-about-dialog" />

PowerShell에서도 현재 설정값을 확인할 수 있습니다:
```powershell
[Environment]::GetEnvironmentVariable("SMILES2IMG_OFFLINE", "User")
[Environment]::GetEnvironmentVariable("SMILES2IMG_OFFLINE", "Machine")
Get-ItemProperty "HKLM:\SOFTWARE\Policies\func_SMILES2IMG" -ErrorAction SilentlyContinue
Get-ItemProperty "HKCU:\SOFTWARE\Policies\func_SMILES2IMG" -ErrorAction SilentlyContinue
```

## 잠금 해제

설정된 **모든 잠금 소스**를 제거한 뒤 Office를 재시작하세요:
```powershell
# 환경 변수 제거 (시스템 변수는 관리자 PowerShell에서 "Machine" 지정)
[Environment]::SetEnvironmentVariable("SMILES2IMG_OFFLINE", $null, "User")
[Environment]::SetEnvironmentVariable("SMILES2IMG_OFFLINE", $null, "Machine")

# 레지스트리 제거 (관리자 PowerShell)
Remove-ItemProperty -Path "HKLM:\SOFTWARE\Policies\func_SMILES2IMG" -Name "OfflineOnly" -ErrorAction SilentlyContinue
```
`OfflineOnly` 값을 `0`으로 변경해도 잠금이 해제됩니다. GPO나 Intune으로 배포된 경우 해당 정책에서도 항목을 제거하거나 비활성화해야 다음 정책 갱신 시 되돌아가지 않습니다.

잠금을 해제하면 각 파일은 자신의 `CustomXMLParts`에 저장된 `Online Lookup` 상태로 복원되며, 별도 설정이 없는 파일은 기본 `OFF` 상태를 유지합니다.

## 관련 페이지

- [**로컬 우선 보안 & 기본 오프라인 모드**](/ko/guide/#privacy) — 정책 잠금 없이 파일별 `Online Lookup`이 동작하는 방식
- [**오프라인 PDB 파일 열기**](/ko/editor/troubleshooting/offline-pdb) — 원격 다운로드 차단 시 로컬 `.pdb` / `.cif` 파일 열기
- [**자주 묻는 질문 (FAQ)**](/ko/guide/faq) — 네트워크 보안, 파일 단위 저장 및 업데이트 안내
