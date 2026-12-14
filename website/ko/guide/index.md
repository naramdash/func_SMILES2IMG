# 소개

`func_SMILES2IMG`는 **Microsoft Excel, Word, PowerPoint** 안에서 편집 가능한 2D 화학 구조식, 분자 물성 계산, 3D 단백질 모델을 바로 다루는 무료·오픈소스(MIT) 추가 기능입니다.

외부 드로잉 툴에서 정적 이미지를 매번 캡처해 붙여넣는 대신, Excel에서는 수식 한 줄로 수백 행의 구조식과 물성을 자동 생성하고 Word·PowerPoint에서는 더블클릭으로 구조식을 제자리에서 수정할 수 있습니다. 핵심 렌더링과 계산은 모두 **내 PC에서 로컬로 실행**됩니다.

## Microsoft Office 앱별 활용

| Office 앱 | 주요 활용 | 가이드 |
| :--- | :--- | :--- |
| <AppBadge app="excel" /> | SMILES 및 이름·CAS·InChI 브리지 변환을 셀 안 2D 구조식(`=SMILES2IMG`)으로 자동 렌더링하고, 22개 물성·3D·변환·SAR 함수 계산을 한 번에 처리합니다. | <span class="s2i-nowrap">[개요 보기 →](/ko/excel/)</span> |
| <AppBadge app="word" /> | 논문 본문과 화합물 SAR 표에 인라인 구조식을 배치하고, `Molecule Info`로 물성을 정확히 복사하며, ACS 학술지 흑백 일괄 변환과 벡터 SVG · CDXML · KET 복사를 지원합니다. | <span class="s2i-nowrap">[개요 보기 →](/ko/word/)</span> |
| <AppBadge app="powerpoint" /> | 슬라이드 텍스트 상자를 투명 다크 모드 구조식으로 변환하고, 발표 중 360° 회전하는 3D 단백질(`.glb`) 삽입과 덱 전체 `Style Presets` 전환을 지원합니다. | <span class="s2i-nowrap">[개요 보기 →](/ko/powerpoint/)</span> |

세 앱 모두 오프라인 **[Ketcher 2D](/ko/editor/)** 편집기와 **[Mol\* 3D](/ko/editor/molstar)** 단백질 뷰어가 내장되어 있어, 삽입된 구조식이나 반응식을 더블클릭하면 레이아웃을 깨뜨리지 않고 즉시 수정할 수 있습니다.

![Microsoft Excel에서 실행 중인 func_SMILES2IMG](/images/excel-showcase.png)

![Microsoft Word에서 실행 중인 func_SMILES2IMG](/images/word-showcase.png)

![Microsoft PowerPoint에서 실행 중인 func_SMILES2IMG](/images/powerpoint-showcase.png)

## 기존 도구와 비교

| 비교 항목 | **func_SMILES2IMG** | **ChemDraw / JChem for Office** | **Chem4Word** |
| :--- | :--- | :--- | :--- |
| **라이선스 및 비용** | **무료 · 오픈소스 (MIT)** | 유료 상용 구독 라이선스 필요 | 무료 오픈소스 |
| **지원 오피스 앱** | **Excel + Word + PowerPoint 통합** | Excel + Word + PowerPoint | Word 전용 |
| **엑셀 구조식 방식** | **네이티브 인셀 이미지(`=SMILES2IMG`)** 및 `.FLOAT` 도형 (별도 시트 변환 불필요) | 전용 시트 변환(Convert Worksheet) 또는 전용 객체 필요 | 미지원 |
| **3D 단백질 뷰어** | **Mol\* 내장 (360° 회전 `.glb` 모델 & 2D 캡처)** | 별도 3D 프로그램 필요 | 미지원 |
| **설치 권한** | **관리자 권한 불필요** (유저 영역 설치) | 관리자(Admin) 설치 및 라이선스 인증 필요 | 설치 마법사 실행 |

## 로컬 우선(Local-First) 기본 오프라인 보안 & 문서 공유 {#privacy}

### 기본 오프라인 보호(`Online Lookup: OFF`) 및 실시간 토글 제어
핵심 물성·3D·SAR·InChI 계산(**네이티브 Clang RDKit `2026.09.3`**), 2D 구조식 렌더링(**EPAM Indigo `1.49.0`**), 2D 스케처(**EPAM Ketcher**), 3D 뷰어 런타임(**Mol\***), 내장 115종 화합물 사전, Style Presets, SVG/CDXML/KET 복사는 **100% 내 PC에서 로컬로 실행**됩니다.

비공개 신약 후보물질 및 지식재산(IP) 보호를 위해 Excel·Word·PowerPoint의 모든 새 파일 및 미설정 파일은 **`[Online Lookup]` 기본값이 `OFF`(오프라인 모드)**로 동작합니다:
* **백그라운드 외부 전송 0건:** 활성 파일의 `Online Lookup`이 `OFF`인 동안에는 모든 외부 네트워크 요청이 차단되며, Mol\*·Ketcher 내부에도 실시간 Chromium WebView2 `403` 방화벽이 작동합니다.
* **명시적 Opt-In (`Molecule Info`):** **`Molecule Info`** 창을 열 때는 SMILES를 외부로 자동 전송하지 않고 `< 100 ms` 내에 로컬 물성·내장 사전·30일 로컬 캐시 이름만 즉시 표시합니다. 미등록 물질의 이름 조회는 해당 파일의 `Online Lookup`이 `ON`일 때 창 안의 **`[Lookup Name on PubChem]`** 버튼을 직접 눌렀을 때만 실행됩니다.
* **파일 단위 저장(`CustomXMLParts`) 및 파일 열기 알림:** 상단 리본 **`[SMILES]` ➔ `[Online Lookup]`** 토글은 **현재 파일 단위**로 동작하며, `.xlsx` · `.docx` · `.pptx` 3종 모두 표준 OOXML **`CustomXMLParts`** 내부에 저장되어 다른 PC로 파일을 전달해도 설정이 유지됩니다(다른 열린 문서나 새 문서는 계속 `OFF` 유지). `Online Lookup: ON`이 저장된 파일을 열 때는 비침해 **`func_SMILES2IMG`** 플로팅 토스트로 즉시 알려 주어 기밀 구조식을 실수로 입력하는 일을 방지합니다. **`About func_SMILES2IMG` ➔ `Network & Privacy`** 탭에서는 사용자별 세부 서비스 3종과 **`[Clear Local PubChem Cache]`**를 관리할 수 있습니다:
  1. **PubChem 이름 / CAS & RCSB 메타데이터 조회:** 미등록 화합물명·CAS(`=NAME2SMILES`, `=SMILES2NAME`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, 중첩 `=SMILES2IMG(...)` 포함)를 초당 4회 스로틀링·`503`/`429` 재시도 백오프로 안전하게 조회하고 로컬 디스크에 30일간 캐시합니다. Excel에서 `Online Lookup`을 `OFF ➔ ON`으로 켜면 **해당 통합 문서의 `#N/A` 이름·CAS 조회 수식이 자동으로 재계산**되며, 동시에 열려 있는 다른 `OFF` 통합 문서는 엄격히 격리됩니다.
  2. **Mol\* 원격 3D 다운로드:** 4자리 PDB 코드(`1CRN`, `4HHB`, `6LU7` 등)로 RCSB PDB / PDBe / AlphaFold 구조를 가져옵니다 *(로컬 `.pdb`/`.cif`/`.sdf` 파일은 오프라인에서 항상 열 수 있음)*.
  3. **GitHub 업데이트 확인:** `About` 창의 **`[Check for Updates]`** 버튼으로 최신 릴리스를 확인합니다.
* **기업 IT 영구 잠금:** 환경 변수 **`SMILES2IMG_OFFLINE=1`** 또는 Windows 그룹 정책(GPO) 레지스트리 **`HKLM\SOFTWARE\Policies\func_SMILES2IMG\OfflineOnly = 1`**(또는 `HKCU`)을 설정하면 파일에 `ON`이 저장되어 있더라도 항상 최우선 차단되며 3개 Office 앱의 리본 토글이 `OFF` 상태로 영구 잠금(`Online Lookup (Locked)`)됩니다 — 환경 변수·레지스트리·GPO·Intune 설정 방법과 적용 확인·해제 절차는 [**기업 오프라인 잠금**](/ko/guide/enterprise-policy)을 참고하세요.

### 추가 기능이 없는 PC / Mac에서 문서 열기
* **Word (`.docx`) & PowerPoint (`.pptx`):** 2D 구조식은 표준 고해상도 PNG 그림으로, 3D 단백질은 표준 `.glb` 3D 모델로 문서에 저장됩니다. 추가 기능이 설치되지 않은 Windows, **macOS**, 아이패드, 웹 오피스에서도 깨짐 없이 열람·인쇄·PDF 저장이 가능합니다.
* **Excel (`.xlsx`):** 이미 렌더링된 이미지 캐시와 계산 결과는 다른 PC에서도 표시됩니다. 재계산(<kbd>F9</kbd>)이 발생할 수 있는 외부 배포 시에는 수식 열을 **값으로 붙여넣기**하거나 **PDF로 저장**해 전달하는 것을 권장합니다.

## 시스템 요구사항

| 항목 | 지원 사양 | 비고 |
| :--- | :--- | :--- |
| **운영체제** | Windows 10 / Windows 11 | 32비트 및 64비트 모두 지원 |
| **Microsoft Office** | Office 2016 / 2019 / 2021 / 2024 / Microsoft 365 | 데스크톱 설치 버전 |
| **필수 런타임** | .NET Framework 4.8 & Edge WebView2 | Windows 10/11 기본 내장 |

## 다음 단계

- [**설치 (PowerShell 자동 설치)**](/ko/guide/install) — 관리자 권한 없이 PowerShell 한 줄로 Excel · Word · PowerPoint 전체에 자동 설치합니다.
- [**시작하기 (첫 분자 그리기)**](/ko/guide/getting-started) — Excel, Word, PowerPoint에서 첫 구조식을 만들어 보세요.
- [**예제 파일 (Playbooks)**](/ko/guide/playbooks) — Excel(10개 탭) · Word(6페이지) · PowerPoint(8슬라이드) 자체 완결형 공식 Playbook을 받아보세요.
