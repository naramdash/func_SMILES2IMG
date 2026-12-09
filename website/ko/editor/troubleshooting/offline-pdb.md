# 오프라인 PDB 파일

기본 오프라인 모드(**`Online Lookup: OFF`**)이거나 사내 방화벽이 RCSB PDB / PDBe 외부 접속을 차단할 때 **Mol\* 3D**에서 3D 단백질 구조를 여는 방법입니다.

## 1. `Fetch` 버튼이 비활성화되었거나 실패하는 이유

1. **기본 오프라인 모드 (`Online Lookup: OFF`):** 기밀 보호를 위해 `func_SMILES2IMG`는 모든 새 파일·미설정 파일에서 기본적으로 Mol\* 원격 다운로드를 차단합니다(상단 **Offline Mode** 배너 표시 + Chromium `403` 방화벽). 공개 PDB(`1CRN`, `4HHB`, `6LU7`)나 AlphaFold 구조를 받으려면 해당 파일에서 리본 **`[SMILES]` ➔ `[Online Lookup]`**을 **`ON`**으로 켜고(`CustomXMLParts` 저장), **`About func_SMILES2IMG` ➔ `Network & Privacy`**에서 **`Mol* 3D Viewer remote PDB / AlphaFold structure downloads`**(사용자별 설정)가 체크되어 있는지 확인하세요.
2. **기업 정책 잠금 / 사내 방화벽:** **`SMILES2IMG_OFFLINE=1`** 또는 GPO **`OfflineOnly=1`**이 설정되어 있거나(리본에 `Online Lookup (Locked)` 표시 — [기업 오프라인 잠금](/ko/guide/enterprise-policy) 참고), 사내 방화벽이 외부 HTTPS를 차단하는 환경에서는 아래 로컬 파일 열기 방법을 사용하세요.

## 2. 로컬 3D 구조 파일을 오프라인으로 열기

Mol\* 3D 뷰어 런타임 자체는 `func_SMILES2IMG` 내부에 내장되어 있어 로컬 파일은 **인터넷 연결 없이 열립니다**:

1. 사용할 구조 파일(`.pdb`, `.cif`, `.bcif`, `.ent`, `.mol`, `.sdf`, `.molj`, `.molx`)을 PC에 준비합니다.
2. 리본에서 **`[SMILES]` ➔ `[3D Structure (Mol*)]`** 메뉴를 클릭합니다.
3. Mol\* 상단 툴바의 **`Open File...`** 버튼을 눌러 로컬 파일을 선택합니다.
4. 원하는 스타일(Cartoon, Surface 등)을 설정한 뒤 **`Apply to Slide`** / **`Apply to Document`** (또는 <kbd>Ctrl</kbd> + <kbd>Enter</kbd>)를 누릅니다.

<FeatureMedia id="common-molstar-3d" />

## 3. 오프라인 모델 추후 재편집

카메라 각도, 스타일 레시피(`.molj`), 모델 정보는 문서 메타데이터(`CustomXMLParts`)에 함께 저장되므로 나중에 더블클릭하면 같은 화면 그대로 다시 열립니다.

## 관련 가이드

- [**WebView2 로딩 오류**](/ko/editor/troubleshooting/webview2-loading) — Ketcher/Mol* 빈 화면 해결 및 %LOCALAPPDATA%\Smiles2Img 캐시 초기화
- [**Mol\* 3D 단백질 뷰어 가이드**](/ko/editor/molstar) — 3D GLB 모델 삽입 및 논문용 2D 단백질 이미지 렌더링 3단계 안내
