# func_SMILES2IMG 리팩터링 진행 기록

범위는 Wave 1–5다. Excel UDF, Office 리본, 편집기, 문서 메타데이터 및 설치 진입점은 호환성을 기준으로 검증했다.

| 단계 | 상태 | 작업 |
| --- | --- | --- |
| Wave 1 | 완료 | 로컬 조회 정책, 문서 정책 저장 실패 처리, Indigo 핸들 수명, 입력 처리 및 UI 예외 수정 |
| Wave 2 | 완료 | 공통 네이티브 로더, 네트워크 전송 및 캐시, 편집기와 UI 헬퍼 통합 |
| Wave 3 | 완료 | Word·PowerPoint COM 수명주기 통합, Excel 매크로 큐 및 범위 읽기, 대형 파일 책임 분리 |
| Wave 4 | 완료 | 릴리스 검증, Office 자동화, 테스트 러너 및 VitePress 구성 정리 |
| Wave 5 | 완료 | RDKit InChI/InChIKey 통합 호출, SMARTS 캐시, x86·x64 네이티브 DLL 재빌드 |
| 최종 검증 | 완료 | x64 전체 55/55, x86 단위·엄격 45/45, Excel 스트레스 6/6, 설치·제거, 문서 빌드 |

이전 진행 안내의 Markdown 본문이 로컬 작업 트리에 없어, 현재 파일과 변경 이력을 기준으로 이 기록을 작성했다. 아래 검증 결과는 이번 작업에서 실제로 실행한 결과를 기록한다.

## Wave 4 구현과 중간 검증

- 테스트 러너의 STA 진입점, 실행 순서, 기본 옵션을 이어 간다. `--filter`는 그룹명과 메서드명을 지원하고, `--continue-on-error`는 실패한 메서드와 스택 추적을 남긴 뒤 다음 메서드를 실행한다. 일치하는 테스트가 없으면 종료 코드 1을 반환한다.
- 기존 리본 XML 검증과 검증된 `imageMso` 목록을 리본 테스트 파일로 이동했다. 리본 XML 검증 메서드의 개별 필터가 작동하는 것을 확인했다.
- 릴리스 패키징에 버전·설치 스크립트 검증을 연결하고, 필수 입력을 확인한 뒤 임시 ZIP을 완성해 대상 경로에 교체한다.
- Windows PowerShell 5.1에서 한글이 들어간 촬영 장면 세 파일을 읽도록 UTF-8 BOM을 적용했다. 설치 안내 렌더러의 지역 함수를 `Add-Type`에서 컴파일할 수 있는 정적 메서드로 바꿨다. 루트 설치·제거 스크립트는 ASCII 및 BOM 없음 검사를 통과했다.
- 검증 완료. 관리 코드 Release 빌드 경고·오류 각 0개, 단위·엄격 45/45 스위트와 4,828건, PowerShell 스크립트 21개 구문 검사, 미디어 C# 도우미 두 개 컴파일, 문서 104개 링크 및 미디어 감사, Playbook 3개 동기화, VitePress 빌드.
- x86/x64 릴리스 패키지 두 개를 생성했다. 각 ZIP의 XLL PE 아키텍처, 필수 DLL, 루트 설치·제거 스크립트와의 일치를 확인했다.
- 첫 `--full` 실행에서 WebView2·WinForms 9개와 Word·PowerPoint 실연동이 통과했다. Excel 자유 배치 그림의 KET 복사는 성공했지만 SMILES 복사에는 활성 셀의 값이 반환됐다. 외부 COM에서 선택된 그림 이름과 KET의 구조를 직접 검사하도록 테스트를 보강한 재실행에서도 재현됐다.
- 복사 순서를 바꾸면 두 번째 명령에서만 재현됐다. Excel 테스트가 한 번 선택한 그림에서 클립보드를 지우거나 그림을 다시 선택하지 않고 SMILES 복사, KET 복사, 스타일 적용을 연속 실행하도록 바꿨다. Excel 실연동에서 세 작업과 배치 방식 보존, 파일별 온라인 조회 저장·격리·자동 재계산이 통과했다. 애드인에 추가했던 임시 진단 코드는 제거했다.
- Excel Playbook의 오래된 수식 개수와 스타일 예제를 바로잡아 재생성했다. 표시 탭 10개, 포함 PNG 64개, OpenXML 수식 오류 0건을 확인했다. Word·PowerPoint Playbook은 기존 문서와 공개 다운로드 파일의 일치를 확인했다. 영문·한글 ADME 안내와 예제 설명을 갱신한 뒤 문서 감사 및 VitePress 빌드를 다시 통과했다.

## Wave 1–4 첫 검증

| 검증 | 결과 |
| --- | --- |
| `Package-Release.ps1` | x86·x64 각각 경고 0, 오류 0. ZIP 두 개 생성 및 필수 항목·XLL 아키텍처·설치 스크립트 일치 확인 |
| `Smiles2Img.Tests --full --continue-on-error` | x64 55/55 스위트, 엄격 사례 4,828건. Ketcher·Mol\*·WinForms UI와 Excel·Word·PowerPoint 실연동 포함 |
| 문서 및 Playbook | 문서 104개 링크, 미디어 감사, VitePress 빌드 통과. Playbook 3종의 원본과 공개 다운로드 및 사이트 빌드 복사본 일치 |
| Windows PowerShell 5.1 | 스크립트 21개 구문 검사, 미디어 C# 도우미 두 개 컴파일, 설치 안내 복사 버튼 검출 확인 |

첫 패키징에는 저장소의 기존 RDKit 바이너리를 사용했다. 아래 후속 검증은 새 네이티브 바이너리를 사용한다.

## 제안서 잔여 항목 후속 작업

| 작업 | 상태 |
| --- | --- |
| Excel 로컬 조회, Mol* 도형 교체, Indigo 종료 | 완료. 오프라인 우선 조회, 새 도형 저장 실패 시 원본 보존, 활성 렌더링이 끝난 뒤 세션 해제 |
| E2E 타임아웃, 클립보드, OpenXML 시트 확인, 로컬 1CRN | 완료. 기본 1CRN과 선택적 RCSB 조회, 클립보드 갱신 및 파일별 정책을 검증 |
| RDKit 2026.09.3 네이티브 브리지 | 완료. InChI와 InChIKey 통합 호출, 실패한 SMARTS 파싱 캐시 및 x86·x64 재빌드 |
| VitePress 단일 데이터, 문서·릴리스, 코드 분리 | 완료. EN/KO 사이드바 링크·라벨 유지, 단일 미디어 목록, 릴리스 태그 검증, 렌더러 및 프리뷰 책임 분리 |

- Excel의 로컬 읽기 경로는 직접 셀 참조와 리터럴을 사용한다. Mol* 교체는 새 세션을 먼저 저장하고 실패하면 새 도형을 제거한다. 기존 도형 삭제 성공 여부가 불확실하면 새 도형과 세션을 보존한다.
- RDKit 공식 소스와 Boost 1.87 헤더를 받아 Clang 22.1.8로 빌드했다. 설치된 MSVC 표준 라이브러리가 Clang 22 이상을 요구해 Clang 21에서 교체했다. [RDKit Release_2026_09_3](https://github.com/rdkit/rdkit/tree/Release_2026_09_3), [Boost 1.87.0](https://www.boost.org/releases/1.87.0/), [LLVM 22.1.8](https://github.com/llvm/llvm-project/releases/tag/llvmorg-22.1.8)

## 최종 검증과 dev 반영 범위

| 검증 | 결과 |
| --- | --- |
| x64 `Smiles2Img.Tests --full --continue-on-error` | 55/55 스위트와 엄격 사례 4,828건 통과. Excel UDF 22개, Word·PowerPoint COM, Ketcher, Mol*, WinForms 포함 |
| x86 `Smiles2Img.Tests --unit` | 45/45 스위트와 엄격 사례 4,828건 통과. 실 Office 연동은 설치된 x64 Office에서 수행 |
| Excel 스트레스와 RCSB | 지정 시트 확인과 도형 크기 복원을 포함한 Excel 스트레스 6/6 통과. 로컬 1CRN과 `--live-network` RCSB 확인. [1CRN 데이터](https://www.rcsb.org/structure/1CRN) |
| 릴리스 패키지 | x86·x64 경고 및 오류 각각 0개. XLL의 PE 아키텍처와 Core에 포함된 RDKit DLL의 SHA-256 및 설치·제거 스크립트 일치 확인 |
| Windows PowerShell 5.1 | PowerShell 소스 23개 구문 검사, 릴리스 일관성 확인. 격리된 레지스트리와 AppData에서 오프라인 ZIP 설치, 로컬 빌드로 업데이트, 제거, 재실행 검증 |
| Playbook 3종 | Word·PowerPoint·Excel 생성과 OpenXML 검증을 임시 경로에서 실행. Excel 표시 탭 10개, PNG 64개와 비이미지 셀 오류 0건. 공식 다운로드는 `examples/` 원본과 다시 동기화 |
| 문서·미디어 | 문서 104개 링크 및 미디어 감사와 VitePress 빌드 통과. 3:2 Playbook 프리뷰 24개 갱신. 대표 프리뷰, 공통 장면, 설치 안내의 프레이밍과 계정 마스킹 확인 |

Excel Playbook 검증이 생성한 헤드리스 Excel 프로세스 한 개는 결과 확인 후 종료했다. 공통 장면과 설치 안내의 추가 촬영본은 검증 경로에 보관했다. 커밋 범위는 리팩터링, 진행 기록, Playbook 프리뷰이며 별도 설계 초안 세 파일은 로컬에 두었다.

## Structure Tools 리본 개편

- Excel·Word·PowerPoint의 `Structure Tools`에 `Copy SMILES`와 `Copy PNG`를 각각 분할 버튼으로 배치했다. 왼쪽 `Copy SMILES` 화살표는 구조 데이터(InChI·InChIKey·CAS·CDXML·KET)를, 가운데 `Copy PNG` 화살표는 벡터 SVG를 제공한다. `Molecule Info`는 한 번 클릭하면 창이 열리는 단일 버튼이다. `Styles`는 독립 그룹에 배치했고, 우클릭 메뉴에서도 각 복사 명령과 `Molecule Info...`를 실행할 수 있다.
- `Copy CAS Number`는 내장 사전과 30일 캐시를 우선 확인한다. 로컬에 없는 CAS는 해당 파일에서 온라인 조회를 허용한 경우 PubChem에서 체크섬을 검증한 번호를 복사한다. `Molecule Info`는 열 때 로컬만 조회하고 명시적 조회 시 이름과 CAS를 갱신한다. CAS는 개별 행과 4개 요약 서식에 포함되며 Excel용 두 서식은 12열을 사용한다.
- 투명 PNG는 스타일·하이라이트를 적용해 두 가지 PNG 클립보드 형식으로 제공한다. 불투명 비트맵은 라이트 스타일에 흰색, Dark Slide 스타일에 짙은 슬레이트색을 사용한다.
- Word에서 붙여넣은 DOCX와 PowerPoint의 밝은 배경·어두운 배경 슬라이드가 포함된 PPTX에서 PNG 알파를 확인했다. Excel의 새 복사 명령, 22개 UDF, 세 호스트의 오프라인 CAS를 실 Office 세션에서 확인했다.
- 공개 화합물 Sildenafil의 CAS를 빈 로컬 캐시에서 실제 PubChem으로 조회했다. 받은 번호는 온라인을 끈 뒤와 별도 프로세스를 다시 실행한 뒤에도 로컬 캐시에서 반환됐다.
- 실제 Molecule Info 조회 버튼을 눌러 Sildenafil 이름, CAS 값, 행의 Copy 버튼이 함께 갱신되는 것을 확인했다. 미리보기 메뉴에서도 알파가 있는 PNG와 비트맵 형식을 확인했다.
- x64 전체 테스트 55/55 및 엄격 사례 4,828건, x86·x64 패키징 경고·오류 각 0개로 통과했다. Office 3종에서 구조 데이터 메뉴와 SVG 메뉴가 분리되어 표시되고 Molecule Info가 단일 버튼으로 표시되는 것을 확인했다. Playbook 3종을 다시 만들고 참조 표의 메뉴 구성을 검증했다.
- 문서의 우클릭 안내 이미지 3개와 리본·물성 조회 관련 영상 7개를 새 화면으로 교체했다. 한영 자막, 문서 104개 링크·미디어 감사, VitePress 빌드와 `git diff --check`를 확인했다.
- 구조 데이터와 이미지 메뉴를 나눈 최종 배치에 맞춰 Playbook 프리뷰 4장과 리본 메뉴가 열리는 영상 4개를 갱신했다. Office 3종의 새 영상에서 `Copy PNG`의 단일 SVG 항목이 보이는지 확인하고 문서 감사와 VitePress 빌드를 다시 통과했다.

## v2.0.0-preview.5 릴리스 검증

- 애드인, 문서 사이트, 설치 스크립트의 버전을 `2.0.0-preview.5`로 맞췄다. 프리뷰 설치 안내는 이 릴리스 태그의 스크립트를 사용한다.
- x86·x64 패키지의 Core 버전과 설치 스크립트를 확인했다. Excel·Word·PowerPoint 실 Office 검증을 포함한 전체 테스트 55개와 엄격 사례 4,828건이 통과했다.
- 새 버전으로 Playbook 3종, 3:2 프리뷰 24장, 우클릭 메뉴 이미지와 문서 영상을 다시 생성했다. 문서 104개 링크·미디어 감사와 VitePress 빌드가 통과했다.
