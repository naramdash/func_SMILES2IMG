# Release & Version Bump Checklist

버전을 올리거나 미리보기(preview) 릴리스를 발행할 때는 아래 10개 항목을 **동시에** 동기화하고 검증 커맨드를 모두 통과시킨 뒤 태그를 푸시합니다.

---

## 1. 동시 수정 대상 파일

1. `office-addin/Directory.Build.props`: `<Version>X.Y.Z-preview.N</Version>`
2. `website/package.json`: `"version": "X.Y.Z-preview.N"`
3. `README.md`: 설치 가이드, Playbook 다운로드 링크 및 버전 번호
4. `website/.vitepress/config.mts`: 최신 버전 배지와 릴리스 노트 링크가 `website/package.json`에서 생성되는지 확인
5. `website/index.md` & `website/ko/index.md`
6. (프리뷰 릴리스 시에만) `website/guide/install.md` & `website/ko/guide/install.md`에 프리뷰 안내 추가, 설치 영상 변경 시 `scripts/media/Capture-InstallWalkthrough.ps1` 재실행
7. `install.ps1`의 기본 폴백 버전(`"vX.Y.Z-preview.N"`)과 COM 어셈블리 폴백(`Version=X.Y.Z.0`), 두 스크립트의 `Get-InstalledFileVersion` 프리뷰 파싱 *(UTF-8 무-BOM 및 7-bit ASCII 유지)*
8. (`Indigo.Net`, `Microsoft.Web.WebView2` 등 의존성 변경 시) `office-addin/Smiles2Img.Core/UI/About/ThirdPartyComponentCatalog.cs`, `office-addin/THIRD_PARTY_NOTICES.md`, `README.md` 동기화
9. **공식 Office Playbook 3종 및 3:2 프리뷰 재생성**: `scripts/playbooks/Generate-All-Playbooks.ps1` 실행하여 새 버전 번호와 신규 기능을 `examples/`, `website/public/examples/previews/`(3:2 WebP)에 반영
10. **라이브 미디어 재촬영 및 3:2 배율·프레이밍 검증** *(UI·기능·버전 표시 변경 시)*: `scripts/media/Capture-LiveDocsMedia.ps1 -Section All`, `scripts/media/Capture-InteractiveMenus.ps1`, `scripts/media/Capture-InstallWalkthrough.ps1` (`1230×820` DIPs 3:2 논리 창 기준) 실행 후 [.agents/media-capture-3x2.md](media-capture-3x2.md) 시각 검증 게이트 확인

---

## 2. 검증 및 배포 커맨드

```powershell
# 1. Release 빌드·패키징 + 3종 Office Playbook 재생성 + Unit/WebView2 테스트 + 문서 링크/미디어 검증
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/build/Package-Release.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/playbooks/Generate-All-Playbooks.ps1
# (UI/기능/버전 화면 변경 시) 라이브 문서 미디어 재촬영 -> .agents/media-capture-3x2.md 시각 검증 게이트 확인 필수
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/media/Capture-LiveDocsMedia.ps1 -Section All
dotnet run --project office-addin/Smiles2Img.Tests -c Release
node website/scripts/sync-playbooks.js
node website/scripts/audit-docs-links.js
node website/scripts/audit-docs-media.js
npm.cmd --prefix website run build

# (권장) 로컬 Office(Word/PowerPoint/Excel)까지 포함한 전체 55개 스위트 E2E 검증
dotnet run --project office-addin/Smiles2Img.Tests -c Release -- --full

# 2. 커밋 및 태그 푸시 -> GitHub Actions(.github/workflows/release.yml) 자동 빌드 및 릴리스 생성
git add -A
git commit -m "chore(release): bump version to vX.Y.Z-preview.N"
git tag -a vX.Y.Z-preview.N -m "func_SMILES2IMG vX.Y.Z-preview.N"
git push origin dev --tags
```
