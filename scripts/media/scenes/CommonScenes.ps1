# =============================================================================
# 4. COMMON EDITORS & DIALOGS OVER LIVE OFFICE (4 Features + Core Screenshots)
# =============================================================================
if ($Section -eq 'All' -or $Section -eq 'Common') {
    Write-Host "`n=== [4/4] Capturing Common Editors & Dialogs Over Live Office ===" -ForegroundColor Cyan
    $word = New-Object -ComObject Word.Application
    $word.Visible = $true
    try {
        $doc = $word.Documents.Add()
        $pIntro = $doc.Paragraphs.Add()
        $pIntro.Range.Text = "func_SMILES2IMG Shared Editors & Dialogs (Excel · Word · PowerPoint)"
        $pIntro.Range.Font.Size = 14
        $pIntro.Range.Font.Bold = 1
        $wHwnd = [IntPtr]$word.ActiveWindow.Hwnd
        $wPid = [LiveCaptureEngine]::GetPidForHwnd($wHwnd)
        try { $word.ActiveWindow.View.Zoom.Percentage = 85 } catch {}
        [void](Set-StandardHostWindow $wHwnd 'Word (Common)')
        Start-Sleep -Milliseconds 600
        [void][LiveCaptureEngine]::SelectRibbonTab($wHwnd, 'SMILES')
        Start-Sleep -Milliseconds 500
        $ptWInsert  = [LiveCaptureEngine]::FindControlRelativeCenter($wHwnd, @('Insert / Edit Structure'))
        $ptWMolInfo = [LiveCaptureEngine]::FindControlRelativeCenter($wHwnd, @('Molecule Info'))
        $ptWAbout   = [LiveCaptureEngine]::FindControlRelativeCenter($wHwnd, @('About func_SMILES2IMG'))

        # --- 4.1 common-ketcher-2d ---
        $c = Start-FeatureClip -Id 'common-ketcher-2d' -HostApp 'common' -MainHwnd $wHwnd -OfficePid $wPid `
            -TitleEn 'EPAM Ketcher 2D Molecular & Reaction Sketcher' `
            -TitleKo 'EPAM Ketcher 2D 분자·반응식 편집기 (공통)' `
            -CaptionEn 'Sketch molecules and multi-step reactions locally offline with ribbon launch and double-click editing.' `
            -CaptionKo '리본 버튼 또는 더블클릭으로 오프라인 Ketcher 2D 편집기를 열어 분자와 반응식을 그립니다.'
        $c.Snap(8, $ptWInsert.X, $ptWInsert.Y)
        $c.ClickAt($ptWInsert.X, $ptWInsert.Y, 'Click [Insert / Edit Structure] on the [SMILES] ribbon to launch Ketcher.', '리본의 [Insert / Edit Structure] 버튼으로 Ketcher를 엽니다.')
        $c.RunWithModal('Ketcher', 2200, {
            Show-LiveKetcherOverHost -OwnerHwnd $wHwnd -Context 'Word' -InitialInput $aspirinSmiles -HoldMs 2200
        }, 'Live WebView2 Ketcher 2D editor running offline inside Office.', '오프라인 WebView2 환경에서 실행 중인 실제 Ketcher 2D 편집기입니다.', @())
        $c.Snap(10, -1, -1)
        Complete-FeatureClip $c

        # --- 4.3 common-molecule-info ---
        $c = Start-FeatureClip -Id 'common-molecule-info' -HostApp 'common' -MainHwnd $wHwnd -OfficePid $wPid `
            -TitleEn 'Detailed Molecule Info Window & 5 Copy Formats' `
            -TitleKo '상세 분자 정보 창 (Molecule Info) & 5가지 서식 내보내기' `
            -CaptionEn 'Inspect calculated property rows with a 2D preview and copy 12-column TSV, Multi-Line, Markdown, or JSON.' `
            -CaptionKo '2D 미리보기와 함께 계산된 물성 행을 확인하고 12열 TSV·마크다운·JSON으로 즉시 복사합니다.'
        $c.Snap(8, $ptWMolInfo.X, $ptWMolInfo.Y)
        $c.ClickAt($ptWMolInfo.X, $ptWMolInfo.Y, 'Click [Molecule Info] to inspect calculated properties and export formats.', '리본의 [Molecule Info]를 클릭해 물성과 복사 서식을 확인합니다.')
        $c.RunWithModal('Molecule Info', 2200, {
            Show-LiveMoleculeInfoOverHost -OwnerHwnd $wHwnd -SmilesOrKet $aspirinSmiles -HoldMs 2200
        }, 'Live MoleculeInfoDialog with GDI+ property icons and multi-format copy export.', 'GDI+ 벡터 아이콘과 다중 서식 복사 버튼을 갖춘 실제 Molecule Info 대화상자입니다.', @())
        $c.Snap(10, -1, -1)
        Complete-FeatureClip $c

        # --- 4.4 common-about-dialog ---
        $c = Start-FeatureClip -Id 'common-about-dialog' -HostApp 'common' -MainHwnd $wHwnd -OfficePid $wPid `
            -TitleEn 'About func_SMILES2IMG & Network Privacy' `
            -TitleKo 'About func_SMILES2IMG 정보 창 & 네트워크 보안 설정' `
            -CaptionEn "Standard 4-tab About dialog showing version v$addinVersion, third-party engines, license notices, and Network & Privacy settings." `
            -CaptionKo "v$addinVersion 버전, 내장 엔진 버전, 오픈소스 라이선스, Network & Privacy 설정과 업데이트 확인을 제공하는 4-탭 정보 창입니다."
        $c.Snap(8, $ptWAbout.X, $ptWAbout.Y)
        $c.ClickAt($ptWAbout.X, $ptWAbout.Y, 'Click [About func_SMILES2IMG] to view version info and check for updates.', '[About func_SMILES2IMG]를 눌러 버전 정보 및 업데이트 확인을 실행합니다.')
        $c.RunWithModal('About func_SMILES2IMG', 2200, {
            Show-LiveAboutOverHost -OwnerHwnd $wHwnd -HoldMs 2200
        }, 'Inspect Third-Party Components & License Notices or click [Check for Updates].', '외장 엔진 버전·오픈소스 라이선스 확인 및 [Check for Updates]를 바로 실행할 수 있습니다.', @())
        $c.Snap(10, -1, -1)
        Complete-FeatureClip $c

        $doc.Close($false)
    } finally {
        try { $word.Quit() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
        Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq '' } | Stop-Process -Force -ErrorAction SilentlyContinue
    }

    # --- 4.2 common-molstar-3d over real Microsoft PowerPoint! ---
    $pptC = New-Object -ComObject PowerPoint.Application
    try {
        $presC = $pptC.Presentations.Add(-1)
        $sC = $presC.Slides.Add(1, 12)
        $sC.FollowMasterBackground = 0
        $sC.Background.Fill.Solid()
        $sC.Background.Fill.ForeColor.RGB = 0x2A170F
        $pHwndC = [IntPtr]$pptC.HWND
        $pPidC = [LiveCaptureEngine]::GetPidForHwnd($pHwndC)
        [void](Set-StandardHostWindow $pHwndC 'PowerPoint (Common)')
        Start-Sleep -Milliseconds 600
        [void][LiveCaptureEngine]::SelectRibbonTab($pHwndC, 'SMILES')
        Start-Sleep -Milliseconds 500
        $ptPMolstar = [LiveCaptureEngine]::FindControlRelativeCenter($pHwndC, @('3D Structure (Mol*)'))

        $c = Start-FeatureClip -Id 'common-molstar-3d' -HostApp 'common' -MainHwnd $pHwndC -OfficePid $pPidC `
            -TitleEn 'Mol* 3D Macromolecular & Protein Viewer (PDB / GLB)' `
            -TitleKo 'Mol* 3D 단백질 · 고분자 뷰어 (공통)' `
            -CaptionEn 'Load PDB codes like 1CRN or 4HHB, style ribbons/surfaces, and insert rotatable GLB models or PNG figures.' `
            -CaptionKo '1CRN, 4HHB 같은 PDB 코드를 불러와 3D 리본/표면 스타일을 꾸미고 문서에 삽입합니다.'
        $c.Snap(8, $ptPMolstar.X, $ptPMolstar.Y)
        $c.ClickAt($ptPMolstar.X, $ptPMolstar.Y, 'Click [3D Structure (Mol*)] on the PowerPoint ribbon to open the 3D viewer.', 'PowerPoint 리본에서 [3D Structure (Mol*)]를 클릭해 3D 뷰어를 엽니다.')
        $c.RunWithModal('Mol*', 2200, {
            [void](Show-LiveMolstarOverHost -OwnerHwnd $pHwndC -Context 'PowerPoint Slide' -PdbId '1CRN' -HoldMs 2200 -AutoApply $false)
        }, 'Live WebGL Mol* 3D viewer displaying Crambin (1CRN) cartoon structure over PowerPoint.', 'PowerPoint 위에서 1CRN 3D 단백질을 실시간 렌더링하는 WebGL Mol* 뷰어입니다.')
        $c.Snap(10, -1, -1)
        Complete-FeatureClip $c

        $presC.Saved = -1
        $presC.Close()
    } finally {
        try { $pptC.Quit() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pptC) | Out-Null
        Get-Process POWERPNT -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq '' } | Stop-Process -Force -ErrorAction SilentlyContinue
    }
}
