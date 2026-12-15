# =============================================================================
# 3. MICROSOFT POWERPOINT LIVE CAPTURE (8 Features + Ribbon + Showcase)
# =============================================================================
if ($Section -eq 'All' -or $Section -eq 'PowerPoint' -or $Section -eq 'UseCases') {
    Write-Host "`n=== [3/4] Capturing Live Microsoft PowerPoint Slide Gallery ===" -ForegroundColor Cyan
    $ppt = New-Object -ComObject PowerPoint.Application
    try {
        $pptAddIn = $null
        foreach ($ai in $ppt.COMAddIns) { if ($ai.ProgId -eq 'Smiles2Img.PowerPoint.AddIn') { $pptAddIn = $ai; break } }
        if (-not $pptAddIn) { throw 'Smiles2Img.PowerPoint.AddIn not registered' }
        if (-not $pptAddIn.Connect) { $pptAddIn.Connect = $true }
        $pptObj = $pptAddIn.Object

        $pres = $ppt.Presentations.Add(-1)
        $pres.PageSetup.SlideWidth = 960
        $pres.PageSetup.SlideHeight = 540
        $pHwnd = [IntPtr]$ppt.HWND
        $pPid = [LiveCaptureEngine]::GetPidForHwnd($pHwnd)
        try { $ppt.ActiveWindow.WindowState = 1 } catch {} # ppWindowNormal
        [void](Set-StandardHostWindow $pHwnd 'PowerPoint')
        Start-Sleep -Milliseconds 700
        [void][LiveCaptureEngine]::SelectRibbonTab($pHwnd, 'SMILES')
        Start-Sleep -Milliseconds 600

        function Reset-PowerPointSlideZoom {
            try {
                # Flush WM_PRINT once so PowerPoint DirectX viewport syncs to resized HiDPI bounds even when display is idle
                $tmpBmp = New-Object System.Drawing.Bitmap(16, 16)
                $tmpG = [System.Drawing.Graphics]::FromImage($tmpBmp)
                $tmpHdc = $tmpG.GetHdc()
                [void][LiveCaptureEngine]::PrintWindow($pHwnd, $tmpHdc, 0)
                $tmpG.ReleaseHdc($tmpHdc)
                $tmpG.Dispose()
                $tmpBmp.Dispose()
                Start-Sleep -Milliseconds 250
                $ppt.ActiveWindow.ViewType = 9 # ppViewNormal
                $ppt.ActiveWindow.Panes.Item(2).Activate()
                $ppt.ActiveWindow.View.ZoomToFit = -1
                Start-Sleep -Milliseconds 250
            } catch {}
        }

        $ptInsert  = [LiveCaptureEngine]::FindControlRelativeCenter($pHwnd, @('Insert / Edit Structure'))
        $ptMolstar = [LiveCaptureEngine]::FindControlRelativeCenter($pHwnd, @('3D Structure (Mol*)'))
        $ptPaste   = [LiveCaptureEngine]::FindControlRelativeCenter($pHwnd, @('Paste Structure'))
        $ptMolInfo = [LiveCaptureEngine]::FindControlRelativeCenter($pHwnd, @('Molecule Info'))
        $ptCopySvgP = [LiveCaptureEngine]::FindControlRelativeCenter($pHwnd, @('Copy PNG'))
        $ptBatch   = [LiveCaptureEngine]::FindControlRelativeCenter($pHwnd, @('Style Presets'))

        function New-DarkSlide($presObj, $titleText, $subText) {
            $s = $presObj.Slides.Add($presObj.Slides.Count + 1, 12)
            $s.FollowMasterBackground = 0
            $s.Background.Fill.Solid()
            $s.Background.Fill.ForeColor.RGB = 0x2A170F # BGR for #0F172A dark slate
            $tbTitle = $s.Shapes.AddTextbox(1, 36, 22, 880, 42)
            $tbTitle.TextFrame.TextRange.Text = $titleText
            $tbTitle.TextFrame.TextRange.Font.Name = 'Segoe UI'
            $tbTitle.TextFrame.TextRange.Font.Size = 22
            $tbTitle.TextFrame.TextRange.Font.Bold = -1
            $tbTitle.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF
            $tbSub = $s.Shapes.AddTextbox(1, 36, 62, 880, 24)
            $tbSub.TextFrame.TextRange.Text = $subText
            $tbSub.TextFrame.TextRange.Font.Name = 'Segoe UI'
            $tbSub.TextFrame.TextRange.Font.Size = 12
            $tbSub.TextFrame.TextRange.Font.Color.RGB = 0xB8A394
            return $s
        }

        if ($Section -eq 'All' -or $Section -eq 'PowerPoint') {
        # --- 3.1 powerpoint-slide-candidate-grid ---
        $sGrid = New-DarkSlide $pres 'Lead Compound Candidates - Dark Slide Screening' 'Inserted via func_SMILES2IMG PowerPoint Add-in • Transparent Dark Mode White Ink'
        $sGrid.Select()
        Reset-PowerPointSlideZoom
        $cards = @(
            @{ Name = 'Aspirin'; Formula = 'C9H8O4'; Smiles = $aspirinSmiles },
            @{ Name = 'Caffeine'; Formula = 'C8H10N4O2'; Smiles = $caffeineSmiles },
            @{ Name = 'Nicotine'; Formula = 'C10H14N2'; Smiles = $nicotineSmiles },
            @{ Name = 'Paracetamol'; Formula = 'C8H9NO2'; Smiles = $paracetamolSmiles }
        )
        $cGrid = Start-FeatureClip -Id 'powerpoint-slide-candidate-grid' -HostApp 'powerpoint' -MainHwnd $pHwnd -OfficePid $pPid `
            -TitleEn 'PowerPoint Gallery: 4-Card Lead Candidate Grid' `
            -TitleKo 'PowerPoint 갤러리: 4종 후보 물질 비교 카드 슬라이드' `
            -CaptionEn 'Arrange 4 compounds on a dark conference slide with transparent backgrounds.' `
            -CaptionKo '어두운 발표 슬라이드 위에 하얀 배경 사각형 없이 4종 후보 물질 카드를 배치합니다.'
        $cGrid.Snap(4, $ptPaste.X, $ptPaste.Y)
        $cGrid.AddCue(2.0, 'Paste SMILES into each card and convert to Dark Mode (White Ink).', '각 후보 카드에 구조식을 삽입하고 투명 흰색 잉크(Dark Mode)로 통일합니다.')
        for ($i = 0; $i -lt $cards.Count; $i++) {
            $card = $cards[$i]
            $cx = 36 + $i * 224
            $box = $sGrid.Shapes.AddShape(1, $cx, 104, 208, 390)
            $box.Fill.Solid()
            $box.Fill.ForeColor.RGB = 0x3B291E # BGR for #1E293B
            $box.Line.ForeColor.RGB = 0x554133
            $t1 = $sGrid.Shapes.AddTextbox(1, $cx + 12, 114, 184, 30)
            $t1.TextFrame.TextRange.Text = $card.Name
            $t1.TextFrame.TextRange.Font.Size = 15
            $t1.TextFrame.TextRange.Font.Bold = -1
            $t1.TextFrame.TextRange.Font.Color.RGB = 0xF8BD38 # BGR Sky Blue #38BDF8
            $t2 = $sGrid.Shapes.AddTextbox(1, $cx + 12, 142, 184, 24)
            $t2.TextFrame.TextRange.Text = $card.Formula
            $t2.TextFrame.TextRange.Font.Size = 11
            $t2.TextFrame.TextRange.Font.Color.RGB = 0xE1D5CB

            $tbMol = $sGrid.Shapes.AddTextbox(1, $cx + 12, 180, 184, 40)
            $tbMol.TextFrame.TextRange.Text = $card.Smiles
            $tbMol.Select()
            [void]$pptObj.ExecuteRibbonAction('OnPasteStructure')
            try { $tbMol.Delete() } catch {}
            $pic = $sGrid.Shapes.Item($sGrid.Shapes.Count)
            $pic.LockAspectRatio = -1
            $pic.Width = 176
            if ($pic.Height -gt 176) { $pic.Height = 176 }
            $pic.Left = $cx + 14 + ((180 - $pic.Width) / 2)
            $pic.Top = 185 + ((180 - $pic.Height) / 2)
            $pic.Select()
            [void]$pptObj.ExecuteRibbonAction('OnStylePresetDark')
            $cGrid.Snap(5, (Scale-RefX $pHwnd (520 + $i * 360)), (Scale-RefY $pHwnd 650))
        }
        $sGrid.Shapes.Item($sGrid.Shapes.Count).Select()
        Start-Sleep -Milliseconds 1200
        $cGrid.CaptureShot(@())
        $cGrid.Snap(6, -1, -1)
        Complete-FeatureClip $cGrid

        # --- 3.2 powerpoint-slide-dark-mode ---
        $sDark = New-DarkSlide $pres 'Dark Mode Presentation Structures (White Ink)' 'Transparent background - high-contrast white carbon bonds'
        $sDark.Select()
        $c = Start-FeatureClip -Id 'powerpoint-slide-dark-mode' -HostApp 'powerpoint' -MainHwnd $pHwnd -OfficePid $pPid `
            -TitleEn 'PowerPoint Gallery: Dark Mode (White Ink + Transparent)' `
            -TitleKo 'PowerPoint 갤러리: 다크 테마용 투명 흰색 결합선 슬라이드' `
            -CaptionEn 'Switch inserted slide molecules to white ink over dark backgrounds.' `
            -CaptionKo '어두운 슬라이드 배경에 맞춰 흰색 잉크 다크 모드로 일괄 전환합니다.'
        [void][Smiles2Img.Office.SafeClipboard]::SetText($aspirinSmiles)
        [void]$pptObj.ExecuteRibbonAction('OnPasteStructure')
        $picDark = $sDark.Shapes.Item($sDark.Shapes.Count)
        $picDark.Select()
        Start-Sleep -Milliseconds 400
        $c.Snap(5, $ptBatch.X, $ptBatch.Y)
        $c.ClickAt($ptBatch.X, $ptBatch.Y, 'Click [Style Presets -> Dark Mode] to convert bonds to crisp white ink.', '[Style Presets -> Dark Mode]를 눌러 흰색 결합선으로 전환합니다.')
        [void]$pptObj.ExecuteRibbonAction('OnStylePresetDark')
        Start-Sleep -Milliseconds 900
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 3.3 powerpoint-slide-reaction ---
        $sRxn = New-DarkSlide $pres 'Synthetic Mechanism & Reaction Pathway Slide' 'Lossless KET coordinates preserved inside PowerPoint Shape.Tags'
        $sRxn.Select()
        $cardRxn = $sRxn.Shapes.AddShape(1, 60, 110, 840, 380)
        $cardRxn.Fill.Solid()
        $cardRxn.Fill.ForeColor.RGB = 0xFFFFFF
        $c = Start-FeatureClip -Id 'powerpoint-slide-reaction' -HostApp 'powerpoint' -MainHwnd $pHwnd -OfficePid $pPid `
            -TitleEn 'PowerPoint Gallery: Multi-Step Reaction Pathway Slide' `
            -TitleKo 'PowerPoint 갤러리: 유기 합성 반응 메커니즘 슬라이드' `
            -CaptionEn 'Sketch reaction arrows and catalysts in Ketcher and place cleanly onto slides.' `
            -CaptionKo 'Ketcher에서 반응 화살표와 촉매를 그려 슬라이드에 배치하고 KET 데이터를 보존합니다.'
        $c.Snap(4, $ptInsert.X, $ptInsert.Y)
        $c.ClickAt($ptInsert.X, $ptInsert.Y, 'Open Ketcher from PowerPoint to sketch the Aspirin synthesis reaction.', 'PowerPoint에서 Ketcher를 열어 살리실산 -> 아스피린 반응식을 작성합니다.')
        $c.RunWithModal('Ketcher', 2000, {
            Show-LiveKetcherOverHost -OwnerHwnd $pHwnd -Context 'PowerPoint' -InitialInput $sampleReactionKet -HoldMs 2000
        }, 'Apply reaction scheme onto the active slide without overflowing bounds.', 'Apply를 눌러 카드 안에 반응식을 깔끔하게 배치합니다.')
        [void][Smiles2Img.Office.SafeClipboard]::SetText("KET:$sampleReactionKet")
        [void]$pptObj.ExecuteRibbonAction('OnPasteStructure')
        $rxnPic = $sRxn.Shapes.Item($sRxn.Shapes.Count)
        $rxnPic.LockAspectRatio = -1
        $rxnPic.Width = 700
        if ($rxnPic.Height -gt 310) { $rxnPic.Height = 310 }
        $rxnPic.Left = 60 + ((840 - $rxnPic.Width) / 2)
        $rxnPic.Top = 115 + ((370 - $rxnPic.Height) / 2)
        try { $ppt.ActiveWindow.Selection.Unselect() } catch {}
        Start-Sleep -Milliseconds 600
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 3.4 powerpoint-slide-molstar-3d ---
        $crn1PptBytes = Get-Live1CrnTransparentPng -OwnerHwnd $pHwnd -Context 'PowerPoint Slide'
        $s3d = New-DarkSlide $pres '3D Macromolecular Target (PDB: 1CRN Crambin)' 'Interactive 360° rotatable GLB & high-DPI transparent 2D figures via Mol*'
        $s3d.Select()
        $c = Start-FeatureClip -Id 'powerpoint-slide-molstar-3d' -HostApp 'powerpoint' -MainHwnd $pHwnd -OfficePid $pPid `
            -TitleEn 'PowerPoint Gallery: Interactive 3D Protein Slide (Mol*)' `
            -TitleKo 'PowerPoint 갤러리: 발표 중 360° 회전하는 3D 단백질 슬라이드' `
            -CaptionEn 'Launch [3D Structure (Mol*)], fetch PDB 1CRN, and place a transparent figure onto your slide.' `
            -CaptionKo '[3D Structure (Mol*)]로 1CRN 단백질을 불러와 슬라이드에 투명하게 삽입합니다.'
        $c.Snap(4, $ptMolstar.X, $ptMolstar.Y)
        $c.ClickAt($ptMolstar.X, $ptMolstar.Y, 'Click [3D Structure (Mol*)] on the PowerPoint ribbon.', '리본의 [3D Structure (Mol*)]를 클릭합니다.')
        $c.RunWithModal('Mol*', 2200, {
            [void](Show-LiveMolstarOverHost -OwnerHwnd $pHwnd -Context 'PowerPoint Slide' -PdbId '1CRN' -HoldMs 2200 -AutoApply $false)
        }, 'Apply 3D Model (GLB) or transparent 2D figure straight onto the dark slide.', '3D 모델(GLB) 또는 투명 2D 이미지를 다크 슬라이드 위에 바로 삽입합니다.')
        if ($crn1PptBytes -and $crn1PptBytes.Length -gt 500) {
            $tmpMolP = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), "p_mol_$([Guid]::NewGuid().ToString('N')).png")
            [System.IO.File]::WriteAllBytes($tmpMolP, $crn1PptBytes)
            $shp3d = $s3d.Shapes.AddPicture($tmpMolP, 0, -1, 220, 105, 520, 390)
            Remove-Item -LiteralPath $tmpMolP -Force -ErrorAction SilentlyContinue
        }
        try { $ppt.ActiveWindow.Selection.Unselect() } catch {}
        Start-Sleep -Milliseconds 600
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 3.5 powerpoint-slide-textbox-quick-insert ---
        $sTb = New-DarkSlide $pres 'Convert Slide TextBox SMILES In-Place' 'Select any TextBox containing SMILES or a chemical name and click Paste Structure'
        $sTb.Select()
        $tbDemo = $sTb.Shapes.AddTextbox(1, 220, 180, 520, 70)
        $tbDemo.TextFrame.TextRange.Text = 'CC(=O)Oc1ccccc1C(=O)O'
        $tbDemo.TextFrame.TextRange.Font.Size = 24
        $tbDemo.TextFrame.TextRange.Font.Color.RGB = 0xF8BD38
        $tbDemo.Select()
        $c = Start-FeatureClip -Id 'powerpoint-slide-textbox-quick-insert' -HostApp 'powerpoint' -MainHwnd $pHwnd -OfficePid $pPid `
            -TitleEn 'PowerPoint Gallery: TextBox SMILES -> Structure In-Place' `
            -TitleKo 'PowerPoint 갤러리: 슬라이드 텍스트 상자 SMILES 제자리 변환' `
            -CaptionEn 'Select a TextBox containing SMILES or "Aspirin" and click [Paste Structure].' `
            -CaptionKo 'SMILES가 적힌 텍스트 상자를 선택하고 [Paste Structure]를 누르면 그 자리에서 도형으로 변환됩니다.'
        $c.Snap(6, $ptPaste.X, $ptPaste.Y)
        $c.ClickAt($ptPaste.X, $ptPaste.Y, 'Click [Paste Structure] while the SMILES TextBox is selected.', 'SMILES 텍스트 상자가 선택된 상태에서 [Paste Structure]를 클릭합니다.')
        [void]$pptObj.ExecuteRibbonAction('OnPasteStructure')
        try { $tbDemo.Delete() } catch {}
        $picTb = $sTb.Shapes.Item($sTb.Shapes.Count)
        $picTb.Select()
        [void]$pptObj.ExecuteRibbonAction('OnStylePresetDark')
        Start-Sleep -Milliseconds 800
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 3.6 powerpoint-slide-live-qa-info ---
        $sGrid.Select()
        $sGrid.Shapes.Item($sGrid.Shapes.Count).Select()
        $c = Start-FeatureClip -Id 'powerpoint-slide-live-qa-info' -HostApp 'powerpoint' -MainHwnd $pHwnd -OfficePid $pPid `
            -TitleEn 'PowerPoint Gallery: Check MW, LogP & TPSA During Live Q&A' `
            -TitleKo 'PowerPoint 갤러리: 발표 질의응답 중 분자량·LogP·TPSA 즉시 확인' `
            -CaptionEn 'Select any slide molecule and click [Molecule Info] to inspect all descriptors live.' `
            -CaptionKo '발표 도중 구조식 도형을 선택하고 [Molecule Info]를 눌러 분자량·물성을 즉시 확인합니다.'
        $c.Snap(4, $ptMolInfo.X, $ptMolInfo.Y)
        $c.ClickAt($ptMolInfo.X, $ptMolInfo.Y, 'Click [Molecule Info] for the selected slide molecule.', '선택한 도형에 대해 [Molecule Info]를 클릭합니다.')
        $c.RunWithModal('Molecule Info', 2200, {
            Show-LiveMoleculeInfoOverHost -OwnerHwnd $pHwnd -SmilesOrKet $paracetamolSmiles -HoldMs 2200
        }, 'Inspect Molecular Weight, Exact Mass, LogP, and copy multi-line slide bullet summaries.', '분자량·정밀질량·LogP를 즉시 확인하고 슬라이드 불릿 목록으로 복사할 수 있습니다.')
        $c.Snap(5, -1, -1)
        Complete-FeatureClip $c

        # --- 3.7 powerpoint-slide-batch-style ---
        $sBatch = New-DarkSlide $pres 'Slide Deck Style Presets Switcher' 'Toggle between Standard Color, ACS B&W, Patent, Presentation & Dark Slide Presets'
        $sBatch.Select()
        [void][Smiles2Img.Office.SafeClipboard]::SetText($ibuprofenSmiles)
        [void]$pptObj.ExecuteRibbonAction('OnPasteStructure')
        $picBatch = $sBatch.Shapes.Item($sBatch.Shapes.Count)
        $picBatch.Select()
        $c = Start-FeatureClip -Id 'powerpoint-slide-batch-style' -HostApp 'powerpoint' -MainHwnd $pHwnd -OfficePid $pPid `
            -TitleEn 'PowerPoint Gallery: Switch Deck Theme with Style Presets' `
            -TitleKo 'PowerPoint 갤러리: Style Presets로 슬라이드 테마 일괄 전환' `
            -CaptionEn 'Cycle a slide deck between Presentation (Bold Color), ACS Journal (1996 B&W), and Dark Slide presets.' `
            -CaptionKo '발표용 굵은 컬러, ACS 논문 흑백, 다크 슬라이드 프리셋으로 덱 전체를 일괄 전환합니다.'
        $c.Snap(4, $ptBatch.X, $ptBatch.Y)
        $c.ClickAt($ptBatch.X, $ptBatch.Y, 'Apply Presentation (Bold Color) style for bright slides and posters.', '먼저 밝은 슬라이드용 Presentation (Bold Color) 프리셋을 적용합니다.')
        [void]$pptObj.ExecuteRibbonAction('OnStylePresetSlide')
        $sBatch.Shapes.Item($sBatch.Shapes.Count).Select()
        Start-Sleep -Milliseconds 600
        $c.Snap(6, $ptBatch.X, $ptBatch.Y)
        $c.ClickAt($ptBatch.X, $ptBatch.Y, 'Switch to Dark Slide (Pastel Color) for dark conference slides.', '이어서 다크 테마 슬라이드용 Dark Slide (Pastel Color)로 전환합니다.')
        [void]$pptObj.ExecuteRibbonAction('OnStylePresetDark')
        Start-Sleep -Milliseconds 900
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 3.8 powerpoint-overview & powerpoint-showcase (captured AFTER all 6 slides exist!) ---
        $sGrid.Select()
        try { $ppt.ActiveWindow.Selection.Unselect() } catch {}
        Reset-PowerPointSlideZoom
        Start-Sleep -Milliseconds 400
        $cOv = Start-FeatureClip -Id 'powerpoint-overview' -HostApp 'powerpoint' -MainHwnd $pHwnd -OfficePid $pPid `
            -TitleEn 'PowerPoint Overview: Dark Mode Slides, Reactions & 3D Proteins' `
            -TitleKo 'PowerPoint 개요: 다크 모드 슬라이드, 반응식 & 3D 단백질 발표' `
            -CaptionEn 'Browse the complete 6-slide presentation deck with dark-mode grids, reactions, and 3D proteins.' `
            -CaptionKo '다크 모드 그리드, 합성 반응식, 3D 단백질이 모두 담긴 6장 PowerPoint 발표 자료 전체 화면입니다.'
        $cOv.CaptureShot(@(
            (Join-Path $imagesDir 'powerpoint-showcase.png')
        ))
        $cOv.MoveTo($ptInsert.X, $ptInsert.Y, 5)
        $cOv.AddCue(1.5, 'Preview Slide 1 (Grid), Slide 3 (Reaction KET) & Slide 4 (Mol* 3D Protein).', '후보 그리드, 반응식 슬라이드, Mol* 3D 단백질 슬라이드를 순차 확인합니다.')
        $sRxn.Select(); Start-Sleep -Milliseconds 300; $cOv.Snap(6, -1, -1)
        $s3d.Select(); Start-Sleep -Milliseconds 400; $cOv.Snap(6, -1, -1)
        $sGrid.Select(); Start-Sleep -Milliseconds 300; $cOv.Snap(4, $ptBatch.X, $ptBatch.Y)
        Complete-FeatureClip $cOv
        }

        if ($Section -eq 'All' -or $Section -eq 'PowerPoint' -or $Section -eq 'UseCases') {
        # --- 3.9 powerpoint-slide-svg-animation ---
        $sSvg = $pres.Slides.Add($pres.Slides.Count + 1, 12)
        $sSvg.FollowMasterBackground = 0
        $sSvg.Background.Fill.Solid()
        $sSvg.Background.Fill.ForeColor.RGB = 0xFAF6F4 # Soft off-white #F4F6FA
        $tbSvgTitle = $sSvg.Shapes.AddTextbox(1, 36, 20, 888, 38)
        $tbSvgTitle.TextFrame.TextRange.Text = 'Step-by-Step SVG Vector Editing & Stage Animation'
        $tbSvgTitle.TextFrame.TextRange.Font.Name = 'Segoe UI'
        $tbSvgTitle.TextFrame.TextRange.Font.Size = 22
        $tbSvgTitle.TextFrame.TextRange.Font.Bold = -1
        $tbSvgTitle.TextFrame.TextRange.Font.Color.RGB = 0x2A170F
        $tbSvgSub = $sSvg.Shapes.AddTextbox(1, 36, 58, 888, 22)
        $tbSvgSub.TextFrame.TextRange.Text = 'Copy Vector SVG -> Paste onto Slide -> Convert to Shape -> Recolor Key Product & Arrow Paths'
        $tbSvgSub.TextFrame.TextRange.Font.Name = 'Segoe UI'
        $tbSvgSub.TextFrame.TextRange.Font.Size = 11.5
        $tbSvgSub.TextFrame.TextRange.Font.Color.RGB = 0x695547

        # Top-left original KET reference box
        $boxOrig = $sSvg.Shapes.AddShape(1, 36, 94, 888, 152)
        $boxOrig.Fill.Solid()
        $boxOrig.Fill.ForeColor.RGB = 0xFFFFFF
        $boxOrig.Line.ForeColor.RGB = 0xE2D5CB
        $lblOrig = $sSvg.Shapes.AddTextbox(1, 50, 100, 360, 22)
        $lblOrig.TextFrame.TextRange.Text = '1. Original Editable KET Scheme (Source)'
        $lblOrig.TextFrame.TextRange.Font.Name = 'Segoe UI'
        $lblOrig.TextFrame.TextRange.Font.Size = 10.5
        $lblOrig.TextFrame.TextRange.Font.Bold = -1
        $lblOrig.TextFrame.TextRange.Font.Color.RGB = 0x8A5A2B

        # Bottom editable vector stage box
        $boxVec = $sSvg.Shapes.AddShape(1, 36, 260, 888, 250)
        $boxVec.Fill.Solid()
        $boxVec.Fill.ForeColor.RGB = 0xFFFFFF
        $boxVec.Line.ForeColor.RGB = 0xC8A882
        $lblVec = $sSvg.Shapes.AddTextbox(1, 50, 268, 520, 22)
        $lblVec.TextFrame.TextRange.Text = '2. Pasted SVG -> Convert to Native PowerPoint Shapes (Highlight & Click Build)'
        $lblVec.TextFrame.TextRange.Font.Name = 'Segoe UI'
        $lblVec.TextFrame.TextRange.Font.Size = 10.5
        $lblVec.TextFrame.TextRange.Font.Bold = -1
        $lblVec.TextFrame.TextRange.Font.Color.RGB = 0x597E0D

        $sSvg.Select()
        Reset-PowerPointSlideZoom
        Start-Sleep -Milliseconds 400

        [void][Smiles2Img.Office.SafeClipboard]::SetText($sampleReactionKet)
        [void]$pptObj.ExecuteRibbonAction('OnPasteStructure')
        $picOrig = $sSvg.Shapes.Item($sSvg.Shapes.Count)
        $picOrig.LockAspectRatio = -1
        $picOrig.Height = 106
        if ($picOrig.Width -gt 780) { $picOrig.Width = 780 }
        $picOrig.Left = 480 - ($picOrig.Width / 2)
        $picOrig.Top = 126
        $picOrig.Select()
        Start-Sleep -Milliseconds 400

        $c = Start-FeatureClip -Id 'powerpoint-slide-svg-animation' -HostApp 'powerpoint' -MainHwnd $pHwnd -OfficePid $pPid `
            -TitleEn 'Use Case: Copy Vector SVG -> Convert to Editable PowerPoint Shapes' `
            -TitleKo '실전 시나리오: Copy Vector SVG -> 파워포인트 네이티브 도형 변환 및 단계 강조' `
            -CaptionEn 'Copy lossless SVG from a reaction scheme, paste onto a slide, convert to native vector shapes, and recolor key regions.' `
            -CaptionKo '반응식에서 [Copy Vector SVG]로 벡터를 복사해 슬라이드에 붙여넣은 뒤 네이티브 도형으로 변환해 핵심 결합·생성물을 강조합니다.'
        $c.Snap(6, $ptCopySvgP.X, $ptCopySvgP.Y)
        $c.ClickAt($ptCopySvgP.X, $ptCopySvgP.Y, 'Select the KET scheme and choose Copy Vector SVG from the Copy PNG arrow.', '반응식을 선택하고 Copy PNG 화살표에서 Copy Vector SVG를 고릅니다.')
        if ([LiveCaptureEngine]::SetRibbonSplitButtonExpanded($pHwnd, 'Copy PNG', $true)) {
            $c.Snap(5, $ptCopySvgP.X, $ptCopySvgP.Y)
            [void][LiveCaptureEngine]::SetRibbonSplitButtonExpanded($pHwnd, 'Copy PNG', $false)
        }
        [void]$pptObj.ExecuteRibbonAction('OnCopySvg')
        Start-Sleep -Milliseconds 400

        # Render the exact SVG XML from MoleculeRenderer and place it as a native Office SVG graphic
        $svgXml = [Smiles2Img.Rendering.MoleculeRenderer]::RenderSvg($sampleReactionKet, [Smiles2Img.Rendering.RenderOptions]::Default)
        $tmpSvgPath = Join-Path ([System.IO.Path]::GetTempPath()) ("s2i_slide_svg_" + [Guid]::NewGuid().ToString('N') + ".svg")
        [System.IO.File]::WriteAllText($tmpSvgPath, $svgXml, [System.Text.UTF8Encoding]::new($false))
        $svgPic = $sSvg.Shapes.AddPicture($tmpSvgPath, 0, -1, 120, 304)
        $svgPic.LockAspectRatio = -1
        $svgPic.Height = 148
        if ($svgPic.Width -gt 800) { $svgPic.Width = 800 }
        $svgPic.Left = 480 - ($svgPic.Width / 2)
        $svgPic.Top = 304
        $svgLeft = $svgPic.Left
        $svgWidth = $svgPic.Width
        $svgTop = $svgPic.Top
        $svgHeight = $svgPic.Height
        $svgPic.Select()
        Start-Sleep -Milliseconds 500
        $c.AddCue(1.8, 'Paste the scalable SVG graphic onto the slide and run Convert to Shape.', '슬라이드에 무손실 SVG 그래픽을 붙여넣고 도형으로 변환(Convert to Shape)을 실행합니다.')
        $c.Snap(6, (Scale-RefX $pHwnd 1380), (Scale-RefY $pHwnd 1250))

        # Convert native SVG graphic into individual editable PowerPoint Freeform vector shapes via SVGEdit
        $firstVecIdx = $sSvg.Shapes.Count
        try {
            $ppt.CommandBars.ExecuteMso('SVGEdit')
            Start-Sleep -Milliseconds 1200
        } catch {
            Write-Warning "SVGEdit failed: $($_.Exception.Message)"
        }

        # SVGEdit splits the SVG Graphic directly into native Freeform shapes starting at $firstVecIdx
        $recoloredCount = 0
        $prodNames = New-Object 'System.Collections.Generic.List[string]'
        $arrowMinX = $svgLeft + ($svgWidth * 0.598)
        $prodMinX  = $svgLeft + ($svgWidth * 0.66)
        $vecTotal = $sSvg.Shapes.Count - $firstVecIdx + 1
        for ($si = $firstVecIdx; $si -le $sSvg.Shapes.Count; $si++) {
            $sh = $sSvg.Shapes.Item($si)
            $centerX = $sh.Left + ($sh.Width / 2.0)
            if ($centerX -ge $prodMinX) {
                try {
                    if ($sh.Fill.Visible -ne 0) { $sh.Fill.ForeColor.RGB = 0x3D3DE1 } # Vivid crimson/coral (BGR #E13D3D)
                    if ($sh.Line.Visible -ne 0) { $sh.Line.ForeColor.RGB = 0x3D3DE1 }
                    $prodNames.Add($sh.Name)
                    $recoloredCount++
                } catch {}
            } elseif ($centerX -ge $arrowMinX) {
                try {
                    if ($sh.Fill.Visible -ne 0) { $sh.Fill.ForeColor.RGB = 0xD8631D } # Cobalt blue arrow (BGR #1D63D8)
                    if ($sh.Line.Visible -ne 0) { $sh.Line.ForeColor.RGB = 0xD8631D }
                    $recoloredCount++
                } catch {}
            }
        }
        Write-Host "    [SVG Convert] Split into $vecTotal native PowerPoint Freeform vector shapes; recolored $recoloredCount shapes." -ForegroundColor DarkCyan

        # Add clean stage footer pills beneath the 3 reaction zones
        $stages = @(
            @{ Text = 'Stage 1: Reactants (Click 1)';      X = 90;  W = 240; Bg = 0xF0E6DC; Fg = 0x473626 },
            @{ Text = 'Stage 2: Arrow (Wipe)';             X = 390; W = 175; Bg = 0xFBE9DA; Fg = 0xB84E10 },
            @{ Text = 'Stage 3: Highlighted Product (Click 3)'; X = 595; W = 290; Bg = 0xE2E2FE; Fg = 0x2626B9 }
        )
        foreach ($st in $stages) {
            $pill = $sSvg.Shapes.AddShape(5, $st.X, 468, $st.W, 28) # msoShapeRoundedRectangle
            $pill.Fill.Solid()
            $pill.Fill.ForeColor.RGB = $st.Bg
            $pill.Line.Visible = 0
            $pill.TextFrame.TextRange.Text = $st.Text
            $pill.TextFrame.TextRange.Font.Name = 'Segoe UI'
            $pill.TextFrame.TextRange.Font.Size = 10.5
            $pill.TextFrame.TextRange.Font.Bold = -1
            $pill.TextFrame.TextRange.Font.Color.RGB = $st.Fg
            $pill.TextFrame.TextRange.ParagraphFormat.Alignment = 2 # ppAlignCenter
        }
        try {
            if ($prodNames.Count -gt 1) {
                $prodGrp = $sSvg.Shapes.Range(@($prodNames)).Group()
                $prodGrp.Select()
            } else {
                $ppt.ActiveWindow.Selection.Unselect()
            }
        } catch {}
        Remove-Item -LiteralPath $tmpSvgPath -Force -ErrorAction SilentlyContinue
        Start-Sleep -Milliseconds 700
        $c.AddCue(2.4, 'Converted SVG paths are now native PowerPoint vector shapes—recolored and grouped by stage for animation.', '변환된 SVG 경로가 네이티브 파워포인트 도형으로 분리되어 단계별 색상 강조와 그룹 애니메이션이 가능합니다.')
        $c.CaptureShot(@())
        $c.Snap(14, -1, -1)
        Complete-FeatureClip $c
        }

        $pres.Saved = -1
        $pres.Close()
    } finally {
        try { $ppt.Quit() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
        Get-Process POWERPNT -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq '' } | Stop-Process -Force -ErrorAction SilentlyContinue
    }
}
