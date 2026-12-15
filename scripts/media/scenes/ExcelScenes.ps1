# =============================================================================
# 1. MICROSOFT EXCEL LIVE CAPTURE (11 Features + Ribbon + Showcase + Matrix)
# =============================================================================
if ($Section -eq 'All' -or $Section -eq 'Excel' -or $Section -eq 'UseCases') {
    Write-Host "`n=== [1/4] Capturing Live Microsoft Excel Features ===" -ForegroundColor Cyan
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $excel.DisplayAlerts = $false
    try {
        [void]$excel.RegisterXLL($distXll)
        $xHwnd = [IntPtr]$excel.Hwnd
        $xPid = [LiveCaptureEngine]::GetPidForHwnd($xHwnd)
        [void](Set-StandardHostWindow $xHwnd 'Excel')
        Start-Sleep -Milliseconds 700
        [void][LiveCaptureEngine]::SelectRibbonTab($xHwnd, 'SMILES')
        Start-Sleep -Milliseconds 600

        $ptInsertSmiles = [LiveCaptureEngine]::FindControlRelativeCenter($xHwnd, @('Insert / Edit Structure', 'Insert / Edit'))
        $ptMolstar      = [LiveCaptureEngine]::FindControlRelativeCenter($xHwnd, @('3D Structure (Mol*)'))
        $ptPaste        = [LiveCaptureEngine]::FindControlRelativeCenter($xHwnd, @('Paste Structure'))
        $ptCopySvg      = [LiveCaptureEngine]::FindControlRelativeCenter($xHwnd, @('Copy PNG'))
        $ptMolInfo      = [LiveCaptureEngine]::FindControlRelativeCenter($xHwnd, @('Molecule Info'))
        $ptBatch        = [LiveCaptureEngine]::FindControlRelativeCenter($xHwnd, @('Style Presets'))
        $ptDiag         = [LiveCaptureEngine]::FindControlRelativeCenter($xHwnd, @('Diagnostics'))
        $ptAbout        = [LiveCaptureEngine]::FindControlRelativeCenter($xHwnd, @('About func_SMILES2IMG'))

        $wb = $excel.Workbooks.Add()
        try { $excel.ActiveWindow.Zoom = 85 } catch {}
        if ($Section -eq 'All' -or $Section -eq 'Excel') {
        # --- 1.1 excel-overview ---
        $ws = $wb.ActiveSheet
        $ws.Name = 'Compounds'
        $ws.Range('A1:F1').Value2 = @('Compound', 'SMILES', '2D Structure (=SMILES2IMG)', 'Formula', 'MW (g/mol)', 'LogP')
        $ws.Range('A1:F1').Font.Bold = $true
        $ws.Range('A1:F1').Interior.Color = 0xD1FAE5
        $ws.Columns.Item(1).ColumnWidth = 12
        $ws.Columns.Item(2).ColumnWidth = 36
        $ws.Columns.Item(3).ColumnWidth = 22
        $ws.Columns.Item(4).ColumnWidth = 11
        $ws.Columns.Item(5).ColumnWidth = 12
        $ws.Columns.Item(6).ColumnWidth = 10
        $rows = @(
            @('Aspirin', $aspirinSmiles),
            @('Caffeine', $caffeineSmiles),
            @('Ibuprofen', $ibuprofenSmiles),
            @('Paracetamol', $paracetamolSmiles)
        )
        for ($i = 0; $i -lt $rows.Count; $i++) {
            $r = $i + 2
            $ws.Cells.Item($r, 1).Value2 = $rows[$i][0]
            $ws.Cells.Item($r, 2).Value2 = $rows[$i][1]
            $ws.Rows.Item($r).RowHeight = 52
        }

        $c = Start-FeatureClip -Id 'excel-overview' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Excel Overview: In-Cell Structure & Property Tables' `
            -TitleKo 'Excel 개요: 셀 안 화학 구조식 & 물성 표 자동 생성' `
            -CaptionEn 'Type =SMILES2IMG(B2), =SMILES2MW(B2), and =SMILES2LOGP(B2) in Microsoft Excel.' `
            -CaptionKo '엑셀 셀에 =SMILES2IMG(B2), =SMILES2MW(B2), =SMILES2LOGP(B2)를 입력해 구조식 표를 완성합니다.'
        $c.Snap(4, $ptInsertSmiles.X, $ptInsertSmiles.Y)
        $c.AddCue(1.6, 'Enter =SMILES2IMG(B2) to render crisp 2D structures inside Excel cells.', '=SMILES2IMG(B2) 수식으로 셀 안에 2D 화학 구조식을 렌더링합니다.')
        [void]$ws.Range('C2').Select()
        $ws.Range('C2').Formula2 = '=SMILES2IMG(B2)'
        $ws.Range('D2').Formula2 = '=SMILES2FORMULA(B2)'
        $ws.Range('E2').Formula2 = '=SMILES2MW(B2)'
        $ws.Range('F2').Formula2 = '=SMILES2LOGP(B2)'
        Start-Sleep -Seconds 2
        $c.Snap(5, (Scale-RefX $xHwnd 520), (Scale-RefY $xHwnd 520))
        $c.AddCue(1.6, 'Fill formulas down to populate Aspirin, Caffeine, Ibuprofen & Paracetamol.', '수식을 아래로 채우면 모든 화합물의 구조식·분자량·LogP가 즉시 채워집니다.')
        for ($r = 3; $r -le 5; $r++) {
            $ws.Range("C$r").Formula2 = "=SMILES2IMG(B$r)"
            $ws.Range("D$r").Formula2 = "=SMILES2FORMULA(B$r)"
            $ws.Range("E$r").Formula2 = "=SMILES2MW(B$r)"
            $ws.Range("F$r").Formula2 = "=SMILES2LOGP(B$r)"
            Start-Sleep -Milliseconds 600
            $c.Snap(4, (Scale-RefX $xHwnd 520), (Scale-RefY $xHwnd (520 + ($r - 2) * 85)))
        }
        Start-Sleep -Seconds 1
        Select-ExcelCell $excel $ws 'C2' 400
        $c.CaptureShot(@(
            (Join-Path $imagesDir 'excel-showcase.png')
        ))
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 1.2 excel-formula-table ---
        $c = Start-FeatureClip -Id 'excel-formula-table' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Recipe: Build a SMILES Structure Table (=SMILES2IMG)' `
            -TitleKo '레시피: SMILES 목록으로 구조식 표 만들기 (=SMILES2IMG)' `
            -CaptionEn 'Scale cell row height and fill down =SMILES2IMG(B2) across rows.' `
            -CaptionKo '행 높이를 조절하고 =SMILES2IMG(B2) 수식을 아래로 채워 구조식 표를 만듭니다.'
        $ws.Range('C2:C5').ClearContents()
        Select-ExcelCell $excel $ws 'C2' 350
        $c.Snap(4, (Scale-RefX $xHwnd 520), (Scale-RefY $xHwnd 520))
        $c.ClickAt((Scale-RefX $xHwnd 520), (Scale-RefY $xHwnd 520), 'Select cell C2 and type =SMILES2IMG(B2).', 'C2 셀에 =SMILES2IMG(B2)를 입력합니다.')
        $ws.Range('C2').Formula2 = '=SMILES2IMG(B2)'
        Start-Sleep -Seconds 2
        $c.Snap(5, (Scale-RefX $xHwnd 520), (Scale-RefY $xHwnd 520))
        $c.AddCue(1.6, 'Fill down C2:C5 for Aspirin, Caffeine, Ibuprofen, and Paracetamol.', 'C2:C5 범위로 수식을 복사해 모든 행을 렌더링합니다.')
        for ($r = 3; $r -le 5; $r++) {
            $ws.Range("C$r").Formula2 = "=SMILES2IMG(B$r)"
            Start-Sleep -Milliseconds 500
            $c.Snap(4, (Scale-RefX $xHwnd 520), (Scale-RefY $xHwnd (520 + ($r - 2) * 85)))
        }
        Start-Sleep -Seconds 1
        Select-ExcelCell $excel $ws 'C3' 400
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 1.3 excel-name-cas ---
        $wsName = $wb.Worksheets.Add()
        $wsName.Name = 'NameAndCAS'
        $wsName.Range('A1:D1').Value2 = @('Input (Name / CAS / Solvent)', 'Structure (=SMILES2IMG(NAME2SMILES))', 'Canonical SMILES (=NAME2SMILES)', 'MW')
        $wsName.Range('A1:D1').Font.Bold = $true
        $wsName.Range('A1:D1').Interior.Color = 0xE0F2FE
        $wsName.Columns.Item(1).ColumnWidth = 22
        $wsName.Columns.Item(2).ColumnWidth = 22
        $wsName.Columns.Item(3).ColumnWidth = 30
        $wsName.Columns.Item(4).ColumnWidth = 12
        $nameInputs = @('Aspirin', '50-78-2', 'Caffeine', 'THF')
        for ($i = 0; $i -lt $nameInputs.Count; $i++) {
            $r = $i + 2
            $wsName.Cells.Item($r, 1).Value2 = $nameInputs[$i]
            $wsName.Rows.Item($r).RowHeight = 52
        }
        $c = Start-FeatureClip -Id 'excel-name-cas' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Recipe: Render Structures from Chemical Names & CAS Numbers' `
            -TitleKo '레시피: 화합물 이름·CAS 번호·실험실 약어로 구조식 그리기' `
            -CaptionEn 'Bridge names, solvents, and CAS numbers with =NAME2SMILES(A2) into =SMILES2IMG(C2) or =SMILES2IMG(NAME2SMILES(A2)).' `
            -CaptionKo '=NAME2SMILES(A2)로 시약 이름·CAS 번호를 SMILES로 변환해 =SMILES2IMG()와 물성 수식에 바로 연결합니다.'
        Select-ExcelCell $excel $wsName 'B2' 350
        $c.Snap(4, (Scale-RefX $xHwnd 480), (Scale-RefY $xHwnd 520))
        $c.AddCue(1.8, 'Type =SMILES2IMG(NAME2SMILES(A2)) for Aspirin, CAS 50-78-2, Caffeine, and THF.', 'Aspirin, 50-78-2, Caffeine, THF에 =SMILES2IMG(NAME2SMILES(A2))를 적용합니다.')
        for ($r = 2; $r -le 5; $r++) {
            $wsName.Range("B$r").Formula2 = "=SMILES2IMG(NAME2SMILES(A$r))"
            $wsName.Range("C$r").Formula2 = "=NAME2SMILES(A$r)"
            $wsName.Range("D$r").Formula2 = "=SMILES2MW(C$r)"
            Start-Sleep -Milliseconds 600
            $c.Snap(4, (Scale-RefX $xHwnd 480), (Scale-RefY $xHwnd (520 + ($r - 2) * 85)))
        }
        Start-Sleep -Seconds 1
        Select-ExcelCell $excel $wsName 'B2' 400
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 1.4 excel-style-matrix ---
        $wsStyle = $wb.Worksheets.Add()
        $wsStyle.Name = 'StyleMatrix'
        $wsStyle.Range('A1:F1').Value2 = @('Style Preset', 'Formula Syntax', 'Aspirin', 'Caffeine', 'Ibuprofen', 'Nicotine')
        $wsStyle.Range('A1:F1').Font.Bold = $true
        $wsStyle.Range('A1:F1').Interior.Color = 0xEDE9FE
        $wsStyle.Columns.Item(1).ColumnWidth = 20
        $wsStyle.Columns.Item(2).ColumnWidth = 38
        $wsStyle.Range('B2:B6').Font.Size = 9.5
        for ($col = 3; $col -le 6; $col++) { $wsStyle.Columns.Item($col).ColumnWidth = 15 }
        $styleMols = @($aspirinSmiles, $caffeineSmiles, $ibuprofenSmiles, $nicotineSmiles)
        $styleDefs = @(
            @{ Label = 'Standard Color';        Style = '';                       Hl = '';         Dark = $false; Display = '=SMILES2IMG(smiles)' },
            @{ Label = 'ACS Journal (1996 B&W)'; Style = 'preset=acs';              Hl = '';         Dark = $false; Display = '=SMILES2IMG(smiles, "preset=acs")' },
            @{ Label = 'Highlight Benzene';        Style = '';                        Hl = 'c1ccccc1'; Dark = $false; Display = '=SMILES2IMG(smiles, , "c1ccccc1")' },
            @{ Label = 'Dark Slide (Pastel)';      Style = 'preset=dark bg=#1E293B';  Hl = '';         Dark = $true;  Display = '=SMILES2IMG(smiles, "preset=dark bg=#1E293B")' },
            @{ Label = 'NMR Atom # & Stereo';   Style = 'label=num,stereo';       Hl = '';         Dark = $false; Display = '=SMILES2IMG(smiles, "label=num,stereo")' }
        )
        for ($rIdx = 0; $rIdx -lt $styleDefs.Count; $rIdx++) {
            $rowNum = $rIdx + 2
            $sd = $styleDefs[$rIdx]
            $wsStyle.Rows.Item($rowNum).RowHeight = 44
            $wsStyle.Cells.Item($rowNum, 1).Value2 = $sd.Label
            $wsStyle.Cells.Item($rowNum, 2).NumberFormat = '@'
            $wsStyle.Cells.Item($rowNum, 2).Value2 = $sd.Display
        }
        $c = Start-FeatureClip -Id 'excel-style-matrix' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Recipe: ACS B&W, Highlighting, Dark Mode & Atom Numbering' `
            -TitleKo '레시피: 논문 흑백(ACS), 작용기 강조, 다크 모드, 원자 번호 스타일' `
            -CaptionEn 'Customize key=value [style] options and SMARTS [highlight] per cell.' `
            -CaptionKo '2번째 [style](key=value)과 3번째 [highlight](SMARTS) 인수로 셀별 스타일을 지정합니다.'
        Select-ExcelCell $excel $wsStyle 'C2' 300
        $c.Snap(4, (Scale-RefX $xHwnd 650), (Scale-RefY $xHwnd 500))
        $c.AddCue(1.8, 'Compare Standard Color, ACS B&W, Benzene Highlight, Dark Mode, and Atom #.', '표준 컬러, ACS 흑백, 벤젠 강조, 다크 모드, 원자 번호 5종 스타일을 렌더링합니다.')
        for ($rIdx = 0; $rIdx -lt $styleDefs.Count; $rIdx++) {
            $rowNum = $rIdx + 2
            $sd = $styleDefs[$rIdx]
            for ($mIdx = 0; $mIdx -lt $styleMols.Count; $mIdx++) {
                $colNum = $mIdx + 3
                $sm = $styleMols[$mIdx]
                if ($sd.Hl) {
                    $wsStyle.Cells.Item($rowNum, $colNum).Formula2 = if ($sd.Style) { "=SMILES2IMG(`"$sm`", `"$($sd.Style)`", `"$($sd.Hl)`")" } else { "=SMILES2IMG(`"$sm`", , `"$($sd.Hl)`")" }
                } elseif ($sd.Style) {
                    $wsStyle.Cells.Item($rowNum, $colNum).Formula2 = "=SMILES2IMG(`"$sm`", `"$($sd.Style)`")"
                } else {
                    $wsStyle.Cells.Item($rowNum, $colNum).Formula2 = "=SMILES2IMG(`"$sm`")"
                }
            }
            if ($sd.Dark) {
                $wsStyle.Range("C${rowNum}:F${rowNum}").Interior.Color = 0x3B291E # Dark slate BGR
            }
            Start-Sleep -Milliseconds 650
            $c.Snap(4, (Scale-RefX $xHwnd 700), (Scale-RefY $xHwnd (460 + $rIdx * 70)))
        }
        Start-Sleep -Seconds 1
        $excel.ActiveWindow.ScrollRow = 1
        $excel.ActiveWindow.ScrollColumn = 1
        Select-ExcelCell $excel $wsStyle 'C3' 420
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 1.5 excel-reactions-ket (Reaction SMILES >> & >reagent> via =SMILES2IMG) ---
        $wsKet = $wb.Worksheets.Add()
        $wsKet.Name = 'Reactions'
        $wsKet.Range('A1:C1').Value2 = @('Reaction SMILES (>> / >reagent>)', 'Rendered Reaction (=SMILES2IMG)', 'Notes')
        $wsKet.Range('A1:C1').Font.Bold = $true
        $wsKet.Columns.Item(1).ColumnWidth = 34
        $wsKet.Columns.Item(2).ColumnWidth = 44
        $wsKet.Columns.Item(3).ColumnWidth = 24
        $wsKet.Rows.Item(2).RowHeight = 105
        $wsKet.Rows.Item(3).RowHeight = 90
        $aspirinRxnSmiles = 'O=C(O)c1ccccc1O.CC(=O)OC(=O)C>>CC(=O)Oc1ccccc1C(=O)O'
        $fischerRxnSmiles = 'CC(=O)O.OCC>[H+]>CC(=O)OCC.O'
        $wsKet.Range('A2').Value2 = $aspirinRxnSmiles
        $wsKet.Range('A3').Value2 = $fischerRxnSmiles
        Select-ExcelCell $excel $wsKet 'B2' 350
        $c = Start-FeatureClip -Id 'excel-reactions-ket' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Recipe: Reaction SMILES Schemes (=SMILES2IMG & Ketcher)' `
            -TitleKo '레시피: 반응 SMILES 도식 (=SMILES2IMG & Ketcher)' `
            -CaptionEn 'Render >> and >reagent> reaction SMILES directly in Excel cells and edit in Ketcher.' `
            -CaptionKo '엑셀 셀에서 >> 및 >촉매> 반응 SMILES를 =SMILES2IMG로 바로 렌더링하고 Ketcher로 편집합니다.'
        $c.Snap(4, (Scale-RefX $xHwnd 550), (Scale-RefY $xHwnd 560))
        $c.ClickAt($ptInsertSmiles.X, $ptInsertSmiles.Y, 'Open Ketcher 2D editor to inspect or sketch the Aspirin acetylation reaction.', 'Ketcher 2D 편집기를 열어 살리실산 아세틸화 반응식을 확인합니다.')
        $c.RunWithModal('Ketcher', 2000, {
            Show-LiveKetcherOverHost -OwnerHwnd $xHwnd -Context 'B2' -InitialInput $aspirinRxnSmiles -HoldMs 2000
        }, 'Apply the salicylic acid + acetic anhydride reaction SMILES back to B2.', 'Apply를 눌러 B2 셀에 =SMILES2IMG(A2) 반응식을 삽입합니다.')
        $wsKet.Range('B2').Formula2 = '=SMILES2IMG(A2)'
        $wsKet.Range('C2').Value2 = 'Aspirin Synthesis (>>)'
        $wsKet.Range('B3').Formula2 = '=SMILES2IMG(A3)'
        $wsKet.Range('C3').Value2 = 'Fischer Esterification (>H+>)'
        Start-Sleep -Seconds 2
        Select-ExcelCell $excel $wsKet 'B2' 400
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 1.6 excel-ribbon-tools ---
        Select-ExcelCell $excel $ws 'C2' 350
        $c = Start-FeatureClip -Id 'excel-ribbon-tools' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Excel Ribbon Tools: Copy PNG, Styles & About func_SMILES2IMG' `
            -TitleKo 'Excel 리본 도구: 구조 복사, Styles, About func_SMILES2IMG' `
            -CaptionEn 'Restyle sheet structures to ACS B&W, copy vector SVG, or inspect diagnostics and About.' `
            -CaptionKo '시트 전체를 ACS 흑백 스타일로 일괄 전환하고 SVG 복사와 정보 창을 확인합니다.'
        $c.Snap(4, $ptCopySvg.X, $ptCopySvg.Y)
        $c.ClickAt($ptCopySvg.X, $ptCopySvg.Y, 'From the Copy PNG arrow, choose Copy Vector SVG.', 'Copy PNG 화살표에서 Copy Vector SVG를 선택합니다.')
        if ([LiveCaptureEngine]::SetRibbonSplitButtonExpanded($xHwnd, 'Copy PNG', $true)) {
            $c.Snap(5, $ptCopySvg.X, $ptCopySvg.Y)
            [void][LiveCaptureEngine]::SetRibbonSplitButtonExpanded($xHwnd, 'Copy PNG', $false)
        }
        [void]$excel.Run('CopySelectedMoleculeSvgCommand')
        Start-Sleep -Milliseconds 400
        $c.Snap(4, $ptCopySvg.X, $ptCopySvg.Y)
        $c.ClickAt($ptBatch.X, $ptBatch.Y, 'Click Style Presets -> ACS Journal (1996 B&W) to restyle the sheet.', 'Style Presets -> ACS Journal (1996 B&W)로 시트 전체를 흑백 변환합니다.')
        [void]$excel.Run('StylePresetAcsCommand')
        Start-Sleep -Seconds 2
        $c.CaptureShot(@())
        $c.Snap(6, (Scale-RefX $xHwnd 520), (Scale-RefY $xHwnd 520))
        $c.ClickAt($ptAbout.X, $ptAbout.Y, "Open About func_SMILES2IMG to verify version v$addinVersion and update status.", "About func_SMILES2IMG 창에서 v$addinVersion 버전과 라이선스를 확인합니다.")
        $c.RunWithModal('About func_SMILES2IMG', 2200, {
            Show-LiveAboutOverHost -OwnerHwnd $xHwnd -HoldMs 2200
        }, 'Inspect Third-Party Components, License Notices & Check for Updates.', '구성요소·라이선스 전문·업데이트 확인을 실행할 수 있습니다.')
        $c.Snap(5, -1, -1)
        Complete-FeatureClip $c
        # Restore color on sheet 1
        $ws.Range('C2:C5').Select()
        [void]$excel.Run('StylePresetStandardCommand')
        Start-Sleep -Seconds 1

        # --- 1.7 excel-legacy-float ---
        $wsFloat = $wb.Worksheets.Add()
        $wsFloat.Name = 'LegacyFloat'
        $wsFloat.Range('A1:D1').Value2 = @('Compound / SMILES', 'Floating Picture (=SMILES2IMG.FLOAT)', 'Name Lookup (.FLOAT)', 'MW')
        $wsFloat.Range('A1:D1').Font.Bold = $true
        $wsFloat.Columns.Item(1).ColumnWidth = 26
        $wsFloat.Columns.Item(2).ColumnWidth = 28
        $wsFloat.Columns.Item(3).ColumnWidth = 26
        $wsFloat.Columns.Item(4).ColumnWidth = 14
        $wsFloat.Range('A2').Value2 = $aspirinSmiles
        $wsFloat.Range('A3').Value2 = $caffeineSmiles
        $wsFloat.Rows.Item(2).RowHeight = 76
        $wsFloat.Rows.Item(3).RowHeight = 76
        $c = Start-FeatureClip -Id 'excel-legacy-float' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Excel 2016–2021 Compatibility (.FLOAT Formulas)' `
            -TitleKo '구버전 Excel 2016–2021 호환 (.FLOAT 수식)' `
            -CaptionEn 'Use =SMILES2IMG.FLOAT (including NAME2SMILES / INCHI2SMILES bridges) on Excel 2016-2021.' `
            -CaptionKo 'Excel 2016~2021에서는 =SMILES2IMG.FLOAT를 사용해 셀 크기에 맞춰 움직이는 그림을 만듭니다.'
        Select-ExcelCell $excel $wsFloat 'B2' 350
        $c.Snap(4, (Scale-RefX $xHwnd 520), (Scale-RefY $xHwnd 520))
        $c.ClickAt((Scale-RefX $xHwnd 520), (Scale-RefY $xHwnd 520), 'Enter =SMILES2IMG.FLOAT(A2) and =SMILES2IMG.FLOAT(NAME2SMILES("Aspirin")) in Row 2.', '2행에 =SMILES2IMG.FLOAT(A2)와 =SMILES2IMG.FLOAT(NAME2SMILES("Aspirin"))을 입력합니다.')
        Invoke-ComRetry { $wsFloat.Range('B2').Formula2 = '=SMILES2IMG.FLOAT(A2)' }
        Invoke-ComRetry { $wsFloat.Range('C2').Formula2 = '=SMILES2IMG.FLOAT(NAME2SMILES("Aspirin"))' }
        Invoke-ComRetry { $wsFloat.Range('D2').Formula2 = '=SMILES2MW(A2)' }
        Start-Sleep -Seconds 1
        $c.Snap(5, (Scale-RefX $xHwnd 860), (Scale-RefY $xHwnd 520))
        $c.ClickAt((Scale-RefX $xHwnd 520), (Scale-RefY $xHwnd 620), 'Fill Row 3 with =SMILES2IMG.FLOAT(A3) and =SMILES2IMG.FLOAT(NAME2SMILES("Caffeine")).', '3행에도 =SMILES2IMG.FLOAT(A3)와 =SMILES2IMG.FLOAT(NAME2SMILES("Caffeine"))을 채웁니다.')
        Invoke-ComRetry { $wsFloat.Range('B3').Formula2 = '=SMILES2IMG.FLOAT(A3)' }
        Invoke-ComRetry { $wsFloat.Range('C3').Formula2 = '=SMILES2IMG.FLOAT(NAME2SMILES("Caffeine"))' }
        Invoke-ComRetry { $wsFloat.Range('D3').Formula2 = '=SMILES2MW(A3)' }
        Start-Sleep -Seconds 2
        Select-ExcelCell $excel $wsFloat 'B2' 400
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 1.8 excel-cheminformatics ---
        $wsChem = $wb.Worksheets.Add()
        $wsChem.Name = 'Cheminformatics'
        $wsChem.Range('A1:J1').Value2 = @('Name', 'SMILES', 'Structure', 'MW', 'ExactMass', 'LogP', 'TPSA', 'Rings', 'Aromatic', 'Fsp3')
        $wsChem.Range('A1:J1').Font.Bold = $true
        $wsChem.Range('A1:J1').Interior.Color = 0xDCFCE7
        $wsChem.Columns.Item(1).ColumnWidth = 10
        $wsChem.Columns.Item(2).ColumnWidth = 23
        $wsChem.Range('B2:B5').Font.Size = 8.5
        $wsChem.Columns.Item(3).ColumnWidth = 14
        $wsChem.Columns.Item(4).ColumnWidth = 8.5
        $wsChem.Columns.Item(5).ColumnWidth = 9.5
        $wsChem.Columns.Item(6).ColumnWidth = 6.5
        $wsChem.Columns.Item(7).ColumnWidth = 6.5
        $wsChem.Columns.Item(8).ColumnWidth = 6
        $wsChem.Columns.Item(9).ColumnWidth = 8
        $wsChem.Columns.Item(10).ColumnWidth = 6.5
        $chemMols = @(
            @('Aspirin', $aspirinSmiles),
            @('Caffeine', $caffeineSmiles),
            @('Ibuprofen', $ibuprofenSmiles),
            @('Nicotine', $nicotineSmiles)
        )
        for ($i = 0; $i -lt $chemMols.Count; $i++) {
            $r = $i + 2
            $wsChem.Rows.Item($r).RowHeight = 52
            $wsChem.Cells.Item($r, 1).Value2 = $chemMols[$i][0]
            $wsChem.Cells.Item($r, 2).Value2 = $chemMols[$i][1]
        }
        $c = Start-FeatureClip -Id 'excel-cheminformatics' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Recipe: MW, Exact Mass, LogP, TPSA & 3D Complexity' `
            -TitleKo '레시피: 분자량, 정밀질량, LogP, TPSA & 3D 복잡도' `
            -CaptionEn 'Compute physicochemical and 3D complexity descriptors locally offline.' `
            -CaptionKo '로컬 오프라인으로 분자량·LogP·TPSA·고리 수·Fsp3를 계산합니다.'
        Select-ExcelCell $excel $wsChem 'D2' 350
        $c.Snap(4, (Scale-RefX $xHwnd 650), (Scale-RefY $xHwnd 500))
        $c.AddCue(1.8, 'Compute structures, MW, Exact Mass, LogP, TPSA & Fsp3 row by row.', '구조식과 분자량·정밀질량·LogP·TPSA·Fsp3를 순차 계산합니다.')
        for ($r = 2; $r -le 5; $r++) {
            $wsChem.Range("C$r").Formula2 = "=SMILES2IMG(B$r)"
            $wsChem.Range("D$r").Formula2 = "=SMILES2MW(B$r)"
            $wsChem.Range("E$r").Formula2 = "=SMILES2EXACTMASS(B$r)"
            $wsChem.Range("F$r").Formula2 = "=SMILES2LOGP(B$r)"
            $wsChem.Range("G$r").Formula2 = "=SMILES2TPSA(B$r)"
            $wsChem.Range("H$r").Formula2 = "=SMILES2RINGS(B$r)"
            $wsChem.Range("I$r").Formula2 = "=SMILES2AROMATIC(B$r)"
            $wsChem.Range("J$r").Formula2 = "=SMILES2FSP3(B$r)"
            Start-Sleep -Milliseconds 500
            $c.Snap(4, (Scale-RefX $xHwnd (580 + ($r - 2) * 140)), (Scale-RefY $xHwnd (490 + ($r - 2) * 80)))
        }
        Start-Sleep -Seconds 1
        $excel.ActiveWindow.ScrollColumn = 1
        $excel.ActiveWindow.ScrollRow = 1
        Select-ExcelCell $excel $wsChem 'D2' 420
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 1.9 excel-sar-screening ---
        $wsSar = $wb.Worksheets.Add()
        $wsSar.Name = 'SARScreening'
        $wsSar.Range('A1:E1').Value2 = @('Compound', 'SMILES', 'Highlight (c1ccccc1)', 'Has Benzene (=SMILES.MATCH)', 'Has Carboxyl (=SMILES.MATCH)')
        $wsSar.Range('A1:E1').Font.Bold = $true
        $wsSar.Columns.Item(1).ColumnWidth = 11
        $wsSar.Columns.Item(2).ColumnWidth = 35
        $wsSar.Columns.Item(3).ColumnWidth = 20
        $wsSar.Columns.Item(4).ColumnWidth = 22
        $wsSar.Columns.Item(5).ColumnWidth = 22
        for ($i = 0; $i -lt $chemMols.Count; $i++) {
            $r = $i + 2
            $wsSar.Rows.Item($r).RowHeight = 52
            $wsSar.Cells.Item($r, 1).Value2 = $chemMols[$i][0]
            $wsSar.Cells.Item($r, 2).Value2 = $chemMols[$i][1]
        }
        $c = Start-FeatureClip -Id 'excel-sar-screening' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Recipe: Substructure Search (SMILES.MATCH) & Scaffold Highlighting' `
            -TitleKo '레시피: 부분구조 검색(SMILES.MATCH) & 골격 하이라이트 스크리닝' `
            -CaptionEn 'Filter scaffolds with =SMILES.MATCH and highlight matching rings with the 3rd [highlight] argument.' `
            -CaptionKo '=SMILES.MATCH로 골격 포함 여부를 판별하고 3번째 [highlight] 인수로 매칭 고리를 강조합니다.'
        Select-ExcelCell $excel $wsSar 'C2' 350
        $c.Snap(4, (Scale-RefX $xHwnd 600), (Scale-RefY $xHwnd 500))
        $c.AddCue(1.8, 'Run =SMILES.MATCH(B2,"c1ccccc1") and highlight benzene rings across rows.', '=SMILES.MATCH 부분구조 검색과 하이라이트 이미지를 순차 생성합니다.')
        for ($r = 2; $r -le 5; $r++) {
            $wsSar.Range("C$r").Formula2 = "=SMILES2IMG(B$r, , `"c1ccccc1`")"
            $wsSar.Range("D$r").Formula2 = "=SMILES.MATCH(B$r, `"c1ccccc1`")"
            $wsSar.Range("E$r").Formula2 = "=SMILES.MATCH(B$r, `"C(=O)O`")"
            Start-Sleep -Milliseconds 500
            $c.Snap(4, (Scale-RefX $xHwnd 720), (Scale-RefY $xHwnd (490 + ($r - 2) * 80)))
        }
        Start-Sleep -Seconds 1
        $excel.ActiveWindow.ScrollColumn = 1
        $excel.ActiveWindow.ScrollRow = 1
        Select-ExcelCell $excel $wsSar 'D2' 420
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 1.10 excel-conversions ---
        $wsConv = $wb.Worksheets.Add()
        $wsConv.Name = 'Conversions'
        $wsConv.Range('A1:E1').Value2 = @('Input Name/CAS', 'SMILES (=NAME2SMILES)', 'Standard InChI (=SMILES2INCHI)', 'InChIKey (=INCHI2INCHIKEY)', 'Bridge (=SMILES2IMG(INCHI2SMILES))')
        $wsConv.Range('A1:E1').Font.Bold = $true
        $wsConv.Columns.Item(1).ColumnWidth = 14
        $wsConv.Columns.Item(2).ColumnWidth = 22
        $wsConv.Columns.Item(3).ColumnWidth = 34
        $wsConv.Columns.Item(4).ColumnWidth = 28
        $wsConv.Columns.Item(5).ColumnWidth = 19
        $wsConv.Range('C:D').Font.Size = 9
        $wsConv.Range('C:D').WrapText = $true
        $wsConv.Range('A2').Value2 = '50-78-2'
        $wsConv.Range('A3').Value2 = 'Ibuprofen'
        $wsConv.Range('A4').Value2 = 'Caffeine'
        for ($r = 2; $r -le 4; $r++) { $wsConv.Rows.Item($r).RowHeight = 68 }
        $c = Start-FeatureClip -Id 'excel-conversions' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Recipe: Convert Between Name, CAS, SMILES, InChI & InChIKey' `
            -TitleKo '레시피: 이름 · CAS · SMILES · InChI · InChIKey 상호 변환' `
            -CaptionEn 'Cross-convert chemical identifiers and bridge IUPAC InChI strings cleanly via INCHI2SMILES and INCHI2INCHIKEY.' `
            -CaptionKo 'CAS 번호, SMILES, InChI, InChIKey를 상호 변환하고 INCHI2SMILES 브리지로 구조식을 렌더링합니다.'
        Select-ExcelCell $excel $wsConv 'B2' 350
        $c.Snap(4, (Scale-RefX $xHwnd 480), (Scale-RefY $xHwnd 500))
        $c.AddCue(1.8, 'Convert CAS 50-78-2, Ibuprofen & Caffeine into SMILES, InChI & InChIKey.', 'CAS 50-78-2, Ibuprofen, Caffeine을 SMILES·InChI·InChIKey로 순차 변환합니다.')
        for ($r = 2; $r -le 4; $r++) {
            $wsConv.Range("B$r").Formula2 = "=NAME2SMILES(A$r)"
            $wsConv.Range("C$r").Formula2 = "=SMILES2INCHI(B$r)"
            $wsConv.Range("D$r").Formula2 = "=INCHI2INCHIKEY(C$r)"
            $wsConv.Range("E$r").Formula2 = "=SMILES2IMG(INCHI2SMILES(C$r))"
            Start-Sleep -Milliseconds 600
            $c.Snap(4, (Scale-RefX $xHwnd 780), (Scale-RefY $xHwnd (490 + ($r - 2) * 90)))
        }
        Start-Sleep -Seconds 1
        $excel.ActiveWindow.ScrollColumn = 1
        $excel.ActiveWindow.ScrollRow = 1
        Select-ExcelCell $excel $wsConv 'D2' 420
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c
        }

        if ($Section -eq 'All' -or $Section -eq 'Excel' -or $Section -eq 'UseCases') {
        # --- 1.12 excel-usecase-eln-stoichiometry ---
        $wsEln = Invoke-ComRetry { $wb.Worksheets.Add() }
        Invoke-ComRetry { $wsEln.Name = 'ELNStoichiometry' }
        Invoke-ComRetry { $wsEln.Activate() }
        try { $excel.ActiveWindow.Zoom = 85 } catch {}
        $wsEln.Range('A1:G1').Value2 = @('Reagent / CAS', 'SMILES (=NAME2SMILES)', 'Structure (=SMILES2IMG)', 'MW (=SMILES2MW)', 'Eq.', 'mmol', 'Mass (mg)')
        $wsEln.Range('A1:G1').Font.Bold = $true
        $wsEln.Range('A1:G1').Interior.Color = 0xEFE7DC
        $wsEln.Columns.Item(1).ColumnWidth = 17
        $wsEln.Columns.Item(2).ColumnWidth = 23
        $wsEln.Columns.Item(3).ColumnWidth = 22
        $wsEln.Columns.Item(4).ColumnWidth = 17
        $wsEln.Columns.Item(5).ColumnWidth = 7
        $wsEln.Columns.Item(6).ColumnWidth = 9
        $wsEln.Columns.Item(7).ColumnWidth = 13
        $wsEln.Range('B2:B4').Font.Size = 9
        $wsEln.Range('A2').Value2 = 'Salicylic Acid'
        $wsEln.Range('A3').Value2 = 'Acetic Anhydride'
        $wsEln.Range('A4').Value2 = '50-78-2'
        $wsEln.Range('E2').Value2 = 1.0
        $wsEln.Range('E3').Value2 = 1.5
        $wsEln.Range('E4').Value2 = 1.0
        $wsEln.Range('F2').Value2 = 5.0
        $wsEln.Range('F2').Interior.Color = 0xCCF5FF
        $wsEln.Range('F2').Font.Bold = $true
        $wsEln.Range('G2:G4').NumberFormat = '0.0 "mg"'
        $wsEln.Range('D2:D4').NumberFormat = '0.00'
        for ($r = 2; $r -le 4; $r++) { $wsEln.Rows.Item($r).RowHeight = 68 }
        $c = Start-FeatureClip -Id 'excel-usecase-eln-stoichiometry' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Use Case: Synthesis ELN & Stoichiometry Calculator' `
            -TitleKo '실전 시나리오: 합성 실험노트(ELN) & 당량·질량 자동 계산기' `
            -CaptionEn 'Populate SMILES, 2D structures, numeric MW, and reagent mg weights from names or CAS, then scale mmol dynamically.' `
            -CaptionKo '시약명·CAS 번호로 SMILES·구조식·분자량·질량(mg)을 채우고 mmol 배치를 변경해 무게를 자동 재계산합니다.'
        Select-ExcelCell $excel $wsEln 'B2' 350
        $c.Snap(4, (Scale-RefX $xHwnd 520), (Scale-RefY $xHwnd 480))
        $c.AddCue(1.8, 'Resolve Salicylic Acid, Acetic Anhydride & CAS 50-78-2 into structures and mg weights.', '시약명과 CAS 번호(50-78-2)로 구조식·분자량·질량(mg)을 자동 계산합니다.')
        for ($r = 2; $r -le 4; $r++) {
            $wsEln.Range("B$r").Formula2 = "=NAME2SMILES(A$r)"
            $wsEln.Range("C$r").Formula2 = "=SMILES2IMG(B$r)"
            $wsEln.Range("D$r").Formula2 = "=SMILES2MW(B$r)"
            if ($r -gt 2) { $wsEln.Range("F$r").Formula2 = "=`$F`$2*E$r" }
            $wsEln.Range("G$r").Formula2 = "=ROUND(D$r*F$r, 1)"
            Start-Sleep -Milliseconds 600
            $c.Snap(4, (Scale-RefX $xHwnd 780), (Scale-RefY $xHwnd (490 + ($r - 2) * 90)))
        }
        Start-Sleep -Seconds 1
        Select-ExcelCell $excel $wsEln 'F2' 450
        $c.Snap(6, (Scale-RefX $xHwnd 1340), (Scale-RefY $xHwnd 490))
        $c.AddCue(1.8, 'Change reaction scale F2 from 5.0 to 10.0 mmol to recalculate every reagent weight.', '기준 스케일 F2를 5.0에서 10.0 mmol로 변경해 모든 시약 질량을 갱신합니다.')
        $wsEln.Range('F2').Value2 = 10.0
        Select-ExcelCell $excel $wsEln 'G4' 600
        $excel.ActiveWindow.ScrollColumn = 1
        $excel.ActiveWindow.ScrollRow = 1
        $c.CaptureShot(@())
        $c.Snap(10, -1, -1)
        Complete-FeatureClip $c

        # --- 1.13 excel-usecase-deduplication ---
        $wsDedup = Invoke-ComRetry { $wb.Worksheets.Add() }
        Invoke-ComRetry { $wsDedup.Name = 'Deduplication' }
        Invoke-ComRetry { $wsDedup.Activate() }
        try { $excel.ActiveWindow.Zoom = 85 } catch {}
        $wsDedup.Range('A1:E1').Value2 = @('Input SMILES / Name', 'Structure', 'Canonical SMILES', 'InChIKey (=SMILES2INCHIKEY)', 'Duplicate Flag')
        $wsDedup.Range('A1:E1').Font.Bold = $true
        $wsDedup.Range('A1:E1').Interior.Color = 0xEFE7DC
        $wsDedup.Columns.Item(1).ColumnWidth = 22
        $wsDedup.Columns.Item(2).ColumnWidth = 14
        $wsDedup.Columns.Item(3).ColumnWidth = 22
        $wsDedup.Columns.Item(4).ColumnWidth = 29
        $wsDedup.Columns.Item(5).ColumnWidth = 14
        $wsDedup.Range('A2:A5').Font.Size = 9.5
        $wsDedup.Range('C2:D5').Font.Size = 9
        $wsDedup.Range('A2').Value2 = 'c1ccccc1C(=O)O'
        $wsDedup.Range('A3').Value2 = 'O=C(O)c1ccccc1'
        $wsDedup.Range('A4').Value2 = 'Aspirin'
        $wsDedup.Range('A5').Value2 = 'Caffeine'
        for ($r = 2; $r -le 5; $r++) { $wsDedup.Rows.Item($r).RowHeight = 64 }
        $c = Start-FeatureClip -Id 'excel-usecase-deduplication' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Use Case: Reagent & Library Deduplication via InChIKey' `
            -TitleKo '실전 시나리오: InChIKey 기반 시약·화합물 중복 제거' `
            -CaptionEn 'Normalize different SMILES strings of the same molecule into identical InChIKeys and flag duplicates with COUNTIF.' `
            -CaptionKo '서로 다르게 표기된 동일 분자 SMILES를 InChIKey로 정규화해 COUNTIF로 중복 항목을 판별합니다.'
        Select-ExcelCell $excel $wsDedup 'C2' 350
        $c.Snap(4, (Scale-RefX $xHwnd 600), (Scale-RefY $xHwnd 490))
        $c.AddCue(1.8, 'Generate Canonical SMILES and 27-character InChIKeys across mixed SMILES and names.', '서로 다른 SMILES 표기와 화합물명에서 표준 SMILES와 InChIKey를 생성합니다.')
        $wsDedup.Range('B2').Formula2 = '=SMILES2IMG(A2)'
        $wsDedup.Range('C2').Formula2 = '=INCHI2SMILES(SMILES2INCHI(A2))'
        $wsDedup.Range('D2').Formula2 = '=SMILES2INCHIKEY(A2)'
        $wsDedup.Range('B3').Formula2 = '=SMILES2IMG(A3)'
        $wsDedup.Range('C3').Formula2 = '=INCHI2SMILES(SMILES2INCHI(A3))'
        $wsDedup.Range('D3').Formula2 = '=SMILES2INCHIKEY(A3)'
        Start-Sleep -Milliseconds 700
        $c.Snap(5, (Scale-RefX $xHwnd 1280), (Scale-RefY $xHwnd 560))
        $wsDedup.Range('B4').Formula2 = '=SMILES2IMG(NAME2SMILES(A4))'
        $wsDedup.Range('C4').Formula2 = '=NAME2SMILES(A4)'
        $wsDedup.Range('D4').Formula2 = '=SMILES2INCHIKEY(C4)'
        $wsDedup.Range('B5').Formula2 = '=SMILES2IMG(NAME2SMILES(A5))'
        $wsDedup.Range('C5').Formula2 = '=NAME2SMILES(A5)'
        $wsDedup.Range('D5').Formula2 = '=SMILES2INCHIKEY(C5)'
        Start-Sleep -Milliseconds 800
        $c.Snap(5, (Scale-RefX $xHwnd 1280), (Scale-RefY $xHwnd 720))
        $c.AddCue(1.8, 'Evaluate COUNTIF on InChIKey: both Benzoic acid variants are flagged as Duplicate.', 'InChIKey 열에 COUNTIF를 적용해 표기가 다른 두 벤조산 항목을 중복(Duplicate)으로 검출합니다.')
        for ($r = 2; $r -le 5; $r++) {
            $wsDedup.Range("E$r").Formula2 = "=IF(COUNTIF(`$D`$2:`$D`$5, D$r)>1, `"Duplicate`", `"Unique`")"
        }
        $wsDedup.Range('E2:E3').Interior.Color = 0xD7D7FE
        $wsDedup.Range('E2:E3').Font.Bold = $true
        $wsDedup.Range('E4:E5').Interior.Color = 0xE7F7DC
        $wsDedup.Range('E2:E5').HorizontalAlignment = -4108
        Start-Sleep -Seconds 1
        $excel.ActiveWindow.ScrollColumn = 1
        $excel.ActiveWindow.ScrollRow = 1
        Select-ExcelCell $excel $wsDedup 'E2' 450
        $c.CaptureShot(@())
        $c.Snap(10, -1, -1)
        Complete-FeatureClip $c

        # --- 1.14 excel-usecase-rgroup-enumeration ---
        $wsRgrp = Invoke-ComRetry { $wb.Worksheets.Add() }
        Invoke-ComRetry { $wsRgrp.Name = 'RGroupEnum' }
        Invoke-ComRetry { $wsRgrp.Activate() }
        try { $excel.ActiveWindow.Zoom = 85 } catch {}
        $wsRgrp.Range('A1:G1').Value2 = @('R-Group', 'Template ($B$2)', 'Analog SMILES (=SUBSTITUTE)', '2D Structure (=SMILES2IMG)', 'MW', 'Formula', 'LogP')
        $wsRgrp.Range('A1:G1').Font.Bold = $true
        $wsRgrp.Range('A1:G1').Interior.Color = 0xEFE7DC
        $wsRgrp.Columns.Item(1).ColumnWidth = 10
        $wsRgrp.Columns.Item(2).ColumnWidth = 23
        $wsRgrp.Columns.Item(3).ColumnWidth = 25
        $wsRgrp.Columns.Item(4).ColumnWidth = 23
        $wsRgrp.Columns.Item(5).ColumnWidth = 9
        $wsRgrp.Columns.Item(6).ColumnWidth = 11
        $wsRgrp.Columns.Item(7).ColumnWidth = 8
        $wsRgrp.Range('B2:C6').Font.Size = 9
        $wsRgrp.Range('B2').Value2 = 'CC(=O)Nc1ccc([R])cc1'
        $wsRgrp.Range('B2').Interior.Color = 0xCCF5FF
        $wsRgrp.Range('B2').Font.Bold = $true
        $rGroups = @('O', 'F', 'C(F)(F)F', 'Cl', 'OC')
        for ($i = 0; $i -lt 4; $i++) {
            $r = $i + 2
            $wsRgrp.Rows.Item($r).RowHeight = 62
            $wsRgrp.Range("A$r").Value2 = $rGroups[$i]
        }
        $wsRgrp.Rows.Item(6).RowHeight = 62
        $c = Start-FeatureClip -Id 'excel-usecase-rgroup-enumeration' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Use Case: R-Group Analog Enumeration with SUBSTITUTE' `
            -TitleKo '실전 시나리오: SUBSTITUTE 기반 R-치환기 유도체 자동 생성' `
            -CaptionEn 'Swap [R] placeholders via Excel SUBSTITUTE to generate analog 2D structures, MW, Formula, and LogP offline.' `
            -CaptionKo '엑셀 SUBSTITUTE 함수로 [R] 치환기를 자동 치환해 유도체 구조식·분자량·화학식·LogP를 오프라인으로 생성합니다.'
        Select-ExcelCell $excel $wsRgrp 'C2' 350
        $c.Snap(4, (Scale-RefX $xHwnd 680), (Scale-RefY $xHwnd 490))
        $c.AddCue(1.8, 'Substitute R-groups (O, F, CF3, Cl) into template $B$2 and compute structures & properties.', '치환기(O, F, CF3, Cl)를 템플릿 $B$2에 치환해 구조식과 물성을 자동 계산합니다.')
        for ($r = 2; $r -le 5; $r++) {
            $wsRgrp.Range("C$r").Formula2 = "=SUBSTITUTE(`$B`$2, `"[R]`", A$r)"
            $wsRgrp.Range("D$r").Formula2 = "=SMILES2IMG(C$r)"
            $wsRgrp.Range("E$r").Formula2 = "=SMILES2MW(C$r)"
            $wsRgrp.Range("F$r").Formula2 = "=SMILES2FORMULA(C$r)"
            $wsRgrp.Range("G$r").Formula2 = "=SMILES2LOGP(C$r)"
            Start-Sleep -Milliseconds 500
            $c.Snap(4, (Scale-RefX $xHwnd 980), (Scale-RefY $xHwnd (490 + ($r - 2) * 85)))
        }
        $c.AddCue(1.8, 'Add a new methoxy fragment (OC) in A6 to render the 5th analog and its descriptors.', 'A6에 새 메톡시 치환기(OC)를 추가하면 5번째 유도체 구조와 물성이 바로 생성됩니다.')
        $wsRgrp.Range('A6').Value2 = 'OC'
        $wsRgrp.Range('C6').Formula2 = '=SUBSTITUTE($B$2, "[R]", A6)'
        $wsRgrp.Range('D6').Formula2 = '=SMILES2IMG(C6)'
        $wsRgrp.Range('E6').Formula2 = '=SMILES2MW(C6)'
        $wsRgrp.Range('F6').Formula2 = '=SMILES2FORMULA(C6)'
        $wsRgrp.Range('G6').Formula2 = '=SMILES2LOGP(C6)'
        Start-Sleep -Seconds 1
        $excel.ActiveWindow.ScrollColumn = 1
        $excel.ActiveWindow.ScrollRow = 1
        Select-ExcelCell $excel $wsRgrp 'C6' 450
        $c.CaptureShot(@())
        $c.Snap(10, -1, -1)
        Complete-FeatureClip $c

        # --- 1.15 excel-usecase-dynamic-filter ---
        $wsFilt = Invoke-ComRetry { $wb.Worksheets.Add() }
        Invoke-ComRetry { $wsFilt.Name = 'DynamicFilter' }
        Invoke-ComRetry { $wsFilt.Activate() }
        try { $excel.ActiveWindow.Zoom = 85 } catch {}
        $wsFilt.Rows.Item(1).RowHeight = 24
        $wsFilt.Rows.Item(2).RowHeight = 22
        $wsFilt.Range('A1').Value2 = 'Master Library (6 Compounds)'
        $wsFilt.Range('A1').Font.Bold = $true
        $wsFilt.Range('G1').Value2 = 'Cutoff LogP <='
        $wsFilt.Range('G1').Font.Bold = $true
        $wsFilt.Range('H1').Value2 = 4.2
        $wsFilt.Range('H1').Interior.Color = 0xCCF5FF
        $wsFilt.Range('H1').Font.Bold = $true
        $wsFilt.Range('H1').HorizontalAlignment = -4108
        $wsFilt.Range('A2:E2').Value2 = @('Compound', 'Structure', 'MW', 'LogP', 'SMILES')
        $wsFilt.Range('A2:E2').Font.Bold = $true
        $wsFilt.Range('A2:E2').Interior.Color = 0xEFE7DC
        $wsFilt.Range('G2:J2').Value2 = @('Filtered Lead', 'Live Structure (=FILTER)', 'MW', 'LogP')
        $wsFilt.Range('G2:J2').Font.Bold = $true
        $wsFilt.Range('G2:J2').Interior.Color = 0xE7F7DC
        $wsFilt.Columns.Item(1).ColumnWidth = 12
        $wsFilt.Columns.Item(2).ColumnWidth = 13
        $wsFilt.Columns.Item(3).ColumnWidth = 8
        $wsFilt.Columns.Item(4).ColumnWidth = 7
        $wsFilt.Columns.Item(5).ColumnWidth = 18
        $wsFilt.Columns.Item(6).ColumnWidth = 3
        $wsFilt.Columns.Item(7).ColumnWidth = 13
        $wsFilt.Columns.Item(8).ColumnWidth = 22
        $wsFilt.Columns.Item(9).ColumnWidth = 8
        $wsFilt.Columns.Item(10).ColumnWidth = 7
        $wsFilt.Range('E3:E8').Font.Size = 8
        $filtData = @(
            @('Caffeine',    $caffeineSmiles),
            @('Paracetamol', $paracetamolSmiles),
            @('Nicotine',    $nicotineSmiles),
            @('Aspirin',     $aspirinSmiles),
            @('Ibuprofen',   $ibuprofenSmiles),
            @('Diclofenac',  'O=C(O)Cc1ccccc1Nc2c(Cl)cccc2Cl')
        )
        for ($i = 0; $i -lt $filtData.Count; $i++) {
            $r = $i + 3
            $wsFilt.Rows.Item($r).RowHeight = 56
            $wsFilt.Range("A$r").Value2 = $filtData[$i][0]
            $wsFilt.Range("E$r").Value2 = $filtData[$i][1]
            $wsFilt.Range("B$r").Formula2 = "=SMILES2IMG(E$r)"
            $wsFilt.Range("C$r").Formula2 = "=SMILES2MW(E$r)"
            $wsFilt.Range("D$r").Formula2 = "=SMILES2LOGP(E$r)"
        }
        $wsFilt.Range('G3').Formula2 = '=FILTER(A3:D8, D3:D8<=H1)'
        Start-Sleep -Seconds 2
        Select-ExcelCell $excel $wsFilt 'G3' 500
        [void][LiveCaptureEngine]::DismissUiaButton($xHwnd, $xPid, 'Got it')
        Start-Sleep -Milliseconds 350
        $c = Start-FeatureClip -Id 'excel-usecase-dynamic-filter' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Use Case: Dynamic In-Cell Structure Filtering (=FILTER)' `
            -TitleKo '실전 시나리오: Microsoft 365 동적 배열(=FILTER) 구조식 자동 필터링' `
            -CaptionEn 'Spill live in-cell 2D chemical structures alongside MW and LogP dynamically as threshold cell H1 changes.' `
            -CaptionKo 'LogP 기준 셀(H1)을 변경하면 =FILTER 함수가 인셀 2D 구조식과 물성 행을 동적으로 다시 추출합니다.'
        Select-ExcelCell $excel $wsFilt 'G3' 400
        [void][LiveCaptureEngine]::DismissUiaButton($xHwnd, $xPid, 'Got it')
        $c.Snap(8, (Scale-RefX $xHwnd 1520), (Scale-RefY $xHwnd 560))
        $c.AddCue(1.8, 'Lower LogP threshold H1 from 4.2 to 2.0: high-LogP compounds drop out automatically.', '기준 셀 H1을 4.2에서 2.0으로 낮추면 고지용성 화합물이 구조식과 함께 자동 제외됩니다.')
        $wsFilt.Range('H1').Value2 = 2.0
        Select-ExcelCell $excel $wsFilt 'H1' 800
        $c.Snap(8, (Scale-RefX $xHwnd 1680), (Scale-RefY $xHwnd 420))
        $c.AddCue(1.6, 'Tighten cutoff H1 to 1.0 to narrow down polar leads, then restore to 2.0.', '기준을 1.0으로 더 조여 친수성 후보만 추린 뒤 2.0으로 복원합니다.')
        $wsFilt.Range('H1').Value2 = 1.0
        Select-ExcelCell $excel $wsFilt 'H1' 800
        $c.Snap(8, (Scale-RefX $xHwnd 1680), (Scale-RefY $xHwnd 420))
        $wsFilt.Range('H1').Value2 = 2.0
        Select-ExcelCell $excel $wsFilt 'G3' 700
        [void][LiveCaptureEngine]::DismissUiaButton($xHwnd, $xPid, 'Got it')
        Start-Sleep -Milliseconds 300
        $excel.ActiveWindow.ScrollColumn = 1
        $excel.ActiveWindow.ScrollRow = 1
        $c.CaptureShot(@())
        $c.Snap(10, -1, -1)
        Complete-FeatureClip $c

        # --- 1.16 excel-diagnostics-dialog ---
        $wsDiag = Invoke-ComRetry { $wb.Worksheets.Add() }
        Invoke-ComRetry { $wsDiag.Name = 'Diagnostics' }
        Invoke-ComRetry { $wsDiag.Activate() }
        try { $excel.ActiveWindow.Zoom = 85 } catch {}
        $wsDiag.Range('A1:D1').Value2 = @('Test Case', 'Input SMILES', 'Formula (=SMILES2IMG)', 'Expected Cause')
        $wsDiag.Range('A1:D1').Font.Bold = $true
        $wsDiag.Range('A1:D1').Interior.Color = 0xEFE7DC
        $wsDiag.Columns.Item(1).ColumnWidth = 18
        $wsDiag.Columns.Item(2).ColumnWidth = 24
        $wsDiag.Columns.Item(3).ColumnWidth = 18
        $wsDiag.Columns.Item(4).ColumnWidth = 26
        $wsDiag.Range('A2').Value2 = 'Valid Aspirin'
        $wsDiag.Range('B2').Value2 = $aspirinSmiles
        $wsDiag.Range('D2').Value2 = 'Valid SMILES -> 2D image'
        $wsDiag.Range('A3').Value2 = 'Unclosed Ring'
        $wsDiag.Range('B3').Value2 = 'c1ccccc'
        $wsDiag.Range('D3').Value2 = 'Unclosed ring #1 (#VALUE!)'
        $wsDiag.Range('A4').Value2 = 'Unmatched Bracket'
        $wsDiag.Range('B4').Value2 = 'CC(=O'
        $wsDiag.Range('D4').Value2 = 'Syntax / parenthesis (#VALUE!)'
        $wsDiag.Range('A5').Value2 = 'Bad Valence'
        $wsDiag.Range('B5').Value2 = 'C(C)(C)(C)(C)C'
        $wsDiag.Range('D5').Value2 = 'Pentavalent carbon (#VALUE!)'
        $wsDiag.Rows.Item(2).RowHeight = 64
        for ($r = 3; $r -le 5; $r++) { $wsDiag.Rows.Item($r).RowHeight = 32 }
        for ($r = 2; $r -le 5; $r++) { $wsDiag.Range("C$r").Formula2 = "=SMILES2IMG(B$r)" }
        Start-Sleep -Seconds 1
        $c = Start-FeatureClip -Id 'excel-diagnostics-dialog' -HostApp 'excel' -MainHwnd $xHwnd -OfficePid $xPid `
            -TitleEn 'Excel Diagnostics: Inspect #VALUE! Indigo Parser Errors' `
            -TitleKo 'Excel 진단 로그(Diagnostics): #VALUE! 화학 문법 오류 원인 확인' `
            -CaptionEn 'Click [SMILES] -> [Diagnostics] to read exact EPAM Indigo parser messages behind #VALUE! cells.' `
            -CaptionKo '#VALUE! 오류가 발생했을 때 리본 [Diagnostics]로 정확한 Indigo 파서 오류 원인을 확인합니다.'
        Select-ExcelCell $excel $wsDiag 'C3' 450
        $c.Snap(6, $ptDiag.X, $ptDiag.Y)
        $c.ClickAt($ptDiag.X, $ptDiag.Y, 'Invalid SMILES returns #VALUE!. Click [Diagnostics] on the [SMILES] ribbon.', '잘못된 SMILES가 #VALUE!를 반환했습니다. 리본의 [Diagnostics] 버튼을 클릭합니다.')
        [void](Invoke-ComRetry { $excel.Run('ShowDiagnostics') })
        Start-Sleep -Milliseconds 900
        $diagHwnd = [LiveCaptureEngine]::FindChildWindowByTitle($xHwnd, $xPid, 'Diagnostic')
        if ($diagHwnd -eq [IntPtr]::Zero) { $diagHwnd = [LiveCaptureEngine]::FindChildWindowByTitle($xHwnd, $xPid, 'Log') }
        if ($diagHwnd -eq [IntPtr]::Zero) { $diagHwnd = [LiveCaptureEngine]::FindChildWindowByTitle($xHwnd, $xPid, '') }
        if ($diagHwnd -ne [IntPtr]::Zero) {
            [LiveCaptureEngine]::PositionChildWindowRelative(
                $xHwnd, $diagHwnd,
                (Scale-RefX $xHwnd 820), (Scale-RefY $xHwnd 920),
                (Scale-RefX $xHwnd 1820), (Scale-RefY $xHwnd 780)
            )
            Start-Sleep -Milliseconds 500
        }
        $c.AddCue(2.4, 'The Diagnostics window lists exact Indigo parser errors for each failing formula.', 'Diagnostics 창에 오류를 일으킨 함수명과 정확한 EPAM Indigo 파서 메시지가 기록됩니다.')
        $c.CaptureShot(@())
        $c.Snap(16, -1, -1)
        if ($diagHwnd -ne [IntPtr]::Zero) {
            [LiveCaptureEngine]::CloseWindow($diagHwnd)
            Start-Sleep -Milliseconds 400
        }
        $c.Snap(6, -1, -1)
        Complete-FeatureClip $c
        }

        $wb.Close($false)
    } finally {
        try { $excel.Quit() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
        Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq '' } | Stop-Process -Force -ErrorAction SilentlyContinue
    }
}
