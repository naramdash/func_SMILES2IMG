# =============================================================================
# 2. MICROSOFT WORD LIVE CAPTURE (7 Features + Ribbon + Showcase)
# =============================================================================
if ($Section -eq 'All' -or $Section -eq 'Word' -or $Section -eq 'UseCases') {
    Write-Host "`n=== [2/4] Capturing Live Microsoft Word Manuscript Tutorial (6 Chapters) ===" -ForegroundColor Cyan
    $word = New-Object -ComObject Word.Application
    $word.Visible = $true
    try {
        $wordAddIn = $null
        foreach ($ai in $word.COMAddIns) { if ($ai.ProgId -eq 'Smiles2Img.Word.AddIn') { $wordAddIn = $ai; break } }
        if (-not $wordAddIn) { throw 'Smiles2Img.Word.AddIn not registered' }
        if (-not $wordAddIn.Connect) { $wordAddIn.Connect = $true }
        $wordObj = $wordAddIn.Object

        $doc = $word.Documents.Add()
        $doc.PageSetup.TopMargin = 36
        $doc.PageSetup.BottomMargin = 36
        $doc.PageSetup.LeftMargin = 48
        $doc.PageSetup.RightMargin = 48
        $word.ActiveWindow.View.Zoom.Percentage = 85
        $wHwnd = [IntPtr]$word.ActiveWindow.Hwnd
        $wPid = [LiveCaptureEngine]::GetPidForHwnd($wHwnd)
        [void](Set-StandardHostWindow $wHwnd 'Word')
        Start-Sleep -Milliseconds 700
        [void][LiveCaptureEngine]::SelectRibbonTab($wHwnd, 'SMILES')
        Start-Sleep -Milliseconds 600

        $ptInsert   = [LiveCaptureEngine]::FindControlRelativeCenter($wHwnd, @('Insert / Edit Structure'))
        $ptMolstar  = [LiveCaptureEngine]::FindControlRelativeCenter($wHwnd, @('3D Structure (Mol*)'))
        $ptPaste    = [LiveCaptureEngine]::FindControlRelativeCenter($wHwnd, @('Paste Structure'))
        $ptCopySvg  = [LiveCaptureEngine]::FindControlRelativeCenter($wHwnd, @('Copy PNG'))
        $ptMolInfo  = [LiveCaptureEngine]::FindControlRelativeCenter($wHwnd, @('Molecule Info'))
        $ptBatch    = [LiveCaptureEngine]::FindControlRelativeCenter($wHwnd, @('Style Presets'))

        if ($Section -eq 'All' -or $Section -eq 'Word') {
        # --- Helper to build manuscript section cleanly ---
        $p1 = $doc.Paragraphs.Add()
        $p1.Range.Text = "Synthesis and Structural Characterization of Aspirin Analogs"
        $p1.Range.Font.Name = "Segoe UI"
        $p1.Range.Font.Size = 18
        $p1.Range.Font.Bold = 1
        $p1.Range.InsertParagraphAfter()

        $pSub = $doc.Paragraphs.Add()
        $pSub.Range.Text = "Research Manuscript Draft - Prepared with func_SMILES2IMG for Microsoft Word"
        $pSub.Range.Font.Name = "Segoe UI"
        $pSub.Range.Font.Size = 10
        $pSub.Range.Font.Color = 0x64748B
        $pSub.Range.InsertParagraphAfter()

        # --- 2.1 Ch.1 Insert Structure with Ketcher ---
        $pCh1 = $doc.Paragraphs.Add()
        $pCh1.Range.Text = "1. Introduction: Acetylsalicylic acid (Aspirin) inhibits COX-1/2 via irreversible acetylation:"
        $pCh1.Range.Font.Name = "Segoe UI"
        $pCh1.Range.Font.Size = 11
        $pCh1.Range.Font.Bold = 0
        $pCh1.Range.Font.Color = 0x1E293B
        $pCh1.Range.InsertParagraphAfter()

        $doc.Range($doc.Content.End - 1, $doc.Content.End - 1).Select()
        $c = Start-FeatureClip -Id 'word-ch1-insert-ketcher' -HostApp 'word' -MainHwnd $wHwnd -OfficePid $wPid `
            -TitleEn 'Word Ch. 1: Insert 2D Structure into Manuscript Prose' `
            -TitleKo 'Word 1장: 논문 서론 본문에 Ketcher로 2D 구조식 삽입' `
            -CaptionEn 'Place the cursor in Word, click [Insert / Edit Structure], sketch in Ketcher, and apply.' `
            -CaptionKo '원고 본문에 커서를 두고 [Insert / Edit Structure]로 구조식을 그려 삽입합니다.'
        $c.Snap(4, $ptInsert.X, $ptInsert.Y)
        $c.ClickAt($ptInsert.X, $ptInsert.Y, 'Click [Insert / Edit Structure] on the Word SMILES ribbon.', 'Word SMILES 리본에서 [Insert / Edit Structure]를 클릭합니다.')
        $c.RunWithModal('Ketcher', 2000, {
            Show-LiveKetcherOverHost -OwnerHwnd $wHwnd -Context 'Word' -InitialInput $aspirinSmiles -HoldMs 2000
        }, 'Press Ctrl+Enter (Apply) to insert Aspirin inline at the cursor.', 'Ctrl+Enter(적용)를 눌러 커서 위치에 고화질 인라인 구조식을 삽입합니다.')
        [void][Smiles2Img.Office.SafeClipboard]::SetText($aspirinSmiles)
        $rCh1Ins = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
        $rCh1Ins.Select()
        [void]$wordObj.ExecuteRibbonAction('OnPasteStructure')
        if ($doc.InlineShapes.Count -gt 0) {
            $picCh1 = $doc.InlineShapes.Item($doc.InlineShapes.Count)
            $picCh1.LockAspectRatio = -1
            $picCh1.Width = 85
        }
        $word.Selection.InsertParagraphAfter()
        $word.ActiveWindow.VerticalPercentScrolled = 0
        Start-Sleep -Milliseconds 450
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 2.2 Ch.2 Quick Insert from Selected SMILES Text ---
        $pCh2 = $doc.Paragraphs.Add()
        $pCh2.Range.Text = "2. Lead Analog (Caffeine):"
        $pCh2.Range.Font.Bold = 1
        $pCh2.Range.InsertParagraphAfter()
        $pCh2Mol = $doc.Paragraphs.Add()
        $pCh2Mol.Range.Text = $caffeineSmiles
        $pCh2Mol.Range.Font.Bold = 0
        $pCh2Mol.Range.Select()
        $c = Start-FeatureClip -Id 'word-ch2-quick-insert' -HostApp 'word' -MainHwnd $wHwnd -OfficePid $wPid `
            -TitleEn 'Word Ch. 2: Convert Highlighted SMILES Text In-Place (Paste Structure)' `
            -TitleKo 'Word 2장: 본문 속 SMILES 텍스트 선택 후 구조식으로 변환' `
            -CaptionEn 'Highlight a SMILES string in Word prose and click [Paste Structure] to replace it in-place.' `
            -CaptionKo '본문에서 SMILES 문자열을 드래그 선택하고 [Paste Structure]를 누르면 해당 위치에서 구조식으로 치환됩니다.'
        $word.ActiveWindow.VerticalPercentScrolled = 0
        $c.Snap(6, $ptPaste.X, $ptPaste.Y)
        $c.ClickAt($ptPaste.X, $ptPaste.Y, 'Highlight the SMILES string and click [Paste Structure].', '선택된 SMILES 상태에서 [Paste Structure]를 클릭합니다.')
        [void]$wordObj.ExecuteRibbonAction('OnPasteStructure')
        if ($doc.InlineShapes.Count -gt 0) {
            $picCh2 = $doc.InlineShapes.Item($doc.InlineShapes.Count)
            $picCh2.LockAspectRatio = -1
            $picCh2.Width = 85
        }
        $word.Selection.InsertParagraphAfter()
        $word.ActiveWindow.VerticalPercentScrolled = 0
        Start-Sleep -Milliseconds 500
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 2.3 Ch.3 Compound Table & Molecule Info ---
        $pCh3 = $doc.Paragraphs.Add()
        $pCh3.Range.Text = "3. Compound Summary Table (Properties & 2D Structures):"
        $pCh3.Range.Font.Bold = 1
        $pCh3.Range.InsertParagraphAfter()
        $tblRange = $doc.Paragraphs.Add().Range
        $tbl = $doc.Tables.Add($tblRange, 3, 4)
        $tbl.Borders.Enable = 1
        $tbl.Cell(1, 1).Range.Text = 'Compound'
        $tbl.Cell(1, 2).Range.Text = '2D Structure'
        $tbl.Cell(1, 3).Range.Text = 'Formula'
        $tbl.Cell(1, 4).Range.Text = 'MW (g/mol)'
        $tbl.Rows.Item(1).Range.Font.Bold = 1
        $tbl.Rows.Item(1).Shading.BackgroundPatternColor = 0xF1F5F9
        $tbl.Cell(2, 1).Range.Text = 'Aspirin'
        $tbl.Cell(2, 3).Range.Text = 'C9H8O4'
        $tbl.Cell(2, 4).Range.Text = '180.16'
        $tbl.Cell(2, 2).Range.Text = $aspirinSmiles
        $rC2 = $tbl.Cell(2, 2).Range
        $rC2.End = $rC2.End - 1
        $rC2.Select()
        [void]$wordObj.ExecuteRibbonAction('OnPasteStructure')
        if ($tbl.Cell(2, 2).Range.InlineShapes.Count -gt 0) {
            $picT2 = $tbl.Cell(2, 2).Range.InlineShapes.Item(1)
            $picT2.LockAspectRatio = -1
            $picT2.Width = 72
        }
        $tbl.Cell(3, 1).Range.Text = 'Ibuprofen'
        $tbl.Cell(3, 3).Range.Text = 'C13H18O2'
        $tbl.Cell(3, 4).Range.Text = '206.28'
        $tbl.Cell(3, 2).Range.Text = $ibuprofenSmiles
        $rC3 = $tbl.Cell(3, 2).Range
        $rC3.End = $rC3.End - 1
        $rC3.Select()
        [void]$wordObj.ExecuteRibbonAction('OnPasteStructure')
        if ($tbl.Cell(3, 2).Range.InlineShapes.Count -gt 0) {
            $picT3 = $tbl.Cell(3, 2).Range.InlineShapes.Item(1)
            $picT3.LockAspectRatio = -1
            $picT3.Width = 72
        }

        $doc.InlineShapes.Item($doc.InlineShapes.Count).Range.Select()
        $word.ActiveWindow.VerticalPercentScrolled = 0
        $c = Start-FeatureClip -Id 'word-ch3-compound-table' -HostApp 'word' -MainHwnd $wHwnd -OfficePid $wPid `
            -TitleEn 'Word Ch. 3: Compound Tables & Molecule Info Copy (TSV / Markdown)' `
            -TitleKo 'Word 3장: 논문 화합물 표 삽입 및 Molecule Info 물성 복사' `
            -CaptionEn 'Insert structures inside Word table cells and open Molecule Info to copy 12-col TSV rows.' `
            -CaptionKo '워드 표 셀 안에 구조식을 넣고 Molecule Info 창에서 계산된 물성과 12열 TSV를 복사합니다.'
        $c.Snap(4, $ptMolInfo.X, $ptMolInfo.Y)
        $c.ClickAt($ptMolInfo.X, $ptMolInfo.Y, 'Select a structure in the table and open Molecule Info.', '표 안의 구조식을 선택하고 Molecule Info를 엽니다.')
        $c.RunWithModal('Molecule Info', 2200, {
            Show-LiveMoleculeInfoOverHost -OwnerHwnd $wHwnd -SmilesOrKet $ibuprofenSmiles -HoldMs 2200
        }, 'Inspect calculated property rows or export a 12-column TSV row straight into Word.', '물성 행을 확인하고 12열 TSV 행이나 개별 물성을 복사할 수 있습니다.')
        $c.Snap(5, -1, -1)
        Complete-FeatureClip $c

        # --- Save word-overview & word-showcase right here cleanly framed from top of Page 1 ---
        $doc.Range(0, 0).Select()
        $word.ActiveWindow.VerticalPercentScrolled = 0
        Start-Sleep -Milliseconds 350
        $cOv = Start-FeatureClip -Id 'word-overview' -HostApp 'word' -MainHwnd $wHwnd -OfficePid $wPid `
            -TitleEn 'Word Overview: Manuscript Paragraphs, Tables & SMILES Ribbon' `
            -TitleKo 'Word 개요: 학술 논문 본문·요약 표 및 SMILES 리본' `
            -CaptionEn 'Full Microsoft Word manuscript powered by func_SMILES2IMG inline structures and table integration.' `
            -CaptionKo 'func_SMILES2IMG 인라인 구조식과 요약 표로 작성된 실제 Microsoft Word 논문 원고 화면입니다.'
        $cOv.CaptureShot(@(
            (Join-Path $imagesDir 'word-showcase.png')
        ))
        $cOv.MoveTo($ptInsert.X, $ptInsert.Y, 6)
        $cOv.AddCue(1.8, 'Insert 2D structures, reaction schemes, and 3D proteins right inside Word.', 'Word 안에서 2D 구조식·반응식·3D 단백질을 자유롭게 삽입하고 편집합니다.')
        $cOv.MoveTo($ptBatch.X, $ptBatch.Y, 8)
        $cOv.Snap(6, $ptBatch.X, $ptBatch.Y)
        Complete-FeatureClip $cOv

        # --- 2.4 Ch.4 Reaction Scheme (KET Metadata) ---
        $pCh4 = $doc.Paragraphs.Add()
        $pCh4.Range.Text = "4. Synthetic Scheme 1 (Salicylic Acid + Acetic Anhydride -> Aspirin, KET):"
        $pCh4.Range.Font.Bold = 1
        $pCh4.Range.InsertParagraphAfter()
        $doc.Range($doc.Content.End - 1, $doc.Content.End - 1).Select()
        $word.ActiveWindow.ScrollIntoView($pCh4.Range, $true)
        $c = Start-FeatureClip -Id 'word-ch4-reaction-scheme' -HostApp 'word' -MainHwnd $wHwnd -OfficePid $wPid `
            -TitleEn 'Word Ch. 4: Insert Multi-Step Reaction Schemes with Lossless KET' `
            -TitleKo 'Word 4장: 다단계 합성 반응식 삽입 및 KET 무손실 보존' `
            -CaptionEn 'Draw reaction schemes in Ketcher; arrows and catalyst annotations survive save & reopen.' `
            -CaptionKo '반응 화살표와 촉매 주석이 포함된 반응식도 AlternativeText KET 데이터로 함께 보존됩니다.'
        $c.Snap(4, $ptInsert.X, $ptInsert.Y)
        $c.ClickAt($ptInsert.X, $ptInsert.Y, 'Open Ketcher from Word to sketch or inspect the Aspirin reaction scheme.', 'Word에서 Ketcher를 열어 살리실산 -> 아스피린 반응식을 작성합니다.')
        $c.RunWithModal('Ketcher', 2000, {
            Show-LiveKetcherOverHost -OwnerHwnd $wHwnd -Context 'Word' -InitialInput $sampleReactionKet -HoldMs 2000
        }, 'Apply Scheme 1 inline into Word with lossless KET metadata.', '적용(Apply)을 눌러 KET 좌표가 보존된 Scheme 1을 본문에 삽입합니다.')
        [void][Smiles2Img.Office.SafeClipboard]::SetText("KET:$sampleReactionKet")
        [void]$wordObj.ExecuteRibbonAction('OnPasteStructure')
        if ($doc.InlineShapes.Count -gt 0) {
            $picRxnW = $doc.InlineShapes.Item($doc.InlineShapes.Count)
            $picRxnW.LockAspectRatio = -1
            $picRxnW.Width = 310
        }
        $word.Selection.InsertParagraphAfter()
        $doc.Range($doc.Content.End - 1, $doc.Content.End - 1).Select()
        $word.ActiveWindow.ScrollIntoView($pCh4.Range, $true)
        Start-Sleep -Milliseconds 500
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 2.5 Ch.5 Double-Click Re-Edit & 3D Protein (Mol*) ---
        $crn1Bytes = Get-Live1CrnTransparentPng -OwnerHwnd $wHwnd -Context 'Word Document'
        $rBreak = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
        $rBreak.InsertBreak(7) # wdPageBreak so Section 5 + 3D Figure 2 sit together cleanly at top of Page 2
        $pCh5 = $doc.Paragraphs.Add()
        $pCh5.Range.Text = "5. Macromolecular Target Structure (Figure 2: PDB 1CRN via Mol* 3D Viewer):"
        $pCh5.Range.Font.Bold = 1
        $pCh5.Range.InsertParagraphAfter()
        $rFig5 = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
        $rFig5.Select()
        $word.ActiveWindow.ScrollIntoView($pCh5.Range, $true)
        $c = Start-FeatureClip -Id 'word-ch5-edit-and-molstar' -HostApp 'word' -MainHwnd $wHwnd -OfficePid $wPid `
            -TitleEn 'Word Ch. 5: In-Place Re-Editing & 3D Protein Figures (Mol*)' `
            -TitleKo 'Word 5장: 그림 더블클릭 수정 & 3D 단백질 Figure 삽입 (Mol*)' `
            -CaptionEn 'Click [3D Structure (Mol*)] to load PDB ID 1CRN and embed a publication figure.' `
            -CaptionKo '[3D Structure (Mol*)]로 1CRN 단백질을 불러와 논문 Figure로 삽입합니다.'
        $c.Snap(4, $ptMolstar.X, $ptMolstar.Y)
        $c.ClickAt($ptMolstar.X, $ptMolstar.Y, 'Click [3D Structure (Mol*)] to open the 3D protein viewer.', '[3D Structure (Mol*)]를 눌러 3D 단백질 뷰어를 엽니다.')
        $c.RunWithModal('Mol*', 2200, {
            [void](Show-LiveMolstarOverHost -OwnerHwnd $wHwnd -Context 'Word Document' -PdbId '1CRN' -HoldMs 2200 -AutoApply $false)
        }, 'Apply camera angle & Cartoon representation to embed Figure 2 in Word.', '원하는 각도와 Cartoon 스타일을 맞춘 뒤 Apply로 원고에 삽입합니다.')
        $tmpMol = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), "w_mol_$([Guid]::NewGuid().ToString('N')).png")
        [System.IO.File]::WriteAllBytes($tmpMol, $crn1Bytes)
        $pMolImg = $doc.Paragraphs.Add()
        $pic3d = $pMolImg.Range.InlineShapes.AddPicture($tmpMol, $false, $true)
        $pic3d.LockAspectRatio = -1
        $pic3d.Width = 220
        $pic3d.AlternativeText = 'MOLSTAR:{"pdb":"1CRN"}'
        $pMolImg.Range.InsertParagraphAfter()
        Remove-Item -LiteralPath $tmpMol -Force -ErrorAction SilentlyContinue
        $pFigCap = $doc.Paragraphs.Add()
        $pFigCap.Range.Text = "Figure 2. Crystal structure of Crambin (PDB: 1CRN) rendered with Mol* 3D."
        $pFigCap.Range.Font.Size = 9.5
        $pFigCap.Range.Font.Bold = 0
        $doc.Range($pCh5.Range.Start, $pCh5.Range.Start).Select()
        $word.ActiveWindow.ScrollIntoView($pCh5.Range, $true)
        Start-Sleep -Milliseconds 600
        $c.CaptureShot(@())
        $c.Snap(8, -1, -1)
        Complete-FeatureClip $c

        # --- 2.6 Ch.6 Style Presets ACS B&W & Copy SVG ---
        $doc.Range($pCh3.Range.Start, $pCh3.Range.Start).Select()
        $word.ActiveWindow.ScrollIntoView($pCh3.Range, $true)
        $word.ActiveWindow.VerticalPercentScrolled = 12
        Start-Sleep -Milliseconds 400
        $c = Start-FeatureClip -Id 'word-ch6-publication-finish' -HostApp 'word' -MainHwnd $wHwnd -OfficePid $wPid `
            -TitleEn 'Word Ch. 6: Pre-Submission ACS B&W Style Presets & Vector SVG' `
            -TitleKo 'Word 6장: 투고 전 ACS 흑백 통일(Style Presets) & SVG 복사' `
            -CaptionEn 'Convert every structure in the manuscript to ACS monochrome B&W and copy vector SVG.' `
            -CaptionKo '원고 전체 구조식을 ACS 흑백 선화로 일괄 전환하고 SVG 벡터를 복사합니다.'
        $c.Snap(5, $ptBatch.X, $ptBatch.Y)
        $c.ClickAt($ptBatch.X, $ptBatch.Y, 'Run [Style Presets -> ACS Journal (1996 B&W)] across the entire Word manuscript.', '[Style Presets -> ACS Journal (1996 B&W)]를 실행해 문서 전체를 흑백 선화로 변환합니다.')
        [void]$wordObj.ExecuteRibbonAction('OnStylePresetAcs')
        $doc.Range($pCh3.Range.Start, $pCh3.Range.Start).Select()
        $word.ActiveWindow.ScrollIntoView($pCh3.Range, $true)
        $word.ActiveWindow.VerticalPercentScrolled = 15
        Start-Sleep -Milliseconds 900
        $c.Snap(6, $ptBatch.X, $ptBatch.Y)
        $c.CaptureShot(@())
        $c.ClickAt($ptCopySvg.X, $ptCopySvg.Y, 'Select a figure and choose Copy Vector SVG from the Copy PNG arrow.', '그림을 선택하고 Copy PNG 화살표에서 Copy Vector SVG를 고릅니다.')
        if ([LiveCaptureEngine]::SetRibbonSplitButtonExpanded($wHwnd, 'Copy PNG', $true)) {
            $c.Snap(5, $ptCopySvg.X, $ptCopySvg.Y)
            [void][LiveCaptureEngine]::SetRibbonSplitButtonExpanded($wHwnd, 'Copy PNG', $false)
        }
        $doc.InlineShapes.Item(1).Range.Select()
        [void]$wordObj.ExecuteRibbonAction('OnCopySvg')
        $c.Snap(6, -1, -1)
        Complete-FeatureClip $c

        # --- 2.7 Word Ribbon Tools Tour ---
        $ptAboutW = [LiveCaptureEngine]::FindControlRelativeCenter($wHwnd, @('About func_SMILES2IMG'))
        [void]$wordObj.ExecuteRibbonAction('OnStylePresetStandard')
        Start-Sleep -Milliseconds 600
        $doc.Range($p1.Range.Start, $p1.Range.Start).Select()
        $word.ActiveWindow.ScrollIntoView($p1.Range, $true)
        $word.ActiveWindow.VerticalPercentScrolled = 0
        Start-Sleep -Milliseconds 400
        $c = Start-FeatureClip -Id 'word-ribbon-tools' -HostApp 'word' -MainHwnd $wHwnd -OfficePid $wPid `
            -TitleEn 'Word Ribbon: [SMILES] Insert, Copy SMILES, Copy PNG, Molecule Info & Styles' `
            -TitleKo 'Word 리본: [SMILES] 구조 삽입 · SVG 복사 · 물성 · 스타일 프리셋' `
            -CaptionEn 'Explore every command on the Microsoft Word [SMILES] ribbon tab.' `
            -CaptionKo 'Microsoft Word 상단 [SMILES] 리본 탭의 주요 도구를 한눈에 확인합니다.'
        $c.Snap(4, $ptInsert.X, $ptInsert.Y)
        $c.MoveTo($ptInsert.X, $ptInsert.Y, 6)
        $c.AddCue(1.2, 'Insert / Edit Structure (Ketcher 2D) and 3D Structure (Mol*).', 'Insert / Edit Structure(Ketcher 2D)와 3D Structure(Mol*)로 2D·3D 구조를 삽입합니다.')
        $c.MoveTo($ptMolstar.X, $ptMolstar.Y, 6)
        $c.MoveTo($ptPaste.X, $ptPaste.Y, 6)
        $c.AddCue(1.2, 'Paste Structure converts selected SMILES or clipboard data in place.', 'Paste Structure로 선택 텍스트나 클립보드 SMILES를 제자리에서 구조식으로 변환합니다.')
        $ptCopySmiles = [LiveCaptureEngine]::FindControlRelativeCenter($wHwnd, @('Copy SMILES'))
        $c.MoveTo($ptCopySmiles.X, $ptCopySmiles.Y, 6)
        if ([LiveCaptureEngine]::SetRibbonSplitButtonExpanded($wHwnd, 'Copy SMILES', $true)) {
            $c.AddCue(1.5, 'Open the Copy SMILES arrow for InChI, InChIKey, CAS, ChemDraw CDXML, and Ketcher KET.', 'Copy SMILES 화살표에서 InChI·InChIKey·CAS·ChemDraw CDXML·Ketcher KET를 복사합니다.')
            $c.Snap(18, $ptCopySmiles.X, $ptCopySmiles.Y)
            [void][LiveCaptureEngine]::SetRibbonSplitButtonExpanded($wHwnd, 'Copy SMILES', $false)
        }
        $c.MoveTo($ptCopySvg.X, $ptCopySvg.Y, 6)
        if ([LiveCaptureEngine]::SetRibbonSplitButtonExpanded($wHwnd, 'Copy PNG', $true)) {
            $c.AddCue(1.5, 'Click Copy PNG for a transparent PNG, or open its arrow for vector SVG.', 'Copy PNG 버튼은 투명 PNG를, 화살표는 벡터 SVG를 복사합니다.')
            $c.Snap(18, $ptCopySvg.X, $ptCopySvg.Y)
            [void][LiveCaptureEngine]::SetRibbonSplitButtonExpanded($wHwnd, 'Copy PNG', $false)
        }
        $c.MoveTo($ptMolInfo.X, $ptMolInfo.Y, 6)
        $c.AddCue(1.2, 'Copy SMILES, Copy PNG, Molecule Info, Styles, and About func_SMILES2IMG.', 'Copy SMILES, Copy PNG, Molecule Info, Styles, About func_SMILES2IMG를 바로 실행합니다.')
        $c.MoveTo($ptBatch.X, $ptBatch.Y, 6)
        $c.MoveTo($ptAboutW.X, $ptAboutW.Y, 6)
        $c.CaptureShot(@())
        $c.Snap(6, -1, -1)
        Complete-FeatureClip $c
        }

        try { $doc.Close($false) } catch {}

        if ($Section -eq 'All' -or $Section -eq 'Word' -or $Section -eq 'UseCases') {
        # --- 2.8 word-usecase-thesis-captions ---
        $docThesis = $word.Documents.Add()
        $docThesis.PageSetup.TopMargin = 36
        $docThesis.PageSetup.BottomMargin = 36
        $docThesis.PageSetup.LeftMargin = 48
        $docThesis.PageSetup.RightMargin = 48
        $word.ActiveWindow.View.Zoom.Percentage = 85
        $wHwndT = [IntPtr]$word.ActiveWindow.Hwnd
        [void](Set-StandardHostWindow $wHwndT 'Word (Thesis)')
        Start-Sleep -Milliseconds 500
        [void][LiveCaptureEngine]::SelectRibbonTab($wHwndT, 'SMILES')
        Start-Sleep -Milliseconds 400
        $ptBatchT = [LiveCaptureEngine]::FindControlRelativeCenter($wHwndT, @('Style Presets'))

        $pThTitle = $docThesis.Paragraphs.Add()
        $pThTitle.Range.Text = 'Chapter 3. Synthesis & Structural Verification of Acetylsalicylic Acid'
        $pThTitle.Range.Font.Name = 'Segoe UI'
        $pThTitle.Range.Font.Size = 16
        $pThTitle.Range.Font.Bold = 1
        $pThTitle.Range.Font.Color = 0x1E293B
        $pThTitle.Range.InsertParagraphAfter()

        $pTh1 = $docThesis.Paragraphs.Add()
        $pTh1.Range.Text = '3.1 Reaction Scheme (Word Captions & Cross-Reference Anchors)'
        $pTh1.Range.Font.Name = 'Segoe UI'
        $pTh1.Range.Font.Size = 12
        $pTh1.Range.Font.Bold = 1
        $pTh1.Range.InsertParagraphAfter()

        $pThBody1 = $docThesis.Paragraphs.Add()
        $pThBody1.Range.Text = 'Color master thesis draft for digital defense PDF and monochrome bound print copy (Scheme 3.1):'
        $pThBody1.Range.Font.Name = 'Segoe UI'
        $pThBody1.Range.Font.Size = 10.5
        $pThBody1.Range.Font.Bold = 0
        $pThBody1.Range.InsertParagraphAfter()

        $docThesis.Range($docThesis.Content.End - 1, $docThesis.Content.End - 1).Select()
        [void][Smiles2Img.Office.SafeClipboard]::SetText($sampleReactionKet)
        [void]$wordObj.ExecuteRibbonAction('OnPasteStructure')
        if ($docThesis.InlineShapes.Count -ge 1) {
            $picTh1 = $docThesis.InlineShapes.Item($docThesis.InlineShapes.Count)
            $picTh1.LockAspectRatio = -1
            $picTh1.Width = 370
        }
        $word.Selection.Collapse(0)
        $word.Selection.InsertParagraphAfter()
        $pCap1 = $docThesis.Paragraphs.Add()
        $pCap1.Range.Text = 'Scheme 3.1. Acid-catalyzed acetylation of salicylic acid to aspirin (KET editable scheme).'
        $pCap1.Range.Font.Name = 'Segoe UI'
        $pCap1.Range.Font.Size = 9.5
        $pCap1.Range.Font.Italic = 1
        $pCap1.Range.Font.Color = 0x64748B
        $pCap1.Range.InsertParagraphAfter()

        $pTh2 = $docThesis.Paragraphs.Add()
        $pTh2.Range.Text = '3.2 Target Compound Characterization'
        $pTh2.Range.Font.Name = 'Segoe UI'
        $pTh2.Range.Font.Size = 12
        $pTh2.Range.Font.Bold = 1
        $pTh2.Range.Font.Italic = 0
        $pTh2.Range.Font.Color = 0x1E293B
        $pTh2.Range.InsertParagraphAfter()

        $docThesis.Range($docThesis.Content.End - 1, $docThesis.Content.End - 1).Select()
        [void][Smiles2Img.Office.SafeClipboard]::SetText($aspirinSmiles)
        [void]$wordObj.ExecuteRibbonAction('OnPasteStructure')
        if ($docThesis.InlineShapes.Count -ge 2) {
            $picTh2 = $docThesis.InlineShapes.Item($docThesis.InlineShapes.Count)
            $picTh2.LockAspectRatio = -1
            $picTh2.Width = 145
        }
        $word.Selection.Collapse(0)
        $word.Selection.InsertParagraphAfter()
        if ($docThesis.InlineShapes.Count -lt 2) { throw "Thesis capture expected 2 inline structures, got $($docThesis.InlineShapes.Count)" }
        $pCap2 = $docThesis.Paragraphs.Add()
        $pCap2.Range.Text = 'Figure 3.1. Target compound 1a (Acetylsalicylic acid, C9H8O4, MW 180.16 g/mol).'
        $pCap2.Range.Font.Name = 'Segoe UI'
        $pCap2.Range.Font.Size = 9.5
        $pCap2.Range.Font.Italic = 1
        $pCap2.Range.Font.Color = 0x64748B
        $pCap2.Range.InsertParagraphAfter()

        $docThesis.Range($pThBody1.Range.Start, $pThBody1.Range.Start).Select()
        $word.ActiveWindow.ScrollIntoView($pThTitle.Range, $true)
        $word.ActiveWindow.VerticalPercentScrolled = 0
        Start-Sleep -Milliseconds 600

        $c = Start-FeatureClip -Id 'word-usecase-thesis-captions' -HostApp 'word' -MainHwnd $wHwndT -OfficePid $wPid `
            -TitleEn 'Use Case: Long Thesis Dual Color/B&W & Preserved Captions' `
            -TitleKo '실전 시나리오: 학위논문 캡션·앵커 유지 및 인쇄용 흑백 일괄 전환' `
            -CaptionEn 'Switch a multi-section thesis draft from color PDF to ACS B&W print copy without disturbing Word captions or anchors.' `
            -CaptionKo '학위논문 초안의 컬러 구조식과 반응식을 캡션 번호·문단 앵커 손상 없이 인쇄용 ACS 흑백으로 일괄 전환합니다.'
        $c.Snap(8, $ptBatchT.X, $ptBatchT.Y)
        $c.ClickAt($ptBatchT.X, $ptBatchT.Y, 'Color thesis master with Scheme 3.1 & Figure 3.1. Run [Style Presets -> ACS Journal (1996 B&W)].', 'Scheme 3.1과 Figure 3.1 캡션이 연결된 컬러 논문 초안에서 [Style Presets -> ACS Journal (1996 B&W)]를 실행합니다.')
        [void]$wordObj.ExecuteRibbonAction('OnStylePresetAcs')
        $docThesis.Range($pThBody1.Range.Start, $pThBody1.Range.Start).Select()
        $word.ActiveWindow.ScrollIntoView($pThTitle.Range, $true)
        $word.ActiveWindow.VerticalPercentScrolled = 0
        Start-Sleep -Milliseconds 900
        $c.AddCue(2.2, 'Both figures convert to monochrome line art while Scheme 3.1 and Figure 3.1 captions remain intact.', '두 그림이 흑백 선화로 변환되면서도 Scheme 3.1·Figure 3.1 캡션과 배치가 그대로 유지됩니다.')
        $c.CaptureShot(@())
        $c.Snap(14, -1, -1)
        Complete-FeatureClip $c
        $docThesis.Close($false)
        }
    } finally {
        try { $word.Quit() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
        Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq '' } | Stop-Process -Force -ErrorAction SilentlyContinue
    }
}
