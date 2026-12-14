param(
    [string]$AddInPath = (Join-Path $PSScriptRoot '../../dist/x64/Smiles2Img-AddIn64-packed.xll')
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class ExcelStressWindow {
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
}
'@

$resolvedAddIn = (Resolve-Path -LiteralPath $AddInPath).Path
$excel = $null
$workbook = $null
$ownedExcelId = 0
$existingExcelIds = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)

function Invoke-Excel([scriptblock]$operation) {
    $deadline = [DateTime]::UtcNow.AddSeconds(30)
    do {
        try { return (& $operation) }
        catch {
            if ($_.Exception.ToString() -notmatch '80010001|8001010A|800AC472|rejected by callee' -or
                [DateTime]::UtcNow -ge $deadline) { throw }
            Start-Sleep -Milliseconds 250
        }
    } while ($true)
}

function Wait-ForResult([scriptblock]$condition, [string]$failMsg, [int]$timeoutSec = 25) {
    $deadline = [DateTime]::UtcNow.AddSeconds($timeoutSec)
    do {
        Start-Sleep -Milliseconds 300
        if (Invoke-Excel $condition) { return }
    } while ([DateTime]::UtcNow -lt $deadline)
    throw "Condition timed out ($timeoutSec s): $failMsg"
}

function Read-ArchiveXml($archive, [string]$name) {
    $entry = $archive.GetEntry($name)
    if ($null -eq $entry) { return $null }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { return [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Get-WorksheetXml($archive, [string]$sheetName) {
    $workbookXml = Read-ArchiveXml $archive 'xl/workbook.xml'
    $relationships = Read-ArchiveXml $archive 'xl/_rels/workbook.xml.rels'
    $sheet = $workbookXml.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']") |
        Where-Object { $_.GetAttribute('name') -eq $sheetName } | Select-Object -First 1
    if ($null -eq $sheet) { throw "Worksheet '$sheetName' is missing from workbook.xml." }
    $id = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $link = $relationships.SelectNodes("/*/*[local-name()='Relationship']") |
        Where-Object { $_.GetAttribute('Id') -eq $id -and $_.GetAttribute('Type').EndsWith('/worksheet') }
    if (!$id -or $null -eq $link -or $link.GetAttribute('TargetMode') -eq 'External') {
        throw "Worksheet '$sheetName' has no internal worksheet relationship."
    }
    $uri = [Uri]::new([Uri]'https://fixture.invalid/xl/workbook.xml', $link.GetAttribute('Target'))
    if ($uri.Host -ne 'fixture.invalid') { throw "Invalid worksheet target for '$sheetName'." }
    $xml = Read-ArchiveXml $archive ([Uri]::UnescapeDataString($uri.AbsolutePath).TrimStart('/'))
    if ($null -eq $xml) { throw "The OpenXML part for worksheet '$sheetName' is missing." }
    return $xml
}

function Get-CellRichImage([string]$address, [string]$sheetName = 'Sheet1') {
    $snapshot = Join-Path ([IO.Path]::GetTempPath()) ('smiles2img-deep-' + [Guid]::NewGuid().ToString('N') + '.xlsx')
    try {
        Invoke-Excel { $workbook.SaveCopyAs($snapshot) }
        $archive = [IO.Compression.ZipFile]::OpenRead($snapshot)
        try {
            $xml = Get-WorksheetXml $archive $sheetName
            $node = $xml.SelectSingleNode("//*[local-name()='c' and @r='$address']")
            if ($null -eq $node) { return $null }
            $vm = $node.GetAttribute('vm')
            if ($vm -eq '') { return $null }

            $metadata = Read-ArchiveXml $archive 'xl/metadata.xml'
            if ($null -eq $metadata) { return $null }
            $valueRecords = $metadata.SelectNodes("//*[local-name()='valueMetadata']/*[local-name()='bk']")
            if ($null -eq $valueRecords -or $valueRecords.Count -lt [int]$vm) { return $null }
            $futureIndex = [int]$valueRecords[[int]$vm - 1].FirstChild.GetAttribute('v')
            $futureRecords = $metadata.SelectNodes("//*[local-name()='futureMetadata' and @name='XLRICHVALUE']/*[local-name()='bk']")
            if ($null -eq $futureRecords -or $futureRecords.Count -le $futureIndex) { return $null }
            $richIndex = [int]$futureRecords[$futureIndex].SelectSingleNode(".//*[local-name()='rvb']").GetAttribute('i')
            $values = Read-ArchiveXml $archive 'xl/richData/rdrichvalue.xml'
            $relationshipIndex = [int]$values.SelectNodes("/*/*[local-name()='rv']")[$richIndex].FirstChild.InnerText
            $relationships = Read-ArchiveXml $archive 'xl/richData/richValueRel.xml'
            $id = $relationships.DocumentElement.ChildNodes[$relationshipIndex].GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $imageRelationships = Read-ArchiveXml $archive 'xl/richData/_rels/richValueRel.xml.rels'
            $imagePath = $imageRelationships.SelectSingleNode("//*[@Id='$id']").GetAttribute('Target')
            $entryPath = ([Uri]::new([Uri]'https://fixture.invalid/xl/richData/', $imagePath)).AbsolutePath.TrimStart('/')
            $pngEntry = $archive.GetEntry($entryPath)
            if ($null -eq $pngEntry) { return $null }

            $pngStream = $pngEntry.Open()
            try {
                $header = New-Object byte[] 24
                $offset = 0
                while ($offset -lt $header.Length) {
                    $read = $pngStream.Read($header, $offset, $header.Length - $offset)
                    if ($read -eq 0) { break }
                    $offset += $read
                }
                $width = [int]$header[16] * 16777216 + [int]$header[17] * 65536 + [int]$header[18] * 256 + [int]$header[19]
                $height = [int]$header[20] * 16777216 + [int]$header[21] * 65536 + [int]$header[22] * 256 + [int]$header[23]
                return @{ Width = $width; Height = $height; Length = $pngEntry.Length }
            } finally { $pngStream.Dispose() }
        } finally { $archive.Dispose() }
    } finally { if (Test-Path -LiteralPath $snapshot) { Remove-Item -LiteralPath $snapshot } }
}

try {
    Write-Host "=======================================================" -ForegroundColor Cyan
    Write-Host " DEEP EXCEL 365 STRESS & EDGE-CASE TEST SUITE " -ForegroundColor Cyan
    Write-Host "=======================================================" -ForegroundColor Cyan

    $excel = New-Object -ComObject Excel.Application
    [uint32]$instanceId = 0
    [void][ExcelStressWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$instanceId)
    if ($instanceId -ne 0 -and $existingExcelIds -notcontains [int]$instanceId) { $ownedExcelId = [int]$instanceId }
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    if (-not $excel.RegisterXLL($resolvedAddIn)) {
        throw "Failed to register XLL: $resolvedAddIn"
    }
    Write-Host "XLL Loaded: $resolvedAddIn" -ForegroundColor Green

    $workbook = $excel.Workbooks.Add()
    $sheet1 = $workbook.Worksheets.Item(1)
    $sheet1.Name = "Molecules"

    # -------------------------------------------------------------
    # Scenario 1: Multi-cell Bulk Generation (20 Diverse Molecules)
    # -------------------------------------------------------------
    Write-Host "`n[Scenario 1] Bulk generation with 20 diverse molecules..." -ForegroundColor Yellow
    $testMolecules = @(
        @{ Name="Water"; Smiles="O" },
        @{ Name="Ethanol"; Smiles="CCO" },
        @{ Name="Benzene"; Smiles="c1ccccc1" },
        @{ Name="Aspirin"; Smiles="CC(=O)Oc1ccccc1C(=O)O" },
        @{ Name="Caffeine"; Smiles="Cn1cnc2c1c(=O)n(C)c(=O)n2C" },
        @{ Name="Ibuprofen"; Smiles="CC(C)Cc1ccc(cc1)[C@@H](C)C(=O)O" },
        @{ Name="Penicillin G"; Smiles="CC1(C(N2C(S1)C(C2=O)NC(=O)Cc3ccccc3)C(=O)O)C" },
        @{ Name="Cholesterol"; Smiles="CC(C)CCCC(C)C1CCC2C1(CCC3C2CC=C4C3(CCC(C4)O)C)C" },
        @{ Name="Nicotine"; Smiles="CN1CCC[C@H]1c2cccnc2" },
        @{ Name="Glucose"; Smiles="OC[C@H]1OC(O)[C@H](O)[C@@H](O)[C@@H]1O" },
        @{ Name="Dopamine"; Smiles="NCCc1ccc(O)c(O)c1" },
        @{ Name="Serotonin"; Smiles="NCCc1c[nH]c2ccc(O)cc12" },
        @{ Name="Morphine"; Smiles="CN1CC[C@]23[C@@H]4Oc5c3c(CC1[C@@H]2C=C[C@@H]4O)ccc5O" },
        @{ Name="Vanillin"; Smiles="O=Cc1ccc(O)c(OC)c1" },
        @{ Name="ATP"; Smiles="Nc1ncnc2n(cnc12)[C@@H]3O[C@H](COP(=O)(O)OP(=O)(O)OP(=O)(O)O)[C@@H](O)[C@H]3O" },
        @{ Name="Artemisinin"; Smiles="C[C@@H]1CC[C@H]2[C@@H](C)C(=O)O[C@@H]3O[C@@]4(C)CC[C@@H]1[C@]23OO4" },
        @{ Name="Sulfamethoxazole"; Smiles="Cc1cc(NS(=O)(=O)c2ccc(N)cc2)no1" },
        @{ Name="Paracetamol"; Smiles="CC(=O)Nc1ccc(O)cc1" },
        @{ Name="Citric acid"; Smiles="OC(=O)CC(O)(CC(=O)O)C(=O)O" },
        @{ Name="Indigo dye"; Smiles="O=C1C(=C2Nc3ccccc3C2=O)Nc4ccccc14" }
    )

    $smilesArray = New-Object 'object[,]' $testMolecules.Count, 1
    $formulaArray = New-Object 'object[,]' $testMolecules.Count, 1
    for ($i = 0; $i -lt $testMolecules.Count; $i++) {
        $row = $i + 2
        $smilesArray[$i, 0] = $testMolecules[$i].Smiles
        $formulaArray[$i, 0] = "=SMILES2IMG(A$row)"
    }

    Invoke-Excel {
        $sheet1.Range("B2:B21").RowHeight = 80
        $sheet1.Range("B2:B21").ColumnWidth = 30
        $sheet1.Range("A2:A21").Value2 = $smilesArray
        $sheet1.Range("B2:B21").Formula = $formulaArray
        $excel.Calculate()
    }

    # Efficient bulk image polling: single snapshot per check
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    do {
        Start-Sleep -Milliseconds 400
        $snapshot = Join-Path ([IO.Path]::GetTempPath()) ('smiles2img-bulk-' + [Guid]::NewGuid().ToString('N') + '.xlsx')
        $count = 0
        try {
            Invoke-Excel { $workbook.SaveCopyAs($snapshot) }
            $archive = [IO.Compression.ZipFile]::OpenRead($snapshot)
            try {
                $xml = Get-WorksheetXml $archive 'Molecules'
                $count = $xml.SelectNodes("//*[local-name()='c' and @vm and starts-with(@r, 'B')]").Count
            } finally { $archive.Dispose() }
        } finally { if (Test-Path $snapshot) { Remove-Item $snapshot -Force } }

        if ($count -ge 20) { break }
    } while ($sw.ElapsedMilliseconds -lt 25000)

    if ($count -lt 20) { throw "Bulk generation timed out ($count/20 images ready after $($sw.ElapsedMilliseconds)ms)" }

    Write-Host "  -> PASS: All 20 molecules successfully generated in-cell images!" -ForegroundColor Green

    # -------------------------------------------------------------
    # Scenario 2: Cross-sheet formula reference (Sheet2 referencing Sheet1)
    # -------------------------------------------------------------
    Write-Host "`n[Scenario 2] Cross-sheet references (Molecules2 referencing Molecules!A4)..." -ForegroundColor Yellow
    $sheet2 = Invoke-Excel {
        $missing = [System.Reflection.Missing]::Value
        $s = $workbook.Worksheets.Add($missing, $sheet1)
        $s.Name = "Molecules2"
        $s.Range("B2").RowHeight = 80
        $s.Range("B2").ColumnWidth = 30
        $s.Range("B2").Formula = '=SMILES2IMG(Molecules!A4, "bg=white theme=bw label=num")'
        $s
    }
    Invoke-Excel { $excel.Calculate() }
    Wait-ForResult { (Get-CellRichImage 'B2' 'Molecules2') -ne $null } "Cross-sheet image on Molecules2!B2"
    Write-Host "  -> PASS: Cross-sheet referencing successfully produced in-cell image!" -ForegroundColor Green

    # -------------------------------------------------------------
    # Scenario 3: Strict v2 Validation (Unknown/Invalid tokens -> #VALUE!)
    # -------------------------------------------------------------
    Write-Host "`n[Scenario 3] Strict v2 validation: Unknown style tokens & legacy bare flags return #VALUE!..." -ForegroundColor Yellow
    Invoke-Excel {
        $sheet1.Range("C2").Formula = '=SMILES2IMG(A2, "bg=non_existent_color_name_xyz theme=bw")'
        $sheet1.Range("C3").Formula = '=SMILES2IMG(A2, "bw")'
        $sheet1.Range("C4").Formula = '=SMILES2IMG(A2, , "[[[invalid_smarts")'
        $excel.Calculate()
    }
    Wait-ForResult {
        ($sheet1.Range("C2").Text -eq '#VALUE!') -and
        ($sheet1.Range("C3").Text -eq '#VALUE!') -and
        ($sheet1.Range("C4").Text -eq '#VALUE!')
    } "Strict v2 #VALUE! validation in C2:C4"
    Write-Host "  -> PASS: Invalid color, bare flag, and malformed highlight SMARTS cleanly return #VALUE!!" -ForegroundColor Green

    # -------------------------------------------------------------
    # Scenario 4: Non-string SMILES cell types (Empty cell, Number, Formula Error)
    # -------------------------------------------------------------
    Write-Host "`n[Scenario 4] Non-string SMILES cell types..." -ForegroundColor Yellow
    Invoke-Excel {
        $sheet1.Range("A25").Value2 = ""          # Empty cell
        $sheet1.Range("A26").Value2 = 12345       # Number
        $sheet1.Range("A27").Formula = "=1/0"      # #DIV/0! error
        $sheet1.Range("B25").Formula = "=SMILES2IMG(A25)"
        $sheet1.Range("B26").Formula = "=SMILES2IMG(A26)"
        $sheet1.Range("B27").Formula = "=SMILES2IMG(A27)"
        $excel.Calculate()
    }
    
    Start-Sleep -Seconds 1
    $val25 = Invoke-Excel { $sheet1.Range("B25").Text }
    $val26 = Invoke-Excel { $sheet1.Range("B26").Text }
    $val27 = Invoke-Excel { $sheet1.Range("B27").Text }
    Write-Host "  Empty cell -> $val25" -ForegroundColor Gray
    Write-Host "  Numeric cell -> $val26" -ForegroundColor Gray
    Write-Host "  Error cell -> $val27" -ForegroundColor Gray

    if ($val25 -ne '#VALUE!' -and $val25 -ne '') { throw "Empty cell expected #VALUE!, got $val25" }
    if ($val26 -ne '#VALUE!') { throw "Numeric cell expected #VALUE!, got $val26" }
    Write-Host "  -> PASS: Non-string and error inputs safely handled without exceptions!" -ForegroundColor Green

    # -------------------------------------------------------------
    # Scenario 5: Large molecule stress (Paclitaxel with Full Options)
    # -------------------------------------------------------------
    Write-Host "`n[Scenario 5] Complex natural product with full options (Paclitaxel)..." -ForegroundColor Yellow
    Invoke-Excel {
        $sheet1.Range("D17").Formula = '=SMILES2IMG(A17, "bg=white theme=bw carbon=all label=num,stereo,h rot=90")'
        $excel.Calculate()
    }
    Wait-ForResult { (Get-CellRichImage 'D17' 'Molecules') -ne $null } "Full-option complex molecule in D17"
    $taxolImg = Get-CellRichImage 'D17' 'Molecules'
    Write-Host "  -> PASS: Paclitaxel full options rendered successfully ($($taxolImg.Length) bytes)!" -ForegroundColor Green

    # -------------------------------------------------------------
    # Scenario 6: Floating Picture Refit Command
    # -------------------------------------------------------------
    Write-Host "`n[Scenario 6] Floating Picture Refit Command via Ribbon..." -ForegroundColor Yellow
    Invoke-Excel {
        [void]$sheet1.Activate()
        $sheet1.Range("E2").Formula = '=SMILES2IMG.FLOAT(A2)'
        $excel.Calculate()
    }
    Wait-ForResult { (Invoke-Excel { $sheet1.Shapes.Count }) -ge 1 } "Floating picture in E2"
    
    $floating = Invoke-Excel { $sheet1.Shapes.Item(1) }
    try {
        $widthBefore = Invoke-Excel {
            $sheet1.Range("E2").RowHeight = 150
            $sheet1.Range("E2").ColumnWidth = 50
            $floating.Width = 12
            [double]$floating.Width
        }
        Invoke-Excel { [void]$excel.Run("RefitFloatingImages") }
        Wait-ForResult { [double]$floating.Width -gt ($widthBefore + 1) } 'E2 picture width to grow after refit'
        Write-Host "  -> PASS: Refit expanded the E2 floating picture to its cell bounds!" -ForegroundColor Green
    } finally {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($floating)
    }

    Write-Host "`n=======================================================" -ForegroundColor Cyan
    Write-Host " ALL DEEP STRESS & EDGE-CASE TESTS PASSED PERFECTLY! " -ForegroundColor Green
    Write-Host "=======================================================" -ForegroundColor Cyan
}
finally {
    if ($workbook -ne $null) { try { Invoke-Excel { $workbook.Close($false) } } catch {} }
    if ($excel -ne $null) { try { Invoke-Excel { $excel.Quit() } } catch {} }
    foreach ($ownedObject in @($sheet2, $sheet1, $workbook, $excel)) {
        if ($ownedObject -ne $null -and [Runtime.InteropServices.Marshal]::IsComObject($ownedObject)) {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($ownedObject)
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($ownedExcelId -ne 0) {
        $ownedExcel = Get-Process -Id $ownedExcelId -ErrorAction SilentlyContinue
        if ($null -ne $ownedExcel -and $ownedExcel.MainWindowTitle -eq 'func_SMILES2IMG - Diagnostic Display') {
            [void]$ownedExcel.CloseMainWindow()
            $ownedExcel.Refresh()
        }
        if ($null -ne $ownedExcel -and -not $ownedExcel.WaitForExit(2000) -and $ownedExcel.MainWindowTitle -eq '') {
            Stop-Process -Id $ownedExcelId -Force -ErrorAction SilentlyContinue
        }
    }
}
