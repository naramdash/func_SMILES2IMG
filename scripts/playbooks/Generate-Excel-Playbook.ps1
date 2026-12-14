<#
.SYNOPSIS
    Generates the official self-contained func_SMILES2IMG Excel Interactive Playbook
    (10 tabs: Quick Start -> Core Rendering -> Properties/3D -> SAR/SMARTS ->
    Conversions -> Styles -> Reaction SMILES -> Real-World Lab Workflows -> Legacy .FLOAT ->
    Complete 22-Function & Ribbon Reference).
#>
param(
    [string]$AddInPath = (Join-Path $PSScriptRoot '..\..\office-addin\dist\x64\Smiles2Img-AddIn64-packed.xll'),
    [string]$OutputPath = (Join-Path $PSScriptRoot '..\..\examples\func_SMILES2IMG_Excel_Playbook.xlsx')
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

# C# Excel COM helper to set 2D object arrays and formulas cleanly across PowerShell dynamic binder
Add-Type -ReferencedAssemblies 'Microsoft.CSharp.dll' -TypeDefinition @'
using System;
public static class ExcelPlaybookHelper {
    public static void SetRangeValue2(object range, object[,] data) {
        dynamic r = range;
        r.Value2 = data;
    }
    public static void SetRangeFormula(object range, object[,] formulas) {
        dynamic r = range;
        try { r.Formula2 = formulas; }
        catch { r.Formula = formulas; }
    }
}
'@

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
if (-not (Test-Path -LiteralPath $AddInPath)) {
    $fallbackXll = Join-Path $env:APPDATA 'Microsoft\AddIns\Smiles2Img\Smiles2Img-AddIn64.xll'
    if (Test-Path -LiteralPath $fallbackXll) { $AddInPath = $fallbackXll }
}
$resolvedAddIn = (Resolve-Path -LiteralPath $AddInPath).Path
$targetFile = [System.IO.Path]::GetFullPath($OutputPath)
$docsPublicFile = [System.IO.Path]::GetFullPath((Join-Path $repoRoot 'website\public\examples\func_SMILES2IMG_Excel_Playbook.xlsx'))

New-Item -ItemType Directory -Path (Split-Path -Parent $targetFile) -Force | Out-Null
New-Item -ItemType Directory -Path (Split-Path -Parent $docsPublicFile) -Force | Out-Null

Import-Module (Join-Path $repoRoot 'scripts\common\OfficeAutomation.psm1') -DisableNameChecking
# Load Smiles2Img.Core to verify canonical InChI strings for Tab 6 parity demos.
[void](Import-SmilesCoreAssembly -RepoRoot $repoRoot)
$addinVersion = Get-RepoVersion -RepoRoot $repoRoot

Write-Host "=== Generating func_SMILES2IMG v$addinVersion — 10-Tab Self-Contained Excel Playbook ===" -ForegroundColor Cyan
Write-Host "Add-in : $resolvedAddIn" -ForegroundColor Gray
Write-Host "Output : $targetFile" -ForegroundColor Gray

$stagedFile = Join-Path (Split-Path -Parent $targetFile) ('.playbook-' + [Guid]::NewGuid().ToString('N') + '.xlsx')

function Invoke-Excel([scriptblock]$operation, [int]$timeoutSec = 45) {
    $deadline = [DateTime]::UtcNow.AddSeconds($timeoutSec)
    do {
        try { return (& $operation) }
        catch {
            $hex = '{0:X8}' -f $_.Exception.HResult
            if (($hex -notmatch '80010001|8001010A|800AC472' -and
                 $_.Exception.ToString() -notmatch '80010001|8001010A|800AC472|rejected') -or
                [DateTime]::UtcNow -ge $deadline) { throw }
            Start-Sleep -Milliseconds 350
        }
    } while ($true)
}

function Get-ColLetter([int]$colIdx1Based) {
    $n = $colIdx1Based
    $res = ''
    while ($n -gt 0) {
        $rem = ($n - 1) % 26
        $res = [char](65 + $rem) + $res
        $n = [math]::Floor(($n - 1) / 26)
    }
    return $res
}

function Set-BannerAndCallout {
    param(
        [object]$sheet,
        [int]$numCols,
        [string]$title,
        [string]$subtitle,
        [int]$titleBgBgr,
        [int]$subBgBgr = 0xF5F3EF
    )
    $lastCol = Get-ColLetter $numCols
    Invoke-Excel {
        $r1 = $sheet.Range("A1:${lastCol}1")
        $r1.Merge()
        $sheet.Range('A1').Value2 = $title
        $r1.Font.Name = 'Segoe UI'
        $r1.Font.Size = 14
        $r1.Font.Bold = $true
        $r1.Font.Color = 0xFFFFFF
        $r1.Interior.Color = $titleBgBgr
        $r1.RowHeight = 34
        $r1.VerticalAlignment = -4108
        $r1.HorizontalAlignment = -4131
        $r1.IndentLevel = 1

        $r2 = $sheet.Range("A2:${lastCol}2")
        $r2.Merge()
        $sheet.Range('A2').Value2 = $subtitle
        $r2.Font.Name = 'Segoe UI'
        $r2.Font.Size = 9.5
        $r2.Font.Color = 0x333333
        $r2.Interior.Color = $subBgBgr
        $r2.RowHeight = 28
        $r2.WrapText = $true
        $r2.VerticalAlignment = -4108
        $r2.HorizontalAlignment = -4131
        $r2.IndentLevel = 1
    }
}

function Add-StyledTable {
    param(
        [object]$sheet,
        [int]$headerRow,
        [string[]]$headers,
        [array]$rows,
        [hashtable]$formulas = @{},
        [int]$headerBgBgr,
        [int[]]$colWidths = @(),
        [int]$rowHeight = 76,
        [int[]]$leftAlignCols = @(),
        [int[]]$monoCols = @()
    )
    $numCols = $headers.Length
    $numRows = $rows.Length
    $lastCol = Get-ColLetter $numCols
    $startRow = $headerRow + 1
    $endRow = $startRow + $numRows - 1

    Invoke-Excel {
        for ($c = 0; $c -lt $numCols; $c++) {
            $sheet.Cells.Item($headerRow, $c + 1).Value2 = $headers[$c]
        }
        $hr = $sheet.Range("A${headerRow}:${lastCol}${headerRow}")
        $hr.Font.Name = 'Segoe UI'
        $hr.Font.Bold = $true
        $hr.Font.Size = 10
        $hr.Font.Color = 0xFFFFFF
        $hr.Interior.Color = $headerBgBgr
        $hr.RowHeight = 26
        $hr.WrapText = $true
        $hr.VerticalAlignment = -4108
        $hr.HorizontalAlignment = -4108
    }

    if ($numRows -gt 0) {
        $dataArr = New-Object 'object[,]' $numRows, $numCols
        for ($r = 0; $r -lt $numRows; $r++) {
            for ($c = 0; $c -lt $numCols; $c++) {
                $val = $rows[$r][$c]
                if ($val -is [string] -and $val.StartsWith('=')) { $val = "'" + $val }
                $dataArr[$r, $c] = $val
            }
        }

        Invoke-Excel {
            $dr = $sheet.Range("A${startRow}:${lastCol}${endRow}")
            [ExcelPlaybookHelper]::SetRangeValue2($dr, $dataArr)
            $dr.Font.Name = 'Segoe UI'
            $dr.Font.Size = 9.5
            $dr.RowHeight = $rowHeight
            $dr.WrapText = $true
            $dr.Borders.LineStyle = 1
            $dr.Borders.Color = 0xDCDCDC
            $dr.VerticalAlignment = -4108
            $dr.HorizontalAlignment = -4108

            # Subtle zebra striping for readability
            for ($r = 0; $r -lt $numRows; $r++) {
                if ($r % 2 -eq 1) {
                    $sheet.Range("A$($startRow + $r):${lastCol}$($startRow + $r)").Interior.Color = 0xFAF9F7
                }
            }

            foreach ($lc in $leftAlignCols) {
                $cl = Get-ColLetter $lc
                $sheet.Range("${cl}${startRow}:${cl}${endRow}").HorizontalAlignment = -4131
            }
            foreach ($mc in $monoCols) {
                $cl = Get-ColLetter $mc
                $mr = $sheet.Range("${cl}${startRow}:${cl}${endRow}")
                $mr.Font.Name = 'Consolas'
                $mr.Font.Size = 9.5
            }
        }
    }

    if ($colWidths.Length -eq $numCols) {
        Invoke-Excel {
            for ($c = 0; $c -lt $numCols; $c++) {
                $sheet.Columns.Item($c + 1).ColumnWidth = $colWidths[$c]
            }
        }
    }

    foreach ($colKey in $formulas.Keys) {
        $colFormulas = $formulas[$colKey]
        $fArr = New-Object 'object[,]' $colFormulas.Length, 1
        for ($r = 0; $r -lt $colFormulas.Length; $r++) {
            $fArr[$r, 0] = $colFormulas[$r]
        }
        Invoke-Excel {
            $fr = $sheet.Range("${colKey}${startRow}:${colKey}$($startRow + $colFormulas.Length - 1)")
            [ExcelPlaybookHelper]::SetRangeFormula($fr, $fArr)
        }
    }
}

function Add-SectionHeader {
    param([object]$sheet, [int]$row, [int]$numCols, [string]$text, [int]$bgBgr = 0xEAECEF, [int]$fgBgr = 0x1E293B)
    $lastCol = Get-ColLetter $numCols
    Invoke-Excel {
        $rng = $sheet.Range("A${row}:${lastCol}${row}")
        $rng.Merge()
        $sheet.Range("A${row}").Value2 = $text
        $rng.Font.Bold = $true
        $rng.Font.Size = 11
        $rng.Font.Color = $fgBgr
        $rng.Interior.Color = $bgBgr
        $rng.RowHeight = 25
        $rng.VerticalAlignment = -4108
        $rng.HorizontalAlignment = -4131
        $rng.IndentLevel = 1
    }
}

# Pre-build canonical InChI strings via RDKit / NativeIndigo for Tab 6 parity showcase
$inchiAspirin = [Smiles2Img.Rendering.MoleculeRenderer]::TryConvertToInchi('CC(=O)Oc1ccccc1C(=O)O')

$excel = $null
$workbook = $null
$saved = $false

try {
    Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq '' } | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 400

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $excel.DisplayAlerts = $false

    Write-Host "Excel Version: $($excel.Version)" -ForegroundColor Gray
    if (-not $excel.RegisterXLL($resolvedAddIn)) {
        throw "Failed to register XLL: $resolvedAddIn"
    }
    Write-Host "[OK] Registered XLL add-in" -ForegroundColor Green

    $workbook = $excel.Workbooks.Add()
    $excel.Calculation = -4135 # xlCalculationManual while populating all 10 tabs cleanly
    while ($workbook.Worksheets.Count -lt 10) {
        $null = $workbook.Worksheets.Add($workbook.Worksheets.Item($workbook.Worksheets.Count))
    }

    $tabSpecs = @(
        @{ Name = '0. Start Here';             Color = 0x6E760F }, # Teal #0F766E (BGR)
        @{ Name = '1. Structure Rendering';    Color = 0xB4661B }, # Blue
        @{ Name = '2. Properties & 3D';        Color = 0x417C10 }, # Excel Green
        @{ Name = '3. SAR & SMARTS';           Color = 0x993366 }, # Purple
        @{ Name = '4. Notation Conversions';   Color = 0x8F5E00 }, # Deep Cyan
        @{ Name = '5. Styles & Transforms';    Color = 0x0066CC }, # Amber/Orange
        @{ Name = '6. Reaction SMILES';        Color = 0x52731E }, # Olive Teal
        @{ Name = '7. Real-World Workflows';   Color = 0x2647D2 }, # Coral Red
        @{ Name = '8. Legacy Excel (.FLOAT)';  Color = 0x336633 }, # Forest
        @{ Name = '9. Ribbon & Reference';     Color = 0x3B291E }  # Slate Navy
    )
    $sheets = @()
    for ($i = 0; $i -lt 10; $i++) {
        $ws = $workbook.Worksheets.Item($i + 1)
        $ws.Name = $tabSpecs[$i].Name
        $ws.Tab.Color = $tabSpecs[$i].Color
        $sheets += $ws
    }

    # =========================================================================
    # TAB 0: Start Here — Self-Contained Quickstart, Roadmap & 3-Min Sandbox
    # =========================================================================
    Write-Host '[1/10] Building Tab 0: Start Here...' -ForegroundColor Yellow
    $s0 = $sheets[0]
    Set-BannerAndCallout $s0 7 `
        "func_SMILES2IMG v$addinVersion — Self-Contained Microsoft Excel Playbook" `
        "No web documentation needed! Explore all 10 tabs from basics to real-world lab workflows. Offline-by-Default (Online Lookup: OFF): RDKit 2026.09.3 descriptors/SMARTS/InChI (20 scalar formulas), Indigo 2D rendering (2 image formulas), Ketcher 2D, and the built-in 115-compound catalog run 100% offline. Toggle [SMILES] -> [Online Lookup] ON anytime to auto-recalculate unlisted PubChem names or fetch RCSB PDBs." `
        0x6E760F

    Add-SectionHeader $s0 4 7 'A. Interactive Sandbox — Try Editing Any Input (Col C) or Double-Click Any Structure Cell (Col E)'
    $t0Headers = @('#', 'Capability', 'Editable Input', 'Formula Syntax (Copyable)', 'Live Result (In-Cell)', 'How to Try It Right Now', 'What You Learn')
    $t0Widths  = @(5, 22, 26, 36, 26, 30, 48)
    $t0Rows = @(
        @(1, 'Name -> 2D Structure',   'Aspirin',                              '=SMILES2IMG(NAME2SMILES(C6))',   '', 'Change "Aspirin" to "Caffeine"',        'Built-in 115-compound catalog works offline via NAME2SMILES(); toggle [Online Lookup: ON] for PubChem'),
        @(2, 'CAS -> 2D Structure',    '58-08-2',                              '=SMILES2IMG(CAS2SMILES(C7))',    '', 'Try "50-78-2" (Aspirin)',               'Strict CAS bridge (local checksum validation) into SMILES2IMG; offline 115 compounds + opt-in PubChem'),
        @(3, 'SMILES -> 2D Structure', 'CC(=O)Oc1ccccc1C(=O)O',                '=SMILES2IMG(C8)',                '', 'Double-click Col E to open Ketcher',    'Offline local Indigo rendering; scales cleanly when resizing rows/columns'),
        @(4, 'InChI -> 2D Structure',  'InChI=1S/C8H10N4O2/c1-10-4-9-6-5(10)7(13)12(3)8(14)11(6)2/h4H,1-3H3', '=SMILES2IMG(INCHI2SMILES(C9))', '', 'Bridge InChI via INCHI2SMILES()', 'Decodes IUPAC Standard InChI cleanly into the SMILES2* rendering & property pipeline'),
        @(5, 'Molecular Weight (MW)',  'CC(=O)Oc1ccccc1C(=O)O',                '=SMILES2MW(C10)',                '', 'Use in math: =SMILES2MW(C10)*10',       'Returns a native Excel Double (180.16) for stoichiometry & mass formulas'),
        @(6, 'Chemical Formula',       'CC(=O)Oc1ccccc1C(=O)O',                '=SMILES2FORMULA(C11)',           '', 'Combine with text: & operator',         'Local offline Hill formula (C9H8O4) without server calls'),
        @(7, 'TPSA (Polar Surface)',   'CC(=O)Oc1ccccc1C(=O)O',                '=SMILES2TPSA(C12)',              '', 'Pass TRUE: =SMILES2TPSA(C12,TRUE)',     'RDKit Ertl TPSA (A^2; optional TRUE includes S/P atoms)'),
        @(8, 'Substructure Match',     'CC(=O)Oc1ccccc1C(=O)O',                '=SMILES.MATCH(C13, "c1ccccc1")', '', 'Swap "c1ccccc1" -> "C(=O)O"',           'Returns TRUE/FALSE for SMARTS/SMILES pharmacophore filtering'),
        @(9, 'ACS 1996 B&W + Stereo',  'CC(C)Cc1ccc(cc1)[C@@H](C)C(=O)O',      '=SMILES2IMG(C14, "preset=acs label=stereo")','', 'Or click Ribbon -> Style Presets',     'Combine preset= with overrides: ACS 1996 monochrome + real CIP (R/S) labels'),
        @(10,'Dark Slide (Pastel CPK)','Cn1cnc2c1c(=O)n(C)c(=O)n2C',           '=SMILES2IMG(C15, "preset=dark bg=#1E293B")','', 'Right-click -> Copy Vector SVG',     'High-contrast pastel CPK + crisp white carbon bonds over dark cells or slides')
    )
    $t0Formulas = @{
        'E' = @(
            '=SMILES2IMG(NAME2SMILES(C6))',
            '=SMILES2IMG(CAS2SMILES(C7))',
            '=SMILES2IMG(C8)',
            '=SMILES2IMG(INCHI2SMILES(C9))',
            '=SMILES2MW(C10)',
            '=SMILES2FORMULA(C11)',
            '=SMILES2TPSA(C12)',
            '=SMILES.MATCH(C13, "c1ccccc1")',
            '=SMILES2IMG(C14, "preset=acs label=stereo")',
            '=SMILES2IMG(C15, "preset=dark bg=#1E293B")'
        )
    }
    Add-StyledTable $s0 5 $t0Headers $t0Rows $t0Formulas 0x88940D $t0Widths 72 @(2,3,4,6,7) @(3,4)

    Add-SectionHeader $s0 17 7 'B. Playbook Roadmap — What Each Tab Teaches (Click Any Tab Below to Jump In)'
    $mapHeaders = @('Tab', 'Sheet Name', 'Level', 'Primary Goal', 'Key Functions / Tools Demonstrated', 'Hands-On Exercise Included', 'Best For')
    $mapRows = @(
        @('0', '0. Start Here',            'Beginner',     'Quick orientation & live sandbox',             'Top 10 formulas + double-click edit',             'Edit Col C & double-click Col E',           'First-time users'),
        @('1', '1. Structure Rendering',   'Beginner',     'Render from Name, CAS, SMILES & InChI',        '=SMILES2IMG, =NAME2SMILES, =CAS2SMILES, =INCHI2SMILES', 'Drag down across 12 compound rows',   'Catalogs & inventories'),
        @('2', '2. Properties & 3D',       'Intermediate', '14-col medicinal chemistry screening table',   'All 9 SMILES property & 3D complexity UDFs',      'Live AVERAGE & SUM dashboard',              'Drug discovery & ADMET'),
        @('3', '3. SAR & SMARTS',          'Intermediate', 'Substructure highlighting & SMARTS filters',   '=SMILES.MATCH, [highlight], LogP & TPSA',         'Edit Query B3 + built-in 12-group SMARTS',  'SAR & scaffold filters'),
        @('4', '4. Notation Conversions',  'Intermediate', 'Standardize & deduplicate chemical IDs',       '=CAS2SMILES, =SMILES2CAS, =CAS2NAME, =NAME2CAS, InChIKey', 'Duplicate detector + CAS bridges',  'Database cleaning'),
        @('5', '5. Styles & Transforms',   'Intermediate', 'ACS B&W, Dark Mode, NMR numbering, rotation',  'All 23 key=value style & highlight presets',      'Edit benchmark molecule B3',                'Papers & presentations'),
        @('6', '6. Reaction SMILES',       'Advanced',     'Organic reaction schemes (>> & >reagent>)',    '=SMILES2IMG(rxn), theme=bw, [highlight]',         'Double-click Aspirin synthesis in Ketcher', 'Synthetic chemistry'),
        @('7', '7. Real-World Workflows',  'Production',   'Copy-ready Stoichiometry & MPO Triage labs',   'Live mg/mmol scaling + Yield % + MPO IF/AND',     'Change Target mmol (H6) to rescale lab',    'Daily bench & med-chem'),
        @('8', '8. Legacy Excel (.FLOAT)', 'Compat',       'Excel 2016 / 2019 / 2021 floating shapes',     '=SMILES2IMG.FLOAT (+ NAME/CAS/InChI bridges)',    '10 floating cell-anchored shapes',          'Excel 2016-2021 users'),
        @('9', '9. Ribbon & Reference',    'Reference',    'Complete 22-UDF catalog & Ribbon guide',     'All 22 UDFs, Copy SMILES v, Copy SVG v, Errors',  'Quick lookup for every Ribbon & UDF tool',    'Offline desktop reference')
    )
    Add-StyledTable $s0 18 $mapHeaders $mapRows @{} 0x475569 @() 28 @(2,4,5,6,7) @()

    # =========================================================================
    # TAB 1: Structure Rendering (Name, CAS, SMILES, InChI)
    # =========================================================================
    Write-Host '[2/10] Building Tab 1: Structure Rendering...' -ForegroundColor Yellow
    $s1 = $sheets[1]
    Set-BannerAndCallout $s1 8 `
        '1. Structure Rendering — Auto-Render from Name, CAS, SMILES & InChI' `
        'Tip: Set Row Height to 62-80 pt for comfortable viewing. On Excel 365/2024, images live natively inside cells and sort/filter with your table. On Excel 2016-2021, append .FLOAT (see Tab 8).' `
        0xB4661B

    $t1Headers = @('#', 'Input Type', 'Input (Name / CAS / SMILES / InChI)', 'Formula Used', '2D Structure (In-Cell)', 'Resolved SMILES', 'Resolved Name', 'Chemical Class & Notes')
    $t1Widths  = @(5, 15, 34, 34, 26, 36, 20, 42)
    $t1Rows = @(
        @(1,  'Common Name', 'Aspirin',                                                                   '=SMILES2IMG(NAME2SMILES(C4))',   '', '=NAME2SMILES(C4)',   '=SMILES2NAME(F4)',   'Acetylsalicylic acid — NSAID analgesic (Name bridge)'),
        @(2,  'Common Name', 'Ibuprofen',                                                                 '=SMILES2IMG(NAME2SMILES(C5))',   '', '=NAME2SMILES(C5)',   '=SMILES2NAME(F5)',   'Propionic acid NSAID with 1 chiral center'),
        @(3,  'Common Name', 'Caffeine',                                                                  '=SMILES2IMG(NAME2SMILES(C6))',   '', '=NAME2SMILES(C6)',   '=SMILES2NAME(F6)',   'Methylxanthine purine alkaloid'),
        @(4,  'Common Name', 'Paracetamol',                                                               '=SMILES2IMG(NAME2SMILES(C7))',   '', '=NAME2SMILES(C7)',   '=SMILES2NAME(F7)',   'Acetaminophen — para-aminophenol analgesic'),
        @(5,  'CAS Number',  '50-78-2',                                                                   '=SMILES2IMG(CAS2SMILES(C8))',    '', '=CAS2SMILES(C8)',    '=CAS2NAME(C8)',      'Aspirin CAS number — strict CAS bridge & direct name'),
        @(6,  'CAS Number',  '58-08-2',                                                                   '=SMILES2IMG(CAS2SMILES(C9))',    '', '=CAS2SMILES(C9)',    '=CAS2NAME(C9)',      'Caffeine CAS registry lookup'),
        @(7,  'CAS Number',  '103-90-2',                                                                  '=SMILES2IMG(CAS2SMILES(C10))',   '', '=CAS2SMILES(C10)',   '=CAS2NAME(C10)',     'Acetaminophen / Paracetamol CAS lookup'),
        @(8,  'SMILES',      'c1ccccc1',                                                                  '=SMILES2IMG(C11)','', 'c1ccccc1',           '=SMILES2NAME(C11)',  'Benzene — local offline rendering (no network)'),
        @(9,  'SMILES',      'CCO',                                                                       '=SMILES2IMG(C12)','', 'CCO',                '=SMILES2NAME(C12)',  'Ethanol — primary aliphatic alcohol'),
        @(10, 'SMILES',      'CN1CCC[C@H]1c2cccnc2',                                                      '=SMILES2IMG(C13)','', 'CN1CCC[C@H]1c2cccnc2','=SMILES2NAME(C13)', 'Nicotine — chiral pyrrolidine + pyridine'),
        @(11, 'SMILES',      'O=Cc1ccc(O)c(OC)c1',                                                        '=SMILES2IMG(C14)','', 'O=Cc1ccc(O)c(OC)c1', '=SMILES2NAME(C14)',  'Vanillin — phenolic aromatic aldehyde'),
        @(12, 'IUPAC InChI', 'InChI=1S/C8H10N4O2/c1-10-4-9-6-5(10)7(13)12(3)8(14)11(6)2/h4H,1-3H3',       '=SMILES2IMG(INCHI2SMILES(C15))', '', '=INCHI2SMILES(C15)', '=SMILES2NAME(F15)',  'InChI bridge: decode via INCHI2SMILES then render & enrich via SMILES2*')
    )
    $t1Formulas = @{
        'E' = @('=SMILES2IMG(NAME2SMILES(C4))','=SMILES2IMG(NAME2SMILES(C5))','=SMILES2IMG(NAME2SMILES(C6))','=SMILES2IMG(NAME2SMILES(C7))','=SMILES2IMG(CAS2SMILES(C8))','=SMILES2IMG(CAS2SMILES(C9))','=SMILES2IMG(CAS2SMILES(C10))','=SMILES2IMG(C11)','=SMILES2IMG(C12)','=SMILES2IMG(C13)','=SMILES2IMG(C14)','=SMILES2IMG(INCHI2SMILES(C15))');
        'F' = @('=NAME2SMILES(C4)','=NAME2SMILES(C5)','=NAME2SMILES(C6)','=NAME2SMILES(C7)','=CAS2SMILES(C8)','=CAS2SMILES(C9)','=CAS2SMILES(C10)','c1ccccc1','CCO','CN1CCC[C@H]1c2cccnc2','O=Cc1ccc(O)c(OC)c1','=INCHI2SMILES(C15)');
        'G' = @('=SMILES2NAME(F4)','=SMILES2NAME(F5)','=SMILES2NAME(F6)','=SMILES2NAME(F7)','=CAS2NAME(C8)','=CAS2NAME(C9)','=CAS2NAME(C10)','=SMILES2NAME(C11)','=SMILES2NAME(C12)','=SMILES2NAME(C13)','=SMILES2NAME(C14)','=SMILES2NAME(F15)')
    }
    Add-StyledTable $s1 3 $t1Headers $t1Rows $t1Formulas 0xC97A22 $t1Widths 74 @(2,3,4,6,8) @(3,4,6)

    # =========================================================================
    # TAB 2: Physicochemical Properties & 3D Complexity Dashboard
    # =========================================================================
    Write-Host '[3/10] Building Tab 2: Properties & 3D Complexity Dashboard...' -ForegroundColor Yellow
    $s2 = $sheets[2]
    $t2Cols = @(
        @{ H = '#';              W = 5;  Fn = $null },
        @{ H = 'Compound';       W = 15; Fn = $null },
        @{ H = 'SMILES';         W = 24; Fn = $null },
        @{ H = '2D Structure';   W = 22; Fn = 'SMILES2IMG' },
        @{ H = 'Formula';        W = 13; Fn = 'SMILES2FORMULA' },
        @{ H = 'MW (g/mol)';     W = 11; Fn = 'SMILES2MW' },
        @{ H = 'Exact Mass';     W = 12; Fn = 'SMILES2EXACTMASS' },
        @{ H = 'LogP';           W = 8;  Fn = 'SMILES2LOGP' },
        @{ H = 'TPSA (A^2)';     W = 10; Fn = 'SMILES2TPSA' },
        @{ H = 'Heavy';          W = 7;  Fn = 'SMILES2HEAVY' },
        @{ H = 'Rings';          W = 7;  Fn = 'SMILES2RINGS' },
        @{ H = 'Arom';           W = 7;  Fn = 'SMILES2AROMATIC' },
        @{ H = 'Fsp3';           W = 8;  Fn = 'SMILES2FSP3' },
        @{ H = 'Med-Chem Note';  W = 36; Fn = $null }
    )
    Set-BannerAndCallout $s2 $t2Cols.Length `
        '2. Physicochemical Descriptors & 3D Complexity Dashboard (Offline Engine)' `
        'RDKit 2026.09.3 Wildman-Crippen LogP & Ertl TPSA paired with 3D complexity metrics: Fsp3 >= 0.25 and fewer Aromatic Rings help improve solubility. All numeric outputs work directly inside AVERAGE / SUM / COUNTIF / IF!' `
        0x417C10

    $t2Drugs = @(
        @('Aspirin',      'CC(=O)Oc1ccccc1C(=O)O',                                                                                           'NSAID; C9H8O4; flat aromatic (Fsp3=0.11)'),
        @('Ibuprofen',    'CC(C)Cc1ccc(cc1)[C@@H](C)C(=O)O',                                                                                 '(S)-NSAID; LogP=3.21; Fsp3=0.46'),
        @('Caffeine',     'Cn1cnc2c1c(=O)n(C)c(=O)n2C',                                                                                      'Purine CNS stimulant; LogP=-1.03; TPSA=61.8'),
        @('Paracetamol',  'CC(=O)Nc1ccc(O)cc1',                                                                                              'Analgesic; compact MW=151.17; TPSA=49.3'),
        @('Penicillin G', 'CC1([C@@H](N2[C@H](S1)[C@@H](C2=O)NC(=O)Cc3ccccc3)C(=O)O)C',                                                      'Beta-lactam antibiotic; bicyclic core'),
        @('Morphine',     'CN1CC[C@]23[C@@H]4Oc5c3c(C[C@@H]1[C@@H]2C=C[C@@H]4O)ccc5O',                                                       'Opioid alkaloid; rigid 5-ring 3D scaffold'),
        @('Dopamine',     'NCCc1ccc(O)c(O)c1',                                                                                               'Neurotransmitter; low MW catecholamine'),
        @('Nicotine',     'CN1CCC[C@H]1c2cccnc2',                                                                                            'Cholinergic ligand; Fsp3=0.50; LogP=1.85'),
        @('Artemisinin',  'C[C@@H]1CC[C@H]2[C@@H](C)C(=O)O[C@@H]3O[C@@]4(C)CC[C@@H]1[C@]23OO4',                                              'Antimalarial endoperoxide; Fsp3=0.93; 0 arom rings'),
        @('Cholesterol',  'C[C@H](CCCC(C)C)[C@H]1CC[C@@H]2[C@@]1(CC[C@H]3[C@H]2CC=C4[C@@]3(CC[C@@H](C4)O)C)C',                               'Sterol lipid; high Fsp3 (0.93) & LogP (7.39)'),
        @('Atorvastatin', 'CC(C)c1c(C(=O)Nc2ccccc2)c(c(n1CC[C@@H](C[C@@H](CC(=O)O)O)O)c3ccc(F)cc3)c4ccccc4',                                  'Statin; 4 aromatic rings; MW=558.7; fluorinated pyrrole'),
        @('Paclitaxel',   'CC1=C2[C@@]([C@]([C@H]([C@@H]3[C@]4([C@H](OC4)C[C@@H]([C@]3(C(=O)[C@@H]2OC(=O)C)C)O)OC(=O)C)OC(=O)c5ccccc5)(C[C@@H]1OC(=O)[C@H](O)[C@@H](NC(=O)c6ccccc6)c7ccccc7)O)(C)C','Taxol natural product; 7 rings; MW=853.9')
    )
    $t2Start = 4
    $t2End = $t2Start + $t2Drugs.Length - 1
    $t2Rows = @()
    for ($i = 0; $i -lt $t2Drugs.Length; $i++) {
        $r = New-Object object[] $t2Cols.Length
        for ($c = 0; $c -lt $r.Length; $c++) { $r[$c] = '' }
        $r[0] = $i + 1; $r[1] = $t2Drugs[$i][0]; $r[2] = $t2Drugs[$i][1]; $r[$r.Length - 1] = $t2Drugs[$i][2]
        $t2Rows += ,$r
    }
    $t2Formulas = @{}
    for ($c = 0; $c -lt $t2Cols.Length; $c++) {
        if ($t2Cols[$c].Fn) {
            $colL = Get-ColLetter ($c + 1)
            $t2Formulas[$colL] = @($t2Start..$t2End | ForEach-Object { "=$($t2Cols[$c].Fn)(C$_)" })
        }
    }
    Add-StyledTable $s2 3 @($t2Cols | ForEach-Object { $_.H }) $t2Rows $t2Formulas 0x4E8E1E @($t2Cols | ForEach-Object { $_.W }) 74 @(2,3,14) @(3,5)

    # Live KPI Summary Row below the 12-drug screening table (Row 17)
    $kpiRow = $t2End + 2
    Add-SectionHeader $s2 ($kpiRow - 1) $t2Cols.Length 'Live Excel Summary Metrics (Calculated Directly from Numeric UDF Outputs Above)' 0xE6F4EA 0x134E4A
    Invoke-Excel {
        $s2.Range("B${kpiRow}").Value2 = 'Library Average / KPI'
        $s2.Range("B${kpiRow}").Font.Bold = $true
        $s2.Range("F${kpiRow}").Formula = "=ROUND(AVERAGE(F${t2Start}:F${t2End}),2)"
        $s2.Range("H${kpiRow}").Formula = "=ROUND(AVERAGE(H${t2Start}:H${t2End}),2)"
        $s2.Range("I${kpiRow}").Formula = "=ROUND(AVERAGE(I${t2Start}:I${t2End}),1)"
        $s2.Range("J${kpiRow}").Formula = "=ROUND(AVERAGE(J${t2Start}:J${t2End}),1)"
        $s2.Range("M${kpiRow}").Formula = "=ROUND(AVERAGE(M${t2Start}:M${t2End}),2)"
        $s2.Range("N${kpiRow}").Value2 = 'UDFs return true Excel numbers for native AVERAGE!'
        $kr = $s2.Range("A${kpiRow}:N${kpiRow}")
        $kr.Interior.Color = 0xF0FDF4
        $kr.Font.Bold = $true
        $kr.RowHeight = 28
        $kr.Borders.LineStyle = 1
        $kr.Borders.Color = 0xB7E4C7
        $kr.VerticalAlignment = -4108
        $kr.HorizontalAlignment = -4108
        $s2.Range("N${kpiRow}").HorizontalAlignment = -4131
    }

    # =========================================================================
    # TAB 3: SAR Substructure Screening & SMARTS Dictionary
    # =========================================================================
    Write-Host '[4/10] Building Tab 3: SAR, SMARTS Highlighting & Dictionary...' -ForegroundColor Yellow
    $s3 = $sheets[3]
    Set-BannerAndCallout $s3 8 `
        '3. Substructure Search (=SMILES.MATCH) & Visual Highlighting ([highlight])' `
        'Interactive Exercise: Edit Cell B3 (copy any SMARTS from the 12-group dictionary below!) to immediately recompute SMILES substructure matches and bright red scaffold highlights via the 3rd [highlight] argument.' `
        0x993366

    Invoke-Excel {
        $s3.Range('A3').Value2 = 'Query SMARTS ($B$3):'
        $s3.Range('A3').Font.Bold = $true
        $s3.Range('A3').HorizontalAlignment = -4152
        $s3.Range('B3').Value2 = 'c1ccccc1'
        $s3.Range('B3').Font.Bold = $true
        $s3.Range('B3').Font.Name = 'Consolas'
        $s3.Range('B3').Interior.Color = 0xE2E2FE
        $s3.Range('B3').HorizontalAlignment = -4108
        $s3.Range('C3').Value2 = 'Try: C(=O)O | c1ccncc1 | c1ccc(O)cc1'
        $s3.Range('C3').Font.Italic = $true
        $s3.Rows.Item(3).RowHeight = 25
    }

    $t3Headers = @('#', 'Compound', 'Target SMILES', 'Match? (=SMILES.MATCH)', 'Highlighted Structure ([highlight])', 'TPSA (=SMILES2TPSA)', 'LogP (=SMILES2LOGP)', 'SAR Pharmacophore Interpretation')
    $t3Widths  = @(5, 18, 30, 22, 26, 20, 18, 44)
    $t3Rows = @(
        @(1,  'Aspirin',     'CC(=O)Oc1ccccc1C(=O)O',                    '', '', '', '', 'Salicylate ester lead containing benzene core -> TRUE'),
        @(2,  'Salicylic Acid','O=C(O)c1ccccc1O',                        '', '', '', '', 'Aspirin precursor with phenolic benzene ring -> TRUE'),
        @(3,  'Ibuprofen',   'CC(C)Cc1ccc(cc1)[C@@H](C)C(=O)O',          '', '', '', '', 'Para-substituted benzene highlighted in bright red'),
        @(4,  'Paracetamol', 'CC(=O)Nc1ccc(O)cc1',                       '', '', '', '', 'Acetamide phenol sharing benzene ring with Aspirin'),
        @(5,  'Vanillin',    'O=Cc1ccc(O)c(OC)c1',                       '', '', '', '', 'Substituted phenolic aldehyde containing benzene'),
        @(6,  'Benzene',     'c1ccccc1',                                 '', '', '', '', 'Minimal exact match to benzene SMARTS query'),
        @(7,  'Pyridine',    'c1ccncc1',                                 '', '', '', '', 'Heteroaromatic N-ring -> FALSE for all-carbon benzene'),
        @(8,  'Nicotine',    'CN1CCC[C@H]1c2cccnc2',                     '', '', '', '', 'Contains pyridine (not benzene) -> FALSE'),
        @(9,  'Caffeine',    'Cn1cnc2c1c(=O)n(C)c(=O)n2C',               '', '', '', '', 'Fused purine xanthine heterocycle -> FALSE'),
        @(10, 'Artemisinin', 'CC1CCC2C(C(=O)OC3C24C1CCC(O3)(OO4)C)C',   '', '', '', '', 'All-aliphatic terpene endoperoxide -> FALSE')
    )
    $t3Formulas = @{
        'D' = @(5..14 | ForEach-Object { "=SMILES.MATCH(C$_, `$B`$3)" });
        'E' = @(5..14 | ForEach-Object { "=SMILES2IMG(C$_, , `$B`$3)" });
        'F' = @(5..14 | ForEach-Object { "=SMILES2TPSA(C$_)" });
        'G' = @(5..14 | ForEach-Object { "=SMILES2LOGP(C$_)" })
    }
    Add-StyledTable $s3 4 $t3Headers $t3Rows $t3Formulas 0xB34D80 $t3Widths 72 @(2,3,8) @(3)

    Add-SectionHeader $s3 16 8 'Built-In 12-Group Medicinal Chemistry SMARTS Quick-Copy Dictionary (Copy Any Pattern into Cell B3 Above!)'
    $smartsHeaders = @('#', 'Functional Group', 'SMARTS Pattern', 'Example Formula', 'Target Matches', 'Chemotype Category', 'Clinical / Synthetic Relevance', 'Copy Tip')
    $smartsRows = @(
        @(1,  'Benzene Ring',       'c1ccccc1',              '=SMILES.MATCH(C5,"c1ccccc1")',       'Aspirin, Ibuprofen', 'Aromatic',      'Core hydrophobic phenyl scaffold',             'Paste into B3'),
        @(2,  'Pyridine Ring',      'c1ccncc1',              '=SMILES.MATCH(C5,"c1ccncc1")',       'Pyridine, Nicotine', 'Heterocycle',   'H-bond acceptor aromatic N-ring',              'Paste into B3'),
        @(3,  'Carboxylic Acid',    'C(=O)[OH]',             '=SMILES.MATCH(C5,"C(=O)[OH]")',      'Aspirin, Ibuprofen', 'Acidic Group',  'Ionizable anionic pharmacophore (pKa ~4)',     'Paste into B3'),
        @(4,  'Ester',              '[#6]C(=O)O[#6]',        '=SMILES.MATCH(C5,"[#6]C(=O)O[#6]")', 'Aspirin, Paclitaxel','Prodrug Linker','Hydrolyzable ester prodrug motif',             'Paste into B3'),
        @(5,  'Amide Bond',         'C(=O)N',                '=SMILES.MATCH(C5,"C(=O)N")',         'Paracetamol, Pen G', 'Peptidomimetic','Metabolically stable H-bond linker',           'Paste into B3'),
        @(6,  'Phenol (-ArOH)',     'c[OH]',                 '=SMILES.MATCH(C5,"c[OH]")',          'Salicylic, Vanillin','H-Bond Donor',  'Antioxidant / phase-II glucuronidation site',  'Paste into B3'),
        @(7,  'Primary Amine',      '[NX3;H2]',              '=SMILES.MATCH(C5,"[NX3;H2]")',       'Dopamine',           'Basic Group',   'Cationic amine at physiological pH',           'Paste into B3'),
        @(8,  'Aryl Halide (F/Cl)', '[c][F,Cl,Br,I]',        '=SMILES.MATCH(C5,"[c][F,Cl,Br,I]")', 'Atorvastatin',       'Halogenated',   'Metabolic blocker / halogen bonding',          'Paste into B3'),
        @(9,  'Sulfonamide',        'S(=O)(=O)N',            '=SMILES.MATCH(C5,"S(=O)(=O)N")',     'Sulfa drugs',        'Bioisostere',   'Classic carboxylic acid bioisostere',          'Paste into B3'),
        @(10, 'Aldehyde',           '[CX3H1](=O)[#6]',       '=SMILES.MATCH(C5,"[CX3H1](=O)[#6]")','Vanillin',           'Reactive Alert','Electrophilic carbonyl / PAINS alert',         'Paste into B3'),
        @(11, 'Nitro Group',        '[$([NX3](=O)=O),$([NX3+](=O)[O-])]', '=SMILES.MATCH(C5,"[$([NX3](=O)=O),$([NX3+](=O)[O-])]")','Nitroaromatics', 'Toxicity Alert','Mutagenicity / structural alert screen', 'Paste into B3'),
        @(12, 'Michael Acceptor',   '[C]=[C]-C(=O)',         '=SMILES.MATCH(C5,"[C]=[C]-C(=O)")',  'Covalent inhibitors','Covalent Warhead','Targeted covalent cysteine warhead',          'Paste into B3')
    )
    Add-StyledTable $s3 17 $smartsHeaders $smartsRows @{} 0x6B2D5C @() 26 @(2,3,4,5,7) @(3,4)

    # =========================================================================
    # TAB 4: Notation Conversions & Duplicate Structure Detection
    # =========================================================================
    Write-Host '[5/10] Building Tab 4: Notation Conversions & Deduplication...' -ForegroundColor Yellow
    $s4 = $sheets[4]
    Set-BannerAndCallout $s4 9 `
        '4. Cross-Notation Conversions & Chemical Library Deduplication (SMILES <-> CAS <-> Name <-> InChI / InChIKey)' `
        'Real-World Trick: Use =SMILES2INCHIKEY to detect duplicate SMILES reliably (Rows 8-9), and use =CAS2SMILES, =SMILES2CAS, =CAS2NAME & =NAME2CAS below for MSDS, purchasing, and regulatory sheets!' `
        0x8F5E00

    $t4Headers = @('#', 'Label / Source', 'Raw SMILES Input', '2D Structure', 'IUPAC InChI (=SMILES2INCHI)', 'InChIKey (=SMILES2INCHIKEY)', 'Round-Trip SMILES (=INCHI2SMILES)', 'Key Parity (=INCHI2INCHIKEY)', 'Duplicate Check (vs Row Above)')
    $t4Widths  = @(5, 22, 28, 24, 38, 28, 28, 22, 24)
    $t4Rows = @(
        @(1, 'Aspirin (Vendor A)',     'CC(=O)Oc1ccccc1C(=O)O',           '', '', '', '', '', ''),
        @(2, 'Caffeine (Vendor A)',    'Cn1cnc2c1c(=O)n(C)c(=O)n2C',      '', '', '', '', '', ''),
        @(3, 'Ibuprofen (Vendor A)',   'CC(C)Cc1ccc(cc1)[C@@H](C)C(=O)O', '', '', '', '', '', ''),
        @(4, 'Paracetamol (Vendor A)', 'CC(=O)Nc1ccc(O)cc1',              '', '', '', '', '', ''),
        @(5, 'Aspirin (Alt SMILES 1)', 'CC(=O)Oc1ccccc1C(=O)O',           '', '', '', '', '', ''),
        @(6, 'Aspirin (Alt SMILES 2)', 'O=C(O)c1ccccc1OC(=O)C',           '', '', '', '', '', '')
    )
    $t4Formulas = @{
        'D' = @(4..9 | ForEach-Object { "=SMILES2IMG(C$_)" });
        'E' = @(4..9 | ForEach-Object { "=SMILES2INCHI(C$_)" });
        'F' = @(4..9 | ForEach-Object { "=SMILES2INCHIKEY(C$_)" });
        'G' = @(4..9 | ForEach-Object { "=INCHI2SMILES(E$_)" });
        'H' = @(4..9 | ForEach-Object { "=INCHI2INCHIKEY(E$_)=F$_" });
        'I' = @(
            'Baseline',
            '=IF(COUNTIF($F$4:F5, F5)>1, "DUPLICATE!", "Unique")',
            '=IF(COUNTIF($F$4:F6, F6)>1, "DUPLICATE!", "Unique")',
            '=IF(COUNTIF($F$4:F7, F7)>1, "DUPLICATE!", "Unique")',
            '=IF(COUNTIF($F$4:F8, F8)>1, "DUPLICATE!", "Unique")',
            '=IF(COUNTIF($F$4:F9, F9)>1, "DUPLICATE!", "Unique")'
        )
    }
    Add-StyledTable $s4 3 $t4Headers $t4Rows $t4Formulas 0xA66E00 $t4Widths 76 @(2,3,5,7) @(3,5,6,7)
    Invoke-Excel {
        $s4.Range('I8:I9').Interior.Color = 0xD7D7FE
        $s4.Range('I8:I9').Font.Bold = $true
        $s4.Range('I8:I9').Font.Color = 0x1C1CB9
    }

    Add-SectionHeader $s4 11 9 'B. Bidirectional CAS Registry Number Bridges (=CAS2SMILES, =SMILES2CAS, =CAS2NAME & =NAME2CAS)'
    $t4bHeaders = @('#', 'Input CAS #', 'CAS -> SMILES (=CAS2SMILES)', '2D Structure (=SMILES2IMG(C))', 'CAS -> Name (=CAS2NAME)', 'Name -> CAS (=NAME2CAS)', 'SMILES -> CAS (=SMILES2CAS)', 'Round-Trip Match', 'Notes')
    $t4bRows = @(
        @(1, '50-78-2',  '', '', '', '', '', '', 'Aspirin — offline 115-compound catalog'),
        @(2, '58-08-2',  '', '', '', '', '', '', 'Caffeine — strict CAS checksum checked locally'),
        @(3, '103-90-2', '', '', '', '', '', '', 'Acetaminophen / Paracetamol'),
        @(4, '109-99-9', '', '', '', '', '', '', 'THF — common lab solvent')
    )
    $t4bFormulas = @{
        'C' = @(13..16 | ForEach-Object { "=CAS2SMILES(B$_)" });
        'D' = @(13..16 | ForEach-Object { "=SMILES2IMG(C$_)" });
        'E' = @(13..16 | ForEach-Object { "=CAS2NAME(B$_)" });
        'F' = @(13..16 | ForEach-Object { "=NAME2CAS(E$_)" });
        'G' = @(13..16 | ForEach-Object { "=SMILES2CAS(C$_)" });
        'H' = @(13..16 | ForEach-Object { "=AND(F$_=B$_, G$_=B$_)" })
    }
    Add-StyledTable $s4 12 $t4bHeaders $t4bRows $t4bFormulas 0x8F5E00 @() 64 @(2,3,5,9) @(2,3,6,7)

    # =========================================================================
    # TAB 5: Drawing Styles, ACS B&W, Dark Mode & Transforms Matrix
    # =========================================================================
    Write-Host '[6/10] Building Tab 5: Styles & Transforms Matrix...' -ForegroundColor Yellow
    $s5 = $sheets[5]
    Set-BannerAndCallout $s5 7 `
        '5. Drawing Styles, Publication ACS B&W, Dark Mode & Geometric Transforms' `
        'Syntax: =SMILES2IMG(smiles, [style], [highlight]). Combine space-separated key=value tokens ("theme=bw label=num,stereo rot=90"), align SAR series with "align=<SMARTS>", or pass SMARTS queries directly in arg 3 with optional "hl-color=". Change Cell B3 to preview all 23 styles!' `
        0x0066CC

    Invoke-Excel {
        $s5.Range('A3').Value2 = 'Test SMILES ($B$3):'
        $s5.Range('A3').Font.Bold = $true
        $s5.Range('A3').HorizontalAlignment = -4152
        $s5.Range('B3').Value2 = 'CC(C)Cc1ccc(cc1)[C@@H](C)C(=O)O'
        $s5.Range('B3').Font.Bold = $true
        $s5.Range('B3').Font.Name = 'Consolas'
        $s5.Range('B3').Interior.Color = 0xFCE8D5
        $s5.Range('B3').HorizontalAlignment = -4108
        $s5.Range('C3').Value2 = '(Ibuprofen — shows chiral stereo + benzene highlight cleanly)'
        $s5.Range('C3').Font.Italic = $true
        $s5.Rows.Item(3).RowHeight = 25
    }

    $t5Headers = @('#', 'Style Preset', 'Arg2 [style]', 'Arg3 [highlight]', 'Formula Syntax (Copyable)', 'Live Rendered Output', 'Use Case & Publication Standard')
    $t5Widths  = @(5, 24, 34, 20, 56, 26, 44)
    $t5Rows = @(
        @(1,  'Standard CPK Color',      '(default)',                                '(default)',       '=SMILES2IMG($B$3)',                                                      '', 'Transparent background + IUPAC element colors'),
        @(2,  'ACS 1996 Journal B&W',    '"preset=acs"',                             '(default)',       '=SMILES2IMG($B$3, "preset=acs")',                                        '', 'ACS Document 1996 monochrome (thin 1.0, 18% spacing)'),
        @(3,  'Patent Filing B&W',       '"preset=patent"',                          '(default)',       '=SMILES2IMG($B$3, "preset=patent")',                                     '', 'USPTO/EPO/KIPO bold B&W (1.8 weight, 20% spacing, CH3)'),
        @(4,  'Dark Slide (Pastel CPK)', '"preset=dark bg=#1E293B"',                 '(default)',       '=SMILES2IMG($B$3, "preset=dark bg=#1E293B")',                            '', 'High-contrast pastel CPK + white carbon bonds for dark UI'),
        @(5,  'Dark Slide (Pure White)', '"preset=dark-mono bg=#0F172A"',            '(default)',       '=SMILES2IMG($B$3, "preset=dark-mono bg=#0F172A")',                       '', 'Crisp pure white monochrome bold bonds for projectors'),
        @(6,  'Presentation Bold Color', '"preset=slide bg=white"',                  '(default)',       '=SMILES2IMG($B$3, "preset=slide bg=white")',                             '', 'Bold CPK (weight=2.0) + opaque white card for slides/posters'),
        @(7,  'Chiral CIP (R/S, E/Z)',   '"preset=acs label=stereo"',                '(default)',       '=SMILES2IMG($B$3, "preset=acs label=stereo")',                           '', 'ACS 1996 + explicit Cahn-Ingold-Prelog (R/S, E/Z) labels'),
        @(8,  'Substructure Highlight',  '(default)',                                '"c1ccccc1"',      '=SMILES2IMG($B$3, , "c1ccccc1")',                                        '', 'Highlights phenyl scaffold in bright red (3rd arg)'),
        @(9,  'Explicit Hydrogens',      '"label=h"',                                '(default)',       '=SMILES2IMG($B$3, "label=h")',                                           '', 'Unfolds all implicit C-H bonds for steric review'),
        @(10, 'Show All Carbon "C"',     '"carbon=all"',                             '(default)',       '=SMILES2IMG($B$3, "carbon=all")',                                        '', 'Displays explicit C labels on every carbon for teaching'),
        @(11, 'Terminal Methyl CH3',     '"carbon=methyl"',                          '(default)',       '=SMILES2IMG($B$3, "carbon=methyl")',                                     '', 'Shows terminal CH3 methyl groups cleanly (patent/organic style)'),
        @(12, 'NMR Numbers + Stereo',    '"theme=bw label=num,stereo"',              '(default)',       '=SMILES2IMG($B$3, "theme=bw label=num,stereo")',                         '', '1-based NMR atom numbers + CIP stereo in monochrome'),
        @(13, 'Rotate 90 deg CW',        '"rot=90"',                                 '(default)',       '=SMILES2IMG($B$3, "rot=90")',                                            '', 'Compact vertical orientation for narrow columns'),
        @(14, 'Rotate 180 deg',          '"rot=180"',                                '(default)',       '=SMILES2IMG($B$3, "rot=180")',                                           '', '180-degree planar orientation alignment'),
        @(15, 'Custom Brand Ink & BG',   '"bg=aliceblue ink=#1E40AF"',               '(default)',       '=SMILES2IMG($B$3, "bg=aliceblue ink=#1E40AF")',                          '', 'Any #hex or CSS named background & corporate ink color'),
        @(16, 'Wiley + Multi-Label Rot', '"preset=wiley label=num,stereo rot=90"',   '(default)',       '=SMILES2IMG($B$3, "preset=wiley label=num,stereo rot=90")',              '', 'Wiley/Angewandte B&W (1.25) + NMR # + CIP stereo + 90 deg'),
        @(17, 'Multi-Query Custom Color','"theme=bw hl-color=#2563EB"',              '"c1ccccc1 C(=O)O"','=SMILES2IMG($B$3, "theme=bw hl-color=#2563EB", "c1ccccc1 C(=O)O")',      '', 'Union highlight of multiple SMARTS in custom blue'),
        @(18, 'SAR Scaffold Alignment',  '"label=stereo align=c1ccccc1"',            '(default)',       '=SMILES2IMG($B$3, "label=stereo align=c1ccccc1")',                       '', 'Rigid-body 2D core alignment across SAR rows (R/S safe)'),
        @(19, 'Spacing & Margin Tuning', '"spacing=24 margin=45 rot=30"',            '(default)',       '=SMILES2IMG($B$3, "spacing=24 margin=45 rot=30")',                       '', 'Wide double-bond gap (24%) + extra padding (45 px) + 30 deg'),
        @(20, 'Bold + HD Print',         '"weight=bold size=hd"',                    '(default)',       '=SMILES2IMG($B$3, "weight=bold size=hd")',                               '', 'Bold strokes (2.0) + HD bond length (120 px) for print'),
        @(21, 'ACS 1996 Journal Color',  '"preset=acs-color"',                       '(default)',       '=SMILES2IMG($B$3, "preset=acs-color")',                                  '', 'ACS thin geometry (1.0) + CPK colors for color journals, TOCs, theses'),
        @(22, 'Textbook (All-C Color)',  '"preset=textbook"',                        '(default)',       '=SMILES2IMG($B$3, "preset=textbook")',                                   '', 'Classroom/general chemistry: every carbon shown (CH3, CH2, CH) in CPK color'),
        @(23, 'Exam / Expanded (Full H)','"preset=expanded"',                        '(default)',       '=SMILES2IMG($B$3, "preset=expanded")',                                   '', 'High-school exam & worksheet B&W with all C and explicit H bonds (photocopy-safe)')
    )
    $t5Formulas = @{
        'F' = @(
            '=SMILES2IMG($B$3)',
            '=SMILES2IMG($B$3, "preset=acs")',
            '=SMILES2IMG($B$3, "preset=patent")',
            '=SMILES2IMG($B$3, "preset=dark bg=#1E293B")',
            '=SMILES2IMG($B$3, "preset=dark-mono bg=#0F172A")',
            '=SMILES2IMG($B$3, "preset=slide bg=white")',
            '=SMILES2IMG($B$3, "preset=acs label=stereo")',
            '=SMILES2IMG($B$3, , "c1ccccc1")',
            '=SMILES2IMG($B$3, "label=h")',
            '=SMILES2IMG($B$3, "carbon=all")',
            '=SMILES2IMG($B$3, "carbon=methyl")',
            '=SMILES2IMG($B$3, "theme=bw label=num,stereo")',
            '=SMILES2IMG($B$3, "rot=90")',
            '=SMILES2IMG($B$3, "rot=180")',
            '=SMILES2IMG($B$3, "bg=aliceblue ink=#1E40AF")',
            '=SMILES2IMG($B$3, "preset=wiley label=num,stereo rot=90")',
            '=SMILES2IMG($B$3, "theme=bw hl-color=#2563EB", "c1ccccc1 C(=O)O")',
            '=SMILES2IMG($B$3, "label=stereo align=c1ccccc1")',
            '=SMILES2IMG($B$3, "spacing=24 margin=45 rot=30")',
            '=SMILES2IMG($B$3, "weight=bold size=hd")',
            '=SMILES2IMG($B$3, "preset=acs-color")',
            '=SMILES2IMG($B$3, "preset=textbook")',
            '=SMILES2IMG($B$3, "preset=expanded")'
        )
    }
    Add-StyledTable $s5 4 $t5Headers $t5Rows $t5Formulas 0x0080E6 $t5Widths 74 @(2,4,5,7) @(3,4,5)

    # =========================================================================
    # TAB 6: Reaction SMILES (>>, >reagent>) & Strict Format Isolation
    # =========================================================================
    Write-Host '[7/10] Building Tab 6: Reaction SMILES & Strict Format Isolation...' -ForegroundColor Yellow
    $s6 = $sheets[6]
    Set-BannerAndCallout $s6 8 `
        '6. Reaction SMILES Schemes (=SMILES2IMG with >> & >reagent>) & InChI Bridge' `
        'Interactive Exercise: Double-click any cell in Col E to open Ketcher 2D. Simple >> and >reagent> reactions save directly as =SMILES2IMG(); bridge IUPAC InChI via INCHI2SMILES(). For multi-step schemes with text conditions, R-groups, or custom arrows, click [Insert / Edit Float] on the ribbon (or accept the automatic fallback prompt) to insert/edit a lossless KET diagram over the sheet!' `
        0x52731E

    $t6Headers = @('#', 'Reaction / Structure Title', 'Reaction SMILES / IUPAC InChI', 'Image Formula', 'Live Rendered Diagram', 'Formula', 'MW (g/mol)', 'Workflow & Export Notes')
    $t6Widths  = @(5, 24, 34, 32, 36, 16, 14, 44)
    $t6Rows = @(
        @(1, 'Aspirin Synthesis (>>)',        'O=C(O)c1ccccc1O.CC(=O)OC(=O)C>>CC(=O)Oc1ccccc1C(=O)O',          '=SMILES2IMG(C4)',                  '', 'Reaction SMILES', 'Multi-Comp', 'Salicylic Acid + Acetic Anhydride -> Aspirin. Double-click Col E to edit in Ketcher!'),
        @(2, 'Paracetamol Acetylation (>>)',  'Nc1ccc(O)cc1.CC(=O)OC(=O)C>>CC(=O)Nc1ccc(O)cc1',                '=SMILES2IMG(C5)',                  '', 'Reaction SMILES', 'Multi-Comp', '4-Aminophenol + Acetic Anhydride -> Paracetamol; export to SVG/CDXML/KET via Copy SVG v'),
        @(3, 'Fischer Esterification (>H+>)', 'CC(=O)O.OCC>[H+]>CC(=O)OCC.O',                                  '=SMILES2IMG(C6)',                  '', 'Reaction SMILES', 'Multi-Comp', 'Reagent/catalyst species inside >...> rendered directly above the reaction arrow!'),
        @(4, 'Amide Coupling (ACS B&W)',      'CC(=O)O.NCC>>CC(=O)NCC.O',                                      '=SMILES2IMG(C7, "theme=bw")',      '', 'Reaction SMILES', 'Multi-Comp', 'Publication B&W style applies cleanly across reactants, arrow, and products'),
        @(5, 'Suzuki Coupling (Highlight)',   'Brc1ccccc1.OB(O)c1ccc(C)cc1>>Cc1ccc(-c2ccccc2)cc1',             '=SMILES2IMG(C8, , "c1ccccc1")',    '', 'Reaction SMILES', 'Multi-Comp', 'SMARTS substructure highlighting works across reaction components simultaneously'),
        @(6, 'Aspirin (IUPAC InChI Bridge)',  $inchiAspirin,                                                    '=SMILES2IMG(INCHI2SMILES(C9))',    '', '', '', 'Bridge IUPAC InChI via INCHI2SMILES() so rendering & properties stay unified on SMILES')
    )
    $t6Formulas = @{
        'E' = @('=SMILES2IMG(C4)','=SMILES2IMG(C5)','=SMILES2IMG(C6)','=SMILES2IMG(C7, "theme=bw")','=SMILES2IMG(C8, , "c1ccccc1")','=SMILES2IMG(INCHI2SMILES(C9))');
        'F' = @('Reaction SMILES','Reaction SMILES','Reaction SMILES','Reaction SMILES','Reaction SMILES','=SMILES2FORMULA(INCHI2SMILES(C9))');
        'G' = @('N/A (Reaction)','N/A (Reaction)','N/A (Reaction)','N/A (Reaction)','N/A (Reaction)','=SMILES2MW(INCHI2SMILES(C9))')
    }
    Add-StyledTable $s6 3 $t6Headers $t6Rows $t6Formulas 0x628A24 $t6Widths 88 @(2,3,4,8) @(3,4,6)

    # =========================================================================
    # TAB 7: Real-World Lab Workflows (Stoichiometry Calculator & Hit-to-Lead MPO)
    # =========================================================================
    Write-Host '[8/10] Building Tab 7: Real-World Chemistry Workflows...' -ForegroundColor Yellow
    $s7 = $sheets[7]
    Set-BannerAndCallout $s7 10 `
        '7. Production Chemistry Templates — Organic Stoichiometry Scale-Up & Hit-to-Lead MPO Triage' `
        'Copy these two ready-to-use templates straight into your lab notebooks! In Table A, change Target Scale (Cell H6) from 10 to 50 mmol — every reagent mass (mg) and theoretical yield updates automatically!' `
        0x2647D2

    # --- Use Case A: Stoichiometry Reaction Scale-Up Sheet ---
    Add-SectionHeader $s7 4 10 'Use Case A: Organic Synthesis Stoichiometry Table (Aspirin Acetylation — Edit Cell H6 to Rescale Reaction!)' 0xE6EEFF 0x1E3A8A
    $s7AHeaders = @('Role', 'Reagent / Product', 'SMILES', '2D Structure', 'Formula', 'MW (g/mol)', 'Equiv.', 'Scale (mmol)', 'Required / Theor. Mass (mg)', 'Actual Yield & % Yield')
    $s7AWidths  = @(16, 20, 26, 24, 13, 12, 10, 13, 18, 22)
    $s7ARows = @(
        @('Limiting Reagent', 'Salicylic Acid',   'O=C(O)c1ccccc1O',       '', '', '', 1.0, 10.0, '', 'Weigh solid (1.0 equiv)'),
        @('Reagent (Excess)', 'Acetic Anhydride', 'CC(=O)OC(=O)C',         '', '', '', 1.5, '',   '', 'Liquid d=1.08 g/mL -> ~1.42 mL'),
        @('Target Product',   'Aspirin',          'CC(=O)Oc1ccccc1C(=O)O', '', '', '', 1.0, '',   '', '')
    )
    $s7AFormulas = @{
        'D' = @('=SMILES2IMG(C6)', '=SMILES2IMG(C7)', '=SMILES2IMG(C8)');
        'E' = @('=SMILES2FORMULA(C6)', '=SMILES2FORMULA(C7)', '=SMILES2FORMULA(C8)');
        'F' = @('=SMILES2MW(C6)', '=SMILES2MW(C7)', '=SMILES2MW(C8)');
        'H' = @('10', '=G7*$H$6', '=G8*$H$6');
        'I' = @('=ROUND(F6*H6, 1)', '=ROUND(F7*H7, 1)', '=ROUND(F8*H8, 1)');
        'J' = @('Weigh solid (1.0 equiv)', 'd=1.08 g/mL (~1.42 mL)', '="Isolated 1440 mg (" & TEXT(1440/I8,"0.0%") & ")"')
    }
    Add-StyledTable $s7 5 $s7AHeaders $s7ARows $s7AFormulas 0x3B5998 $s7AWidths 74 @(1,2,3,10) @(3,5)
    Invoke-Excel {
        $s7.Range('H6').Interior.Color = 0xCCF5FF
        $s7.Range('H6').Font.Bold = $true
        $s7.Range('J8').Interior.Color = 0xE6F4EA
        $s7.Range('J8').Font.Bold = $true
    }

    # --- Use Case B: Hit-to-Lead Candidate Triage (Multi-Parameter Optimization) ---
    Add-SectionHeader $s7 10 10 'Use Case B: Medicinal Chemistry Hit-to-Lead Triage (Auto-Decision: MW <= 500 + LogP <= 4.0 + TPSA <= 90 + Fsp3 >= 0.20 + Arom <= 3)' 0xF3E8FF 0x581C87
    $s7BHeaders = @('ID', 'Candidate', 'SMILES', '2D Structure', 'MW', 'LogP', 'TPSA', 'Fsp3', 'Arom. Rings', 'MPO Decision (Formula)')
    $s7BRows = @(
        @('CPD-01', 'Ibuprofen',   'CC(C)Cc1ccc(cc1)[C@@H](C)C(=O)O', '', '', '', '', '', '', ''),
        @('CPD-02', 'Caffeine',    'Cn1cnc2c1c(=O)n(C)c(=O)n2C',      '', '', '', '', '', '', ''),
        @('CPD-03', 'Nicotine',    'CN1CCC[C@H]1c2cccnc2',            '', '', '', '', '', '', ''),
        @('CPD-04', 'Aspirin',     'CC(=O)Oc1ccccc1C(=O)O',           '', '', '', '', '', '', ''),
        @('CPD-05', 'Atorvastatin','CC(C)c1c(C(=O)Nc2ccccc2)c(c(n1CC[C@@H](C[C@@H](CC(=O)O)O)O)c3ccc(F)cc3)c4ccccc4', '', '', '', '', '', '', '')
    )
    $s7BFormulas = @{
        'D' = @(12..16 | ForEach-Object { "=SMILES2IMG(C$_)" });
        'E' = @(12..16 | ForEach-Object { "=SMILES2MW(C$_)" });
        'F' = @(12..16 | ForEach-Object { "=SMILES2LOGP(C$_)" });
        'G' = @(12..16 | ForEach-Object { "=SMILES2TPSA(C$_)" });
        'H' = @(12..16 | ForEach-Object { "=SMILES2FSP3(C$_)" });
        'I' = @(12..16 | ForEach-Object { "=SMILES2AROMATIC(C$_)" });
        'J' = @(12..16 | ForEach-Object { "=IF(AND(E$_<=500,F$_<=4,G$_<=90,H$_>=0.2,I$_<=3),`"ADVANCE`",`"OPTIMIZE`")" })
    }
    Add-StyledTable $s7 11 $s7BHeaders $s7BRows $s7BFormulas 0x7E22CE @() 72 @(2,3) @(3)
    Invoke-Excel {
        $s7.Range('I17').Value2 = 'Candidates Advancing:'
        $s7.Range('I17').Font.Bold = $true
        $s7.Range('I17').HorizontalAlignment = -4152
        $s7.Range('J17').Formula = '=COUNTIF(J12:J16,"ADVANCE") & " of " & COUNTA(J12:J16)'
        $s7.Range('J17').Font.Bold = $true
        $s7.Range('J17').Interior.Color = 0xE6F4EA
        $s7.Range('J17').HorizontalAlignment = -4108
        $s7.Rows.Item(17).RowHeight = 25
    }

    # =========================================================================
    # TAB 8: Legacy Excel 2016 / 2019 / 2021 Compatibility (.FLOAT Mode)
    # =========================================================================
    Write-Host '[9/10] Building Tab 8: Legacy Excel (.FLOAT)...' -ForegroundColor Yellow
    $s8 = $sheets[8]
    Set-BannerAndCallout $s8 8 `
        '8. Legacy Excel 2016 / 2019 / 2021 Compatibility (=SMILES2IMG.FLOAT)' `
        'Excel 2016-2021 lacks native in-cell pictures — use =SMILES2IMG.FLOAT(...) (including bridged NAME2SMILES / CAS2SMILES / INCHI2SMILES inputs) to insert cell-anchored shapes (xlMoveAndSize). All 20 scalar property/SAR/conversion formulas work identically without .FLOAT! (Need a cell-independent reaction banner? Click [Insert / Edit Float] on the ribbon for xlFreeFloating KET diagrams.)' `
        0x336633

    $t8Headers = @('#', 'Mode', 'Compound', 'Input (SMILES / Name)', 'Style Preset', 'Formula Syntax (Copyable)', 'Live Floating Shape (.FLOAT)', 'Compatibility Notes')
    $t8Widths  = @(5, 14, 16, 28, 22, 48, 28, 42)
    $t8Rows = @(
        @(1,  'SMILES',    'Ethanol',      'CCO',                              'Default Color',    '=SMILES2IMG.FLOAT(D4)',                                      '', 'Anchored floating shape that moves & resizes with cell'),
        @(2,  'Name Bridge','Aspirin',     'Aspirin',                          'Name Lookup',      '=SMILES2IMG.FLOAT(NAME2SMILES(D5))',                         '', 'Built-in 115-compound catalog offline via NAME2SMILES(); toggle [Online Lookup: ON] for PubChem'),
        @(3,  'Background','Paracetamol',  'CC(=O)Nc1ccc(O)cc1',               'White Canvas',     '=SMILES2IMG.FLOAT(D6, "bg=white")',                                  '', 'Opaque white background card'),
        @(4,  'Monochrome','Aspirin',      'CC(=O)Oc1ccccc1C(=O)O',            'ACS B&W',          '=SMILES2IMG.FLOAT(D7, "theme=bw")',                                  '', 'Monochrome patent/journal line art on Excel 2016-2021'),
        @(5,  'Stereo',    'L-Lactic Acid','C[C@H](O)C(=O)O',                  'Chiral R/S',       '=SMILES2IMG.FLOAT(D8, "label=stereo")',                              '', 'Displays absolute stereochemistry labels'),
        @(6,  'Hydrogens', 'Ethanol',      'CCO',                              'Explicit H',       '=SMILES2IMG.FLOAT(D9, "label=h")',                                   '', 'Unfolded C-H hydrogens'),
        @(7,  'Combined',  'Aspirin',      'CC(=O)Oc1ccccc1C(=O)O',            'B&W + NMR #',      '=SMILES2IMG.FLOAT(D10, "theme=bw label=num")',                       '', 'Space-separated key=value options work identically in .FLOAT'),
        @(8,  'Dark Mode', 'Nicotine',     'CN1CCC[C@H]1c2cccnc2',             'Dark + Stereo',    '=SMILES2IMG.FLOAT(D11, "theme=dark bg=#1E293B label=stereo")',       '', 'White ink + heteroatoms over dark background'),
        @(9,  'Transform', 'Nicotine',     'CN1CCC[C@H]1c2cccnc2',             'Rotate 270 deg',   '=SMILES2IMG.FLOAT(D12, "rot=270")',                                  '', 'Planar 270-degree rotation (stereo-safe)'),
        @(10, 'All-in-One','Aspirin',      'CC(=O)Oc1ccccc1C(=O)O',            'White+Full+Rot90', '=SMILES2IMG.FLOAT(D13, "bg=white theme=bw label=num,stereo rot=90")','', 'Full v2 key=value option matrix supported on legacy Excel')
    )
    $t8Formulas = @{
        'G' = @(
            '=SMILES2IMG.FLOAT(D4)',
            '=SMILES2IMG.FLOAT(NAME2SMILES(D5))',
            '=SMILES2IMG.FLOAT(D6, "bg=white")',
            '=SMILES2IMG.FLOAT(D7, "theme=bw")',
            '=SMILES2IMG.FLOAT(D8, "label=stereo")',
            '=SMILES2IMG.FLOAT(D9, "label=h")',
            '=SMILES2IMG.FLOAT(D10, "theme=bw label=num")',
            '=SMILES2IMG.FLOAT(D11, "theme=dark bg=#1E293B label=stereo")',
            '=SMILES2IMG.FLOAT(D12, "rot=270")',
            '=SMILES2IMG.FLOAT(D13, "bg=white theme=bw label=num,stereo rot=90")'
        )
    }
    Add-StyledTable $s8 3 $t8Headers $t8Rows $t8Formulas 0x3D7A3D $t8Widths 76 @(2,3,4,6,8) @(4,6)

    # =========================================================================
    # TAB 9: Complete Offline Reference (Ribbon, 3-Level Menu & All 22 UDFs)
    # =========================================================================
    Write-Host '[10/10] Building Tab 9: Complete 22-Function & Ribbon Reference...' -ForegroundColor Yellow
    $s9 = $sheets[9]
    Set-BannerAndCallout $s9 6 `
        "9. Complete Offline Desktop Reference — [SMILES] Ribbon & All 22 Excel Functions" `
        "Everything you need in one tab: exact v$addinVersion Ribbon buttons, 3-level right-click menu, all 22 strict functions, and #N/A / #VALUE! / #NAME? fixes." `
        0x3B291E

    Add-SectionHeader $s9 4 6 'A. Excel [SMILES] Ribbon Tab & 3-Level Right-Click Menu Reference'
    $r9Headers = @('Ribbon Group', 'Exact Button / Menu Label', 'How to Access', 'Primary Action', 'Output / Export Options', 'Tips & Cross-App Notes')
    $r9Widths  = @(18, 28, 22, 34, 32, 42)
    $r9Rows = @(
        @('Insert Structure', 'Insert / Edit Structure v',    'Ribbon SplitButton / Double-Click', 'Click top for cell =SMILES2IMG or edit selected shape; v for Freeform 2D Picture (KET)', 'Inserts =SMILES2IMG(...) or Freeform 2D Picture (KET)', 'Auto-offers Freeform 2D (KET) fallback for non-SMILES arrows/text/R-groups'),
        @('Insert Structure', '3D Structure (Mol*)',          'Ribbon -> [SMILES]',          'Opens Mol* 3D viewer (local .pdb/.cif offline)',  '3D Model (.glb) or Transparent 2D PNG',    'Toggle [Online Lookup: ON] to fetch 1CRN/4HHB/6LU7'),
        @('Insert Structure', 'Paste Structure',              'Ribbon or Right-Click',       'Converts active cell, 1-col range, or clipboard', 'Writes =SMILES2IMG (direct or NAME/CAS/InChI bridge)', 'Supports SMILES, InChI, CDXML & Name/CAS; batch-fills B2:B20; KET fallback on complex diagrams'),
        @('Structure Tools',  'Copy SMILES v (InChI · Key)',  'Ribbon SplitButton / Menu',   'Click top for Canonical SMILES; v for InChI/Key', 'Canonical SMILES, IUPAC InChI, 27-char InChIKey', 'Unified chemical identifier copy button across Excel, Word & PowerPoint'),
        @('Structure Tools',  'Copy SVG v (CDXML · KET)',     'Ribbon SplitButton / Menu',   'Click top for WYSIWYG SVG; v for CDXML or KET',   'Vector SVG (styled), ChemDraw CDXML, KET', 'Copy SVG preserves cell [style]/[highlight]; dropdown for ChemDraw/Ketcher'),
        @('Structure Tools',  'Molecule Info',                'Ribbon or Right-Click',       'Instant local 12 descriptors + 2D preview dialog','Summary, 12-col TSV, List, Markdown, JSON','Opt-in [Lookup Name on PubChem] when Online ON'),
        @('Structure Tools',  'Style Presets v (Editor)',     'Ribbon SplitButton / Menu',   'Click top for Live-Preview Style Editor; v 9 presets', 'Standard, ACS (B&W/Color), Patent, Textbook, Exam, Slide, Dark', 'Edits 13 keys + SMARTS highlight visually; Right-click -> Edit Style...'),
        @('Network',          'Online Lookup (Default OFF)',  'Ribbon -> [SMILES] Toggle',   'Gates PubChem, Mol* remote fetch & Update Check', 'OFF->ON auto-recalculates #N/A name/CAS cells','Saved per file in CustomXMLParts; lockable via SMILES2IMG_OFFLINE=1'),
        @('Diagnostics/About','Diagnostics & About',          'Ribbon -> [SMILES]',          'Logs, Cache Rebuild, Docs, Network & Privacy tab','Parser log, Clear PubChem Cache, Licenses','About -> Network & Privacy for per-service toggles')
    )
    Add-StyledTable $s9 5 $r9Headers $r9Rows @{} 0x475569 $r9Widths 30 @(1,2,3,4,5,6) @()

    Add-SectionHeader $s9 15 6 'B. Complete 22-Function Excel UDF Catalog (SMILES Engine + Name, CAS & InChI Bridges)'
    $f9Headers = @('Category', 'Function Name', 'Syntax', 'Return Type', 'Network?', 'Description')
    $f9Rows = @(
        @('In-Cell Image (1)',    'SMILES2IMG',        '=SMILES2IMG(smiles, [style], [highlight])',       'In-Cell Picture', 'Offline',  'Render 2D structure or >> reaction from strict SMILES (bridge Name/CAS/InChI via *2SMILES)'),
        @('Legacy Float (1)',     'SMILES2IMG.FLOAT',  '=SMILES2IMG.FLOAT(smiles, [style], [highlight])', 'Floating Shape',  'Offline',  'Excel 2016-2021 floating picture from strict SMILES (bridge Name/CAS/InChI via *2SMILES)'),
        @('SMILES Props (10)',    'SMILES2NAME',       '=SMILES2NAME(smiles)',                            'Text (String)',   'PubChem*', 'Resolve strict SMILES to common substance name (cached)'),
        @('SMILES Props (10)',    'SMILES2FORMULA',    '=SMILES2FORMULA(smiles)',                         'Text (String)',   'Offline',  'Hill molecular formula (e.g. C9H8O4) from strict SMILES'),
        @('SMILES Props (10)',    'SMILES2MW',         '=SMILES2MW(smiles)',                              'Number (Double)', 'Offline',  'Average molecular weight (g/mol) from strict SMILES'),
        @('SMILES Props (10)',    'SMILES2EXACTMASS',  '=SMILES2EXACTMASS(smiles)',                       'Number (Double)', 'Offline',  'Monoisotopic exact mass for HRMS (Da) from strict SMILES'),
        @('SMILES Props (10)',    'SMILES2LOGP',       '=SMILES2LOGP(smiles)',                            'Number (Double)', 'Offline',  'RDKit Wildman-Crippen octanol-water LogP'),
        @('SMILES Props (10)',    'SMILES2TPSA',       '=SMILES2TPSA(smiles, [include_sp])',              'Number (Double)', 'Offline',  'RDKit Ertl TPSA (A^2; [include_sp]=TRUE for S/P)'),
        @('SMILES Props (10)',    'SMILES2HEAVY',      '=SMILES2HEAVY(smiles)',                           'Number (Int)',    'Offline',  'Heavy (non-hydrogen) atom count'),
        @('SMILES Props (10)',    'SMILES2RINGS',      '=SMILES2RINGS(smiles)',                           'Number (Int)',    'Offline',  'Total ring count (RDKit SymmSSSR)'),
        @('SMILES Props (10)',    'SMILES2AROMATIC',   '=SMILES2AROMATIC(smiles)',                        'Number (Int)',    'Offline',  'Aromatic ring count'),
        @('SMILES Props (10)',    'SMILES2FSP3',       '=SMILES2FSP3(smiles)',                            'Number (Double)', 'Offline',  'Fraction of sp3 carbons (0.00-1.00)'),
        @('SAR Search (1)',       'SMILES.MATCH',      '=SMILES.MATCH(targetSmiles, querySmarts)',        'Boolean',         'Offline',  'TRUE if strict SMILES target contains SMARTS/SMILES substructure'),
        @('ID Bridge (9)',        'NAME2SMILES',       '=NAME2SMILES(nameOrCas)',                         'Text (String)',   'PubChem*', 'Resolve chemical name or valid CAS to SMILES (cached); bridge to SMILES2* formulas'),
        @('ID Bridge (9)',        'CAS2SMILES',        '=CAS2SMILES(cas)',                                'Text (String)',   'PubChem*', 'Strict CAS Registry Number (local check digit) to canonical SMILES (cached)'),
        @('ID Bridge (9)',        'SMILES2CAS',        '=SMILES2CAS(smiles)',                             'Text (String)',   'PubChem*', 'Strict SMILES to representative CAS number (offline catalog + PubChem synonyms)'),
        @('ID Bridge (9)',        'CAS2NAME',          '=CAS2NAME(cas)',                                  'Text (String)',   'PubChem*', 'Strict CAS Registry Number directly to substance name (cached)'),
        @('ID Bridge (9)',        'NAME2CAS',          '=NAME2CAS(name)',                                 'Text (String)',   'PubChem*', 'Chemical name / alias directly to representative CAS number (cached)'),
        @('ID Bridge (9)',        'SMILES2INCHI',      '=SMILES2INCHI(smiles)',                           'Text (String)',   'Offline',  'Convert strict SMILES to IUPAC Standard InChI'),
        @('ID Bridge (9)',        'SMILES2INCHIKEY',   '=SMILES2INCHIKEY(smiles)',                        'Text (String)',   'Offline',  'Convert strict SMILES to 27-char InChIKey (deduplication)'),
        @('ID Bridge (9)',        'INCHI2SMILES',      '=INCHI2SMILES(inchi)',                            'Text (String)',   'Offline',  'Bridge strict IUPAC InChI to canonical SMILES for SMILES2* formulas'),
        @('ID Bridge (9)',        'INCHI2INCHIKEY',    '=INCHI2INCHIKEY(inchi)',                          'Text (String)',   'Offline',  'Direct lossless 27-char InChIKey directly from strict IUPAC InChI')
    )
    Add-StyledTable $s9 16 $f9Headers $f9Rows @{} 0x334155 @() 24 @(1,2,3,6) @(2,3)

    Add-SectionHeader $s9 40 6 'C. Built-In Troubleshooting Guide (#N/A, #VALUE!, #NAME? & Sharing Workbooks)'
    $trHeaders = @('Symptom / Code', 'Cause', 'Exact Fix', 'Notes', 'Applies To', 'Quick Check')
    $trRows = @(
        @('#N/A (Missing)',   'Online Lookup OFF (default) for unlisted name/CAS, R-group, or metal LogP/TPSA', 'Toggle Ribbon [SMILES] -> [Online Lookup] ON (auto-recalcs #N/A)', 'Built-in 115 compounds work offline; metal keeps MW/Formula', 'Name / CAS / Props', 'Check [Online Lookup] toggle'),
        @('#VALUE! (Error)',  'Invalid syntax, bad CAS check digit, bad [style]/[highlight], or wrong notation', 'Use key=value [style]; bridge Name/CAS/InChI via *2SMILES; check Diagnostics',  'Strict input & option guards prevent silent typos', 'All UDFs',            'Check Diagnostics'),
        @('#NAME? (Missing)', 'Add-in not loaded or Excel 2016-2021',         'Re-run install.ps1 or append .FLOAT',         'See Tab 8 for .FLOAT formulas',     'Excel 2016-2021',     'File -> Options -> Add-ins'),
        @('Sharing .xlsx',  'Co-author on macOS or PC without add-in',      'Cached PNG images & values stay visible',     'Avoid Ctrl+Alt+F9 without add-in',  'All Excel versions',  'Export PDF for lock')
    )
    Add-StyledTable $s9 41 $trHeaders $trRows @{} 0x3B291E @() 28 @(1,2,3,4,5,6) @()

    Write-Host "`nRecalculating all 10 tabs and waiting for async image & .FLOAT rendering..." -ForegroundColor Cyan
    Invoke-Excel {
        $excel.Calculation = -4105 # xlCalculationAutomatic
        $s8.Activate()
        $excel.Calculate()
    }

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $maxWaitSec = 75
    do {
        Start-Sleep -Seconds 4
        $floatShapes = 0
        $pendingErrors = 0
        $counts = Invoke-Excel {
            $fs = $s8.Shapes.Count
            $pe = 0
            # Check key PubChem/async cells on Tabs 0, 1, 2, 4, 6, 7 for any lingering #N/A or errors
            foreach ($wsCheck in @($s0, $s1, $s2, $s3, $s4, $s5, $s6, $s7, $s8)) {
                $ur = $wsCheck.UsedRange
                $vals = $ur.Value2
                if ($vals -is [object[,]]) {
                    $rMax = $vals.GetLength(0); $cMax = $vals.GetLength(1)
                    for ($r = 1; $r -le $rMax; $r++) {
                        for ($c = 1; $c -le $cMax; $c++) {
                            $v = $vals[$r, $c]
                            if ($v -is [int] -and $v -lt -2146826000) { $pe++ }
                        }
                    }
                }
            }
            @{ Shapes = $fs; Errors = $pe }
        }
        $floatShapes = $counts.Shapes
        $pendingErrors = $counts.Errors
        Write-Host ("  Elapsed: {0,2}s | Tab 8 .FLOAT Shapes: {1}/10 | Pending Excel Errors: {2}" -f [int]$sw.Elapsed.TotalSeconds, $floatShapes, $pendingErrors) -ForegroundColor Gray
        if ($floatShapes -ge 10 -and $pendingErrors -eq 0 -and $sw.Elapsed.TotalSeconds -ge 12) {
            Start-Sleep -Seconds 3
            break
        }
    } while ($sw.Elapsed.TotalSeconds -lt $maxWaitSec)

    # Strict Zero-Error Audit across ALL 10 sheets before saving!
    Write-Host "`nRunning strict cell-by-cell zero-error audit across all 10 tabs..." -ForegroundColor Cyan
    $errorReport = New-Object 'System.Collections.Generic.List[string]'
    Invoke-Excel {
        foreach ($wsCheck in $sheets) {
            $ur = $wsCheck.UsedRange
            $r0 = $ur.Row; $c0 = $ur.Column
            $rCnt = $ur.Rows.Count; $cCnt = $ur.Columns.Count
            for ($r = 1; $r -le $rCnt; $r++) {
                for ($c = 1; $c -le $cCnt; $c++) {
                    $cell = $ur.Cells.Item($r, $c)
                    $frm = [string]$cell.Formula
                    # In-cell RichData image cells report #VALUE! via legacy COM; verified post-save via OpenXML vm= attribute
                    if ($frm -match '^=SMILES2IMG\(') { continue }
                    $txt = ([string]$cell.Text).Trim()
                    $val = $cell.Value2
                    $isErrVal = ($val -is [int] -and $val -lt -2146826000)
                    if ($isErrVal -or $txt -match '^#(REF!|NAME\?|VALUE!|N/A|DIV/0!|NUM!|NULL!)$') {
                        $addr = "$(Get-ColLetter ($c0 + $c - 1))$($r0 + $r - 1)"
                        $errorReport.Add("$($wsCheck.Name)!$addr = $txt (Formula: $frm)")
                    }
                }
            }
        }
    }
    if ($errorReport.Count -gt 0) {
        $errorReport | ForEach-Object { Write-Warning "  [ERR] $_" }
        throw "Workbook audit failed with $($errorReport.Count) Excel formula errors!"
    }
    Write-Host '[PASS] 0 formula errors across all 10 worksheets!' -ForegroundColor Green

    Write-Host "`nSaving Excel Playbook to: $targetFile" -ForegroundColor Cyan
    Invoke-Excel {
        $s0.Activate()
        $workbook.SaveAs($stagedFile, 51)
    }
    $saved = $true

} finally {
    if ($workbook) { try { $workbook.Close($false) } catch {} }
    if ($excel) {
        try {
            $excel.Quit()
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
        } catch {}
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if (-not $saved -and (Test-Path -LiteralPath $stagedFile)) {
        Remove-Item -LiteralPath $stagedFile -Force
    }
}

# OpenXML Integrity Verification
$zip = $null
$verified = $false
try {
    $fileSizeKB = [math]::Round((Get-Item -LiteralPath $stagedFile).Length / 1KB, 1)
    $zip = [System.IO.Compression.ZipFile]::OpenRead($stagedFile)
    $entries = @($zip.Entries | Select-Object -ExpandProperty FullName)
    $sheetCount = @($entries | Where-Object { $_ -like 'xl/worksheets/sheet*.xml' }).Count
    $pngCount   = @($entries | Where-Object { $_ -like 'xl/media/*.png' }).Count
    $richCount  = @($entries | Where-Object { $_ -like 'xl/richData/*' }).Count
    $xmlErrors  = New-Object 'System.Collections.Generic.List[string]'
    foreach ($se in ($zip.Entries | Where-Object { $_.FullName -like 'xl/worksheets/sheet*.xml' })) {
        $sr = New-Object System.IO.StreamReader($se.Open())
        $sXml = $sr.ReadToEnd(); $sr.Dispose()
        foreach ($m in [regex]::Matches($sXml, '<c [^>]*t="e"[^>]*>.*?</c>')) {
            if ($m.Value -notmatch 'vm="') { $xmlErrors.Add("$($se.Name): $($m.Value)") }
        }
    }
    Write-Host "`n=== Excel Playbook Verification ===" -ForegroundColor Cyan
    Write-Host "  File Size : $fileSizeKB KB" -ForegroundColor Green
    Write-Host "  Sheets    : $sheetCount (10 visible + hidden richData helper)" -ForegroundColor Green
    Write-Host "  PNG Media : $pngCount embedded structure images" -ForegroundColor Green
    Write-Host "  RichData  : $richCount entries" -ForegroundColor Green
    Write-Host "  XML Errors: $($xmlErrors.Count) non-image error cells" -ForegroundColor $(if ($xmlErrors.Count -eq 0) { 'Green' } else { 'Red' })
    if ($xmlErrors.Count -gt 0) {
        $xmlErrors | ForEach-Object { Write-Warning "  [XML ERR] $_" }
        throw "OpenXML audit failed with $($xmlErrors.Count) non-image error cell(s)!"
    }
    if ($sheetCount -lt 10) { throw "Expected >= 10 sheets, found $sheetCount" }
    if ($pngCount -lt 30)   { throw "Expected >= 30 embedded PNG images, found $pngCount" }
    $verified = $true
} finally {
    if ($zip) { $zip.Dispose() }
    if (-not $verified -and (Test-Path -LiteralPath $stagedFile)) {
        Remove-Item -LiteralPath $stagedFile -Force
    }
}

if (Test-Path -LiteralPath $targetFile) {
    [System.IO.File]::Replace($stagedFile, $targetFile, [NullString]::Value)
} else {
    [System.IO.File]::Move($stagedFile, $targetFile)
}
Copy-Item -LiteralPath $targetFile -Destination $docsPublicFile -Force
Write-Host "[OK] Synced copy to: $docsPublicFile" -ForegroundColor Green

Write-Host "`n[PASS] func_SMILES2IMG_Excel_Playbook.xlsx generated and verified!" -ForegroundColor Green
