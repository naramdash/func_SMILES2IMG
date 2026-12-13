<#
.SYNOPSIS
    Captures real, live 3-level right-click Context Menu screenshots ("Chemical Structure -> Copy Molecule Info -> ...")
    from Microsoft Excel, Word, and PowerPoint using shared LiveCaptureEngine (Per-Monitor DPI-Aware PrintWindow,
    3:2 1230x820 logical sizing, title-bar sanitization) + UIA ExpandCollapsePattern.
    Uses SendInput when running on an interactive desktop (WinSta0\Default) and WM_CONTEXTMENU/RBUTTON messages otherwise.
#>
param(
    [ValidateSet('All', 'Excel', 'Word', 'PowerPoint')]
    [string]$TargetApp = 'All'
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, System.Windows.Forms, UIAutomationClient, UIAutomationTypes, WindowsBase

# Load shared LiveCaptureEngine (SSOT for Per-Monitor DPI scaling, 3:2 sizing, Ribbon selection, and title-bar masking)
if (-not ('LiveCaptureEngine' -as [type])) {
    $engineCs = Get-Content (Join-Path $PSScriptRoot 'LiveCaptureEngine.cs') -Raw
    Add-Type -TypeDefinition $engineCs -ReferencedAssemblies @(
        'System.Drawing',
        'System.Windows.Forms',
        'UIAutomationClient',
        'UIAutomationTypes',
        'WindowsBase'
    ) -ErrorAction Stop
}

[LiveCaptureEngine]::InitDpi()

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$publicDir = Join-Path $repoRoot 'website\public'
$imagesDir = Join-Path $publicDir 'images'
New-Item -ItemType Directory -Path $imagesDir -Force | Out-Null
$distXll = Join-Path $repoRoot 'office-addin\dist\x64\Smiles2Img-AddIn64-packed.xll'
if (-not (Test-Path $distXll)) {
    $distXll = Join-Path $env:APPDATA 'Microsoft\AddIns\Smiles2Img\Smiles2Img-AddIn64.xll'
}

function Expand-CascadingChemicalMenu([int]$procId) {
    $AE = [System.Windows.Automation.AutomationElement]
    $TS = [System.Windows.Automation.TreeScope]
    $deadline = [DateTime]::UtcNow.AddSeconds(4)
    $chemItem = $null
    while ([DateTime]::UtcNow -lt $deadline -and -not $chemItem) {
        $wins = $AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $procId)))
        foreach ($w in $wins) {
            $chemItem = $w.FindFirst($TS::Descendants, (New-Object System.Windows.Automation.PropertyCondition($AE::NameProperty, 'Chemical Structure')))
            if ($chemItem) { break }
        }
        if (-not $chemItem) { Start-Sleep -Milliseconds 150 }
    }
    if (-not $chemItem) { return $false }

    try { $chemItem.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern).Expand() } catch { return $false }
    Start-Sleep -Milliseconds 450

    $infoItem = $null
    $deadline2 = [DateTime]::UtcNow.AddSeconds(3)
    while ([DateTime]::UtcNow -lt $deadline2 -and -not $infoItem) {
        $wins2 = $AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $procId)))
        foreach ($w2 in $wins2) {
            $infoItem = $w2.FindFirst($TS::Descendants, (New-Object System.Windows.Automation.PropertyCondition($AE::NameProperty, 'Copy Molecule Info')))
            if ($infoItem) { break }
        }
        if (-not $infoItem) { Start-Sleep -Milliseconds 150 }
    }
    if ($infoItem) {
        try { $infoItem.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern).Expand() } catch {}
        Start-Sleep -Milliseconds 450
    }
    return $true
}

function Select-RibbonTab([IntPtr]$mainHwnd, [string]$tabName) {
    if ([LiveCaptureEngine]::SelectRibbonTab($mainHwnd, $tabName)) {
        Start-Sleep -Milliseconds 450
    }
}

# 1. WORD CONTEXT MENU
if ($TargetApp -eq 'All' -or $TargetApp -eq 'Word') {
    Write-Host "[*] Capturing live 3-level Word Context Menu..." -ForegroundColor Cyan
    $word = New-Object -ComObject Word.Application
    $word.Visible = $true
    try {
        $doc = $word.Documents.Add()
        $word.Selection.TypeText("Aspirin: CC(=O)Oc1ccccc1C(=O)O")
        $doc.Range(9, 30).Select()

        $hwnd = [IntPtr]$word.ActiveWindow.Hwnd
        [uint32]$wPid = [LiveCaptureEngine]::GetPidForHwnd($hwnd)
        [void][LiveCaptureEngine]::SetMainWindowSizeLogical($hwnd, 4, 4, 1230, 820)
        Start-Sleep -Milliseconds 600
        Select-RibbonTab $hwnd 'SMILES'

        $wwg = [LiveCaptureEngine]::FindChildByClassPrefix($hwnd, '_WwG')
        $r = New-Object LiveCaptureEngine+RECT
        [void][LiveCaptureEngine]::GetWindowRect($wwg, [ref]$r)
        $cx = [int]($r.L + ($r.R - $r.L) * 0.24)
        $cy = [int]($r.T + 55)
        $lp = [IntPtr](($cy -shl 16) -bor ($cx -band 0xFFFF))
        [void][LiveCaptureEngine]::PostMessage($wwg, 0x007B, $wwg, $lp)

        if (Expand-CascadingChemicalMenu ([int]$wPid)) {
            $n = [LiveCaptureEngine]::CaptureWithPopups($hwnd, $wPid, @(
                (Join-Path $imagesDir 'word-context-menu-guide.png')
            ))
            Write-Host "  [PASS] Captured live Word 3-level context menu ($n popups)" -ForegroundColor Green
        } else {
            Write-Warning "  [SKIP] Word context menu did not appear in this desktop session."
        }
        [void][LiveCaptureEngine]::PostMessage($hwnd, 0x0100, [IntPtr]0x1B, [IntPtr]0)
        $doc.Close($false)
    } finally {
        try { $word.Quit() } catch {}
        [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
    }
}

# 2. EXCEL CONTEXT MENU
if ($TargetApp -eq 'All' -or $TargetApp -eq 'Excel') {
    Write-Host "[*] Capturing live 3-level Excel Context Menu..." -ForegroundColor Cyan
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $excel.DisplayAlerts = $false
    try { $excel.ShowSelectionFloaties = $false } catch {}
    try {
        [void]$excel.RegisterXLL($distXll)
        $wb = $excel.Workbooks.Add()
        try { $excel.ActiveWindow.Zoom = 85 } catch {}
        $ws = $wb.ActiveSheet
        $ws.Range("A1").Value2 = "Compound"
        $ws.Range("B1").Value2 = "SMILES"
        $ws.Range("C1").Value2 = "2D Structure"
        $ws.Range("D1").Value2 = "MW"
        $ws.Range("A2").Value2 = "Aspirin"
        $ws.Range("B2").Value2 = "CC(=O)Oc1ccccc1C(=O)O"
        $ws.Range("C2").RowHeight = 72
        $ws.Range("A3").Value2 = "Caffeine"
        $ws.Range("B3").Value2 = "Cn1cnc2c1c(=O)n(C)c(=O)n2C"
        $ws.Range("C3").RowHeight = 72
        $ws.Range("C2:C3").ColumnWidth = 22
        $ws.Range("B2").ColumnWidth = 28
        $ws.Range("C2").Formula = "=SMILES2IMG(B2)"
        $ws.Range("D2").Formula = "=SMILES2MW(B2)"
        $ws.Range("C3").Formula = "=SMILES2IMG(B3)"
        $ws.Range("D3").Formula = "=SMILES2MW(B3)"
        Start-Sleep -Seconds 2
        $ws.Range("C3").Select()

        $hwnd = [IntPtr]$excel.Hwnd
        [uint32]$xPid = [LiveCaptureEngine]::GetPidForHwnd($hwnd)
        [void][LiveCaptureEngine]::SetMainWindowSizeLogical($hwnd, 4, 4, 1230, 820)
        Start-Sleep -Milliseconds 600
        Select-RibbonTab $hwnd 'SMILES'

        $x7 = [LiveCaptureEngine]::FindChildByClassPrefix($hwnd, 'EXCEL7')
        $r = New-Object LiveCaptureEngine+RECT
        [void][LiveCaptureEngine]::GetWindowRect($x7, [ref]$r)
        # Client coords inside EXCEL7 hitting row 3 / col C so any mini-toolbar stays inside Sheet Grid (never overlapping ribbon) and all 3 menu levels fit comfortably
        $clientX = 320
        $clientY = 185
        $lpClient = [IntPtr](($clientY -shl 16) -bor ($clientX -band 0xFFFF))
        [void][LiveCaptureEngine]::PostMessage($x7, 0x0204, [IntPtr]2, $lpClient) # WM_RBUTTONDOWN
        Start-Sleep -Milliseconds 70
        [void][LiveCaptureEngine]::PostMessage($x7, 0x0205, [IntPtr]0, $lpClient) # WM_RBUTTONUP
        Start-Sleep -Milliseconds 500

        if (-not (Expand-CascadingChemicalMenu ([int]$xPid))) {
            try { [void][LiveCaptureEngine]::SetForegroundWindow($hwnd) } catch {}
            [LiveCaptureEngine]::RightClickScreen(($r.L + $clientX), ($r.T + $clientY))
            Start-Sleep -Milliseconds 450
            [void](Expand-CascadingChemicalMenu ([int]$xPid))
        }

        if (Expand-CascadingChemicalMenu ([int]$xPid)) {
            $n = [LiveCaptureEngine]::CaptureWithPopups($hwnd, $xPid, @(
                (Join-Path $imagesDir 'excel-context-menu-guide.png')
            ))
            Write-Host "  [PASS] Captured live Excel 3-level context menu ($n popups)" -ForegroundColor Green
        } else {
            Write-Warning "  [WARN] Could not expand Excel context menu."
        }
        [void][LiveCaptureEngine]::PostMessage($hwnd, 0x0100, [IntPtr]0x1B, [IntPtr]0)
        $wb.Close($false)
    } finally {
        try { $excel.Quit() } catch {}
        [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
}

# 3. POWERPOINT CONTEXT MENU
if ($TargetApp -eq 'All' -or $TargetApp -eq 'PowerPoint') {
    Write-Host "[*] Capturing live 3-level PowerPoint Context Menu..." -ForegroundColor Cyan
    $ppt = New-Object -ComObject PowerPoint.Application
    try {
        $pres = $ppt.Presentations.Add(-1)
        $pres.PageSetup.SlideWidth = 960
        $pres.PageSetup.SlideHeight = 540
        $slide = $pres.Slides.Add(1, 12)
        $slide.FollowMasterBackground = 0
        $slide.Background.Fill.Solid()
        $slide.Background.Fill.ForeColor.RGB = 0x2A170F # BGR for dark slate #0F172A

        $pptAddIn = $null
        foreach ($ai in $ppt.COMAddIns) { if ($ai.ProgId -eq 'Smiles2Img.PowerPoint.AddIn') { $pptAddIn = $ai; break } }
        $pptObj = $pptAddIn.Object

        $tb = $slide.Shapes.AddTextbox(1, 140, 80, 260, 60)
        $tb.TextFrame.TextRange.Text = "CC(=O)Oc1ccccc1C(=O)O"
        $tb.Select()
        [void]$pptObj.ExecuteRibbonAction("OnPasteStructure")
        Start-Sleep -Milliseconds 400
        if ($slide.Shapes.Count -ge 1) {
            $shp = $slide.Shapes.Item(1)
            $shp.Left = 24
            $shp.Top = 60
            $shp.Width = 220
            $shp.Height = 165
            $shp.Select()
            [void]$pptObj.ExecuteRibbonAction("OnStylePresetDark")
            Start-Sleep -Milliseconds 300
            if ($slide.Shapes.Count -ge 1) { $shp = $slide.Shapes.Item($slide.Shapes.Count); $shp.Select() }
        }
        try { $tb.Delete() } catch {}

        $hwnd = [IntPtr]$ppt.HWND
        [uint32]$pPid = [LiveCaptureEngine]::GetPidForHwnd($hwnd)
        [void][LiveCaptureEngine]::SetMainWindowSizeLogical($hwnd, 4, 4, 1230, 820)
        Start-Sleep -Milliseconds 600
        Select-RibbonTab $hwnd 'SMILES'

        $mdi = [LiveCaptureEngine]::FindChildByClassPrefix($hwnd, 'mdiClass')
        $r = New-Object LiveCaptureEngine+RECT
        [void][LiveCaptureEngine]::GetWindowRect($mdi, [ref]$r)
        # Convert the PowerPoint picture near top-left from Slide points (960x540) to screen pixels so all 3 cascading menus fit cleanly
        $aw = $ppt.ActiveWindow
        $scrX = [int]$aw.PointsToScreenPixelsX($shp.Left + 24)
        $scrY = [int]$aw.PointsToScreenPixelsY($shp.Top + 24)
        $clientX = $scrX - $r.L
        $clientY = $scrY - $r.T
        $lpClient = [IntPtr](($clientY -shl 16) -bor ($clientX -band 0xFFFF))
        [void][LiveCaptureEngine]::PostMessage($mdi, 0x0204, [IntPtr]2, $lpClient)
        Start-Sleep -Milliseconds 70
        [void][LiveCaptureEngine]::PostMessage($mdi, 0x0205, [IntPtr]0, $lpClient)
        Start-Sleep -Milliseconds 500

        if (-not (Expand-CascadingChemicalMenu ([int]$pPid))) {
            try { [void][LiveCaptureEngine]::SetForegroundWindow($hwnd) } catch {}
            [LiveCaptureEngine]::RightClickScreen(($r.L + $clientX), ($r.T + $clientY))
            Start-Sleep -Milliseconds 450
            [void](Expand-CascadingChemicalMenu ([int]$pPid))
        }

        if (Expand-CascadingChemicalMenu ([int]$pPid)) {
            $n = [LiveCaptureEngine]::CaptureWithPopups($hwnd, $pPid, @(
                (Join-Path $imagesDir 'powerpoint-context-menu-guide.png')
            ))
            Write-Host "  [PASS] Captured live PowerPoint 3-level context menu ($n popups)" -ForegroundColor Green
        } else {
            Write-Warning "  [WARN] Could not expand PowerPoint context menu."
        }
        [void][LiveCaptureEngine]::PostMessage($hwnd, 0x0100, [IntPtr]0x1B, [IntPtr]0)
        $pres.Saved = -1
        $pres.Close()
    } finally {
        try { $ppt.Quit() } catch {}
        [Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
    }
}

Get-Process EXCEL,WINWORD,POWERPNT -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq '' } | Stop-Process -Force -ErrorAction SilentlyContinue
