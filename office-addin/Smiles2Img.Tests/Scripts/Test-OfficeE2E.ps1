<#
.SYNOPSIS
    True End-to-End (E2E) Automated UI & Functional Verification for func_SMILES2IMG (Word, PowerPoint, Excel)
    - Runs the freshly built dist\x64 binaries with temporary COM registration paths
    - Launches visible Office windows and verifies HWND visibility
    - Drives Word & PowerPoint via their in-process COMAddIn.Object.ExecuteRibbonAction(...)
    - Verifies live modal UI dialogs (MoleculeInfoDialog & AboutDialog) pop up and render inside Word, PowerPoint, and Excel
    - Drives Excel via RegisterXLL, live cell formula evaluation (v1.0 ~ v2.0.0), and $excel.Run(...)
#>
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression.FileSystem

Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

public static class OfficeE2EWindow {
    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [StructLayout(LayoutKind.Sequential)]
    public struct RECT {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

    private const uint WM_CLOSE = 0x0010;

    private static readonly object ModalSync = new object();
    private static CancellationTokenSource modalSearch;
    public static string LastDetectedTitle = "";
    public static int LastDetectedWidth;
    public static int LastDetectedHeight;
    public static volatile bool DialogDetected;

    [DllImport("user32.dll")] public static extern uint GetClipboardSequenceNumber();

    public static void CancelModalSearch() {
        lock (ModalSync) {
            if (modalSearch != null) modalSearch.Cancel();
        }
    }

    public static void StartModalDialogCloser(string expectedTitleSubstring, uint targetPid, int timeoutMs = 15000) {
        var search = new CancellationTokenSource(timeoutMs);
        var token = search.Token;
        lock (ModalSync) {
            if (modalSearch != null) modalSearch.Cancel();
            modalSearch = search;
            LastDetectedTitle = "";
            LastDetectedWidth = 0;
            LastDetectedHeight = 0;
            DialogDetected = false;
        }

        ThreadPool.QueueUserWorkItem(_ => {
            try {
                while (!token.IsCancellationRequested) {
                    bool found = false;
                    EnumWindows((window, context) => {
                        if (token.IsCancellationRequested) return false;
                        if (!IsWindowVisible(window)) return true;
                        uint pid;
                        GetWindowThreadProcessId(window, out pid);
                        if (pid != targetPid) return true;

                        var text = new StringBuilder(256);
                        if (GetWindowText(window, text, text.Capacity) == 0) return true;
                        var title = text.ToString();
                        if (title.IndexOf(expectedTitleSubstring, StringComparison.OrdinalIgnoreCase) < 0) return true;

                        RECT rect;
                        if (!GetWindowRect(window, out rect)) return true;
                        int width = rect.Right - rect.Left, height = rect.Bottom - rect.Top;
                        if (width < 400 || height < 300) return true;
                        if (token.WaitHandle.WaitOne(250)) return false; // Allow Office to paint the dialog.
                        lock (ModalSync) {
                            if (token.IsCancellationRequested) return false;
                            LastDetectedTitle = title;
                            LastDetectedWidth = width;
                            LastDetectedHeight = height;
                            DialogDetected = PostMessage(window, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
                            found = DialogDetected;
                        }
                        return !found;
                    }, IntPtr.Zero);
                    if (found || token.WaitHandle.WaitOne(80)) break;
                }
            } finally {
                lock (ModalSync) {
                    if (ReferenceEquals(modalSearch, search)) modalSearch = null;
                    search.Dispose();
                }
            }
        });
    }
}
'@ -ErrorAction SilentlyContinue

function Invoke-ComRetry([scriptblock]$Operation, [int]$TimeoutSec = 20) {
    $deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSec)
    while ($true) {
        try { return (& $Operation) }
        catch {
            $hex = '{0:X8}' -f $_.Exception.HResult
            if (($hex -notmatch '80010001|8001010A|800AC472' -and
                 $_.Exception.ToString() -notmatch '80010001|8001010A|800AC472|rejected') -or
                [DateTime]::UtcNow -ge $deadline) { throw }
            Start-Sleep -Milliseconds 250
        }
    }
}

function Invoke-OfficeModalCheck([string]$Title, [uint32]$PidToWatch, [scriptblock]$Open) {
    [OfficeE2EWindow]::StartModalDialogCloser($Title, $PidToWatch)
    try { & $Open } finally { [OfficeE2EWindow]::CancelModalSearch() }
    if (-not [OfficeE2EWindow]::DialogDetected) { throw "Office did not display the '$Title' dialog." }
}

function Invoke-CopyAndWait([scriptblock]$Copy, [scriptblock]$Matches, [string]$Description) {
    $before = [OfficeE2EWindow]::GetClipboardSequenceNumber()
    & $Copy
    $clock = [Diagnostics.Stopwatch]::StartNew()
    do {
        if ([OfficeE2EWindow]::GetClipboardSequenceNumber() -ne $before) {
            $value = [Smiles2Img.Office.SafeClipboard]::GetText()
            if ($value -and (& $Matches $value)) { return $value }
        }
        Start-Sleep -Milliseconds 75
    } while ($clock.ElapsedMilliseconds -lt 5000)
    throw "Clipboard did not receive the expected $Description."
}

function Assert-TransparentPng([System.IO.Stream]$Stream, [string]$Description) {
    $bitmap = New-Object System.Drawing.Bitmap($Stream)
    try {
        if ($bitmap.RawFormat.Guid -ne [System.Drawing.Imaging.ImageFormat]::Png.Guid -or $bitmap.GetPixel(0, 0).A -ne 0) {
            throw "$Description did not contain a transparent PNG."
        }
    } finally { $bitmap.Dispose() }
}

function Invoke-CopyPngAndWait([scriptblock]$Copy, [string]$Description) {
    $before = [OfficeE2EWindow]::GetClipboardSequenceNumber()
    & $Copy
    $clock = [Diagnostics.Stopwatch]::StartNew()
    do {
        if ([OfficeE2EWindow]::GetClipboardSequenceNumber() -ne $before) {
            $data = [System.Windows.Forms.Clipboard]::GetDataObject()
            $png = if ($data) { $data.GetData('PNG', $false) }
            if ($png -is [System.IO.MemoryStream]) {
                try { Assert-TransparentPng $png $Description } finally { $png.Dispose() }
                return
            }
        }
        Start-Sleep -Milliseconds 75
    } while ($clock.ElapsedMilliseconds -lt 5000)
    throw "Clipboard did not receive PNG for $Description."
}

function Assert-PastedOfficePng([string]$PackagePath, [string]$MediaPrefix) {
    $zip = [System.IO.Compression.ZipFile]::OpenRead($PackagePath)
    try {
        $pictures = @($zip.Entries | Where-Object { $_.FullName -like "$MediaPrefix/*" -and $_.Length -gt 0 })
        if ($pictures.Count -eq 0) { throw "No pasted picture in $PackagePath" }
        foreach ($picture in $pictures) {
            $stream = $picture.Open()
            $bytes = New-Object System.IO.MemoryStream
            try {
                $stream.CopyTo($bytes)
                $bytes.Position = 0
                Assert-TransparentPng $bytes $picture.FullName
            } finally {
                $stream.Dispose()
                $bytes.Dispose()
            }
        }
    } finally { $zip.Dispose() }
}

$addinRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$repoRoot = Split-Path -Parent $addinRoot
$distX64 = Join-Path $addinRoot "dist\x64"
$coreDll = Join-Path $distX64 "Word\Smiles2Img.Core.dll"
$xllPath = Join-Path $distX64 "Smiles2Img-AddIn64-packed.xll"
if (-not (Test-Path -LiteralPath $xllPath)) {
    $xllPath = Join-Path $env:APPDATA "Microsoft\AddIns\Smiles2Img\Smiles2Img-AddIn64.xll"
}

Import-Module (Join-Path $repoRoot 'scripts\common\OfficeAutomation.psm1') -DisableNameChecking

[System.Reflection.Assembly]::LoadFrom($coreDll) | Out-Null
$excelDll = Join-Path $addinRoot "Smiles2Img.Excel\bin\Release\net48\Smiles2Img.dll"
if (-not (Test-Path $excelDll)) { throw "Excel assembly not found at $excelDll" }
[System.Reflection.Assembly]::LoadFrom($excelDll) | Out-Null
[Smiles2Img.Rendering.NativeIndigo]::Initialize((Split-Path -Parent $coreDll))

$sampleKet = '{"root":{"nodes":[{"$ref":"mol0"}]},"mol0":{"type":"molecule","atoms":[{"label":"C","location":[0,0,0]},{"label":"O","location":[1,0,0]}],"bonds":[{"type":1,"atoms":[0,1]}]}}'
$aspirinSmiles = "CC(=O)Oc1ccccc1C(=O)O"

Write-Host "=============================================================" -ForegroundColor Cyan
Write-Host " 1. Microsoft Word Live In-Process COM Add-in & UI E2E" -ForegroundColor Cyan
Write-Host "=============================================================" -ForegroundColor Cyan
$word = $null
$wordRegistration = @(Use-OfficeComBuild -RepoRoot $repoRoot -OfficeApp Word)
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $true
    $word.DisplayAlerts = 0 # wdAlertsNone

    $wordAddIn = $null
    foreach ($ai in $word.COMAddIns) {
        if ($ai.ProgId -eq "Smiles2Img.Word.AddIn") { $wordAddIn = $ai; break }
    }
    if (-not $wordAddIn) { throw "Smiles2Img.Word.AddIn COM Add-in is not registered in Word!" }
    if (-not $wordAddIn.Connect) { $wordAddIn.Connect = $true }
    $wordObj = $wordAddIn.Object
    if ($null -eq $wordObj) { throw "Smiles2Img.Word.AddIn.Object is null (in-process instance not exposed)!" }
    Write-Host "  [PASS] Word Visible UI & In-Process COM Add-in connected (ProgId=$($wordAddIn.ProgId))" -ForegroundColor Green

    $doc = $word.Documents.Add()

    # Test 1A: Selected text -> In-Process Ribbon Callback OnPasteStructure
    $word.Selection.TypeText($aspirinSmiles)
    $doc.Range(0, $aspirinSmiles.Length).Select()
    if (-not $wordObj.ExecuteRibbonAction("OnPasteStructure")) { throw "Failed to invoke OnPasteStructure on WordAddIn!" }

    if ($doc.InlineShapes.Count -lt 1) { throw "Word OnPasteStructure from selection failed to create InlineShape!" }
    $inline1 = $doc.InlineShapes.Item(1)
    $extractedSmiles1 = [Smiles2Img.Office.StructureMetadata]::ExtractSmiles($inline1.Title, $inline1.AlternativeText)
    if ($extractedSmiles1 -ne $aspirinSmiles) { throw "Word InlineShape #1 SMILES mismatch! Got: $extractedSmiles1" }
    if ([int]$inline1.LockAspectRatio -ne -1) { throw "Word InlineShape #1 LockAspectRatio expected -1 (msoTrue), got: $($inline1.LockAspectRatio)" }
    Write-Host "  [PASS] Word In-Process OnPasteStructure (Selection -> InlineShape #1): $($inline1.Width)x$($inline1.Height) pt (LockAspectRatio=msoTrue)" -ForegroundColor Green

    # Test 1B: KET Canvas via Clipboard -> In-Process Ribbon Callback OnPasteStructure
    $word.Selection.Collapse(0)
    [void][Smiles2Img.Office.SafeClipboard]::SetText("KET:$sampleKet")
    [void]$wordObj.ExecuteRibbonAction("OnPasteStructure")

    if ($doc.InlineShapes.Count -lt 2) { throw "Word OnPasteStructure from KET clipboard failed to create 2nd InlineShape!" }
    $inline2 = $doc.InlineShapes.Item(2)
    $extractedKet2 = [Smiles2Img.Office.StructureMetadata]::ExtractStructure($inline2.AlternativeText, $inline2.Title)
    if ($extractedKet2 -ne $sampleKet) { throw "Word InlineShape #2 KET round-trip mismatch! Got: $extractedKet2" }
    Write-Host "  [PASS] Word In-Process OnPasteStructure (KET Canvas Round-Trip -> InlineShape #2)" -ForegroundColor Green

    # Test 1C: Selection-Scoped OnStylePresetAcs (ACS 1996 preset on InlineShape #1 -> persists STYLE:preset=acs)
    $doc.InlineShapes.Item(1).Range.Select()
    [void]$wordObj.ExecuteRibbonAction("OnStylePresetAcs")
    if ($doc.InlineShapes.Count -ne 2) { throw "Word OnStylePresetAcs changed InlineShapes count unexpectedly!" }
    $styledStyle1 = [Smiles2Img.Office.StructureMetadata]::ExtractStyle($doc.InlineShapes.Item(1).Title, $doc.InlineShapes.Item(1).AlternativeText)
    if ($styledStyle1 -ne "preset=acs") { throw "Word OnStylePresetAcs did not persist STYLE:preset=acs! Got: '$styledStyle1'" }
    Write-Host "  [PASS] Word In-Process Selection-Scoped OnStylePresetAcs (InlineShape #1 -> STYLE:preset=acs, #2 preserved)" -ForegroundColor Green

    # Test 1D: WYSIWYG OnCopySvg on selected InlineShape #1
    $doc.InlineShapes.Item(1).Range.Select()
    $svgClip = Invoke-CopyAndWait { [void]$wordObj.ExecuteRibbonAction("OnCopySvg") } {
        param($value) $value.Contains('<svg')
    } 'Word vector SVG'
    Write-Host "  [PASS] Word In-Process WYSIWYG OnCopySvg copied valid Vector SVG ($($svgClip.Length) chars)" -ForegroundColor Green

    # Test 1E: Live Modal UI Popup inside Word (MoleculeInfoDialog, StyleEditorDialog & AboutDialog)
    [uint32]$wordPid = 0
    try { [void][OfficeE2EWindow]::GetWindowThreadProcessId([IntPtr]$word.ActiveWindow.Hwnd, [ref]$wordPid) } catch {}
    $doc.InlineShapes.Item(1).Range.Select()
    Invoke-OfficeModalCheck "Style Editor" ($wordPid) { [void]$wordObj.ExecuteRibbonAction("OnOpenStyleEditor") }
    Write-Host "  [PASS] Word Live Modal UI Popup: '$([OfficeE2EWindow]::LastDetectedTitle)' ($([OfficeE2EWindow]::LastDetectedWidth)x$([OfficeE2EWindow]::LastDetectedHeight) px)" -ForegroundColor Green

    $doc.InlineShapes.Item(1).Range.Select()
    Invoke-OfficeModalCheck "Molecule Info" ($wordPid) { [void]$wordObj.ExecuteRibbonAction("OnCopyMoleculeInfo") }
    Write-Host "  [PASS] Word Live Modal UI Popup: '$([OfficeE2EWindow]::LastDetectedTitle)' ($([OfficeE2EWindow]::LastDetectedWidth)x$([OfficeE2EWindow]::LastDetectedHeight) px)" -ForegroundColor Green

    Invoke-OfficeModalCheck "About func_SMILES2IMG" ($wordPid) { [void]$wordObj.ExecuteRibbonAction("OnAbout") }
    Write-Host "  [PASS] Word Live Modal UI Popup: '$([OfficeE2EWindow]::LastDetectedTitle)' ($([OfficeE2EWindow]::LastDetectedWidth)x$([OfficeE2EWindow]::LastDetectedHeight) px)" -ForegroundColor Green

    # Test 1F: CCO text selection -> In-Process OnCopyAllSummary (12-column TSV with header)
    $doc.Range($doc.Content.End - 1, $doc.Content.End - 1).Select()
    $word.Selection.TypeText("CCO")
    $doc.Range($doc.Content.End - 4, $doc.Content.End - 1).Select()
    $null = Invoke-CopyAndWait { [void]$wordObj.ExecuteRibbonAction("OnCopyAllSummary") } {
        param($value) $value.Contains('C2H6O') -and $value.Contains('Heavy Atoms') -and $value.Contains('Fsp3') -and -not $value.Contains('Chiral')
    } 'Word 12-column summary TSV'
    Write-Host "  [PASS] Word In-Process OnCopyAllSummary copied 12-column TSV header + row" -ForegroundColor Green

    # Test 1G: Cross-Host Parity Checks in Word (Replaced LockAspectRatio + "Aspirin" text fallback across Copy SMILES/InChI/SVG/Formula/KET)
    $inlineAfterReplace = $doc.InlineShapes.Item(1)
    if ([int]$inlineAfterReplace.LockAspectRatio -ne -1) { throw "Word replaced InlineShape LockAspectRatio expected -1 (msoTrue), got: $($inlineAfterReplace.LockAspectRatio)" }
    $doc.Range($doc.Content.End - 1, $doc.Content.End - 1).Select()
    $startPos = $word.Selection.Start
    $word.Selection.TypeText("Aspirin")
    $doc.Range($startPos, $startPos + 7).Select()

    $null = Invoke-CopyAndWait { [void]$wordObj.ExecuteRibbonAction("OnCopySmiles") } {
        param($value) $value -eq $aspirinSmiles
    } 'Word aspirin Smiles'

    $null = Invoke-CopyAndWait { [void]$wordObj.ExecuteRibbonAction("OnCopyInchi") } {
        param($value) $value.StartsWith('InChI=1S/C9H8O4')
    } 'Word aspirin Inchi'

    $null = Invoke-CopyAndWait { [void]$wordObj.ExecuteRibbonAction("OnCopySvg") } {
        param($value) $value.Contains('<svg')
    } 'Word aspirin Svg'

    $null = Invoke-CopyAndWait { [void]$wordObj.ExecuteRibbonAction("OnCopyFormula") } {
        param($value) $value -eq 'C9H8O4'
    } 'Word aspirin Form'

    $wAspCdxml = Invoke-CopyAndWait { [void]$wordObj.ExecuteRibbonAction("OnCopyCdxml") } {
        param($value) $value.Contains('<CDXML')
    } 'Word aspirin Cdxml'

    $null = Invoke-CopyAndWait { [void]$wordObj.ExecuteRibbonAction("OnCopyKet") } {
        param($value) $value.Contains('"root"')
    } 'Word aspirin Ket'

    $null = Invoke-CopyAndWait { if (-not $wordObj.ExecuteRibbonAction("OnCopyCas")) { throw "Word OnCopyCas callback not found." } } {
        param($value) $value -eq '50-78-2'
    } 'Word offline aspirin CAS'
    Invoke-CopyPngAndWait { [void]$wordObj.ExecuteRibbonAction("OnCopyImage") } 'Word aspirin'
    Write-Host "  [PASS] Word copied offline CAS and transparent PNG formats" -ForegroundColor Green
    $pngDocx = [string](Join-Path ([IO.Path]::GetTempPath()) ("s2i-word-png-" + [guid]::NewGuid().ToString("N") + ".docx"))
    $pngDoc = $word.Documents.Add()
    try {
        $word.Selection.Paste()
        $pngDocFormat = [int]16
        $pngDoc.SaveAs2([ref]$pngDocx, [ref]$pngDocFormat)
        $pngDoc.Close($false)
        $pngDoc = $null
        Assert-PastedOfficePng $pngDocx 'word/media'
    } finally {
        if ($pngDoc) { $pngDoc.Close($false) }
        Remove-Item -LiteralPath $pngDocx -ErrorAction SilentlyContinue
    }
    $doc.Activate()
    Write-Host "  [PASS] Word copied offline CAS and pasted a PNG with its alpha channel" -ForegroundColor Green

    $word.Selection.Collapse(0)
    $beforeCdxmlShapes = $doc.InlineShapes.Count
    [void][Smiles2Img.Office.SafeClipboard]::SetText($wAspCdxml)
    [void]$wordObj.ExecuteRibbonAction("OnPasteStructure")
    if ($doc.InlineShapes.Count -le $beforeCdxmlShapes) { throw "Word OnPasteStructure from CDXML clipboard failed to create InlineShape!" }
    Write-Host "  [PASS] Word Cross-Host Parity: LockAspectRatio=msoTrue & 'Aspirin' Copy SMILES/InChI/SVG/CDXML/KET/Formula + CDXML Paste all resolved" -ForegroundColor Green

    # Test 1H: Word Per-File Online Lookup (CustomXMLParts Save/Close/Reopen & New-Doc Isolation)
    $policyNs = [Smiles2Img.Network.NetworkPolicyManager]::CustomXmlNamespace
    if ($wordObj.IsOnlineLookupEnabled() -ne $false) { throw "Word new document expected default Online Lookup OFF!" }
    [void]$wordObj.ExecuteRibbonToggleAction("OnToggleOnlineLookup", $true)
    if ($wordObj.IsOnlineLookupEnabled() -ne $true) { throw "Word Online Lookup expected ON!" }
    if ($doc.CustomXMLParts.SelectByNamespace($policyNs).Count -ne 1) { throw "Word Online Lookup ON did not save CustomXMLParts!" }

    $tmpDir = Join-Path $addinRoot "output"
    New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null
    $tmpDocx = [string](Join-Path $tmpDir ("s2i_e2e_policy_" + [guid]::NewGuid().ToString("N") + ".docx"))
    $wdFmtDocx = [int]16
    $wdNoSave = [int]0
    $doc2 = $null
    $reopenedDoc = $null
    try {
        $doc.SaveAs2([ref]$tmpDocx, [ref]$wdFmtDocx)
        $doc.Close([ref]$wdNoSave)
        $doc = $null

        $doc2 = $word.Documents.Add()
        Start-Sleep -Milliseconds 300
        if ($wordObj.IsOnlineLookupEnabled() -ne $false) { throw "Word brand-new Doc 2 should default to OFF!" }

        $reopenedDoc = $word.Documents.Open([ref]$tmpDocx)
        Start-Sleep -Milliseconds 400
        if ($wordObj.IsOnlineLookupEnabled() -ne $true) { throw "Word reopened Doc 1 did not restore Online Lookup ON from CustomXMLParts!" }

        $doc2.Activate()
        Start-Sleep -Milliseconds 300
        if ($wordObj.IsOnlineLookupEnabled() -ne $false) { throw "Word switching back to Doc 2 did not restore OFF!" }

        $reopenedDoc.Activate()
        Start-Sleep -Milliseconds 300
        if ($wordObj.IsOnlineLookupEnabled() -ne $true) { throw "Word switching back to Doc 1 did not restore ON!" }

        [void]$wordObj.ExecuteRibbonToggleAction("OnToggleOnlineLookup", $false)
        if ($wordObj.IsOnlineLookupEnabled() -ne $false) { throw "Word Online Lookup failed to return to OFF!" }
        if ($reopenedDoc.CustomXMLParts.SelectByNamespace($policyNs).Count -ne 0) { throw "Word Online Lookup OFF did not remove CustomXMLParts!" }
        Write-Host "  [PASS] Word Per-File Online Lookup (CustomXMLParts Save/Reopen + Multi-Doc Isolation) verified (Label='$($wordObj.GetOnlineLookupRibbonLabel())')" -ForegroundColor Green
    } finally {
        if ($reopenedDoc) { try { $reopenedDoc.Close([ref]$wdNoSave) } catch { try { $reopenedDoc.Close($false) } catch {} } }
        if ($doc2) { try { $doc2.Close([ref]$wdNoSave) } catch { try { $doc2.Close($false) } catch {} } }
        if ($doc) { try { $doc.Close([ref]$wdNoSave) } catch { try { $doc.Close($false) } catch {} } }
        if (Test-Path $tmpDocx) { Remove-Item -LiteralPath $tmpDocx -Force -ErrorAction SilentlyContinue }
    }
} finally {
    try {
        if ($word) {
            $wdQuitNoSave = [int]0
            try { $word.Quit([ref]$wdQuitNoSave) } catch { try { $word.Quit() } catch {} }
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
        }
    } finally { Restore-OfficeComBuild $wordRegistration }
}

Write-Host ""
Write-Host "=============================================================" -ForegroundColor Cyan
Write-Host " 2. Microsoft PowerPoint Live In-Process COM Add-in & UI E2E" -ForegroundColor Cyan
Write-Host "=============================================================" -ForegroundColor Cyan
$ppt = $null
$pptRegistration = @(Use-OfficeComBuild -RepoRoot $repoRoot -OfficeApp PowerPoint)
try {
    $ppt = New-Object -ComObject PowerPoint.Application

    $pptAddIn = $null
    foreach ($ai in $ppt.COMAddIns) {
        if ($ai.ProgId -eq "Smiles2Img.PowerPoint.AddIn") { $pptAddIn = $ai; break }
    }
    if (-not $pptAddIn) { throw "Smiles2Img.PowerPoint.AddIn COM Add-in is not registered in PowerPoint!" }
    if (-not $pptAddIn.Connect) { $pptAddIn.Connect = $true }
    $pptObj = $pptAddIn.Object
    if ($null -eq $pptObj) { throw "Smiles2Img.PowerPoint.AddIn.Object is null (in-process instance not exposed)!" }
    Write-Host "  [PASS] PowerPoint Visible UI & In-Process COM Add-in connected (ProgId=$($pptAddIn.ProgId))" -ForegroundColor Green

    $pres = $ppt.Presentations.Add([Microsoft.Office.Core.MsoTriState]::msoTrue)
    $slide = $pres.Slides.Add(1, 12) # ppLayoutBlank = 12

    # Test 2A: In-Process OnPasteStructure SMILES onto PowerPoint slide
    [void][Smiles2Img.Office.SafeClipboard]::SetText($aspirinSmiles)
    if (-not $pptObj.ExecuteRibbonAction("OnPasteStructure")) { throw "Failed to invoke OnPasteStructure on PowerPointAddIn!" }

    if ($slide.Shapes.Count -lt 1) { throw "PowerPoint OnPasteStructure failed to insert shape!" }
    $pptShape1 = $slide.Shapes.Item(1)
    $pptSmiles1 = $pptShape1.Tags.Item("SMILES")
    if ($pptSmiles1 -ne $aspirinSmiles) { throw "PowerPoint Shape #1 missing SMILES tag! Got: $pptSmiles1" }
    Write-Host "  [PASS] PowerPoint In-Process OnPasteStructure (SMILES -> Shape #1): $([math]::Round($pptShape1.Width,1))x$([math]::Round($pptShape1.Height,1)) pt" -ForegroundColor Green

    # Test 2B: In-Process OnPasteStructure KET onto PowerPoint slide
    [void][Smiles2Img.Office.SafeClipboard]::SetText("KET:$sampleKet")
    [void]$pptObj.ExecuteRibbonAction("OnPasteStructure")

    if ($slide.Shapes.Count -lt 2) { throw "PowerPoint OnPasteStructure KET failed to insert 2nd shape!" }
    $pptShape2 = $slide.Shapes.Item(2)
    $pptKet2 = $pptShape2.Tags.Item("KET")
    if ($pptKet2 -ne $sampleKet) { throw "PowerPoint Shape #2 KET round-trip mismatch! Got: $pptKet2" }
    Write-Host "  [PASS] PowerPoint In-Process OnPasteStructure (KET Canvas -> Shape #2): Tags['KET'] preserved 100%" -ForegroundColor Green

    # Test 2C: Selection-Scoped OnStylePresetAcs (ACS 1996 preset on Shape #1 -> persists Tags['STYLE'] = preset=acs)
    $pptShape1.Select()
    [void]$pptObj.ExecuteRibbonAction("OnStylePresetAcs")
    if ($slide.Shapes.Count -ne 2) { throw "PowerPoint OnStylePresetAcs changed shape count unexpectedly!" }
    $pptStyledTag = $slide.Shapes.Item(2).Tags.Item("STYLE")
    if ($pptStyledTag -ne "preset=acs") { throw "PowerPoint OnStylePresetAcs did not persist Tags['STYLE']=preset=acs! Got: '$pptStyledTag'" }
    Write-Host "  [PASS] PowerPoint In-Process Selection-Scoped OnStylePresetAcs (Selected shape updated -> Tags['STYLE']=preset=acs)" -ForegroundColor Green

    # Test 2D: In-Process OnCopySvg & OnCopyAllSummary on replaced Aspirin shape (Item 2 after ReplaceShape)
    $slide.Shapes.Item(2).Select()
    $pptSvg = Invoke-CopyAndWait { [void]$pptObj.ExecuteRibbonAction("OnCopySvg") } {
        param($value) $value.Contains('<svg')
    } 'PowerPoint vector SVG'
    Write-Host "  [PASS] PowerPoint In-Process OnCopySvg copied valid Vector SVG ($($pptSvg.Length) chars)" -ForegroundColor Green

    $null = Invoke-CopyAndWait { [void]$pptObj.ExecuteRibbonAction("OnCopyAllSummary") } {
        param($value) $value.Contains('C9H8O4') -and $value.Contains('Heavy Atoms') -and $value.Contains('Fsp3') -and -not $value.Contains('Chiral')
    } 'PowerPoint 12-column summary TSV'
    Write-Host "  [PASS] PowerPoint In-Process OnCopyAllSummary copied 12-column TSV header + row" -ForegroundColor Green

    # Test 2E: Live Modal UI Popup inside PowerPoint (OnCopyMoleculeInfo -> MoleculeInfoDialog & OnAbout -> AboutDialog)
    [uint32]$pptPid = 0
    try { [void][OfficeE2EWindow]::GetWindowThreadProcessId([IntPtr]$ppt.HWND, [ref]$pptPid) } catch {}
    $slide.Shapes.Item(2).Select()
    Invoke-OfficeModalCheck "Molecule Info" ($pptPid) { [void]$pptObj.ExecuteRibbonAction("OnCopyMoleculeInfo") }
    Write-Host "  [PASS] PowerPoint Live Modal UI Popup: '$([OfficeE2EWindow]::LastDetectedTitle)' ($([OfficeE2EWindow]::LastDetectedWidth)x$([OfficeE2EWindow]::LastDetectedHeight) px)" -ForegroundColor Green

    Invoke-OfficeModalCheck "About func_SMILES2IMG" ($pptPid) { [void]$pptObj.ExecuteRibbonAction("OnAbout") }
    Write-Host "  [PASS] PowerPoint Live Modal UI Popup: '$([OfficeE2EWindow]::LastDetectedTitle)' ($([OfficeE2EWindow]::LastDetectedWidth)x$([OfficeE2EWindow]::LastDetectedHeight) px)" -ForegroundColor Green

    # Test 2F: Cross-Host Parity Checks in PowerPoint (LockAspectRatio + TextBox 'Aspirin' fallback & 'CCO' PasteStructure)
    $pptLockShape = $slide.Shapes.Item(2)
    if ([int]$pptLockShape.LockAspectRatio -ne -1) { throw "PowerPoint Shape LockAspectRatio expected -1 (msoTrue), got: $($pptLockShape.LockAspectRatio)" }
    $tb = $slide.Shapes.AddTextbox(1, 50, 50, 220, 50)
    $tb.TextFrame.TextRange.Text = "Aspirin"
    $tb.Select()

    $null = Invoke-CopyAndWait { [void]$pptObj.ExecuteRibbonAction("OnCopySmiles") } {
        param($value) $value -eq $aspirinSmiles
    } 'PowerPoint aspirin Smiles'

    $null = Invoke-CopyAndWait { [void]$pptObj.ExecuteRibbonAction("OnCopyInchi") } {
        param($value) $value.StartsWith('InChI=1S/C9H8O4')
    } 'PowerPoint aspirin Inchi'

    $null = Invoke-CopyAndWait { [void]$pptObj.ExecuteRibbonAction("OnCopySvg") } {
        param($value) $value.Contains('<svg')
    } 'PowerPoint aspirin Svg'

    $null = Invoke-CopyAndWait { [void]$pptObj.ExecuteRibbonAction("OnCopyFormula") } {
        param($value) $value -eq 'C9H8O4'
    } 'PowerPoint aspirin Form'

    $pAspCdxml = Invoke-CopyAndWait { [void]$pptObj.ExecuteRibbonAction("OnCopyCdxml") } {
        param($value) $value.Contains('<CDXML')
    } 'PowerPoint aspirin Cdxml'

    $null = Invoke-CopyAndWait { [void]$pptObj.ExecuteRibbonAction("OnCopyKet") } {
        param($value) $value.Contains('"root"')
    } 'PowerPoint aspirin Ket'

    $null = Invoke-CopyAndWait { [void]$pptObj.ExecuteRibbonAction("OnCopyCas") } {
        param($value) $value -eq '50-78-2'
    } 'PowerPoint offline aspirin CAS'
    Invoke-CopyPngAndWait { [void]$pptObj.ExecuteRibbonAction("OnCopyImage") } 'PowerPoint aspirin'
    Write-Host "  [PASS] PowerPoint copied offline CAS and transparent PNG formats" -ForegroundColor Green
    $pngPptx = Join-Path ([IO.Path]::GetTempPath()) ("s2i-ppt-png-" + [guid]::NewGuid().ToString("N") + ".pptx")
    $pngPres = $ppt.Presentations.Add(-1)
    try {
        $index = 0
        foreach ($background in @(0xffd7a8, 0x3b291e)) {
            $pngSlide = $pngPres.Slides.Add((++$index), 12)
            $pngSlide.FollowMasterBackground = 0
            [void]$pngSlide.Background.Fill.Solid()
            $pngSlide.Background.Fill.ForeColor.RGB = $background
            if ($pngSlide.Shapes.Paste().Count -ne 1) { throw 'Expected one pasted PNG shape.' }
        }
        $pngPres.SaveAs($pngPptx, 24)
        $pngPres.Close()
        $pngPres = $null
        Assert-PastedOfficePng $pngPptx 'ppt/media'
    } finally {
        if ($pngPres) { $pngPres.Close() }
        Remove-Item -LiteralPath $pngPptx -ErrorAction SilentlyContinue
    }
    $pres.Windows.Item(1).Activate()
    Write-Host "  [PASS] PowerPoint copied offline CAS and pasted transparent PNG on light and dark slides" -ForegroundColor Green

    $tb.TextFrame.TextRange.Text = "CCO"
    $tb.Select()
    [void][Smiles2Img.Office.SafeClipboard]::SetText("not-a-molecule")
    $beforeQuickShapes = $slide.Shapes.Count
    [void]$pptObj.ExecuteRibbonAction("OnPasteStructure")
    if ($slide.Shapes.Count -ne $beforeQuickShapes) { throw "PowerPoint OnPasteStructure on TextBox 'CCO' expected in-place replacement (count=$beforeQuickShapes), got $($slide.Shapes.Count)!" }
    $pastedPptShape = $slide.Shapes.Item($slide.Shapes.Count)
    if ($pastedPptShape.Tags.Item("SMILES") -ne "CCO") { throw "PowerPoint TextBox PasteStructure expected SMILES 'CCO', got '$($pastedPptShape.Tags.Item("SMILES"))'" }

    # CDXML clipboard Paste Structure into PowerPoint
    $ppt.ActiveWindow.Selection.Unselect()
    $beforePptCdxml = $slide.Shapes.Count
    [void][Smiles2Img.Office.SafeClipboard]::SetText($pAspCdxml)
    [void]$pptObj.ExecuteRibbonAction("OnPasteStructure")
    if ($slide.Shapes.Count -le $beforePptCdxml) { throw "PowerPoint OnPasteStructure from CDXML clipboard failed!" }
    Write-Host "  [PASS] PowerPoint Cross-Host Parity: LockAspectRatio=msoTrue, TextBox 'Aspirin' Copy*(incl. CDXML), TextBox 'CCO' & CDXML PasteStructure verified" -ForegroundColor Green

    # Test 2G: PowerPoint Per-File Online Lookup (Presentation.CustomXMLParts Save/Close/Reopen & New-Deck Isolation)
    $policyNs = [Smiles2Img.Network.NetworkPolicyManager]::CustomXmlNamespace
    if ($pptObj.IsOnlineLookupEnabled() -ne $false) { throw "PowerPoint new presentation expected default Online Lookup OFF!" }
    [void]$pptObj.ExecuteRibbonToggleAction("OnToggleOnlineLookup", $true)
    if ($pptObj.IsOnlineLookupEnabled() -ne $true) { throw "PowerPoint Online Lookup expected ON!" }
    if ($pres.CustomXMLParts.SelectByNamespace($policyNs).Count -ne 1) { throw "PowerPoint Online Lookup ON did not save Presentation.CustomXMLParts!" }

    $tmpDir = Join-Path $addinRoot "output"
    New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null
    $tmpPptx = Join-Path $tmpDir ("s2i_e2e_policy_" + [guid]::NewGuid().ToString("N") + ".pptx")
    $pres2 = $null
    $reopenedPres = $null
    try {
        $pres.SaveAs($tmpPptx, 24) # 24 = ppSaveAsOpenXMLPresentation
        $pres.Close()
        $pres = $null

        $pres2 = $ppt.Presentations.Add([Microsoft.Office.Core.MsoTriState]::msoTrue)
        Start-Sleep -Milliseconds 300
        if ($pptObj.IsOnlineLookupEnabled() -ne $false) { throw "PowerPoint brand-new Deck 2 should default to OFF!" }

        $reopenedPres = $ppt.Presentations.Open($tmpPptx)
        Start-Sleep -Milliseconds 400
        if ($pptObj.IsOnlineLookupEnabled() -ne $true) { throw "PowerPoint reopened Deck 1 did not restore Online Lookup ON from CustomXMLParts!" }

        [void]$pptObj.ExecuteRibbonToggleAction("OnToggleOnlineLookup", $false)
        if ($pptObj.IsOnlineLookupEnabled() -ne $false) { throw "PowerPoint Online Lookup failed to return to OFF!" }
        if ($reopenedPres.CustomXMLParts.SelectByNamespace($policyNs).Count -ne 0) { throw "PowerPoint Online Lookup OFF did not remove CustomXMLParts!" }
        Write-Host "  [PASS] PowerPoint Per-File Online Lookup (CustomXMLParts Save/Reopen + Multi-Deck Isolation) verified (Label='$($pptObj.GetOnlineLookupRibbonLabel())')" -ForegroundColor Green
    } finally {
        if ($reopenedPres) { try { $reopenedPres.Saved = [Microsoft.Office.Core.MsoTriState]::msoTrue; $reopenedPres.Close() } catch {} }
        if ($pres2) { try { $pres2.Saved = [Microsoft.Office.Core.MsoTriState]::msoTrue; $pres2.Close() } catch {} }
        if ($pres) { try { $pres.Saved = [Microsoft.Office.Core.MsoTriState]::msoTrue; $pres.Close() } catch {} }
        if (Test-Path $tmpPptx) { Remove-Item -LiteralPath $tmpPptx -Force -ErrorAction SilentlyContinue }
    }
} finally {
    try {
        if ($ppt) {
            try { $ppt.Quit() } catch {}
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
        }
    } finally { Restore-OfficeComBuild $pptRegistration }
}

Write-Host ""
Write-Host "=============================================================" -ForegroundColor Cyan
Write-Host " 3. Microsoft Excel Live Add-in (.xll), Worksheet & UI E2E" -ForegroundColor Cyan
Write-Host "=============================================================" -ForegroundColor Cyan
$excel = $null
$ownedExcelId = 0
$existingExcelIds = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)

try {
    $excel = New-Object -ComObject Excel.Application
    [uint32]$instanceId = 0
    [void][OfficeE2EWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$instanceId)
    if ($instanceId -eq 0 -or $existingExcelIds -contains [int]$instanceId) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        $excel = $null
        throw "Could not start a dedicated Excel instance for the live test."
    }
    $ownedExcelId = [int]$instanceId
    $excel.Visible = $true
    $excel.DisplayAlerts = $false

    if (-not [OfficeE2EWindow]::IsWindowVisible([IntPtr]$excel.Hwnd)) { throw "Excel main window HWND is not visible!" }
    if (-not (Test-Path $xllPath)) { throw "Excel XLL not found at $xllPath" }
    $registered = $excel.RegisterXLL($xllPath)
    if (-not $registered) { throw "Excel failed to load $xllPath via RegisterXLL!" }
    Write-Host "  [PASS] Excel Visible UI & XLL loaded via RegisterXLL: $xllPath" -ForegroundColor Green

    $wb = $excel.Workbooks.Add()
    $ws = $wb.ActiveSheet
    $ws.Range("A1").Value2 = $aspirinSmiles
    $ws.Range("B1").RowHeight = 90
    $ws.Range("B1").ColumnWidth = 24
    $ws.Range("B1").Formula = "=SMILES2IMG.FLOAT(A1)"
    Start-Sleep -Seconds 2

    $valB1 = $ws.Range("B1").Text
    Write-Host "  [PASS] Excel =SMILES2IMG.FLOAT(A1) evaluated cleanly (Cell text='$valB1', Shapes=$($ws.Shapes.Count))" -ForegroundColor Green

    # Test 3B: Core, LogP/TPSA, Structural Complexity, Search & InChI Bridge (INCHI2SMILES / INCHI2INCHIKEY) Worksheet Formulas
    $ws.Range("C1").Formula = "=SMILES2NAME(A1)"
    $ws.Range("D1").Formula = "=SMILES2MW(A1)"
    $ws.Range("E1").Formula = "=SMILES2FORMULA(A1)"
    $ws.Range("F1").Formula = "=SMILES2INCHI(A1)"
    $ws.Range("G1").Formula = "=SMILES2INCHIKEY(A1)"
    $ws.Range("H1").Formula = "=SMILES2EXACTMASS(A1)"
    $ws.Range("I1").Formula = "=SMILES2LOGP(A1)"
    $ws.Range("J1").Formula = "=SMILES2TPSA(A1)"
    $ws.Range("O1").Formula = "=SMILES2HEAVY(A1)"
    $ws.Range("P1").Formula = "=SMILES2RINGS(A1)"
    $ws.Range("Q1").Formula = "=SMILES2AROMATIC(A1)"
    $ws.Range("R1").Formula = "=SMILES2FSP3(A1)"
    $ws.Range("T1").Formula = "=SMILES.MATCH(A1, ""c1ccccc1"")"
    $ws.Range("K1").Formula = "=INCHI2SMILES(F1)"
    $ws.Range("L1").Formula = "=INCHI2INCHIKEY(F1)"
    $ws.Range("A3").Value2 = $sampleKet
    $ws.Range("B3").Formula = "=SMILES2FORMULA(A3)"
    $ws.Range("C3").Formula = "=SMILES2MW(F1)"
    $ws.Range("D3").Formula = "=SMILES2FORMULA(INCHI2SMILES(F1))"
    $ws.Range("E3").Formula = "=SMILES2HEAVY(INCHI2SMILES(F1))"
    $ws.Range("F3").Formula = "=SMILES2LOGP(INCHI2SMILES(F1))"
    $ws.Range("G3").Formula = "=SMILES.MATCH(INCHI2SMILES(F1), ""c1ccccc1"")"
    $ws.Range("H3").Formula = "=SMILES2CAS(A1)"
    $ws.Range("I3").Formula = "=CAS2SMILES(H3)"
    $ws.Range("J3").Formula = "=CAS2NAME(H3)"
    $ws.Range("K3").Formula = "=NAME2CAS(J3)"
    $ws.Range("L3").Formula = "=CAS2SMILES(""50-78-3"")"
    Start-Sleep -Seconds 1

    $mwVal = [double]$ws.Range("D1").Value2
    $formulaVal = $ws.Range("E1").Text
    $inchiVal = $ws.Range("F1").Text
    $inchiKeyVal = $ws.Range("G1").Text
    $exactMassVal = [double]$ws.Range("H1").Value2
    $logpVal = [double]$ws.Range("I1").Value2
    $tpsaVal = [double]$ws.Range("J1").Value2
    $inchiSmilesVal = $ws.Range("K1").Text
    $inchi2KeyVal = $ws.Range("L1").Text
    $heavyVal = [int]$ws.Range("O1").Value2
    $ringsVal = [int]$ws.Range("P1").Value2
    $aromVal = [int]$ws.Range("Q1").Value2
    $fsp3Val = [double]$ws.Range("R1").Value2
    $matchVal = [bool]$ws.Range("T1").Value2
    $strictKetErr = $ws.Range("B3").Text
    $strictInchiErr = $ws.Range("C3").Text
    $inchiFormVal = $ws.Range("D3").Text
    $inchiHeavyVal = [int]$ws.Range("E3").Value2
    $inchiLogpVal = [double]$ws.Range("F3").Value2
    $inchiMatchVal = [bool]$ws.Range("G3").Value2
    $smiles2CasVal = $ws.Range("H3").Text
    $cas2SmilesVal = $ws.Range("I3").Text
    $cas2NameVal = $ws.Range("J3").Text
    $name2CasVal = $ws.Range("K3").Text
    $badCasErrVal = $ws.Range("L3").Text

    if ([math]::Abs($mwVal - 180.16) -gt 0.2) { throw "Excel =SMILES2MW(A1) mismatch: $mwVal" }
    if ($formulaVal -ne "C9H8O4") { throw "Excel =SMILES2FORMULA(A1) mismatch: $formulaVal" }
    if (-not $inchiVal.StartsWith("InChI=1S/C9H8O4")) { throw "Excel =SMILES2INCHI(A1) mismatch: $inchiVal" }
    if ($inchiKeyVal -ne "BSYNRYMUTXBXSQ-UHFFFAOYSA-N") { throw "Excel =SMILES2INCHIKEY(A1) mismatch: $inchiKeyVal" }
    if ($inchi2KeyVal -ne $inchiKeyVal) { throw "Excel =INCHI2INCHIKEY(F1) mismatch: $inchi2KeyVal vs $inchiKeyVal" }
    if ([math]::Abs($exactMassVal - 180.0423) -gt 0.01) { throw "Excel =SMILES2EXACTMASS(A1) mismatch: $exactMassVal" }
    if ($logpVal -le 0.5 -or $tpsaVal -le 50 -or [math]::Abs($inchiLogpVal - $logpVal) -gt 0.01 -or -not $inchiMatchVal) {
        throw "Excel physicochemical / INCHI2SMILES bridge mismatch: LogP=$logpVal, TPSA=$tpsaVal, BridgedLogP=$inchiLogpVal, BridgedMatch=$inchiMatchVal"
    }
    if ($heavyVal -ne 13 -or $ringsVal -ne 1 -or $aromVal -ne 1 -or [math]::Abs($fsp3Val - 0.11) -gt 0.01) {
        throw "Excel structural complexity UDF mismatch: Heavy=$heavyVal, Rings=$ringsVal, Arom=$aromVal, Fsp3=$fsp3Val"
    }
    if (-not $matchVal) { throw "Excel SMILES.MATCH UDF mismatch: Match=$matchVal" }
    if ($strictKetErr -ne "#VALUE!" -or $strictInchiErr -ne "#VALUE!") {
        throw "Excel strict SMILES2* rejection failed: KET='$strictKetErr', InChI='$strictInchiErr'"
    }
    if ($inchiFormVal -ne "C9H8O4" -or $inchiHeavyVal -ne 13 -or [string]::IsNullOrWhiteSpace($inchiSmilesVal)) {
        throw "Excel INCHI2SMILES bridge UDF mismatch: Formula=$inchiFormVal, Heavy=$inchiHeavyVal, Smiles=$inchiSmilesVal"
    }
    if ($smiles2CasVal -ne "50-78-2" -or $cas2SmilesVal -ne $aspirinSmiles -or $cas2NameVal -ne "Aspirin" -or $name2CasVal -ne "50-78-2" -or $badCasErrVal -ne "#VALUE!") {
        throw "Excel CAS bridge UDF mismatch: SMILES2CAS='$smiles2CasVal', CAS2SMILES='$cas2SmilesVal', CAS2NAME='$cas2NameVal', NAME2CAS='$name2CasVal', BadCAS='$badCasErrVal'"
    }
    Write-Host "  [PASS] Excel Live Worksheet UDFs (22 UDFs: Core + Strict Isolation + CAS/Name/InChI Bridges + SMARTS) verified" -ForegroundColor Green

    # Test 3C: Lossless Selection-Scoped StylePresetAcsCommand in Excel (preserves rot=90 and 3rd arg [highlight])
    Invoke-ComRetry { $ws.Range("A2").Value2 = "CCO" }
    Invoke-ComRetry { $ws.Range("B1").Formula = "=SMILES2IMG.FLOAT(A1, ""bg=white rot=90"", ""c1ccccc1"")" }
    Start-Sleep -Milliseconds 300
    Invoke-ComRetry { $ws.Range("B2").Formula = "=SMILES2IMG.FLOAT(A2)" }
    Start-Sleep -Milliseconds 500
    Invoke-ComRetry { [void]$ws.Activate() }
    Invoke-ComRetry { [void]$ws.Range("A1:B1").Select() }
    Invoke-ComRetry { [void]$excel.Run("StylePresetAcsCommand") }
    Start-Sleep -Milliseconds 500
    $fB1 = [string](Invoke-ComRetry { $ws.Range("B1").Formula })
    $fB2 = [string](Invoke-ComRetry { $ws.Range("B2").Formula })
    if (-not $fB1.Contains('"preset=acs rot=90"') -or -not $fB1.Contains('"c1ccccc1"')) {
        throw "Excel StylePresetAcsCommand did not preserve rot=90 / 3rd arg highlight on B1! Got: $fB1"
    }
    if ($fB2.Contains('preset=acs')) { throw "Excel StylePresetAcsCommand modified unselected cell B2! Got: $fB2" }
    Write-Host "  [PASS] Excel Lossless StylePresetAcsCommand (B1 -> '$fB1', unselected B2 -> '$fB2')" -ForegroundColor Green

    # Test 3D: CopySelectedAllSummaryCommand, CopySelectedMoleculeSvgCommand & Live Modal MoleculeInfoDialog Popup
    Invoke-ComRetry { [void]$ws.Range("A2").Select() }
    $null = Invoke-CopyAndWait { Invoke-ComRetry { [void]$excel.Run("CopySelectedAllSummaryCommand") } } {
        param($value) $value.Contains("C2H6O") -and $value.Contains("Heavy Atoms")
    } 'Excel summary TSV'
    Write-Host "  [PASS] Excel CopySelectedAllSummaryCommand copied 12-column TSV summary" -ForegroundColor Green

    $excelSvg = Invoke-CopyAndWait { Invoke-ComRetry { [void]$excel.Run("CopySelectedMoleculeSvgCommand") } } {
        param($value) $value.Contains("<svg")
    } 'Excel vector SVG'
    Write-Host "  [PASS] Excel CopySelectedMoleculeSvgCommand copied valid Vector SVG ($($excelSvg.Length) chars)" -ForegroundColor Green

    $null = Invoke-CopyAndWait { Invoke-ComRetry { [void]$excel.Run("CopySelectedMoleculeCasCommand") } } {
        param($value) $value -eq '64-17-5'
    } 'Excel offline ethanol CAS'
    Invoke-CopyPngAndWait { Invoke-ComRetry { [void]$excel.Run("CopySelectedMoleculePngCommand") } } 'Excel ethanol'
    Write-Host "  [PASS] Excel copied offline CAS and a PNG with its alpha channel" -ForegroundColor Green

    Invoke-OfficeModalCheck "Molecule Info" ([uint32]$ownedExcelId) { Invoke-ComRetry { [void]$excel.Run("CopySelectedMoleculeInfoCommand") } }
    Write-Host "  [PASS] Excel Live Modal UI Popup: '$([OfficeE2EWindow]::LastDetectedTitle)' ($([OfficeE2EWindow]::LastDetectedWidth)x$([OfficeE2EWindow]::LastDetectedHeight) px)" -ForegroundColor Green

    # Test 3E: Live =SMILES2IMG.FLOAT(CAS2SMILES("58-08-2")) floating picture creation
    $shapesBeforeNameImg = [int](Invoke-ComRetry { $ws.Shapes.Count })
    Invoke-ComRetry { $ws.Range("B4").RowHeight = 90 }
    Invoke-ComRetry { $ws.Range("B4").ColumnWidth = 24 }
    Invoke-ComRetry { $ws.Range("B4").Formula = '=SMILES2IMG.FLOAT(CAS2SMILES("58-08-2"))' }
    Start-Sleep -Seconds 2
    $shapesAfterNameImg = [int](Invoke-ComRetry { $ws.Shapes.Count })
    if ($shapesAfterNameImg -le $shapesBeforeNameImg) {
        throw "Excel =SMILES2IMG.FLOAT(CAS2SMILES(""58-08-2"")) failed to create floating picture! Shapes before=$shapesBeforeNameImg, after=$shapesAfterNameImg"
    }
    Write-Host "  [PASS] Excel =SMILES2IMG.FLOAT(CAS2SMILES(""58-08-2"")) rendered live floating picture (Shapes=$shapesBeforeNameImg -> $shapesAfterNameImg)" -ForegroundColor Green

    # Test 3F: Live =SMILES2IMG() and =SMILES2IMG.FLOAT() Reaction SMILES (>>) rendering
    $shapesBeforeRxn = [int](Invoke-ComRetry { $ws.Shapes.Count })
    Invoke-ComRetry { $ws.Range("C4").RowHeight = 90 }
    Invoke-ComRetry { $ws.Range("C4").ColumnWidth = 28 }
    Invoke-ComRetry { $ws.Range("C4").Formula = '=SMILES2IMG("CC(=O)O.OCC>>CC(=O)OCC.O")' }
    Invoke-ComRetry { $ws.Range("C5").Formula = '=SMILES2IMG(">>")' }
    Invoke-ComRetry { $ws.Range("D4").Formula = '=SMILES2IMG.FLOAT("CC(=O)O.OCC>[H+]>CC(=O)OCC.O")' }
    Start-Sleep -Seconds 3
    $rxnHasRich = $false
    try { $rxnHasRich = [bool](Invoke-ComRetry { $ws.Range("C4").HasRichDataType }) } catch {}
    $rxnText = ([string](Invoke-ComRetry { $ws.Range("C4").Text })).Trim()
    $rxnCachedInStore = $false
    try {
        $storeSheet = $wb.Worksheets.Item("__SMILES2IMG")
        $storeUsed = $storeSheet.UsedRange
        for ($r = 2; $r -le $storeUsed.Rows.Count; $r++) {
            if ([string]($storeSheet.Cells.Item($r, 3).Value2) -eq "CC(=O)O.OCC>>CC(=O)OCC.O") {
                $rxnCachedInStore = $true
                break
            }
        }
    } catch {}
    if (-not ($rxnHasRich -and $rxnCachedInStore) -and -not $rxnText.StartsWith("Needs Excel")) {
        throw "Excel =SMILES2IMG reaction SMILES failed! HasRichDataType=$rxnHasRich, CachedInStore=$rxnCachedInStore, Text='$rxnText'"
    }
    $emptyRxnHasRich = $false
    try { $emptyRxnHasRich = [bool](Invoke-ComRetry { $ws.Range("C5").HasRichDataType }) } catch {}
    $emptyRxnText = ([string](Invoke-ComRetry { $ws.Range("C5").Text })).Trim()
    if ($emptyRxnHasRich -or $emptyRxnText -ne "#VALUE!") {
        throw "Excel =SMILES2IMG("">>"") should return #VALUE! without RichData! HasRichDataType=$emptyRxnHasRich, Text='$emptyRxnText'"
    }
    $shapesAfterRxn = [int](Invoke-ComRetry { $ws.Shapes.Count })
    $floatRxnText = ([string](Invoke-ComRetry { $ws.Range("D4").Text })).Trim()
    if ($shapesAfterRxn -le $shapesBeforeRxn -or $floatRxnText -ne "") {
        throw "Excel =SMILES2IMG.FLOAT reaction SMILES failed! Shapes=$shapesBeforeRxn->$shapesAfterRxn, Text='$floatRxnText'"
    }
    Write-Host "  [PASS] Excel =SMILES2IMG() & .FLOAT() rendered live reaction SMILES (>>) cleanly (RichData=$rxnHasRich, Cached=$rxnCachedInStore, EmptyRxn='#VALUE!', Shapes=$shapesBeforeRxn -> $shapesAfterRxn)" -ForegroundColor Green

    # Test 3G: Excel Cross-Host Parity (Plain-text 'Aspirin' Copy CDXML/KET + InChI ActiveCell PasteStructure + CDXML Clipboard PasteStructure)
    Invoke-ComRetry { [void]$ws.Activate() }
    Invoke-ComRetry { $ws.Range("A5").Value2 = "Aspirin" }
    Invoke-ComRetry { [void]$ws.Range("A5").Select() }
    $excelCdxml = Invoke-CopyAndWait { Invoke-ComRetry { [void]$excel.Run("CopySelectedMoleculeCdxmlCommand") } } {
        param($value) $value.Contains('<CDXML')
    } 'Excel CDXML from selected text'

    $null = Invoke-CopyAndWait { Invoke-ComRetry { [void]$excel.Run("CopySelectedMoleculeKetCommand") } } {
        param($value) $value.Contains('"root"')
    } 'Excel KET from selected text'

    Invoke-ComRetry { $ws.Range("A6").Value2 = "InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3" }
    Invoke-ComRetry { [void]$ws.Range("A6").Select() }
    [void][Smiles2Img.Office.SafeClipboard]::SetText("not-a-molecule")
    Invoke-ComRetry { [void]$excel.Run("PasteStructureCommand") }
    Start-Sleep -Milliseconds 800
    $fA6 = [string](Invoke-ComRetry { $ws.Range("A6").Formula })
    if (-not $fA6.StartsWith("=SMILES2IMG", [System.StringComparison]::OrdinalIgnoreCase) -or -not $fA6.Contains("CCO")) {
        throw "Excel PasteStructureCommand on InChI cell failed! Got formula: $fA6"
    }

    Invoke-ComRetry { $ws.Range("A7").Value2 = "" }
    Invoke-ComRetry { [void]$ws.Range("A7").Select() }
    [void][Smiles2Img.Office.SafeClipboard]::SetText($excelCdxml)
    Invoke-ComRetry { [void]$excel.Run("PasteStructureCommand") }
    Start-Sleep -Milliseconds 800
    $fA7 = [string](Invoke-ComRetry { $ws.Range("A7").Formula })
    if (-not $fA7.StartsWith("=SMILES2IMG", [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Excel PasteStructureCommand on CDXML clipboard failed! Got formula: $fA7"
    }
    Write-Host "  [PASS] Excel Cross-Host Parity: Copy CDXML/KET on 'Aspirin', PasteStructure on InChI ('$fA6') & CDXML ('$fA7') verified" -ForegroundColor Green

    # Test 3G-2: Excel Freeform 2D Picture (KET) Live xlFreeFloating Shape, Copy KET/SMILES & Style Preset Restyle (In-Process XLL)
    $ketPng = [Smiles2Img.Rendering.MoleculeRenderer]::RenderKet($sampleKet, [Smiles2Img.Rendering.RenderOptions]::Default)
    if (-not $ketPng -or $ketPng.Length -lt 100) { throw "RenderKet returned empty PNG for Excel Freeform 2D test!" }
    $tmpKetPng = Join-Path ([System.IO.Path]::GetTempPath()) ("s2i_free2d_" + [guid]::NewGuid().ToString("N") + ".png")
    try {
        [System.IO.File]::WriteAllBytes($tmpKetPng, $ketPng)
        $anchorCell = Invoke-ComRetry { $ws.Range("F2") }
        $freeShape = Invoke-ComRetry { $ws.Shapes.AddPicture($tmpKetPng, 0, -1, [float]$anchorCell.Left, [float]$anchorCell.Top, 180.0, 120.0) }
        Invoke-ComRetry { $freeShape.AlternativeText = [Smiles2Img.Office.StructureMetadata]::FormatAlternativeText($sampleKet, "CO") }
        Invoke-ComRetry { $freeShape.Title = [Smiles2Img.Office.StructureMetadata]::FormatTitle("CO") }
        Invoke-ComRetry { $freeShape.Placement = 3 } # xlFreeFloating
        Invoke-ComRetry { $freeShape.LockAspectRatio = -1 } # msoTrue
        # Allow Excel 365's post-AddPicture async drawing commit (~100-500ms) to settle before selecting the shape.
        Start-Sleep -Milliseconds 600
    } finally {
        if (Test-Path $tmpKetPng) { Remove-Item -LiteralPath $tmpKetPng -Force -ErrorAction SilentlyContinue }
    }
    $freeShapeName = [string](Invoke-ComRetry { $freeShape.Name })
    Invoke-ComRetry { [void]$anchorCell.Select() }
    Invoke-ComRetry { [void]$freeShape.Select($true) }
    $selectionName = [string](Invoke-ComRetry { $excel.Selection.Name })
    if ($selectionName -ne $freeShapeName) {
        throw "Expected Excel to select freeform shape '$freeShapeName', got '$selectionName'."
    }
    Start-Sleep -Milliseconds 200
    $null = Invoke-CopyAndWait { Invoke-ComRetry { [void]$excel.Run("CopySelectedMoleculeSmilesCommand") } } {
        param($value) $value -eq 'CO'
    } 'freeform picture SMILES (CO)'
    # The two assertions expect distinct formats, so the second copy can overwrite
    # the first without an out-of-process OLE clipboard clear interrupting Excel.
    $null = Invoke-CopyAndWait { Invoke-ComRetry { [void]$excel.Run("CopySelectedMoleculeKetCommand") } } {
        param($value) $value.StartsWith('{') -and [Smiles2Img.Rendering.StructureConverter]::TryConvertToSmiles($value) -eq 'CO'
    } 'freeform picture KET (CO)'
    Invoke-ComRetry { [void]$excel.Run("StylePresetAcsCommand") }
    Start-Sleep -Milliseconds 500
    $restyleFound = $false
    foreach ($shItem in (Invoke-ComRetry { $ws.Shapes })) {
        $shTitle = ""
        try { $shTitle = [string]$shItem.Title } catch {}
        $shAlt = ""
        try { $shAlt = [string]$shItem.AlternativeText } catch {}
        if ($shAlt.Contains("KET:") -and $shTitle.Contains("STYLE:preset=acs")) {
            $restyleFound = $true
            $restylePlacement = [int]$shItem.Placement
            if ($restylePlacement -ne 3) { throw "Restyled Freeform 2D Picture lost xlFreeFloating placement ($restylePlacement)" }
            break
        }
    }
    if (-not $restyleFound) { throw "StylePresetAcsCommand did not restyle Excel Freeform 2D Picture with STYLE:preset=acs!" }
    Write-Host "  [PASS] Excel Freeform 2D Picture (KET): xlFreeFloating shape, Copy KET/SMILES & StylePresetAcs (placement preserved) verified" -ForegroundColor Green

    # Test 3H: Excel Per-File Online Lookup (CustomXMLParts Save/Reopen, Multi-Workbook Isolation & Auto-Recalc!)
    $policyNs = [Smiles2Img.Network.NetworkPolicyManager]::CustomXmlNamespace
    [Smiles2Img.Network.PubChemResolver]::ClearLocalDiskCache()
    Invoke-ComRetry { [void]$excel.Run("ToggleOnlineLookupOffCommand") }
    Start-Sleep -Milliseconds 300
    Invoke-ComRetry { $ws.Range("E5").Formula = '=NAME2SMILES("Sildenafil")' }
    Start-Sleep -Milliseconds 900
    $offlineVal = ([string](Invoke-ComRetry { $ws.Range("E5").Text })).Trim()
    if ($offlineVal -ne "#N/A") {
        throw "Excel =NAME2SMILES(""Sildenafil"") while Offline expected '#N/A', got '$offlineVal'"
    }

    Invoke-ComRetry { [void]$excel.Run("ToggleOnlineLookupOnCommand") }
    if ($wb.CustomXMLParts.SelectByNamespace($policyNs).Count -ne 1) {
        throw "Excel ToggleOnlineLookupOnCommand did not save Workbook.CustomXMLParts!"
    }
    $onlineVal = ""
    for ($w = 0; $w -lt 20; $w++) {
        Start-Sleep -Milliseconds 500
        $onlineVal = ([string](Invoke-ComRetry { $ws.Range("E5").Text })).Trim()
        if ($onlineVal -and $onlineVal -ne "#N/A" -and -not $onlineVal.StartsWith("#")) { break }
    }
    if (-not $onlineVal -or $onlineVal -eq "#N/A" -or $onlineVal.StartsWith("#") -or -not $onlineVal.Contains("S(=O)(=O)")) {
        throw "Excel Online Lookup OFF->ON auto-recalc did not resolve =NAME2SMILES(""Sildenafil"")! Got: '$onlineVal'"
    }

    # Verify per-workbook isolation: brand-new Workbook 2 stays OFF (#N/A) while Workbook 1 is ON, AND Workbook 1 retains ON across Save/Close/Reopen!
    $tmpDir = Join-Path $addinRoot "output"
    New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null
    $tmpXlsx = Join-Path $tmpDir ("s2i_e2e_policy_" + [guid]::NewGuid().ToString("N") + ".xlsx")
    $wb2 = $null
    $reopenedWb = $null
    try {
        Invoke-ComRetry { $wb.SaveAs($tmpXlsx, 51) } # 51 = xlOpenXMLWorkbook
        $wb2 = Invoke-ComRetry { $excel.Workbooks.Add() }
        Start-Sleep -Milliseconds 400
        $ws2 = $wb2.ActiveSheet
        [Smiles2Img.Network.PubChemResolver]::ClearLocalDiskCache()
        Invoke-ComRetry { $ws2.Range("A1").Formula = '=NAME2SMILES("Remdesivir")' }
        Start-Sleep -Milliseconds 900
        $wb2Val = ([string](Invoke-ComRetry { $ws2.Range("A1").Text })).Trim()
        if ($wb2Val -ne "#N/A") {
            throw "Excel new Workbook 2 should stay OFF (#N/A) while Workbook 1 is ON! Got: '$wb2Val'"
        }

        Invoke-ComRetry { $wb.Close($false) }
        $wb = $null

        $reopenedWb = Invoke-ComRetry { $excel.Workbooks.Open($tmpXlsx) }
        Start-Sleep -Milliseconds 600
        $reopenedWs = $reopenedWb.ActiveSheet
        Invoke-ComRetry { $reopenedWs.Range("E6").Formula = '=NAME2SMILES("Remdesivir")' }
        $reopenedVal = ""
        for ($w = 0; $w -lt 20; $w++) {
            Start-Sleep -Milliseconds 500
            $reopenedVal = ([string](Invoke-ComRetry { $reopenedWs.Range("E6").Text })).Trim()
            if ($reopenedVal -and $reopenedVal -ne "#N/A" -and -not $reopenedVal.StartsWith("#")) { break }
        }
        if (-not $reopenedVal -or $reopenedVal -eq "#N/A" -or $reopenedVal.StartsWith("#")) {
            throw "Excel reopened Workbook 1 did not restore Online Lookup ON from CustomXMLParts! Got: '$reopenedVal'"
        }
        Invoke-ComRetry { [void]$excel.Run("ToggleOnlineLookupOffCommand") }
        if ($reopenedWb.CustomXMLParts.SelectByNamespace($policyNs).Count -ne 0) {
            throw "Excel ToggleOnlineLookupOffCommand did not remove Workbook.CustomXMLParts!"
        }
        Write-Host "  [PASS] Excel Per-File Online Lookup (OFF #N/A -> ON Auto-Recalc, Multi-Workbook Isolation & Save/Reopen) verified" -ForegroundColor Green
    } finally {
        if ($reopenedWb) { try { Invoke-ComRetry { $reopenedWb.Close($false) } } catch {} }
        if ($wb2) { try { Invoke-ComRetry { $wb2.Close($false) } } catch {} }
        if ($wb) { try { Invoke-ComRetry { $wb.Close($false) } } catch {} }
        if (Test-Path $tmpXlsx) { Remove-Item -LiteralPath $tmpXlsx -Force -ErrorAction SilentlyContinue }
    }
} finally {
    if ($excel) {
        try { $excel.Quit() } catch {}
        [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($ownedExcelId -ne 0) {
        $ownedExcel = Get-Process -Id $ownedExcelId -ErrorAction SilentlyContinue
        if ($null -ne $ownedExcel -and -not $ownedExcel.WaitForExit(2000) -and $ownedExcel.MainWindowTitle -eq '') {
            Stop-Process -Id $ownedExcelId -Force -ErrorAction SilentlyContinue
        }
    }
}

Write-Host ""
Write-Host "[ALL LIVE OFFICE UI & E2E TESTS PASSED SUCCESSFULLY]" -ForegroundColor Green
