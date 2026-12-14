<#
.SYNOPSIS
    Captures genuine live-driven screenshots (.webp), usage videos (.webm + .mp4),
    bilingual WebVTT captions (.en.vtt / .ko.vtt), and hero media directly from running
    Microsoft Excel, Word, PowerPoint, EPAM Ketcher, Mol* 3D Viewer, MoleculeInfoDialog,
    and AboutDialog on Windows.
#>
param(
    [ValidateSet('All', 'Excel', 'Word', 'PowerPoint', 'Common', 'UseCases', 'Finalize')]
    [string]$Section = 'All',
    [string]$PublicOutputDirectory = (Join-Path $PSScriptRoot '..\..\website\public')
)

$ErrorActionPreference = 'Stop'
$CaptureLogicalWidth  = 1230
$CaptureLogicalHeight = 820
Add-Type -AssemblyName System.Drawing, System.Windows.Forms, UIAutomationClient, UIAutomationTypes, WindowsBase

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
Import-Module (Join-Path $repoRoot 'scripts\common\OfficeAutomation.psm1') -Force

$publicDir = [IO.Path]::GetFullPath($PublicOutputDirectory)
$imagesDir = Join-Path $publicDir 'images'
$mediaRoot = Join-Path $publicDir 'media'
$manifestPublicPath = Join-Path $mediaRoot 'manifest.json'

New-Item -ItemType Directory -Path $mediaRoot, $imagesDir -Force | Out-Null

Import-LiveCaptureEngine -RepoRoot $repoRoot

# Ensure English Office language preference keys are set
$installLangScript = Join-Path $PSScriptRoot 'Install-OfficeEnglishPack.ps1'
if (Test-Path $installLangScript) {
    & $installLangScript -RegistryOnly | Out-Null
}

# Verify FFmpeg
$env:Path = [Environment]::GetEnvironmentVariable('Path', 'Machine') + ';' + [Environment]::GetEnvironmentVariable('Path', 'User') + ';' + $env:Path
$ffmpeg = (Get-Command ffmpeg -ErrorAction Stop).Source
$ffprobe = (Get-Command ffprobe -ErrorAction Stop).Source

# Load Smiles2Img.Core + initialize NativeIndigo
[void](Import-SmilesCoreAssembly -RepoRoot $repoRoot)

$distXll = Join-Path $repoRoot 'office-addin\dist\x64\Smiles2Img-AddIn64-packed.xll'
if (-not (Test-Path $distXll)) {
    $distXll = Join-Path $env:APPDATA 'Microsoft\AddIns\Smiles2Img\Smiles2Img-AddIn64.xll'
}

$addinVersion = Get-RepoVersion -RepoRoot $repoRoot

# Clean any orphaned headless Office processes from prior runs
Stop-HeadlessOfficeProcesses
Start-Sleep -Milliseconds 300

# Load existing manifest: keep all entries on partial section runs, and preserve externally managed entries (e.g. install walkthrough) on full runs
$manifest = [ordered]@{}
if (Test-Path $manifestPublicPath) {
    try {
        $existingJson = [System.IO.File]::ReadAllText($manifestPublicPath, [System.Text.UTF8Encoding]::new($false))
        $existing = $existingJson | ConvertFrom-Json
        foreach ($prop in $existing.PSObject.Properties) {
            if ($Section -ne 'All' -or $prop.Name -eq 'common-install-walkthrough') {
                $manifest[$prop.Name] = $prop.Value
            }
        }
    } catch {
        Write-Warning "Failed to load existing manifest.json: $($_.Exception.Message)"
    }
}

$runnerPid = [uint32]$PID
$aspirinSmiles = 'CC(=O)Oc1ccccc1C(=O)O'
$caffeineSmiles = 'Cn1cnc2c1c(=O)n(C)c(=O)n2C'
$ibuprofenSmiles = 'CC(C)Cc1ccc(cc1)[C@@H](C)C(=O)O'
$nicotineSmiles = 'c1cncc(c1)[C@@H]2CCCN2C'
$paracetamolSmiles = 'CC(=O)Nc1ccc(O)cc1'
$sampleReactionKet = [Smiles2Img.Rendering.MoleculeRenderer]::TryConvertToKet('O=C(O)c1ccccc1O.CC(=O)OC(=O)C>>CC(=O)Oc1ccccc1C(=O)O')
$sampleSingleKet = [Smiles2Img.Rendering.MoleculeRenderer]::TryConvertToKet($aspirinSmiles)

function Save-ManifestFiles {
    Update-MediaManifest -ManifestPath $manifestPublicPath -Entries $manifest -ReplaceAll
}

function Set-StandardHostWindow([IntPtr]$hwnd, [string]$label) {
    $sz = [LiveCaptureEngine]::SetMainWindowSizeLogical($hwnd, 4, 4, $CaptureLogicalWidth, $CaptureLogicalHeight)
    $dpiScale = [LiveCaptureEngine]::GetWindowDpiScale($hwnd)
    Write-Host ("  [Window] {0} sized to {1}x{2} px ({3}x{4} DIPs @ {5}% DPI)" -f `
        $label, $sz.Width, $sz.Height, $CaptureLogicalWidth, $CaptureLogicalHeight, [int][Math]::Round($dpiScale * 100)) -ForegroundColor DarkCyan
    return $sz
}

function Scale-RefX([IntPtr]$hwnd, [int]$refX) {
    $sz = [LiveCaptureEngine]::GetWindowSize($hwnd)
    if ($sz.Width -le 0) { return $refX }
    return [int][Math]::Round($refX * $sz.Width / 2768.0)
}

function Scale-RefY([IntPtr]$hwnd, [int]$refY) {
    $sz = [LiveCaptureEngine]::GetWindowSize($hwnd)
    if ($sz.Width -le 0) { return $refY }
    return [int][Math]::Round($refY * $sz.Width / 2766.0)
}

function Format-VttTime([double]$sec) {
    $clamped = [Math]::Max([double]0.0, [double]$sec)
    $ts = [TimeSpan]::FromSeconds($clamped)
    return ('{0:D2}:{1:D2}:{2:D2}.{3:D3}' -f $ts.Hours, $ts.Minutes, $ts.Seconds, $ts.Milliseconds)
}

function Select-ExcelCell($excelObj, $sheetObj, [string]$cellAddr, [int]$waitMs = 380) {
    [void](Invoke-ComRetry { $sheetObj.Activate() })
    try { if ($excelObj.ActiveWindow.Zoom -ne 85) { $excelObj.ActiveWindow.Zoom = 85 } } catch {}
    [void](Invoke-ComRetry { $sheetObj.Range($cellAddr).Select() })
    try { [void]$excelObj.Calculate() } catch {}
    Start-Sleep -Milliseconds $waitMs
}

function Write-VttFile([string]$path, [array]$cues, [string]$langField, [double]$maxDur, [string]$fallbackEn, [string]$fallbackKo) {
    $lines = New-Object 'System.Collections.Generic.List[string]'
    $lines.Add('WEBVTT')
    $lines.Add('')

    $norm = New-Object 'System.Collections.Generic.List[hashtable]'
    foreach ($cue in $cues) {
        $text = if ($langField -eq 'ko') { $cue.ko } else { $cue.en }
        if ([string]::IsNullOrWhiteSpace($text)) { continue }
        $norm.Add(@{ tStart = [double]$cue.tStart; tEnd = [double]$cue.tEnd; text = $text })
    }

    if ($norm.Count -gt 0) {
        $sorted = @($norm | Sort-Object { $_.tStart })
        $cursorEnd = 0.0
        for ($i = 0; $i -lt $sorted.Count; $i++) {
            $cItem = $sorted[$i]
            if (-not $cItem -or [string]::IsNullOrWhiteSpace($cItem.text)) { continue }
            $ts = [Math]::Max([double]$cursorEnd, [double]$cItem.tStart)
            if ($ts -ge ($maxDur - 0.15)) {
                $ts = [Math]::Max([double]0.0, [double]($maxDur - 0.5))
                if ($i -gt 0 -and $ts -lt $cursorEnd) { continue }
            }
            $nextStart = if ($i + 1 -lt $sorted.Count) { [Math]::Max([double]($ts + 0.35), [double]$sorted[$i + 1].tStart) } else { $maxDur }
            $te = [Math]::Min([double]$maxDur, [Math]::Min([double]$cItem.tEnd, [double]($nextStart - 0.03)))
            if ($i + 1 -eq $sorted.Count) { $te = [Math]::Min([double]$maxDur, [Math]::Max([double]($ts + 0.5), [double]$cItem.tEnd)) }
            if ($te -le $ts) { $te = [Math]::Min([double]$maxDur, [double]($ts + 0.4)) }
            if ($te -le $ts) { continue }
            $lines.Add("$(Format-VttTime $ts) --> $(Format-VttTime $te)")
            $lines.Add($cItem.text)
            $lines.Add('')
            $cursorEnd = $te + 0.03
        }
    }
    if ($lines.Count -le 2) {
        $fb = if ($langField -eq 'ko') { $fallbackKo } else { $fallbackEn }
        if ([string]::IsNullOrWhiteSpace($fb)) {
            $fb = if ($langField -eq 'ko') { 'func_SMILES2IMG 실시간 실행 화면' } else { 'func_SMILES2IMG Live Workflow' }
        }
        $endSec = [Math]::Max([double]0.8, [double]$maxDur)
        $lines.Add("00:00:00.000 --> $(Format-VttTime $endSec)")
        $lines.Add($fb)
        $lines.Add('')
    }
    [System.IO.File]::WriteAllLines($path, $lines, [System.Text.UTF8Encoding]::new($false))
}

function Start-FeatureClip {
    param(
        [string]$Id,
        [string]$HostApp,
        [IntPtr]$MainHwnd,
        [uint32]$OfficePid,
        [string]$TitleEn,
        [string]$TitleKo,
        [string]$CaptionEn,
        [string]$CaptionKo
    )

    $outDir = Join-Path $mediaRoot $Id
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    $framesDir = Join-Path ([System.IO.Path]::GetTempPath()) ("s2i_cap_" + $Id + "_" + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $framesDir -Force | Out-Null

    $state = [pscustomobject]@{
        Id        = $Id
        HostApp   = $HostApp
        MainHwnd  = $MainHwnd
        OfficePid = $OfficePid
        TitleEn   = $TitleEn
        TitleKo   = $TitleKo
        CaptionEn = $CaptionEn
        CaptionKo = $CaptionKo
        OutDir    = $outDir
        FramesDir = $framesDir
        Fps       = 12
        FrameIdx  = 0
        LastPng   = ''
        CurX      = (Scale-RefX $MainHwnd 1120)
        CurY      = (Scale-RefY $MainHwnd 630)
        Cues      = (New-Object 'System.Collections.Generic.List[hashtable]')
        ShotSaved = $false
        ShotPath  = (Join-Path $framesDir 'shot_raw.png')
    }

    $state | Add-Member -MemberType ScriptMethod -Name Snap -Value {
        param([int]$count = 1, [int]$cx = -1, [int]$cy = -1, [double]$ripple = 0)
        for ($i = 0; $i -lt $count; $i++) {
            $this.FrameIdx++
            $p = Join-Path $this.FramesDir ('f_{0:D4}.png' -f $this.FrameIdx)
            if ($i -eq 0 -or $ripple -gt 0) {
                [LiveCaptureEngine]::CaptureCompositeFrame($this.MainHwnd, $this.OfficePid, $script:runnerPid, $cx, $cy, [float]$ripple, $p)
                $this.LastPng = $p
            } else {
                Copy-Item -LiteralPath $this.LastPng -Destination $p -Force
            }
        }
    }

    $state | Add-Member -MemberType ScriptMethod -Name MoveTo -Value {
        param([int]$tx, [int]$ty, [int]$steps = 6)
        $sx = $this.CurX; $sy = $this.CurY
        for ($i = 1; $i -le $steps; $i++) {
            $t = $i / [double]$steps
            $ease = $t * $t * (3.0 - 2.0 * $t)
            $nx = [int]($sx + ($tx - $sx) * $ease)
            $ny = [int]($sy + ($ty - $sy) * $ease)
            $this.FrameIdx++
            $p = Join-Path $this.FramesDir ('f_{0:D4}.png' -f $this.FrameIdx)
            [LiveCaptureEngine]::CaptureCompositeFrame($this.MainHwnd, $this.OfficePid, $script:runnerPid, $nx, $ny, 0, $p)
            $this.LastPng = $p
        }
        $this.CurX = $tx; $this.CurY = $ty
    }

    $state | Add-Member -MemberType ScriptMethod -Name ClickAt -Value {
        param([int]$tx, [int]$ty, [string]$cueEn = '', [string]$cueKo = '')
        $this.MoveTo($tx, $ty, 6)
        $tStart = $this.FrameIdx / [double]$this.Fps
        foreach ($r in @(0.25, 0.55, 0.85)) {
            $this.FrameIdx++
            $p = Join-Path $this.FramesDir ('f_{0:D4}.png' -f $this.FrameIdx)
            [LiveCaptureEngine]::CaptureCompositeFrame($this.MainHwnd, $this.OfficePid, $script:runnerPid, $tx, $ty, [float]$r, $p)
            $this.LastPng = $p
        }
        if ($cueEn -or $cueKo) {
            $this.Cues.Add(@{ tStart = $tStart; tEnd = ($tStart + 2.2); en = $cueEn; ko = $cueKo })
        }
    }

    $state | Add-Member -MemberType ScriptMethod -Name AddCue -Value {
        param([double]$durSec, [string]$cueEn, [string]$cueKo)
        $tStart = $this.FrameIdx / [double]$this.Fps
        $this.Cues.Add(@{ tStart = $tStart; tEnd = ($tStart + $durSec); en = $cueEn; ko = $cueKo })
    }

    $state | Add-Member -MemberType ScriptMethod -Name CaptureShot -Value {
        param([string[]]$extraCopyPaths = @())
        [LiveCaptureEngine]::CaptureCompositeFrame($this.MainHwnd, $this.OfficePid, $script:runnerPid, -1, -1, 0, $this.ShotPath)
        [LiveCaptureEngine]::VerifyImageDiverse($this.ShotPath, 800, 450)
        $this.ShotSaved = $true
        foreach ($ep in $extraCopyPaths) {
            $dir = Split-Path -Parent $ep
            if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            Copy-Item -LiteralPath $this.ShotPath -Destination $ep -Force
        }
    }

    $state | Add-Member -MemberType ScriptMethod -Name RunWithModal -Value {
        param([string]$titleSub, [int]$holdMs, [scriptblock]$invokeModal, [string]$cueEn = '', [string]$cueKo = '', [string[]]$extraShotCopies = @())
        $tStart = $this.FrameIdx / [double]$this.Fps
        if ($cueEn -or $cueKo) {
            $this.Cues.Add(@{ tStart = $tStart; tEnd = ($tStart + 2.8); en = $cueEn; ko = $cueKo })
        }
        $prevIdx = $this.FrameIdx
        [LiveCaptureEngine]::StartModalSnapLoop($this.MainHwnd, $this.OfficePid, $script:runnerPid, $this.FramesDir, $this.FrameIdx, $titleSub, $holdMs)
        & $invokeModal
        $newIdx = [LiveCaptureEngine]::StopModalSnapLoop()
        $captured = $newIdx - $prevIdx
        $bestIdx = [LiveCaptureEngine]::LastActiveModalShotFrameIndex
        Write-Host "    [Modal] '$titleSub': +$captured frames (best=$bestIdx)" -ForegroundColor DarkCyan
        if ($captured -le 0 -and $extraShotCopies.Count -gt 0) {
            throw "Modal capture '$titleSub' recorded 0 frames; refusing to leave stale extraShotCopies."
        }
        if ($newIdx -gt $this.FrameIdx) {
            $this.FrameIdx = $newIdx
            if ($bestIdx -lt 1) { $bestIdx = [Math]::Max(1, $this.FrameIdx - 4) }
            $midFrame = Join-Path $this.FramesDir ('f_{0:D4}.png' -f $bestIdx)
            if (Test-Path $midFrame) {
                $this.LastPng = $midFrame
                if (-not $this.ShotSaved -or $extraShotCopies.Count -gt 0) {
                    Copy-Item -LiteralPath $midFrame -Destination $this.ShotPath -Force
                    $this.ShotSaved = $true
                    foreach ($ep in $extraShotCopies) {
                        $dir = Split-Path -Parent $ep
                        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
                        Copy-Item -LiteralPath $midFrame -Destination $ep -Force
                    }
                }
            }
        }
    }

    return $state
}

function Complete-FeatureClip {
    param([pscustomobject]$Clip)

    if (-not $Clip.ShotSaved) { $Clip.CaptureShot(@()) }
    [LiveCaptureEngine]::VerifyImageDiverse($Clip.ShotPath, 800, 450)

    if ($Clip.FrameIdx -lt 36) {
        $Clip.Snap((36 - $Clip.FrameIdx), -1, -1, 0)
    }

    $encoded = Invoke-FfmpegEncodeClip -FfmpegPath $ffmpeg -FfprobePath $ffprobe `
        -InputPattern (Join-Path $Clip.FramesDir 'f_%04d.png') `
        -ShotSourcePath $Clip.ShotPath -OutDir $Clip.OutDir -Fps $Clip.Fps -ClipId $Clip.Id

    $dur = if ($encoded.DurationSec -gt 0.1) { $encoded.DurationSec } else { [Math]::Round($Clip.FrameIdx / [double]$Clip.Fps, 2) }
    Write-VttFile -path (Join-Path $Clip.OutDir 'captions.en.vtt') -cues $Clip.Cues -langField 'en' -maxDur $dur -fallbackEn $Clip.CaptionEn -fallbackKo $Clip.CaptionKo
    Write-VttFile -path (Join-Path $Clip.OutDir 'captions.ko.vtt') -cues $Clip.Cues -langField 'ko' -maxDur $dur -fallbackEn $Clip.CaptionEn -fallbackKo $Clip.CaptionKo

    $durRounded = [Math]::Round($dur, 1)
    $manifest[$Clip.Id] = [ordered]@{
        id          = $Clip.Id
        host        = $Clip.HostApp
        titleEn     = $Clip.TitleEn
        titleKo     = $Clip.TitleKo
        shot        = "/media/$($Clip.Id)/shot.webp"
        webm        = "/media/$($Clip.Id)/clip.webm"
        mp4         = "/media/$($Clip.Id)/clip.mp4"
        captionEn   = $Clip.CaptionEn
        captionKo   = $Clip.CaptionKo
        vttEn       = "/media/$($Clip.Id)/captions.en.vtt"
        vttKo       = "/media/$($Clip.Id)/captions.ko.vtt"
        version     = $addinVersion
        capturedAt  = (Get-Date).ToString('yyyy-MM-dd')
        width       = 1920
        height      = 1280
        durationSec = $durRounded
    }
    Save-ManifestFiles

    Write-Host ("  [OK] {0,-34} | WebP 1920x1280 ({1}KB) | MP4 {2}KB | WebM {3}KB | {4}s" -f `
        $Clip.Id, [int]((Get-Item $encoded.ShotPath).Length/1KB), [int]((Get-Item $encoded.Mp4Path).Length/1KB), [int]((Get-Item $encoded.WebmPath).Length/1KB), $durRounded) -ForegroundColor Green

    Remove-Item -LiteralPath $Clip.FramesDir -Recurse -Force -ErrorAction SilentlyContinue
}

function Show-LiveKetcherOverHost {
    param([IntPtr]$OwnerHwnd, [string]$Context, [string]$InitialInput, [bool]$ToggleWhiteBg = $false, [int]$HoldMs = 2000)
    $form = New-Object Smiles2Img.Editors.KetcherForm($Context, $InitialInput)
    try {
        Show-AutoClosingDialog -Dialog $form -OwnerHwnd $OwnerHwnd -TimeoutMs ($HoldMs + 15500)
    } finally { $form.Dispose() }
}

function Convert-DarkBgToTransparent([byte[]]$pngBytes) {
    return ,[LiveCaptureEngine]::ConvertDarkBgToTransparent($pngBytes)
}

$script:cached1CrnPng = $null
function Get-Live1CrnTransparentPng([IntPtr]$OwnerHwnd, [string]$Context) {
    $diskCache = Join-Path ([System.IO.Path]::GetTempPath()) 's2i_cached_1crn_trans.png'
    if ($script:cached1CrnPng -and $script:cached1CrnPng.Length -gt 8000) {
        return ,$script:cached1CrnPng
    }
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        $res = Show-LiveMolstarOverHost -OwnerHwnd $OwnerHwnd -Context $Context -PdbId '1CRN' -HoldMs (3000 + $attempt * 800) -AutoApply $true
        if ($res -and $res.ImageBytes -and $res.ImageBytes.Length -gt 8000) {
            $script:cached1CrnPng = Convert-DarkBgToTransparent $res.ImageBytes
            [System.IO.File]::WriteAllBytes($diskCache, $script:cached1CrnPng)
            return ,$script:cached1CrnPng
        }
        Start-Sleep -Milliseconds 600
    }
    if (Test-Path $diskCache) {
        $diskBytes = [System.IO.File]::ReadAllBytes($diskCache)
        if ($diskBytes.Length -gt 8000) {
            $script:cached1CrnPng = $diskBytes
            return ,$script:cached1CrnPng
        }
    }
    throw 'Failed to capture valid 1CRN transparent PNG from MolstarForm after 3 live attempts.'
}

function Show-LiveMolstarOverHost {
    param([IntPtr]$OwnerHwnd, [string]$Context, [string]$PdbId, [int]$HoldMs = 2200, [bool]$AutoApply = $true)
    $wasOnline = [Smiles2Img.Network.NetworkPolicyManager]::IsOnlineEnabled
    if (-not $wasOnline) { [void][Smiles2Img.Network.NetworkPolicyManager]::SetOnlineLookupEnabled($true) }
    try {
        $form = New-Object Smiles2Img.Editors.MolstarForm($Context, $PdbId, $null)
        try {
            $form.AutoApplyAfterLoadForTest = $AutoApply
            Show-AutoClosingDialog -Dialog $form -OwnerHwnd $OwnerHwnd -TimeoutMs ($HoldMs + 12000)
            $bytes = $form.ResultImageBytes
            if (-not $bytes) { $bytes = $form.ResultUiViewportPngBytes }
            return @{ ImageBytes = $bytes; GlbBytes = $form.ResultGlbBytes }
        } finally { $form.Dispose() }
    } finally {
        if (-not $wasOnline) { [void][Smiles2Img.Network.NetworkPolicyManager]::SetOnlineLookupEnabled($false) }
    }
}

function Show-LiveMoleculeInfoOverHost {
    param([IntPtr]$OwnerHwnd, [string]$SmilesOrKet, [int]$HoldMs = 2000)
    $info = [Smiles2Img.Network.CompoundInfoResolver]::TryGetMoleculeInfo($SmilesOrKet, $true)
    $dlg = New-Object Smiles2Img.UI.MoleculeInfoDialog($info, 'Molecule Info & Chemical Properties')
    try {
        Show-AutoClosingDialog -Dialog $dlg -OwnerHwnd $OwnerHwnd -TimeoutMs ($HoldMs + 1500)
    } finally { $dlg.Dispose() }
}

function Show-LiveAboutOverHost {
    param([IntPtr]$OwnerHwnd, [int]$HoldMs = 2000)
    $dlg = New-Object Smiles2Img.UI.AboutDialog('func_SMILES2IMG')
    try {
        Show-AutoClosingDialog -Dialog $dlg -OwnerHwnd $OwnerHwnd -TimeoutMs ($HoldMs + 3500) -CenterOverOwner
    } finally { $dlg.Dispose() }
}

# Scene modules (dot-sourced to share capture state cleanly)
$scenesDir = Join-Path $PSScriptRoot 'scenes'
. (Join-Path $scenesDir 'ExcelScenes.ps1')
. (Join-Path $scenesDir 'WordScenes.ps1')
. (Join-Path $scenesDir 'PowerPointScenes.ps1')
. (Join-Path $scenesDir 'CommonScenes.ps1')

# =============================================================================
# 5. FINALIZE COMPILATION VIDEOS & HERO LIVE MEDIA
# =============================================================================
if ($Section -eq 'All' -or $Section -eq 'Finalize') {
    Write-Host "`n=== [5/5] Building App Overview Compilation Videos & Live Hero Media ===" -ForegroundColor Cyan

    $heroSrc1 = Join-Path $mediaRoot 'excel-overview\clip.mp4'
    $heroSrc2 = Join-Path $mediaRoot 'excel-reactions-ket\clip.mp4'
    $heroPosterSrc = Join-Path $mediaRoot 'excel-overview\shot.webp'
    $heroPublicWebm = Join-Path $publicDir 'hero-demo.webm'
    $heroPublicPoster = Join-Path $publicDir 'hero-demo-poster.webp'
    $heroPublicWebp = Join-Path $publicDir 'hero-demo.webp'
    $heroConcatTxt = Join-Path ([System.IO.Path]::GetTempPath()) ('hero_' + [Guid]::NewGuid().ToString('N') + '.txt')
    $heroClipLines = @()
    if (Test-Path $heroSrc1) { $heroClipLines += "file '$($heroSrc1.Replace('\','/'))'" }
    if (Test-Path $heroSrc2) { $heroClipLines += "file '$($heroSrc2.Replace('\','/'))'" }
    if ($heroClipLines.Count -gt 0) {
        [System.IO.File]::WriteAllLines($heroConcatTxt, $heroClipLines, [System.Text.UTF8Encoding]::new($false))
        $heroJoined = Join-Path ([System.IO.Path]::GetTempPath()) ('hero_joined_' + [Guid]::NewGuid().ToString('N') + '.mp4')
        try {
            Invoke-FfmpegChecked -FfmpegPath $ffmpeg -Context 'hero concat' -Arguments @('-hide_banner', '-loglevel', 'error', '-y', '-f', 'concat', '-safe', '0', '-i', $heroConcatTxt, '-c', 'copy', $heroJoined)
            Invoke-FfmpegChecked -FfmpegPath $ffmpeg -Context 'hero webm' -Arguments @('-hide_banner', '-loglevel', 'error', '-y', '-i', $heroJoined, '-vf', 'scale=1280:854:flags=lanczos', '-c:v', 'libvpx-vp9', '-b:v', '0', '-crf', '34', '-row-mt', '1', '-an', $heroPublicWebm)
            if (Test-Path $heroPosterSrc) {
                Invoke-FfmpegChecked -FfmpegPath $ffmpeg -Context 'hero poster' -Arguments @('-hide_banner', '-loglevel', 'error', '-y', '-i', $heroPosterSrc, '-vf', 'scale=1280:854:flags=lanczos', '-c:v', 'libwebp', '-quality', '84', $heroPublicPoster)
            } else {
                Invoke-FfmpegChecked -FfmpegPath $ffmpeg -Context 'hero poster fallback' -Arguments @('-hide_banner', '-loglevel', 'error', '-y', '-i', $heroJoined, '-frames:v', '1', '-vf', 'scale=1280:854:flags=lanczos', '-c:v', 'libwebp', '-quality', '84', $heroPublicPoster)
            }
            Invoke-FfmpegChecked -FfmpegPath $ffmpeg -Context 'hero animated webp' -Arguments @('-hide_banner', '-loglevel', 'error', '-y', '-i', $heroJoined, '-vf', 'scale=1280:854:flags=lanczos', '-c:v', 'libwebp_anim', '-lossless', '0', '-compression_level', '6', '-q:v', '80', '-preset', 'default', '-loop', '0', $heroPublicWebp)
        } finally {
            Remove-Item -LiteralPath $heroConcatTxt, $heroJoined -Force -ErrorAction SilentlyContinue
        }
        Write-Host "  [OK] Generated live hero-demo.webm ($([int]((Get-Item $heroPublicWebm).Length/1KB)) KB), hero-demo-poster.webp ($([int]((Get-Item $heroPublicPoster).Length/1KB)) KB), hero-demo.webp ($([int]((Get-Item $heroPublicWebp).Length/1KB)) KB)" -ForegroundColor Green
    }
}

Save-ManifestFiles
Write-Host "`n[ALL LIVE MEDIA CAPTURE COMPLETED SUCCESSFULLY]" -ForegroundColor Green
