Set-StrictMode -Version Latest

function Get-RepoVersion {
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [string]$Fallback = '2.0.0'
    )
    $propsPath = Join-Path $RepoRoot 'office-addin\Directory.Build.props'
    if (Test-Path -LiteralPath $propsPath) {
        try {
            $xml = [xml]([System.IO.File]::ReadAllText($propsPath, [System.Text.UTF8Encoding]::new($false)))
            $ver = [string]$xml.Project.PropertyGroup.Version
            if (-not [string]::IsNullOrWhiteSpace($ver)) { return $ver.Trim() }
        } catch {}
    }
    return $Fallback
}

function Import-SmilesCoreAssembly {
    param(
        [Parameter(Mandatory)][string]$RepoRoot
    )
    $candidates = @(
        (Join-Path $RepoRoot 'office-addin\dist\x64\Word\Smiles2Img.Core.dll'),
        (Join-Path $RepoRoot 'office-addin\Smiles2Img.Core\bin\Release\net48\Smiles2Img.Core.dll')
    )
    $coreDll = $null
    foreach ($c in $candidates) {
        if (Test-Path -LiteralPath $c) { $coreDll = (Resolve-Path -LiteralPath $c).Path; break }
    }
    if (-not $coreDll) {
        throw "Smiles2Img.Core.dll not found in dist\x64\Word or Smiles2Img.Core\bin\Release\net48."
    }
    if (-not ('Smiles2Img.Rendering.NativeIndigo' -as [type])) {
        [System.Reflection.Assembly]::LoadFrom($coreDll) | Out-Null
    }
    [Smiles2Img.Rendering.NativeIndigo]::Initialize((Split-Path -Parent $coreDll))
    return $coreDll
}

function Import-LiveCaptureEngine {
    param(
        [Parameter(Mandatory)][string]$RepoRoot
    )
    if (-not ('LiveCaptureEngine' -as [type])) {
        $enginePath = Join-Path $RepoRoot 'scripts\media\LiveCaptureEngine.cs'
        $engineCs = [System.IO.File]::ReadAllText($enginePath, [System.Text.UTF8Encoding]::new($false))
        Add-Type -TypeDefinition $engineCs -ReferencedAssemblies @(
            'System.Drawing',
            'System.Windows.Forms',
            'UIAutomationClient',
            'UIAutomationTypes',
            'WindowsBase'
        ) -ErrorAction Stop
    }
    [LiveCaptureEngine]::InitDpi()
}

function Invoke-ComRetry {
    param(
        [Parameter(Mandatory)][scriptblock]$Operation,
        [int]$TimeoutSec = 30,
        [int]$RetryDelayMs = 300
    )
    $deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSec)
    while ($true) {
        try {
            return (& $Operation)
        } catch {
            $hex = '{0:X8}' -f $_.Exception.HResult
            if (($hex -notmatch '80010001|8001010A|800AC472' -and
                 $_.Exception.ToString() -notmatch '80010001|8001010A|800AC472|rejected') -or
                [DateTime]::UtcNow -ge $deadline) {
                throw
            }
            Start-Sleep -Milliseconds $RetryDelayMs
        }
    }
}

function Stop-HeadlessOfficeProcesses {
    Get-Process EXCEL, WINWORD, POWERPNT -ErrorAction SilentlyContinue |
        Where-Object { $_.MainWindowTitle -eq '' } |
        Stop-Process -Force -ErrorAction SilentlyContinue
}

function Restore-OfficeComBuild {
    param([object[]]$Registration)

    foreach ($entry in $Registration) {
        if ((Get-ItemPropertyValue -LiteralPath $entry.Path -Name CodeBase) -eq $entry.TestUri) {
            Set-ItemProperty -LiteralPath $entry.Path -Name Assembly -Value $entry.Assembly
            Set-ItemProperty -LiteralPath $entry.Path -Name CodeBase -Value $entry.CodeBase
        }
    }
}

function Use-OfficeComBuild {
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][ValidateSet('Word', 'PowerPoint')][string]$OfficeApp
    )
    $processName = if ($OfficeApp -eq 'Word') { 'WINWORD' } else { 'POWERPNT' }
    if (Get-Process -Name $processName -ErrorAction SilentlyContinue) {
        throw "Close $OfficeApp before testing a different COM add-in build."
    }

    $clsid = if ($OfficeApp -eq 'Word') { '{41A5C1F0-559A-46E0-B9C0-8B35A0F1D910}' } else { '{A755973C-21FB-494A-A3C5-086AFFB7C2AC}' }
    $dll = (Resolve-Path -LiteralPath (Join-Path $RepoRoot "office-addin\dist\x64\$OfficeApp\Smiles2Img.$OfficeApp.dll")).Path
    $testUri = ([uri]$dll).AbsoluteUri
    $assembly = [Reflection.AssemblyName]::GetAssemblyName($dll).FullName
    $registration = @()
    try {
        foreach ($root in 'HKCU:\Software\Classes','HKCU:\Software\Classes\Wow6432Node') {
            $serverPath = "$root\CLSID\$clsid\InprocServer32"
            if (-not (Test-Path -LiteralPath $serverPath)) { continue }
            $keys = @(Get-Item -LiteralPath $serverPath) + @(Get-ChildItem -LiteralPath $serverPath)
            foreach ($key in $keys) {
                $previousUri = $key.GetValue('CodeBase')
                $previousAssembly = $key.GetValue('Assembly')
                if (-not $previousUri -or -not $previousAssembly) { continue }
                $registration += [pscustomobject]@{
                    Path = $key.PSPath
                    CodeBase = $previousUri
                    Assembly = $previousAssembly
                    TestUri = $testUri
                }
                Set-ItemProperty -LiteralPath $key.PSPath -Name CodeBase -Value $testUri
                Set-ItemProperty -LiteralPath $key.PSPath -Name Assembly -Value $assembly
            }
        }
        if ($registration.Count -eq 0) { throw "The $OfficeApp COM add-in has no per-user CodeBase registration." }
        return $registration
    } catch {
        Restore-OfficeComBuild $registration
        throw
    }
}

function Invoke-FfmpegChecked {
    param(
        [Parameter(Mandatory)][string]$FfmpegPath,
        [Parameter(Mandatory)][string[]]$Arguments,
        [string]$Context = 'ffmpeg'
    )
    & $FfmpegPath @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "FFmpeg failed ($Context) with exit code $LASTEXITCODE."
    }
}

function Invoke-FfmpegEncodeClip {
    param(
        [Parameter(Mandatory)][string]$FfmpegPath,
        [Parameter(Mandatory)][string]$FfprobePath,
        [Parameter(Mandatory)][string]$InputPattern,
        [Parameter(Mandatory)][string]$ShotSourcePath,
        [Parameter(Mandatory)][string]$OutDir,
        [int]$Fps = 12,
        [int]$Width = 1920,
        [int]$Height = 1280,
        [int]$Mp4Crf = 23,
        [int]$WebmCrf = 34,
        [int]$WebpQuality = 86,
        [string]$ClipId = 'clip'
    )
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
    $mp4Path  = Join-Path $OutDir 'clip.mp4'
    $webmPath = Join-Path $OutDir 'clip.webm'
    $shotWebp = Join-Path $OutDir 'shot.webp'

    $scaleFilter = "scale=${Width}:${Height}:flags=lanczos,format=yuv420p"
    Invoke-FfmpegChecked -FfmpegPath $FfmpegPath -Context "$ClipId MP4" -Arguments @(
        '-hide_banner', '-loglevel', 'error', '-y', '-framerate', "$Fps", '-i', $InputPattern,
        '-vf', $scaleFilter, '-c:v', 'libx264', '-preset', 'medium', '-crf', "$Mp4Crf", '-movflags', '+faststart', $mp4Path
    )
    Invoke-FfmpegChecked -FfmpegPath $FfmpegPath -Context "$ClipId WebM" -Arguments @(
        '-hide_banner', '-loglevel', 'error', '-y', '-framerate', "$Fps", '-i', $InputPattern,
        '-vf', $scaleFilter, '-c:v', 'libvpx-vp9', '-b:v', '0', '-crf', "$WebmCrf", '-row-mt', '1', $webmPath
    )
    Invoke-FfmpegChecked -FfmpegPath $FfmpegPath -Context "$ClipId WebP" -Arguments @(
        '-hide_banner', '-loglevel', 'error', '-y', '-i', $ShotSourcePath,
        '-vf', "scale=${Width}:${Height}:flags=lanczos", '-c:v', 'libwebp', '-quality', "$WebpQuality", $shotWebp
    )

    $dur = 0.0
    try {
        $rawDur = & $FfprobePath -v error -show_entries format=duration -of default=noprint_wrappers=1:nokey=1 $mp4Path
        if ($LASTEXITCODE -eq 0 -and -not [string]::IsNullOrWhiteSpace($rawDur)) {
            $dur = [Math]::Round([double]$rawDur, 2)
        }
    } catch {}

    return [pscustomobject]@{
        Mp4Path     = $mp4Path
        WebmPath    = $webmPath
        ShotPath    = $shotWebp
        DurationSec = $dur
    }
}

function Update-MediaManifest {
    param(
        [Parameter(Mandatory)][string]$ManifestPath,
        [Parameter(Mandatory)][System.Collections.IDictionary]$Entries,
        [switch]$ReplaceAll
    )
    $merged = [ordered]@{}
    if (-not $ReplaceAll -and (Test-Path -LiteralPath $ManifestPath)) {
        $existingJson = [System.IO.File]::ReadAllText($ManifestPath, [System.Text.UTF8Encoding]::new($false))
        $existingObj = $existingJson | ConvertFrom-Json
        foreach ($prop in $existingObj.PSObject.Properties) {
            $merged[$prop.Name] = $prop.Value
        }
    }
    foreach ($key in $Entries.Keys) {
        $merged[$key] = $Entries[$key]
    }
    $dir = Split-Path -Parent $ManifestPath
    if (-not [string]::IsNullOrEmpty($dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $json = $merged | ConvertTo-Json -Depth 6
    [System.IO.File]::WriteAllText($ManifestPath, $json, [System.Text.UTF8Encoding]::new($false))
}

function Show-AutoClosingDialog {
    param(
        [Parameter(Mandatory)][System.Windows.Forms.Form]$Dialog,
        [IntPtr]$OwnerHwnd = [IntPtr]::Zero,
        [int]$TimeoutMs = 4000,
        [switch]$CenterOverOwner
    )
    $t = New-Object System.Windows.Forms.Timer
    $t.Tag = $Dialog
    $t.Interval = [Math]::Max(300, $TimeoutMs)
    $t.Add_Tick({
        param($sender, $e)
        $sender.Stop()
        try { $sender.Tag.Close() } catch {}
    })
    try {
        if ($CenterOverOwner) {
            $Dialog.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
            $mr = New-Object LiveCaptureEngine+RECT
            if ($OwnerHwnd -ne [IntPtr]::Zero -and [LiveCaptureEngine]::GetWindowRect($OwnerHwnd, [ref]$mr) -and ($mr.R -gt $mr.L)) {
                $cx = [int]($mr.L + (($mr.R - $mr.L) - $Dialog.Width) / 2)
                $cy = [int]($mr.T + (($mr.B - $mr.T) - $Dialog.Height) / 2)
                $Dialog.Location = New-Object System.Drawing.Point([Math]::Max(40, $cx), [Math]::Max(40, $cy))
            } else {
                $Dialog.Location = New-Object System.Drawing.Point(400, 220)
            }
            $Dialog.TopMost = $true
            $Dialog.Tag = $t
            $Dialog.Add_Shown({
                param($sender, $e)
                $sender.Activate()
                $sender.BringToFront()
                if ($sender.Tag) { $sender.Tag.Start() }
            })
            [void]$Dialog.ShowDialog()
        } else {
            $t.Start()
            if ($OwnerHwnd -ne [IntPtr]::Zero) {
                $owner = New-Object Smiles2Img.UI.Win32Window($OwnerHwnd)
                [void]$Dialog.ShowDialog($owner)
            } else {
                [void]$Dialog.ShowDialog()
            }
        }
    } finally {
        try { $t.Stop() } catch {}
        $t.Dispose()
    }
}

function Get-PlaybookMolstarPreview {
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][string]$HostTitle,
        [Parameter(Mandatory)][IntPtr]$OwnerHwnd
    )
    $diskCache = Join-Path ([IO.Path]::GetTempPath()) 's2i_cached_1crn_trans.png'
    $samplePng = Join-Path $RepoRoot 'office-addin\output\samples\e2e_molstar_1crn.png'
    foreach ($candidate in @($diskCache, $samplePng)) {
        if (Test-Path -LiteralPath $candidate) {
            $bytes = [IO.File]::ReadAllBytes($candidate)
            if ($bytes.Length -gt 8000) { return ,$bytes }
        }
    }

    Import-LiveCaptureEngine -RepoRoot $RepoRoot
    $wasOnline = [Smiles2Img.Network.NetworkPolicyManager]::IsOnlineEnabled
    if (-not $wasOnline) { [void][Smiles2Img.Network.NetworkPolicyManager]::SetOnlineLookupEnabled($true) }
    try {
        for ($attempt = 1; $attempt -le 3; $attempt++) {
            $form = New-Object Smiles2Img.Editors.MolstarForm($HostTitle, '1CRN', $null)
            try {
                $form.AutoApplyAfterLoadForTest = $true
                Show-AutoClosingDialog -Dialog $form -OwnerHwnd $OwnerHwnd -TimeoutMs 15000
                $img = $form.ResultImageBytes
                if (-not $img) { $img = $form.ResultUiViewportPngBytes }
            } finally {
                $form.Dispose()
            }
            if ($img -and $img.Length -gt 8000) {
                $transparent = [LiveCaptureEngine]::ConvertSampledBgToTransparent($img)
                [IO.File]::WriteAllBytes($diskCache, $transparent)
                return ,$transparent
            }
            Start-Sleep -Milliseconds 500
        }
        throw 'Could not obtain live 1CRN PNG from MolstarForm.'
    } finally {
        if (-not $wasOnline) { [void][Smiles2Img.Network.NetworkPolicyManager]::SetOnlineLookupEnabled($false) }
    }
}

Export-ModuleMember -Function @(
    'Get-RepoVersion',
    'Import-SmilesCoreAssembly',
    'Import-LiveCaptureEngine',
    'Invoke-ComRetry',
    'Stop-HeadlessOfficeProcesses',
    'Use-OfficeComBuild',
    'Restore-OfficeComBuild',
    'Invoke-FfmpegChecked',
    'Invoke-FfmpegEncodeClip',
    'Update-MediaManifest',
    'Show-AutoClosingDialog',
    'Get-PlaybookMolstarPreview'
)
