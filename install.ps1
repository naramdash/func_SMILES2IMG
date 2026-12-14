<#
.SYNOPSIS
    func_SMILES2IMG Automatic Installer (Excel, Word, PowerPoint)
.DESCRIPTION
    Automatically detects Office bitness (32-bit vs 64-bit),
    installs Excel Add-in (.xll) and Word/PowerPoint COM Add-ins (.dll),
    unblocks all files, and registers them in Office and Windows COM registry (HKCU, no admin required).
#>
[CmdletBinding()]
param(
    [switch]$Force,
    [string]$Version = $(
        if ($v) { $v }
        elseif ($env:SMILES2IMG_VERSION) { $env:SMILES2IMG_VERSION }
        else { 'latest' }
    )
)

try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
} catch {}

$ErrorActionPreference = 'Stop'

Write-Host "=== func_SMILES2IMG Installer (Excel, Word, PowerPoint) ===" -ForegroundColor Cyan

# Version extractor helper
function Get-InstalledFileVersion($filePath) {
    if (-not $filePath -or -not (Test-Path -LiteralPath $filePath)) { return $null }
    try {
        $info = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($filePath)
        $rawVer = if ($info.ProductVersion) { $info.ProductVersion } elseif ($info.FileVersion) { $info.FileVersion } else { $null }
        if ($rawVer -and $rawVer -match '^(\d+\.\d+\.\d+(?:-[A-Za-z0-9.]+)?)') {
            return "v$($matches[1])"
        }
        return $rawVer
    } catch {
        return $null
    }
}

# 1. Check if Office applications are running
$officeProcs = Get-Process -Name EXCEL, WINWORD, POWERPNT -ErrorAction SilentlyContinue
if ($officeProcs) {
    $procNames = ($officeProcs | Select-Object -ExpandProperty ProcessName -Unique) -join ', '
    Write-Warning "The following Office application(s) are currently running: $procNames."
    Write-Warning "Please save your work and close them so add-in registration can complete."
    if (-not $Force) {
        $confirm = Read-Host "Close Office applications now? (y/N)"
        if ($confirm -match '^[yY]') {
            $officeProcs | Stop-Process -Force
            Start-Sleep -Seconds 1
        } else {
            Write-Host "Installation aborted. Please close Office apps and run the installer again." -ForegroundColor Yellow
            return
        }
    } else {
        $officeProcs | Stop-Process -Force
        Start-Sleep -Seconds 1
    }
}

# 2. Detect Office Bitness & Version
$bitness = 'x64'
$officeVersion = '16.0'

$c2r = Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" -ErrorAction SilentlyContinue
if ($c2r -and $c2r.Platform) {
    $bitness = if ($c2r.Platform -eq 'x86') { 'x86' } else { 'x64' }
} else {
    try {
        $excel = New-Object -ComObject Excel.Application
        $bitness = if ($excel.OperatingSystem -match '64-bit') { 'x64' } else { 'x86' }
        if ($excel.Version) { $officeVersion = $excel.Version }
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    } catch {
        $bitness = if ([Environment]::Is64BitOperatingSystem) { 'x64' } else { 'x86' }
    }
}

Write-Host "[+] Detected Office Architecture: $bitness (Office $officeVersion)" -ForegroundColor Green

# 3. Target Directories & Detect Previous Installation
$addInsDir = Join-Path $env:APPDATA 'Microsoft\AddIns'
$suiteDir = Join-Path $addInsDir 'Smiles2Img'

$unpackedXllName = if ($bitness -eq 'x64') { 'Smiles2Img-AddIn64.xll' } else { 'Smiles2Img-AddIn.xll' }
$dnaName         = if ($bitness -eq 'x64') { 'Smiles2Img-AddIn64.dna' } else { 'Smiles2Img-AddIn.dna' }
$packedXllName   = if ($bitness -eq 'x64') { 'Smiles2Img-AddIn64-packed.xll' } else { 'Smiles2Img-AddIn-packed.xll' }

$previousVersion = $null
$isUpgrade = $false

$prevCandidateFiles = @(
    (Join-Path $suiteDir 'Smiles2Img.Core.dll'),
    (Join-Path $suiteDir 'Smiles2Img.dll'),
    (Join-Path $suiteDir $unpackedXllName),
    (Join-Path $addInsDir $packedXllName)
)

foreach ($candidate in $prevCandidateFiles) {
    if (Test-Path -LiteralPath $candidate) {
        $isUpgrade = $true
        $prevVer = Get-InstalledFileVersion $candidate
        if ($prevVer) {
            $previousVersion = $prevVer
            break
        }
    }
}

if (-not $isUpgrade) {
    $excelRegPathCheck = "HKCU:\Software\Microsoft\Office\$officeVersion\Excel\Options"
    if (Test-Path $excelRegPathCheck) {
        $checkProps = Get-ItemProperty $excelRegPathCheck -ErrorAction SilentlyContinue
        if ($checkProps) {
            $hasExcelEntry = $checkProps.PSObject.Properties | Where-Object { $_.Name -match '^OPEN(\d+)?$' -and $_.Value -match 'Smiles2Img' }
            if ($hasExcelEntry) {
                $isUpgrade = $true
            }
        }
    }
}

if (-not (Test-Path $addInsDir)) { New-Item -ItemType Directory -Path $addInsDir -Force | Out-Null }
if (-not (Test-Path $suiteDir))  { New-Item -ItemType Directory -Path $suiteDir -Force | Out-Null }

$tag = if ($Version -eq 'latest' -or [string]::IsNullOrWhiteSpace($Version)) { 'latest' } else { if ($Version -notmatch '^v') { "v$Version" } else { $Version } }
$registeredApps = [System.Collections.Generic.List[string]]::new()

# -------------------------------------------------------------
# 4. Deploy func_SMILES2IMG Files (%APPDATA%\Microsoft\AddIns\Smiles2Img)
# -------------------------------------------------------------
$localZipXll  = if ($PSScriptRoot) { Join-Path $PSScriptRoot $unpackedXllName } else { $null }
$localZipCore = if ($PSScriptRoot) { Join-Path $PSScriptRoot "Smiles2Img.Core.dll" } else { $null }
$localWordDir = if ($PSScriptRoot) { Join-Path $PSScriptRoot "office-addin\dist\$bitness\Word" } else { $null }
$localPptDir  = if ($PSScriptRoot) { Join-Path $PSScriptRoot "office-addin\dist\$bitness\PowerPoint" } else { $null }
$localBinDir  = if ($PSScriptRoot) { Join-Path $PSScriptRoot "office-addin\Smiles2Img.Excel\bin\Release\net48" } else { $null }

if ($tag -eq 'latest' -and $localZipXll -and (Test-Path -LiteralPath $localZipXll) -and $localZipCore -and (Test-Path -LiteralPath $localZipCore)) {
    Write-Host "[+] Installing func_SMILES2IMG files from local offline package..." -ForegroundColor Cyan
    Get-ChildItem -LiteralPath $PSScriptRoot -File | Where-Object { $_.Extension -in @('.dll', '.xll', '.dna', '.ps1') } | ForEach-Object {
        Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $suiteDir $_.Name) -Force
    }
    Get-ChildItem -LiteralPath $suiteDir -File | ForEach-Object {
        try { Unblock-File -LiteralPath $_.FullName -ErrorAction SilentlyContinue } catch {}
    }
} elseif ($tag -eq 'latest' -and $localWordDir -and (Test-Path $localWordDir) -and $localPptDir -and (Test-Path $localPptDir) -and $localBinDir -and (Test-Path $localBinDir)) {
    Write-Host "[+] Installing func_SMILES2IMG files from local build..." -ForegroundColor Cyan
    Copy-Item -Path "$localWordDir\*.dll" -Destination $suiteDir -Force
    Copy-Item -Path "$localPptDir\*.dll" -Destination $suiteDir -Force
    Get-ChildItem -Path $localBinDir -Filter "*.dll" |
        Where-Object { $_.Name -ne 'Microsoft.Web.WebView2.Wpf.dll' } |
        ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $suiteDir -Force }
    Copy-Item -LiteralPath (Join-Path $localBinDir $unpackedXllName) -Destination (Join-Path $suiteDir $unpackedXllName) -Force
    Copy-Item -LiteralPath (Join-Path $localBinDir $dnaName) -Destination (Join-Path $suiteDir $dnaName) -Force
} else {
    # Remote download zip package
    $zipName = "func_SMILES2IMG-$bitness.zip"
    $zipUrl = if ($tag -eq 'latest') {
        "https://github.com/naramdash/func_SMILES2IMG/releases/latest/download/$zipName"
    } else {
        "https://github.com/naramdash/func_SMILES2IMG/releases/download/$tag/$zipName"
    }
    $tempZip = Join-Path $env:TEMP $zipName
    try {
        Write-Host "[+] Downloading func_SMILES2IMG package ($tag): $zipUrl" -ForegroundColor Cyan
        Invoke-WebRequest -Uri $zipUrl -OutFile $tempZip -UseBasicParsing
        Expand-Archive -LiteralPath $tempZip -DestinationPath $suiteDir -Force
    } catch {
        Write-Warning "func_SMILES2IMG zip package not found on release ($($_.Exception.Message))."
        Write-Warning "Falling back to standalone packed Excel Add-in..."
    } finally {
        if (Test-Path $tempZip) { Remove-Item $tempZip -Force -ErrorAction SilentlyContinue }
    }
}

# -------------------------------------------------------------
# 5. Register Excel Add-in (.xll)
# -------------------------------------------------------------
$targetXllPath = Join-Path $suiteDir $unpackedXllName
if (-not (Test-Path -LiteralPath $targetXllPath)) {
    # Fallback to packed XLL
    $targetXllPath = Join-Path $addInsDir $packedXllName
    $localPacked = if ($PSScriptRoot -and $tag -eq 'latest') { Join-Path $PSScriptRoot "office-addin\dist\$bitness\$packedXllName" } else { $null }
    if ($localPacked -and (Test-Path -LiteralPath $localPacked)) {
        Copy-Item -LiteralPath $localPacked -Destination $targetXllPath -Force
    } else {
        $downloadUrl = if ($tag -eq 'latest') {
            "https://github.com/naramdash/func_SMILES2IMG/releases/latest/download/$packedXllName"
        } else {
            "https://github.com/naramdash/func_SMILES2IMG/releases/download/$tag/$packedXllName"
        }
        Invoke-WebRequest -Uri $downloadUrl -OutFile $targetXllPath -UseBasicParsing
    }
    # Clean up legacy slow packed/unpacked XLLs from AddIns root directory if present
    Get-ChildItem -Path $addInsDir -Filter 'Smiles2Img*.xll' -File -ErrorAction SilentlyContinue | Where-Object { $_.FullName -ne $targetXllPath } | Remove-Item -Force -ErrorAction SilentlyContinue
}

Unblock-File -LiteralPath $targetXllPath

# Register in Excel Options
$excelRegPath = "HKCU:\Software\Microsoft\Office\$officeVersion\Excel\Options"
if (-not (Test-Path $excelRegPath)) { New-Item -Path $excelRegPath -Force | Out-Null }

$props = Get-ItemProperty $excelRegPath -ErrorAction SilentlyContinue
$openKeyToUse = $null
if ($props) {
    $openProps = $props.PSObject.Properties | Where-Object { $_.Name -match '^OPEN(\d+)?$' }
    foreach ($p in $openProps) {
        if ($p.Value -match 'Smiles2Img') {
            $openKeyToUse = $p.Name
            break
        }
    }
}
if (-not $openKeyToUse) {
    if (-not $props -or -not $props.OPEN) {
        $openKeyToUse = 'OPEN'
    } else {
        $idx = 1
        while ($props.("OPEN$idx")) { $idx++ }
        $openKeyToUse = "OPEN$idx"
    }
}
$regValue = "/R `"$targetXllPath`""
Set-ItemProperty -Path $excelRegPath -Name $openKeyToUse -Value $regValue
Write-Host "[+] Excel Add-in registered ($openKeyToUse): $regValue" -ForegroundColor Green
$registeredApps.Add("Excel")

# -------------------------------------------------------------
# 6. Register Word & PowerPoint COM Add-ins (.dll)
# -------------------------------------------------------------

# Unblock all DLLs in suite directory
Get-ChildItem -Path $suiteDir -Filter "*.dll" | ForEach-Object {
    Unblock-File -LiteralPath $_.FullName
}

# Helper to register COM AddIn in HKCU (Zero Admin Required)
function Register-OfficeComAddIn {
    param(
        [string]$ProgId,
        [string]$Clsid,
        [string]$ClassName,
        [string]$AssemblyString,
        [string]$DllPath,
        [string]$OfficeApp,
        [string]$FriendlyName,
        [string]$Description
    )

    if (-not (Test-Path -LiteralPath $DllPath)) {
        Write-Warning "File not found: $DllPath. Skipping $OfficeApp add-in registration."
        return
    }

    $codeBaseUri = ([uri]$DllPath).AbsoluteUri
    $roots = @("HKCU:\Software\Classes", "HKCU:\Software\Classes\Wow6432Node")

    foreach ($root in $roots) {
        # ProgID
        $pKey = "$root\$ProgId"
        New-Item -Path $pKey -Force | Out-Null
        Set-ItemProperty -Path $pKey -Name "(Default)" -Value $ClassName
        New-Item -Path "$pKey\CLSID" -Force | Out-Null
        Set-ItemProperty -Path "$pKey\CLSID" -Name "(Default)" -Value $Clsid

        # CLSID
        $cKey = "$root\CLSID\$Clsid"
        New-Item -Path $cKey -Force | Out-Null
        Set-ItemProperty -Path $cKey -Name "(Default)" -Value $ClassName

        # InprocServer32
        $sKey = "$cKey\InprocServer32"
        New-Item -Path $sKey -Force | Out-Null
        Set-ItemProperty -Path $sKey -Name "(Default)" -Value "mscoree.dll"
        Set-ItemProperty -Path $sKey -Name "ThreadingModel" -Value "Both"
        Set-ItemProperty -Path $sKey -Name "Class" -Value $ClassName
        Set-ItemProperty -Path $sKey -Name "Assembly" -Value $AssemblyString
        Set-ItemProperty -Path $sKey -Name "RuntimeVersion" -Value "v4.0.30319"
        Set-ItemProperty -Path $sKey -Name "CodeBase" -Value $codeBaseUri

        # ProgId subkey under CLSID
        New-Item -Path "$cKey\ProgId" -Force | Out-Null
        Set-ItemProperty -Path "$cKey\ProgId" -Name "(Default)" -Value $ProgId

        # Implemented Categories
        New-Item -Path "$cKey\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}" -Force | Out-Null
    }

    # Office App Addin registration
    $addInKey = "HKCU:\Software\Microsoft\Office\$OfficeApp\Addins\$ProgId"
    New-Item -Path $addInKey -Force | Out-Null
    Set-ItemProperty -Path $addInKey -Name "FriendlyName" -Value $FriendlyName
    Set-ItemProperty -Path $addInKey -Name "Description" -Value $Description
    Set-ItemProperty -Path $addInKey -Name "LoadBehavior" -Value 3 -Type DWord
    Set-ItemProperty -Path $addInKey -Name "CommandLineSafe" -Value 0 -Type DWord

    Write-Host "[+] $OfficeApp COM Add-in registered: $FriendlyName" -ForegroundColor Green
    $registeredApps.Add($OfficeApp)
}

# Register Word COM Add-in
$wordDllPath = Join-Path $suiteDir 'Smiles2Img.Word.dll'
if (Test-Path $wordDllPath) {
    $wordAssembly = try { [System.Reflection.AssemblyName]::GetAssemblyName($wordDllPath).FullName } catch { "Smiles2Img.Word, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null" }
    Register-OfficeComAddIn `
        -ProgId "Smiles2Img.Word.AddIn" `
        -Clsid "{41A5C1F0-559A-46E0-B9C0-8B35A0F1D910}" `
        -ClassName "Smiles2Img.Word.WordAddIn" `
        -AssemblyString $wordAssembly `
        -DllPath $wordDllPath `
        -OfficeApp "Word" `
        -FriendlyName "func_SMILES2IMG" `
        -Description "Chemical structure renderer, Ketcher 2D editor, Mol* 3D viewer, and molecular property tools for Word."
}

# Register PowerPoint COM Add-in
$pptDllPath = Join-Path $suiteDir 'Smiles2Img.PowerPoint.dll'
if (Test-Path $pptDllPath) {
    $pptAssembly = try { [System.Reflection.AssemblyName]::GetAssemblyName($pptDllPath).FullName } catch { "Smiles2Img.PowerPoint, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null" }
    Register-OfficeComAddIn `
        -ProgId "Smiles2Img.PowerPoint.AddIn" `
        -Clsid "{A755973C-21FB-494A-A3C5-086AFFB7C2AC}" `
        -ClassName "Smiles2Img.PowerPoint.PowerPointAddIn" `
        -AssemblyString $pptAssembly `
        -DllPath $pptDllPath `
        -OfficeApp "PowerPoint" `
        -FriendlyName "func_SMILES2IMG" `
        -Description "Chemical structure renderer, Ketcher 2D editor, Mol* 3D viewer, and slide styling tools for PowerPoint."
}

# Register Windows Toast Notification AUMID
try {
    $aumidKey = "HKCU:\Software\Classes\AppUserModelId\func_SMILES2IMG"
    New-Item -Path $aumidKey -Force | Out-Null
    Set-ItemProperty -Path $aumidKey -Name "DisplayName" -Value "func_SMILES2IMG"
} catch { }

# Detect installed version
$installedCandidateFiles = @(
    (Join-Path $suiteDir 'Smiles2Img.Core.dll'),
    (Join-Path $suiteDir 'Smiles2Img.dll'),
    (Join-Path $suiteDir $unpackedXllName),
    (Join-Path $addInsDir $packedXllName)
)
$installedVersion = $null
foreach ($candidate in $installedCandidateFiles) {
    if (Test-Path -LiteralPath $candidate) {
        $instVer = Get-InstalledFileVersion $candidate
        if ($instVer) {
            $installedVersion = $instVer
            break
        }
    }
}
if (-not $installedVersion) {
    $installedVersion = if ($tag -ne 'latest') { $tag } else { "v2.0.0-preview.4" }
}

# -------------------------------------------------------------
# 7. Installation Summary Output
# -------------------------------------------------------------
$modeLabel = if ($isUpgrade) { "$([char]0xC5C5)$([char]0xADF8)$([char]0xB808)$([char]0xC774)$([char]0xB4DC) (Upgrade)" } else { "$([char]0xC2E0)$([char]0xADDC) $([char]0xC124)$([char]0xCE58) (Clean Install)" }
$prevVerLabel = if ($previousVersion) { $previousVersion } elseif ($isUpgrade) { "$([char]0xAE30)$([char]0xC874) $([char]0xC124)$([char]0xCE58)$([char]0xB428) ($([char]0xBC84)$([char]0xC804) $([char]0xC815)$([char]0xBCF4) $([char]0xC5C6)$([char]0xC74C))" } else { "$([char]0xC5C6)$([char]0xC74C) ($([char]0xC2E0)$([char]0xADDC) $([char]0xC124)$([char]0xCE58))" }
$currVerLabel = if ($installedVersion) { $installedVersion } else { "$([char]0xCD5C)$([char]0xC2E0) $([char]0xBC84)$([char]0xC804)" }
$registeredAppsText = if ($registeredApps.Count -gt 0) { ($registeredApps -join ', ') } else { "$([char]0xC5C6)$([char]0xC74C)" }

Write-Host ""
Write-Host "======================================================================" -ForegroundColor Cyan
Write-Host " [SUMMARY] func_SMILES2IMG $([char]0xC124)$([char]0xCE58) $([char]0xC694)$([char]0xC57D)" -ForegroundColor Cyan
Write-Host "----------------------------------------------------------------------" -ForegroundColor Cyan
Write-Host "  * $([char]0xC124)$([char]0xCE58) $([char]0xAD6C)$([char]0xBD84) (Mode):          $modeLabel" -ForegroundColor White
Write-Host "  * $([char]0xC774)$([char]0xC804) $([char]0xC124)$([char]0xCE58) $([char]0xBC84)$([char]0xC804) (Previous):  $prevVerLabel" -ForegroundColor $(if ($isUpgrade) { "Yellow" } else { "Gray" })
Write-Host "  * $([char]0xD604)$([char]0xC7AC) $([char]0xC124)$([char]0xCE58) $([char]0xBC84)$([char]0xC804) (Current):   $currVerLabel" -ForegroundColor Green
Write-Host "  * Office $([char]0xC544)$([char]0xD0A4)$([char]0xD14D)$([char]0xCC98) (Arch):    $bitness (Office $officeVersion)" -ForegroundColor White
Write-Host "  * $([char]0xB4F1)$([char]0xB85D)$([char]0xB41C) Office $([char]0xD504)$([char]0xB85C)$([char]0xADF8)$([char]0xB7A8):    $registeredAppsText" -ForegroundColor White
Write-Host "  * $([char]0xC124)$([char]0xCE58) $([char]0xB514)$([char]0xB809)$([char]0xD130)$([char]0xB9AC):              $suiteDir" -ForegroundColor Gray
Write-Host "======================================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "[SUCCESS] func_SMILES2IMG $([char]0xC124)$([char]0xC815)$([char]0xC774) $([char]0xC644)$([char]0xB8CC)$([char]0xB418)$([char]0xC5C8)$([char]0xC2B5)$([char]0xB2C8)$([char]0xB2E4)!" -ForegroundColor Cyan
Write-Host "  * Excel:      Type =SMILES2IMG(""CCO"") in any cell" -ForegroundColor White
Write-Host "  * Word:       Click 'Insert Structure' in the [SMILES] ribbon tab" -ForegroundColor White
Write-Host "  * PowerPoint: Click 'Insert Structure' in the [SMILES] ribbon tab" -ForegroundColor White
Write-Host "  * All apps:   Double-click any molecule image to edit in Ketcher!" -ForegroundColor Yellow

# -------------------------------------------------------------
# 8. Check Windows 11 Smart App Control (SAC)
# -------------------------------------------------------------
$sacPolicy = Get-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\CI\Policy" -ErrorAction SilentlyContinue
if ($sacPolicy -and $sacPolicy.VerifiedAndReputablePolicyState -eq 1) {
    Write-Host "`n----------------------------------------------------------------------" -ForegroundColor Yellow
    Write-Host "[!] Notice: Windows 11 Smart App Control (SAC) is enabled on this system." -ForegroundColor Yellow
    Write-Host "    If Excel shows '#NAME?' or 'file format and extension do not match' warnings:" -ForegroundColor Gray
    Write-Host "    1. Open Windows Security > App & browser control > Smart App Control settings" -ForegroundColor Gray
    Write-Host "    2. Set it to 'Off' (Real-time Microsoft Defender Antivirus remains 100% active)" -ForegroundColor Gray
    Write-Host "    3. Restart Office to use func_SMILES2IMG normally." -ForegroundColor Gray
    Write-Host "----------------------------------------------------------------------" -ForegroundColor Yellow
}
