<#
.SYNOPSIS
    Packages architecture-specific dist output (x86 & x64) for GitHub Releases.
    Passes -p:NativeBitness=x86 / x64 so each archive embeds only its matching native DLLs (~35-40% smaller).
#>
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$slnPath = Join-Path $repoRoot "office-addin\Smiles2Img.sln"

foreach ($helper in @('install.ps1', 'uninstall.ps1')) {
    $helperPath = Join-Path $repoRoot $helper
    if (Test-Path $helperPath) {
        $bytes = [System.IO.File]::ReadAllBytes($helperPath)
        if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
            [System.IO.File]::WriteAllBytes($helperPath, $bytes[3..($bytes.Length - 1)])
            Write-Host "[!] Stripped UTF-8 BOM from $helper" -ForegroundColor Yellow
        }
    }
}

# Build x86 first and x64 second so local workspace bin/Release/net48 stays ready for x64 test runs afterwards.
foreach ($arch in @('x86', 'x64')) {
    Write-Host "[+] Building solution in Release configuration (NativeBitness=$arch)..." -ForegroundColor Cyan
    dotnet build $slnPath -c Release "-p:NativeBitness=$arch" --no-incremental --nologo -v quiet
    if ($LASTEXITCODE -ne 0) { throw "dotnet build ($arch) failed with exit code $LASTEXITCODE" }

    $distArch = Join-Path $repoRoot "office-addin\dist\$arch"
    if (-not (Test-Path $distArch)) { continue }

    # Remove unused WebView2 WPF assembly if left over from older builds
    foreach ($sub in @('Word', 'PowerPoint')) {
        $staleWpf = Join-Path $distArch "$sub\Microsoft.Web.WebView2.Wpf.dll"
        if (Test-Path $staleWpf) { Remove-Item $staleWpf -Force -ErrorAction SilentlyContinue }
    }

    $tempDir = Join-Path $env:TEMP "func_SMILES2IMG-$arch"
    if (Test-Path $tempDir) { Remove-Item $tempDir -Recurse -Force }
    New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

    $wordDir = Join-Path $distArch "Word"
    $pptDir  = Join-Path $distArch "PowerPoint"
    $excelDir = Join-Path $repoRoot "office-addin\src\Smiles2Img.Excel\bin\Release\net48"
    $xllName = if ($arch -eq 'x64') { "Smiles2Img-AddIn64.xll" } else { "Smiles2Img-AddIn.xll" }
    $dnaName = if ($arch -eq 'x64') { "Smiles2Img-AddIn64.dna" } else { "Smiles2Img-AddIn.dna" }
    $packedXllName = if ($arch -eq 'x64') { "Smiles2Img-AddIn64-packed.xll" } else { "Smiles2Img-AddIn-packed.xll" }

    if (Test-Path $wordDir) { Copy-Item -Path "$wordDir\*.dll" -Destination $tempDir -Force }
    if (Test-Path $pptDir)  { Copy-Item -Path "$pptDir\*.dll" -Destination $tempDir -Force }
    if (Test-Path (Join-Path $excelDir $xllName)) {
        Copy-Item (Join-Path $excelDir $xllName) -Destination $tempDir -Force
        Copy-Item (Join-Path $excelDir $dnaName) -Destination $tempDir -Force
        Get-ChildItem -Path $excelDir -Filter "*.dll" |
            Where-Object { $_.Name -ne 'Microsoft.Web.WebView2.Wpf.dll' } |
            ForEach-Object { Copy-Item $_.FullName -Destination $tempDir -Force }
    }

    foreach ($helper in @('install.ps1', 'uninstall.ps1')) {
        $helperPath = Join-Path $repoRoot $helper
        if (Test-Path $helperPath) { Copy-Item $helperPath -Destination $tempDir -Force }
    }

    $zipPath = Join-Path $distArch "func_SMILES2IMG-$arch.zip"
    if (Test-Path $zipPath) { Remove-Item $zipPath -Force }

    Compress-Archive -Path "$tempDir\*.*" -DestinationPath $zipPath -Force
    Remove-Item $tempDir -Recurse -Force -ErrorAction SilentlyContinue

    $zipMb = [math]::Round((Get-Item $zipPath).Length / 1MB, 2)
    $packedXllPath = Join-Path $distArch $packedXllName
    $xllInfo = if (Test-Path $packedXllPath) { " | $packedXllName ($([math]::Round((Get-Item $packedXllPath).Length / 1MB, 2)) MB)" } else { "" }
    Write-Host "[+] Created $zipPath ($zipMb MB)$xllInfo" -ForegroundColor Green
}
