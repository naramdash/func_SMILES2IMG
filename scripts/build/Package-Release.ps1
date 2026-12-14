<#
.SYNOPSIS
    Packages architecture-specific dist output (x86 & x64) for GitHub Releases.
    Passes -p:NativeBitness=x86 / x64 so each archive embeds only its matching native DLLs (~35-40% smaller).
#>
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$slnPath = Join-Path $repoRoot "office-addin\Smiles2Img.sln"

& (Join-Path $PSScriptRoot 'Verify-ReleaseConsistency.ps1')

# Build x86 first and x64 second so local workspace bin/Release/net48 stays ready for x64 test runs afterwards.
foreach ($arch in @('x86', 'x64')) {
    Write-Host "[+] Building solution in Release configuration (NativeBitness=$arch)..." -ForegroundColor Cyan
    dotnet build $slnPath -c Release "-p:NativeBitness=$arch" --no-incremental --nologo -v quiet
    if ($LASTEXITCODE -ne 0) { throw "dotnet build ($arch) failed with exit code $LASTEXITCODE" }

    $distArch = Join-Path $repoRoot "office-addin\dist\$arch"
    $wordDir = Join-Path $distArch "Word"
    $pptDir  = Join-Path $distArch "PowerPoint"
    $excelDir = Join-Path $repoRoot "office-addin\Smiles2Img.Excel\bin\Release\net48"
    $xllName = if ($arch -eq 'x64') { "Smiles2Img-AddIn64.xll" } else { "Smiles2Img-AddIn.xll" }
    $dnaName = if ($arch -eq 'x64') { "Smiles2Img-AddIn64.dna" } else { "Smiles2Img-AddIn.dna" }
    $packedXllName = if ($arch -eq 'x64') { "Smiles2Img-AddIn64-packed.xll" } else { "Smiles2Img-AddIn-packed.xll" }

    $requiredFiles = @(
        (Join-Path $wordDir 'Smiles2Img.Word.dll'),
        (Join-Path $pptDir 'Smiles2Img.PowerPoint.dll'),
        (Join-Path $excelDir 'Smiles2Img.dll'),
        (Join-Path $excelDir $xllName),
        (Join-Path $excelDir $dnaName)
    )
    foreach ($path in $requiredFiles) {
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "Missing $arch release file: $path" }
    }

    $zipPath = Join-Path $distArch "func_SMILES2IMG-$arch.zip"
    $stage = Join-Path (Resolve-Path -LiteralPath $distArch).Path ('.package-' + [Guid]::NewGuid().ToString('N'))
    $filesDir = Join-Path $stage 'files'
    $stagedZip = Join-Path $stage 'release.zip'
    try {
        New-Item -ItemType Directory -Path $filesDir -Force | Out-Null
        foreach ($source in @($wordDir, $pptDir, $excelDir)) {
            Get-ChildItem -LiteralPath $source -Filter '*.dll' -File |
                Where-Object { $_.Name -ne 'Microsoft.Web.WebView2.Wpf.dll' } |
                Copy-Item -Destination $filesDir -Force
        }
        Copy-Item -LiteralPath @((Join-Path $excelDir $xllName), (Join-Path $excelDir $dnaName),
            (Join-Path $repoRoot 'install.ps1'), (Join-Path $repoRoot 'uninstall.ps1')) -Destination $filesDir
        Compress-Archive -Path "$filesDir\*" -DestinationPath $stagedZip
        if (Test-Path -LiteralPath $zipPath) {
            [System.IO.File]::Replace($stagedZip, $zipPath, [NullString]::Value)
        } else {
            [System.IO.File]::Move($stagedZip, $zipPath)
        }
    } finally {
        if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }
    }

    $zipMb = [math]::Round((Get-Item $zipPath).Length / 1MB, 2)
    $packedXllPath = Join-Path $distArch $packedXllName
    $xllInfo = if (Test-Path $packedXllPath) { " | $packedXllName ($([math]::Round((Get-Item $packedXllPath).Length / 1MB, 2)) MB)" } else { "" }
    Write-Host "[+] Created $zipPath ($zipMb MB)$xllInfo" -ForegroundColor Green
}
