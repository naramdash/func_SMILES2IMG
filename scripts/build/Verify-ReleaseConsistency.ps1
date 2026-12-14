<#
.SYNOPSIS
    Verifies release version consistency, installer script encoding/AST contracts,
    and prohibited product naming rules across func_SMILES2IMG.
#>
param([string]$Tag)

$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$issues = New-Object 'System.Collections.Generic.List[string]'

# 1. Read canonical version from office-addin/Directory.Build.props
$propsPath = Join-Path $repoRoot 'office-addin\Directory.Build.props'
$propsXml = [xml]([System.IO.File]::ReadAllText($propsPath, [System.Text.UTF8Encoding]::new($false)))
$propsVersion = ([string]$propsXml.Project.PropertyGroup.Version).Trim()
if ([string]::IsNullOrWhiteSpace($propsVersion)) {
    $issues.Add('office-addin/Directory.Build.props is missing <Version>.')
}

# 2. Verify website/package.json version parity
$pkgPath = Join-Path $repoRoot 'website\package.json'
$pkgObj = ([System.IO.File]::ReadAllText($pkgPath, [System.Text.UTF8Encoding]::new($false))) | ConvertFrom-Json
$pkgVersion = ([string]$pkgObj.version).Trim()
if ($pkgVersion -ne $propsVersion) {
    $issues.Add("Version mismatch: Directory.Build.props ($propsVersion) != website/package.json ($pkgVersion).")
}
$assemblyVersion = ([string]$propsXml.Project.PropertyGroup.AssemblyVersion).Trim()
if (-not $Tag -and $env:GITHUB_REF_TYPE -eq 'tag') { $Tag = $env:GITHUB_REF_NAME }
if ($Tag -and $Tag -cne "v$propsVersion") {
    $issues.Add("Release tag '$Tag' must match 'v$propsVersion'.")
}

# 3. Verify install.ps1 and uninstall.ps1 (UTF-8 no-BOM, pure 7-bit ASCII, PowerShell AST)
foreach ($scriptName in @('install.ps1', 'uninstall.ps1')) {
    $fullPath = Join-Path $repoRoot $scriptName
    if (-not (Test-Path -LiteralPath $fullPath)) {
        $issues.Add("Missing root installer script: $scriptName")
        continue
    }
    $bytes = [System.IO.File]::ReadAllBytes($fullPath)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        $issues.Add("$scriptName contains a UTF-8 BOM (EF BB BF), which breaks 'irm ... | iex' in Windows PowerShell 5.1.")
    }
    $lines = [System.IO.File]::ReadAllLines($fullPath, [System.Text.Encoding]::UTF8)
    for ($i = 0; $i -lt $lines.Length; $i++) {
        if ($lines[$i] -match '[^\x00-\x7F]') {
            $issues.Add("$scriptName contains non-ASCII character(s) at line $($i + 1). Use `$([char]0xXXXX) instead.")
            break
        }
    }
    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($fullPath, [ref]$tokens, [ref]$errors)
    if ($errors.Count -gt 0) {
        $issues.Add("$scriptName has PowerShell syntax error(s): $($errors[0].Message)")
    }
    if ($scriptName -eq 'install.ps1') {
        $fallback = $ast.FindAll({
            param($n)
            $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and
                $n.Left -is [System.Management.Automation.Language.VariableExpressionAst] -and
                $n.Left.VariablePath.UserPath -eq 'installedVersion'
        }, $true) | ForEach-Object { $_.Right.Extent.Text }
        $expected = '"v' + $propsVersion + '"'
        if (($fallback -join '') -notmatch [regex]::Escape($expected)) {
            $issues.Add("install.ps1 installed-version fallback must be v$propsVersion.")
        }
        foreach ($assembly in 'Smiles2Img.Word', 'Smiles2Img.PowerPoint') {
            $expectedAssembly = "$assembly, Version=$assemblyVersion, Culture=neutral"
            if ((($lines -join "`n").IndexOf($expectedAssembly, [StringComparison]::Ordinal)) -lt 0) {
                $issues.Add("install.ps1 fallback assembly version for $assembly must be $assemblyVersion.")
            }
        }
    }
}

# 4. Verify prohibited brand names do not appear in install.ps1 / uninstall.ps1 / README.md / THIRD_PARTY_NOTICES.md
$prohibitedTerms = @(
    'SMILES for Office',
    'SMILES for Microsoft Office Suite',
    'SMILES Office Suite',
    'SMILES for Excel',
    'SMILES for Word',
    'SMILES for PowerPoint',
    'About SMILES'
)
foreach ($relFile in @('install.ps1', 'uninstall.ps1', 'README.md', 'office-addin\THIRD_PARTY_NOTICES.md')) {
    $p = Join-Path $repoRoot $relFile
    if (-not (Test-Path -LiteralPath $p)) { continue }
    $content = [System.IO.File]::ReadAllText($p, [System.Text.Encoding]::UTF8)
    foreach ($term in $prohibitedTerms) {
        if ($content.IndexOf($term, [System.StringComparison]::Ordinal) -ge 0) {
            $issues.Add("$relFile contains prohibited brand term '$term' (AGENTS.md §0).")
        }
    }
}

# 5. Verify official Playbooks exist at repo root examples/
foreach ($pb in @(
    'examples\func_SMILES2IMG_Excel_Playbook.xlsx',
    'examples\func_SMILES2IMG_Word_Playbook.docx',
    'examples\func_SMILES2IMG_PowerPoint_Playbook.pptx'
)) {
    if (-not (Test-Path -LiteralPath (Join-Path $repoRoot $pb))) {
        $issues.Add("Missing required official Playbook: $pb")
    }
}

if ($issues.Count -gt 0) {
    Write-Error ("Release consistency verification failed ($($issues.Count) issue(s)):`n  - " + ($issues -join "`n  - "))
    exit 1
}

Write-Host "[PASS] Release consistency verified (Version=v$propsVersion, Installers=ASCII/NoBOM/AST OK, Naming=Clean, Playbooks=3/3)" -ForegroundColor Green
