<#
.SYNOPSIS
    Generates a slow, beginner-friendly 5-step mouse walkthrough video and screenshot
    for installing func_SMILES2IMG via PowerShell (common-install-walkthrough).
#>
param(
    [switch]$SaveDebugFrames,
    [string]$PublicOutputDirectory = (Join-Path $PSScriptRoot '..\..\website\public')
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
Import-Module (Join-Path $repoRoot 'scripts\common\OfficeAutomation.psm1') -Force

$docsDir = Join-Path $repoRoot 'website'
$distDocsDir = Join-Path $docsDir '.vitepress\dist'
$mediaRoot = Join-Path ([IO.Path]::GetFullPath($PublicOutputDirectory)) 'media'
$outDir = Join-Path $mediaRoot 'common-install-walkthrough'
$manifestPublicPath = Join-Path $mediaRoot 'manifest.json'

if (-not (Test-Path (Join-Path $distDocsDir 'guide\install.html'))) {
    throw "Built install page not found at $distDocsDir\guide\install.html. Run 'npm.cmd --prefix website run build' first."
}

New-Item -ItemType Directory -Path $outDir -Force | Out-Null

$env:Path = [Environment]::GetEnvironmentVariable('Path', 'Machine') + ';' + [Environment]::GetEnvironmentVariable('Path', 'User') + ';' + $env:Path
$ffmpeg = (Get-Command ffmpeg -ErrorAction Stop).Source
$ffprobe = (Get-Command ffprobe -ErrorAction Stop).Source
$nodeExe = (Get-Command node -ErrorAction Stop).Source
$edgeExe = @(
    'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',
    'C:\Program Files\Microsoft\Edge\Application\msedge.exe'
) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if (-not $edgeExe) { throw 'Microsoft Edge executable not found.' }

$addinVersion = Get-RepoVersion -RepoRoot $repoRoot

# 1. Serve website/.vitepress/dist locally and capture real /guide/install page
$workTemp = Join-Path ([System.IO.Path]::GetTempPath()) ('s2i_install_vid_' + [Guid]::NewGuid().ToString('N'))
$framesDir = Join-Path $workTemp 'frames'
New-Item -ItemType Directory -Path $framesDir -Force | Out-Null

$browserShotPath = Join-Path $workTemp 'edge_install_1230x820.png'
$edgeProfile = Join-Path $workTemp 'edge-profile'
$serverJsPath = Join-Path $workTemp 'serve.js'
$portFilePath = Join-Path $workTemp 'port.txt'

$serverJs = @'
const http = require('http');
const fs = require('fs');
const path = require('path');

const distRoot = path.resolve(process.argv[2]);
const portOutFile = process.argv[3];
const mimeTypes = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.webp': 'image/webp',
  '.jpg': 'image/jpeg',
  '.json': 'application/json; charset=utf-8',
  '.woff2': 'font/woff2',
  '.woff': 'font/woff',
  '.vtt': 'text/vtt; charset=utf-8'
};

const server = http.createServer((req, res) => {
  const urlPath = (req.url || '/').split('?')[0].split('#')[0];
  let rel = urlPath.startsWith('/func_SMILES2IMG/') ? urlPath.slice('/func_SMILES2IMG/'.length) : urlPath.replace(/^\/+/, '');
  if (!rel || rel.endsWith('/')) rel += 'index.html';
  let filePath = path.resolve(distRoot, rel);
  const relative = path.relative(distRoot, filePath);
  if (relative === '..' || relative.startsWith('..' + path.sep) || path.isAbsolute(relative)) {
    res.writeHead(403); res.end(); return;
  }
  if (!fs.existsSync(filePath) && fs.existsSync(filePath + '.html')) filePath += '.html';
  if (!fs.existsSync(filePath) || fs.statSync(filePath).isDirectory()) {
    const idx = path.join(filePath, 'index.html');
    if (fs.existsSync(idx)) filePath = idx;
    else { res.writeHead(404); res.end('Not found'); return; }
  }
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.html' && filePath.replace(/\\/g, '/').endsWith('/guide/install.html')) {
    let html = fs.readFileSync(filePath, 'utf8');
    html = html.replace('</head>', '<style>.s2i-figure{display:none!important;}</style></head>');
    res.writeHead(200, { 'Content-Type': mimeTypes[ext] });
    res.end(html, 'utf8');
    return;
  }
  res.writeHead(200, { 'Content-Type': mimeTypes[ext] || 'application/octet-stream' });
  fs.createReadStream(filePath).pipe(res);
});

server.listen(0, '127.0.0.1', () => {
  const addr = server.address();
  fs.writeFileSync(portOutFile, String(addr.port), 'utf8');
});
'@

[System.IO.File]::WriteAllText($serverJsPath, $serverJs, [System.Text.UTF8Encoding]::new($false))

$serverProc = $null
try {
    $serverProc = Start-Process -FilePath $nodeExe -ArgumentList @("`"$serverJsPath`"", "`"$distDocsDir`"", "`"$portFilePath`"") -PassThru -WindowStyle Hidden
    $deadline = [DateTime]::UtcNow.AddSeconds(10)
    while (-not (Test-Path -LiteralPath $portFilePath) -and [DateTime]::UtcNow -lt $deadline) {
        Start-Sleep -Milliseconds 100
    }
    if (-not (Test-Path -LiteralPath $portFilePath)) {
        throw 'Timed out waiting for ephemeral VitePress HTTP server.'
    }
    $port = ([System.IO.File]::ReadAllText($portFilePath, [System.Text.UTF8Encoding]::new($false))).Trim()
    $targetUrl = "http://127.0.0.1:$port/func_SMILES2IMG/guide/install.html"
    Write-Host "[+] Capturing real Edge screenshot of $targetUrl (1230x820)..." -ForegroundColor Cyan

    $edgeArgs = "--headless=new --disable-gpu --hide-scrollbars --lang=en-US --window-size=1230,820 --force-device-scale-factor=1 --user-data-dir=`"$edgeProfile`" --virtual-time-budget=3000 --screenshot=`"$browserShotPath`" `"$targetUrl`""
    $edgeProc = Start-Process -FilePath $edgeExe -ArgumentList $edgeArgs -PassThru -Wait -WindowStyle Hidden
    if ($edgeProc.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $browserShotPath)) {
        throw "Edge screenshot capture failed (ExitCode=$($edgeProc.ExitCode))."
    }
} finally {
    if ($serverProc -and -not $serverProc.HasExited) {
        try { Stop-Process -Id $serverProc.Id -Force -ErrorAction SilentlyContinue } catch {}
    }
}

# 2. Load extracted C# compositor and render 405 frames
if (-not ('InstallWalkthroughRenderer' -as [type])) {
    $rendererCs = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'InstallWalkthroughRenderer.cs'), [System.Text.UTF8Encoding]::new($false))
    Add-Type -TypeDefinition $rendererCs -ReferencedAssemblies @('System.Drawing') -ErrorAction Stop
}

$copyBtnLocalRect = [InstallWalkthroughRenderer]::LocateTealCopyButton($browserShotPath)
Write-Host "[+] Located teal Copy button at viewport rect: X=$($copyBtnLocalRect.X) Y=$($copyBtnLocalRect.Y) W=$($copyBtnLocalRect.Width) H=$($copyBtnLocalRect.Height)" -ForegroundColor Green

$rawShotPath = Join-Path $workTemp 'shot_raw.png'
$debugDir = if ($SaveDebugFrames) { [System.IO.Path]::GetTempPath() } else { '' }
Write-Host '[+] Rendering 405 slow beginner-friendly frames (1920x1280 @ 15fps = 27.0s)...' -ForegroundColor Cyan
[InstallWalkthroughRenderer]::RenderAllFrames($browserShotPath, $copyBtnLocalRect, $framesDir, $rawShotPath, $addinVersion, $debugDir)

# 3. Encode MP4 + WebM + WebP and write bilingual WebVTT + manifest
$encoded = Invoke-FfmpegEncodeClip -FfmpegPath $ffmpeg -FfprobePath $ffprobe `
    -InputPattern (Join-Path $framesDir 'f_%04d.png') `
    -ShotSourcePath $rawShotPath -OutDir $outDir -Fps 15 -Mp4Crf 22 -WebmCrf 32 -ClipId 'common-install-walkthrough'

$vttEn = @(
    'WEBVTT', '',
    '00:00.000 --> 00:05.200', 'Step 1: Click the teal Copy button on the install command box.', '',
    '00:05.200 --> 00:10.600', 'Step 2: Right-click the Windows Start button on your taskbar.', '',
    '00:10.600 --> 00:15.000', 'Step 3: Click "Terminal" (Win 11) or "Windows PowerShell" (Win 10) - no Admin rights needed.', '',
    '00:15.000 --> 00:19.800', 'Step 4: Right-click inside the PowerShell window to paste automatically.', '',
    '00:19.800 --> 00:27.000', 'Step 5: Press Enter, wait until [SUCCESS] appears, then reopen Office.'
)
$vttKo = @(
    'WEBVTT', '',
    '00:00.000 --> 00:05.200', '1단계: 설치 명령어 상자 오른쪽의 청록색 [복사] 버튼을 클릭합니다.', '',
    '00:05.200 --> 00:10.600', '2단계: 작업표시줄의 Windows 시작 버튼(⊞)을 마우스로 우클릭합니다.', '',
    '00:10.600 --> 00:15.000', '3단계: [터미널(Terminal)] 또는 [Windows PowerShell]을 클릭합니다 (관리자 권한 불필요).', '',
    '00:15.000 --> 00:19.800', '4단계: 열린 PowerShell 창 안쪽을 마우스로 우클릭해 명령어를 자동 붙여넣기합니다.', '',
    '00:19.800 --> 00:27.000', '5단계: Enter를 누르고 [SUCCESS] 메시지가 나오면 Excel/Word/PowerPoint를 다시 엽니다.'
)

[System.IO.File]::WriteAllLines((Join-Path $outDir 'captions.en.vtt'), $vttEn, [System.Text.UTF8Encoding]::new($false))
[System.IO.File]::WriteAllLines((Join-Path $outDir 'captions.ko.vtt'), $vttKo, [System.Text.UTF8Encoding]::new($false))

$dur = [Math]::Round($encoded.DurationSec, 1)
Update-MediaManifest -ManifestPath $manifestPublicPath -Entries @{
    'common-install-walkthrough' = [ordered]@{
        id          = 'common-install-walkthrough'
        host        = 'common'
        titleEn     = 'Mouse-First 5-Step PowerShell Installation Walkthrough'
        titleKo     = '마우스로 따라하는 5단계 PowerShell 설치 가이드'
        shot        = '/media/common-install-walkthrough/shot.webp'
        webm        = '/media/common-install-walkthrough/clip.webm'
        mp4         = '/media/common-install-walkthrough/clip.mp4'
        captionEn   = 'Step-by-step installation video: Copy command -> Right-click Start -> Open Terminal / PowerShell -> Right-click to paste -> Press Enter.'
        captionKo   = '5단계 설치 안내 영상: 복사 버튼 클릭 -> 시작 버튼 우클릭 -> Terminal / PowerShell 열기 -> 창 안쪽 우클릭 붙여넣기 -> Enter 실행.'
        vttEn       = '/media/common-install-walkthrough/captions.en.vtt'
        vttKo       = '/media/common-install-walkthrough/captions.ko.vtt'
        version     = $addinVersion
        capturedAt  = (Get-Date -Format 'yyyy-MM-dd')
        width       = 1920
        height      = 1280
        durationSec = $dur
    }
}

Remove-Item -LiteralPath $workTemp -Recurse -Force -ErrorAction SilentlyContinue

Write-Host ("  [OK] common-install-walkthrough | WebP 1920x1280 ({0} KB) | MP4 {1} KB | WebM {2} KB | {3}s" -f `
    [int]((Get-Item $encoded.ShotPath).Length / 1KB),
    [int]((Get-Item $encoded.Mp4Path).Length / 1KB),
    [int]((Get-Item $encoded.WebmPath).Length / 1KB),
    $dur) -ForegroundColor Green
