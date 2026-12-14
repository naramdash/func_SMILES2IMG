param(
    [ValidateSet("All", "x64", "x86")]
    [string]$Arch = "All",

    [string]$WorkspaceRoot = "",
    [string]$RdkitSourceDir = "",
    [string]$LlvmBinDir = "",
    [string]$BoostRoot = "",
    [string]$BuildRoot = "",
    [string]$VsBuildToolsRoot = "",
    [switch]$Clean,
    [switch]$BridgeOnly
)

$ErrorActionPreference = "Stop"

$repoRoot = if ([string]::IsNullOrWhiteSpace($WorkspaceRoot)) {
    Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
} else {
    (Resolve-Path $WorkspaceRoot).Path
}

$bridgeSource = Join-Path $repoRoot "office-addin\native\rdkit-bridge"
if (-not (Test-Path (Join-Path $bridgeSource "CMakeLists.txt"))) {
    throw "Bridge CMakeLists.txt not found at: $bridgeSource"
}

if ([string]::IsNullOrWhiteSpace($BuildRoot)) {
    $BuildRoot = Join-Path $env:TEMP "func_SMILES2IMG_rdkit_build"
}

function Resolve-RequiredPath([string]$Value, [string]$Name) {
    if ([string]::IsNullOrWhiteSpace($Value) -or -not (Test-Path $Value)) {
        throw "Required path '$Name' not found: '$Value'"
    }
    return (Resolve-Path $Value).Path
}

$rdkitSrc = Resolve-RequiredPath $RdkitSourceDir "RdkitSourceDir"
$llvmBin  = Resolve-RequiredPath $LlvmBinDir "LlvmBinDir"
$boostDir = Resolve-RequiredPath $BoostRoot "BoostRoot"

if ([string]::IsNullOrWhiteSpace($VsBuildToolsRoot)) {
    $vswhere = Join-Path ${env:ProgramFiles(x86)} "Microsoft Visual Studio\Installer\vswhere.exe"
    if (Test-Path $vswhere) {
        $detected = (& $vswhere -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath | Select-Object -First 1)
        if (-not [string]::IsNullOrWhiteSpace($detected)) {
            $VsBuildToolsRoot = $detected.Trim()
        }
    }
    if ([string]::IsNullOrWhiteSpace($VsBuildToolsRoot)) {
        $VsBuildToolsRoot = "C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools"
    }
}
$vsRoot = Resolve-RequiredPath $VsBuildToolsRoot "VsBuildToolsRoot"

$vcvarsall = Join-Path $vsRoot "VC\Auxiliary\Build\vcvarsall.bat"
$cmakeExe  = Join-Path $vsRoot "Common7\IDE\CommonExtensions\Microsoft\CMake\CMake\bin\cmake.exe"
$ninjaExe  = Join-Path $vsRoot "Common7\IDE\CommonExtensions\Microsoft\CMake\Ninja\ninja.exe"
$clangCl   = Join-Path $llvmBin "clang-cl.exe"
$lldLink   = Join-Path $llvmBin "lld-link.exe"
$llvmLib   = Join-Path $llvmBin "llvm-lib.exe"

foreach ($tool in @($vcvarsall, $cmakeExe, $ninjaExe, $clangCl, $lldLink, $llvmLib)) {
    if (-not (Test-Path $tool)) {
        throw "Required build tool not found: $tool"
    }
}

$boostCmakeDir = Join-Path $BuildRoot "cmake\Boost-1.87.0"
New-Item -ItemType Directory -Force -Path $boostCmakeDir | Out-Null
$incForward = $boostDir.Replace('\', '/')
@"
if(NOT TARGET Boost::headers)
  add_library(Boost::headers INTERFACE IMPORTED)
  set_target_properties(Boost::headers PROPERTIES INTERFACE_INCLUDE_DIRECTORIES "$incForward")
endif()
if(NOT TARGET Boost::boost)
  add_library(Boost::boost INTERFACE IMPORTED)
  set_target_properties(Boost::boost PROPERTIES INTERFACE_LINK_LIBRARIES "Boost::headers")
endif()
set(Boost_INCLUDE_DIRS "$incForward")
set(Boost_VERSION "1.87.0")
set(Boost_FOUND TRUE)
"@ | Set-Content -Path (Join-Path $boostCmakeDir "BoostConfig.cmake") -Encoding ASCII

@'
set(PACKAGE_VERSION "1.87.0")
if(PACKAGE_VERSION VERSION_LESS PACKAGE_FIND_VERSION)
  set(PACKAGE_VERSION_COMPATIBLE FALSE)
else()
  set(PACKAGE_VERSION_COMPATIBLE TRUE)
  if(PACKAGE_FIND_VERSION STREQUAL PACKAGE_VERSION)
    set(PACKAGE_VERSION_EXACT TRUE)
  endif()
endif()
'@ | Set-Content -Path (Join-Path $boostCmakeDir "BoostConfigVersion.cmake") -Encoding ASCII

$arches = if ($Arch -eq "All") { @("x64", "x86") } else { @($Arch) }

foreach ($targetArch in $arches) {
    Write-Host "=== Building smiles2img_rdkit.dll ($targetArch) with LLVM clang-cl + lld-link ===" -ForegroundColor Cyan

    $archBuildDir  = Join-Path $BuildRoot "build-$targetArch"
    $rdkitBuildDir = Join-Path $archBuildDir "rdkit"
    $bridgeBuildDir = Join-Path $archBuildDir "bridge"

    if ($Clean -and (Test-Path $archBuildDir)) {
        Remove-Item -Recurse -Force $archBuildDir
    }
    New-Item -ItemType Directory -Force -Path $rdkitBuildDir | Out-Null
    New-Item -ItemType Directory -Force -Path $bridgeBuildDir | Out-Null

    $vcvarsArg = if ($targetArch -eq "x64") { "x64" } else { "amd64_x86" }
    $clangTargetFlag = if ($targetArch -eq "x64") { "-m64" } else { "-m32" }

    $cmakeForward    = $cmakeExe
    $ninjaForward    = $ninjaExe.Replace('\', '/')
    $clangForward    = $clangCl.Replace('\', '/')
    $lldForward      = $lldLink.Replace('\', '/')
    $llvmLibForward  = $llvmLib.Replace('\', '/')
    $rdkitForward    = $rdkitSrc.Replace('\', '/')
    $boostForward    = $boostDir.Replace('\', '/')
    $boostCfgFwd     = $boostCmakeDir.Replace('\', '/')
    $bridgeForward   = $bridgeSource.Replace('\', '/')
    $rdkitBldFwd     = $rdkitBuildDir.Replace('\', '/')
    $bridgeBldFwd    = $bridgeBuildDir.Replace('\', '/')

    $stepA = if (-not $BridgeOnly) {
@"
"$cmakeForward" -G Ninja -S "$rdkitForward" -B "$rdkitBldFwd" ^
  -DCMAKE_POLICY_DEFAULT_CMP0091=NEW ^
  -DCMAKE_MSVC_RUNTIME_LIBRARY=MultiThreaded ^
  -DCMAKE_BUILD_TYPE=Release ^
  -DCMAKE_MAKE_PROGRAM="$ninjaForward" ^
  -DCMAKE_C_COMPILER="$clangForward" ^
  -DCMAKE_CXX_COMPILER="$clangForward" ^
  -DCMAKE_LINKER="$lldForward" ^
  -DCMAKE_AR="$llvmLibForward" ^
  -DCMAKE_C_FLAGS="$clangTargetFlag /DWIN32 /D_WINDOWS" ^
  -DCMAKE_CXX_FLAGS="$clangTargetFlag /DWIN32 /D_WINDOWS /EHsc" ^
  -DCMAKE_C_FLAGS_RELEASE="/O2 /Ob2 /DNDEBUG -Wno-everything" ^
  -DCMAKE_CXX_FLAGS_RELEASE="/O2 /Ob2 /DNDEBUG /URDK_USE_STANDALONE_ZLIB -Wno-everything" ^
  -DBoost_DIR="$boostCfgFwd" ^
  -DRDK_BUILD_PYTHON_WRAPPERS=OFF ^
  -DRDK_BUILD_BOOST_PYTHON_WRAPPERS=OFF ^
  -DRDK_BUILD_NANOBIND_WRAPPERS=OFF ^
  -DRDK_BUILD_SWIG_WRAPPERS=OFF ^
  -DRDK_BUILD_CPP_TESTS=OFF ^
  -DRDK_BUILD_CONTRIB=OFF ^
  -DRDK_BUILD_PGSQL=OFF ^
  -DRDK_BUILD_INCHI_SUPPORT=ON ^
  -DRDK_BUILD_AVALON_SUPPORT=OFF ^
  -DRDK_BUILD_FREESASA_SUPPORT=OFF ^
  -DRDK_BUILD_COORDGEN_SUPPORT=OFF ^
  -DRDK_BUILD_MAEPARSER_SUPPORT=OFF ^
  -DRDK_BUILD_DESCRIPTORS3D=OFF ^
  -DRDK_BUILD_CHEMDRAW_SUPPORT=OFF ^
  -DRDK_BUILD_PUBCHEMSHAPE_SUPPORT=OFF ^
  -DRDK_BUILD_SLN_SUPPORT=OFF ^
  -DRDK_BUILD_MOLINTERCHANGE_SUPPORT=OFF ^
  -DRDK_BUILD_XYZ2MOL_SUPPORT=OFF ^
  -DRDK_BUILD_YAEHMOP_SUPPORT=OFF ^
  -DRDK_BUILD_CAIRO_SUPPORT=OFF ^
  -DRDK_BUILD_FREETYPE_SUPPORT=OFF ^
  -DRDK_INSTALL_COMIC_FONTS=OFF ^
  -DRDK_USE_BOOST_SERIALIZATION=OFF ^
  -DRDK_USE_BOOST_IOSTREAMS=OFF ^
  -DRDK_USE_BOOST_STACKTRACE=OFF ^
  -DRDK_USE_FLEXBISON=OFF ^
  -DRDK_BUILD_COMPRESSED_SUPPLIERS=OFF ^
  -DRDK_BUILD_THREADSAFE_SSS=ON ^
  -DRDK_OPTIMIZE_POPCNT=OFF ^
  -DRDK_INSTALL_DLLS_MSVC=OFF ^
  -DRDK_INSTALL_STATIC_LIBS=ON ^
  -DRDK_INSTALL_INTREE=OFF
if errorlevel 1 exit /b 1

"$cmakeForward" --build "$rdkitBldFwd" --target Descriptors RDInchiLib SubstructMatch FileParsers SmilesParse GraphMol RDGeneral --parallel
if errorlevel 1 exit /b 1
"@
    } else { "" }

    $cmdFile = Join-Path $archBuildDir "run-build.cmd"
    $cmdScript = @"
@echo off
setlocal
call "$vcvarsall" $vcvarsArg
if errorlevel 1 exit /b 1

$stepA

"$cmakeForward" -G Ninja -S "$bridgeForward" -B "$bridgeBldFwd" ^
  -DCMAKE_BUILD_TYPE=Release ^
  -DCMAKE_MAKE_PROGRAM="$ninjaForward" ^
  -DCMAKE_CXX_COMPILER="$clangForward" ^
  -DCMAKE_LINKER="$lldForward" ^
  -DCMAKE_AR="$llvmLibForward" ^
  -DCMAKE_CXX_FLAGS="$clangTargetFlag /DWIN32 /D_WINDOWS /EHsc" ^
  -DRDKIT_SOURCE_DIR="$rdkitForward" ^
  -DRDKIT_BUILD_DIR="$rdkitBldFwd" ^
  -DBOOST_INCLUDE_DIR="$boostForward"
if errorlevel 1 exit /b 1

"$cmakeForward" --build "$bridgeBldFwd" --target smiles2img_rdkit --parallel
if errorlevel 1 exit /b 1
"@
    Set-Content -Path $cmdFile -Value $cmdScript -Encoding ASCII

    & cmd.exe /c "`"$cmdFile`""
    if ($LASTEXITCODE -ne 0) {
        throw "Clang RDKit build failed for $targetArch (exit code $LASTEXITCODE)"
    }

    $builtDll = Join-Path $bridgeBuildDir "smiles2img_rdkit.dll"
    if (-not (Test-Path $builtDll)) {
        throw "Expected output DLL not found: $builtDll"
    }

    $destDir = Join-Path $repoRoot "office-addin\Smiles2Img.Core\runtimes\win-$targetArch\native"
    New-Item -ItemType Directory -Force -Path $destDir | Out-Null
    $destDll = Join-Path $destDir "smiles2img_rdkit.dll"
    Copy-Item -Path $builtDll -Destination $destDll -Force

    $sizeMb = [Math]::Round((Get-Item $destDll).Length / 1MB, 2)
    Write-Host "Built & staged $destDll ($sizeMb MB)" -ForegroundColor Green
}
