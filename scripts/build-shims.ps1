[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [ValidatePattern('^[0-9A-Za-z._-]+$')]
    [string]$Version = '2026-12-15',
    [string[]]$Architectures = @('x64', 'x86')
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot
$ShimSrcDir = Join-Path $RepoRoot 'src\OKO.ComShim'
$OutBaseDir = Join-Path $ShimSrcDir "bin\$Configuration"
$ObjBaseDir = Join-Path $ShimSrcDir "obj\$Configuration"

function Find-VsInstallRoot {
    $vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    if (Test-Path -LiteralPath $vswhere) {
        $path = & $vswhere -all -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath | Select-Object -First 1
        if ($path -and (Test-Path -LiteralPath $path)) { return $path }
    }
    throw 'Visual Studio C++ Build Tools (Microsoft.VisualStudio.Component.VC.Tools.x86.x64) not found.'
}

$vsRoot = Find-VsInstallRoot
$hosts = @(
    @{ Name = 'Excel';      Macro = 'OKO_HOST_EXCEL';      Desc = 'OKO for Excel COM Add-in Shim' },
    @{ Name = 'Word';       Macro = 'OKO_HOST_WORD';       Desc = 'OKO for Word COM Add-in Shim' },
    @{ Name = 'PowerPoint'; Macro = 'OKO_HOST_POWERPOINT'; Desc = 'OKO for PowerPoint COM Add-in Shim' },
    @{ Name = 'Outlook';    Macro = 'OKO_HOST_OUTLOOK';    Desc = 'OKO for Classic Outlook COM Add-in Shim' }
)

foreach ($arch in $Architectures) {
    $vcvars = if ($arch -eq 'x64') {
        Join-Path $vsRoot 'VC\Auxiliary\Build\vcvars64.bat'
    } else {
        Join-Path $vsRoot 'VC\Auxiliary\Build\vcvars32.bat'
    }
    if (-not (Test-Path -LiteralPath $vcvars)) {
        throw "MSVC environment script missing: $vcvars"
    }

    $outDir = Join-Path $OutBaseDir $arch
    $objDir = Join-Path $ObjBaseDir $arch
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    New-Item -ItemType Directory -Path $objDir -Force | Out-Null
    Get-ChildItem -LiteralPath $outDir -File -ErrorAction SilentlyContinue | Remove-Item -Force

    $midlEnv = if ($arch -eq 'x64') { 'amd64' } else { 'win32' }
    $machine = if ($arch -eq 'x64') { 'X64' } else { 'X86' }
    $extraLink = if ($arch -eq 'x64') { '/HIGHENTROPYVA' } else { '/SAFESEH' }
    $optFlags = if ($Configuration -eq 'Release') { '/O2 /DNDEBUG' } else { '/Od /D_DEBUG' }

    # Build all 4 host shims for this architecture in a single vcvars shell for speed
    $batchLines = @(
        '@echo off',
        "call `"$vcvars`" >nul || exit /b 1"
    )

    foreach ($h in $hosts) {
        $dllName = "OKO.$($h.Name).$arch.dll"
        $outDll = Join-Path $outDir $dllName
        $hostObjDir = Join-Path $objDir $h.Name
        New-Item -ItemType Directory -Path $hostObjDir -Force | Out-Null

        $tlbFile = Join-Path $hostObjDir "OKO.$($h.Name).$arch.tlb"
        $resFile = Join-Path $hostObjDir "OKO.$($h.Name).$arch.res"
        $objFile = Join-Path $hostObjDir "OKO.$($h.Name).$arch.obj"
        $verHdr  = Join-Path $hostObjDir 'OkoHostVersion.h'
        $idlSrc = Join-Path $ShimSrcDir 'OkoComShim.idl'
        $rcSrc  = Join-Path $ShimSrcDir 'OkoComShim.rc'
        $cppSrc = Join-Path $ShimSrcDir 'OkoComShim.cpp'
        $defSrc = Join-Path $ShimSrcDir 'OkoComShim.def'
        $tlbEscaped = $tlbFile.Replace('\', '\\')

        $hdrContent = @(
            "#define OKO_TLB_PATH `"$tlbEscaped`"",
            "#define OKO_VERSION_STR `"$Version`"",
            "#define OKO_FILEDESC_STR `"$($h.Desc)`"",
            "#define OKO_ORIGNAME_STR `"$dllName`""
        )
        [System.IO.File]::WriteAllLines($verHdr, $hdrContent, (New-Object System.Text.ASCIIEncoding))

        $batchLines += "echo Building $dllName ($Configuration, $arch)..."
        $batchLines += "midl.exe /nologo /env $midlEnv /D$($h.Macro) /tlb `"$tlbFile`" /h nul /iid nul /proxy nul /dlldata nul `"$idlSrc`" >nul || exit /b 1"
        $batchLines += "rc.exe /nologo /I `"$hostObjDir`" /fo `"$resFile`" `"$rcSrc`" || exit /b 1"
        $batchLines += "cl.exe /nologo /c /MT /W4 /WX /EHsc /GS /guard:cf /sdl $optFlags /DUNICODE /D_UNICODE /D$($h.Macro) /Fo`"$objFile`" `"$cppSrc`" || exit /b 1"
        $libFile = Join-Path $hostObjDir "OKO.$($h.Name).$arch.lib"
        $batchLines += "link.exe /nologo /DLL /MACHINE:$machine /RELEASE /OPT:REF /OPT:ICF /DYNAMICBASE /NXCOMPAT /GUARD:CF /BREPRO /DEBUG:NONE $extraLink /IMPLIB:`"$libFile`" /DEF:`"$defSrc`" /OUT:`"$outDll`" `"$objFile`" `"$resFile`" advapi32.lib ole32.lib oleaut32.lib shlwapi.lib || exit /b 1"
    }

    $batchPath = Join-Path $objDir "build_$arch.cmd"
    [System.IO.File]::WriteAllLines($batchPath, $batchLines, (New-Object System.Text.ASCIIEncoding))
    & cmd.exe /c "`"$batchPath`""
    if ($LASTEXITCODE -ne 0) {
        throw "Native COM shim build failed for $arch (exit code $LASTEXITCODE)."
    }
}

Write-Host "Built all native COM shim DLLs cleanly under $OutBaseDir"
