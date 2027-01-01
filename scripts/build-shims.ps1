[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [ValidatePattern('^[0-9A-Za-z._-]+$')]
    [string]$Version = '2026-12-15',
    [ValidateSet('x64', 'x86')]
    [string[]]$Architectures = @('x64', 'x86'),
    [ValidatePattern('^[0-9]+\.[0-9]+\.[0-9]+\.[0-9]+$')]
    [string]$AssemblyVersion = ''
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot
$ShimSrcDir = Join-Path $RepoRoot 'src\OKO.ComShim'
$OutBaseDir = Join-Path $ShimSrcDir "bin\$Configuration"
$ObjBaseDir = Join-Path $ShimSrcDir "obj\$Configuration"

if ([string]::IsNullOrWhiteSpace($AssemblyVersion)) {
    $propsPath = Join-Path $RepoRoot 'Directory.Build.props'
    if (Test-Path -LiteralPath $propsPath) {
        $propsXml = [xml](Get-Content -LiteralPath $propsPath -Raw)
        $av = [string]$propsXml.Project.PropertyGroup.AssemblyVersion
        if ($av -match '^[0-9]+\.[0-9]+\.[0-9]+\.[0-9]+$') { $AssemblyVersion = $av }
    }
    if ([string]::IsNullOrWhiteSpace($AssemblyVersion)) { $AssemblyVersion = '1.0.0.0' }
}

function Find-VsInstallRoot {
    $vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    if (Test-Path -LiteralPath $vswhere) {
        $path = & $vswhere -all -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath | Select-Object -First 1
        if ($path -and (Test-Path -LiteralPath $path)) { return $path }
    }
    throw 'Visual Studio C++ Build Tools (Microsoft.VisualStudio.Component.VC.Tools.x86.x64) not found.'
}

$vsRoot = Find-VsInstallRoot

$buildArchBlock = {
    param(
        [string]$Arch,
        [string]$VsRoot,
        [string]$ShimSrcDir,
        [string]$OutBaseDir,
        [string]$ObjBaseDir,
        [string]$Configuration,
        [string]$Version,
        [string]$AssemblyVersion
    )
    $ErrorActionPreference = 'Stop'

    $vcvars = if ($Arch -eq 'x64') {
        Join-Path $VsRoot 'VC\Auxiliary\Build\vcvars64.bat'
    } else {
        Join-Path $VsRoot 'VC\Auxiliary\Build\vcvars32.bat'
    }
    if (-not (Test-Path -LiteralPath $vcvars)) {
        throw "MSVC environment script missing: $vcvars"
    }

    # Capture MSVC environment once without interpolating any workspace paths into cmd.exe
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = 'cmd.exe'
    $psi.Arguments = '/d /s /c "call "' + $vcvars + '" >nul && set"'
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $proc = [System.Diagnostics.Process]::Start($psi)
    $envText = $proc.StandardOutput.ReadToEnd()
    $errText = $proc.StandardError.ReadToEnd()
    $proc.WaitForExit()
    if ($proc.ExitCode -ne 0) {
        throw "vcvars failed for $Arch (exit $($proc.ExitCode)): $errText"
    }
    foreach ($line in ($envText -split "`r?`n")) {
        $eq = $line.IndexOf('=')
        if ($eq -gt 0) {
            $k = $line.Substring(0, $eq)
            $v = $line.Substring($eq + 1)
            [System.Environment]::SetEnvironmentVariable($k, $v, 'Process')
        }
    }

    $hosts = @(
        @{ Name = 'Excel';      Macro = 'OKO_HOST_EXCEL';      Desc = 'OKO for Excel COM Add-in Shim' },
        @{ Name = 'Word';       Macro = 'OKO_HOST_WORD';       Desc = 'OKO for Word COM Add-in Shim' },
        @{ Name = 'PowerPoint'; Macro = 'OKO_HOST_POWERPOINT'; Desc = 'OKO for PowerPoint COM Add-in Shim' },
        @{ Name = 'Outlook';    Macro = 'OKO_HOST_OUTLOOK';    Desc = 'OKO for Classic Outlook COM Add-in Shim' }
    )

    $outDir = Join-Path $OutBaseDir $Arch
    $objDir = Join-Path $ObjBaseDir $Arch
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    New-Item -ItemType Directory -Path $objDir -Force | Out-Null
    Get-ChildItem -LiteralPath $outDir -File -ErrorAction SilentlyContinue | Remove-Item -Force

    $midlEnv = if ($Arch -eq 'x64') { 'amd64' } else { 'win32' }
    $machine = if ($Arch -eq 'x64') { 'X64' } else { 'X86' }
    [string[]]$extraLink = if ($Arch -eq 'x64') { @('/HIGHENTROPYVA', '/CETCOMPAT') } else { @('/SAFESEH') }
    [string[]]$optFlags = if ($Configuration -eq 'Release') { @('/O2', '/DNDEBUG') } else { @('/Od', '/D_DEBUG') }
    $taskPaneAsm = "OKO.Excel, Version=$AssemblyVersion, Culture=neutral, PublicKeyToken=null"

    $idlSrc = Join-Path $ShimSrcDir 'OkoComShim.idl'
    $rcSrc  = Join-Path $ShimSrcDir 'OkoComShim.rc'
    $cppSrc = Join-Path $ShimSrcDir 'OkoComShim.cpp'
    $defSrc = Join-Path $ShimSrcDir 'OkoComShim.def'

    foreach ($h in $hosts) {
        $dllName = "OKO.$($h.Name).$Arch.dll"
        $outDll = Join-Path $outDir $dllName
        $hostObjDir = Join-Path $objDir $h.Name
        New-Item -ItemType Directory -Path $hostObjDir -Force | Out-Null

        $tlbFile = Join-Path $hostObjDir "OKO.$($h.Name).$Arch.tlb"
        $resFile = Join-Path $hostObjDir "OKO.$($h.Name).$Arch.res"
        $objFile = Join-Path $hostObjDir "OKO.$($h.Name).$Arch.obj"
        $libFile = Join-Path $hostObjDir "OKO.$($h.Name).$Arch.lib"
        $verHdr  = Join-Path $hostObjDir 'OkoHostVersion.h'
        $tlbEscaped = $tlbFile.Replace('\', '\\')

        $hdrContent = @(
            "#define OKO_TLB_PATH `"$tlbEscaped`"",
            "#define OKO_VERSION_STR `"$Version`"",
            "#define OKO_FILEDESC_STR `"$($h.Desc)`"",
            "#define OKO_ORIGNAME_STR `"$dllName`"",
            "#define OKO_TASKPANE_ASM_WSTR L`"$taskPaneAsm`""
        ) -join "`r`n"
        $hdrContent += "`r`n"
        if (-not (Test-Path -LiteralPath $verHdr) -or ([IO.File]::ReadAllText($verHdr) -cne $hdrContent)) {
            [System.IO.File]::WriteAllText($verHdr, $hdrContent, (New-Object System.Text.ASCIIEncoding))
        }

        Write-Host "Building $dllName ($Configuration, $Arch)..."
        # Native tools write progress (e.g. IDL filenames) to stderr; merge into stdout so parallel
        # Receive-Job -ErrorAction Stop only fails on real non-zero exit codes.
        & midl.exe /nologo /env $midlEnv "/D$($h.Macro)" /tlb $tlbFile /h nul /iid nul /proxy nul /dlldata nul $idlSrc 2>&1 | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "midl.exe failed for $dllName (exit $LASTEXITCODE)." }

        & rc.exe /nologo /I $hostObjDir /fo $resFile $rcSrc 2>&1 | ForEach-Object { "$_" }
        if ($LASTEXITCODE -ne 0) { throw "rc.exe failed for $dllName (exit $LASTEXITCODE)." }

        & cl.exe /nologo /c /MT /W4 /WX /EHsc /GS /guard:cf /sdl @optFlags /DUNICODE /D_UNICODE "/D$($h.Macro)" /I $hostObjDir "/Fo$objFile" $cppSrc 2>&1 | ForEach-Object { "$_" }
        if ($LASTEXITCODE -ne 0) { throw "cl.exe failed for $dllName (exit $LASTEXITCODE)." }

        & link.exe /nologo /DLL "/MACHINE:$machine" /RELEASE /OPT:REF /OPT:ICF /DYNAMICBASE /NXCOMPAT /GUARD:CF /BREPRO /DEBUG:NONE /DEPENDENTLOADFLAG:0x800 @extraLink "/IMPLIB:$libFile" "/DEF:$defSrc" "/OUT:$outDll" $objFile $resFile advapi32.lib ole32.lib oleaut32.lib shlwapi.lib wintrust.lib crypt32.lib 2>&1 | ForEach-Object { "$_" }
        if ($LASTEXITCODE -ne 0) { throw "link.exe failed for $dllName (exit $LASTEXITCODE)." }
    }
}

$uniqueArches = @($Architectures | Select-Object -Unique)
if ($uniqueArches.Count -gt 1) {
    $jobs = foreach ($arch in $uniqueArches) {
        Start-Job -ScriptBlock $buildArchBlock -ArgumentList $arch, $vsRoot, $ShimSrcDir, $OutBaseDir, $ObjBaseDir, $Configuration, $Version, $AssemblyVersion
    }
    try {
        Wait-Job -Job $jobs | Out-Null
        foreach ($job in $jobs) {
            Receive-Job -Job $job -ErrorAction Stop
            if ($job.State -ne 'Completed') {
                throw "Native COM shim build job failed with state $($job.State)."
            }
        }
    } finally {
        Remove-Job -Job $jobs -Force -ErrorAction SilentlyContinue
    }
} else {
    & $buildArchBlock $uniqueArches[0] $vsRoot $ShimSrcDir $OutBaseDir $ObjBaseDir $Configuration $Version $AssemblyVersion
}

Write-Host "Built all native COM shim DLLs cleanly under $OutBaseDir"
