[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [ValidatePattern('^[0-9A-Za-z._-]+$')]
    [string]$Version = '2026-12-15',
    [ValidatePattern('^\d{4}-\d{2}-\d{2}$')]
    [string]$BuildDate = ([DateTimeOffset]::UtcNow.ToString('yyyy-MM-dd')),
    [string]$DotNetPath = '',
    [string]$StageUnsignedDllsDir = '',
    [string]$SignedDllsDir = '',
    [switch]$SkipShims
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot

function Find-MSBuild {
    $vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    if (Test-Path $vswhere) {
        $path = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\MSBuild.exe' | Select-Object -First 1
        if ($path -and (Test-Path $path)) { return $path }
    }
    $cmd = Get-Command msbuild.exe -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    if ($DotNetPath -and (Test-Path -LiteralPath $DotNetPath)) { return $DotNetPath }
    $dotnet = Get-Command dotnet.exe -ErrorAction SilentlyContinue
    if ($dotnet -and (& $dotnet.Source --list-sdks)) { return $dotnet.Source }
    throw 'MSBuild.exe not found. Install Visual Studio Build Tools or Visual Studio with MSBuild.'
}

function Assert-SafeCleanupDirectory([string]$PathToCheck, [bool]$MustBeInsideRepo) {
    $resolved = [IO.Path]::GetFullPath($PathToCheck)
    if ($resolved -match '^[A-Za-z]:\\?$' -or $resolved.StartsWith('\\')) {
        throw "Unsafe cleanup target: $resolved"
    }
    if ($MustBeInsideRepo) {
        $repoPrefix = [IO.Path]::GetFullPath($RepoRoot).TrimEnd('\') + '\'
        if (-not $resolved.StartsWith($repoPrefix, [StringComparison]::OrdinalIgnoreCase)) {
            throw "Build cleanup target is outside the repository: $resolved"
        }
    }
    if ((Test-Path -LiteralPath $resolved) -and ((Get-Item -LiteralPath $resolved).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw "Build cleanup target must not be a reparse point: $resolved"
    }
}

function Write-ZipFromEntries {
    param(
        [string]$ZipPath,
        [hashtable[]]$Entries
    )
    if (Test-Path -LiteralPath $ZipPath) { Remove-Item -LiteralPath $ZipPath -Force }
    $fs = [System.IO.File]::Open($ZipPath, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::ReadWrite)
    $zip = $null
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false)
        foreach ($item in $Entries) {
            $entryName = ([string]$item.EntryName).Replace('\', '/')
            [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
                $zip,
                [string]$item.SourcePath,
                $entryName,
                [System.IO.Compression.CompressionLevel]::Optimal
            ) | Out-Null
        }
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
        $fs.Dispose()
    }
}

$msbuild = Find-MSBuild
[string[]]$buildPrefix = if ([IO.Path]::GetFileNameWithoutExtension($msbuild) -eq 'dotnet') { @('msbuild') } else { @() }
Write-Host "Using MSBuild: $msbuild"

$useSignedDlls = -not [string]::IsNullOrWhiteSpace($SignedDllsDir)

if (-not $useSignedDlls) {
    # 1. Start native COM shim builds concurrently with parallel multi-proc managed build
    $shimJob = $null
    if (-not $SkipShims) {
        $shimScript = Join-Path $PSScriptRoot 'build-shims.ps1'
        Write-Host "Starting parallel native COM shim build ($Configuration, x64 + x86)..."
        $shimJob = Start-Job -ScriptBlock {
            param($script, $cfg, $ver)
            $ErrorActionPreference = 'Stop'
            & $script -Configuration $cfg -Version $ver
            if ($null -ne $LASTEXITCODE -and $LASTEXITCODE -ne 0) { throw "Native COM shim build failed with exit code $LASTEXITCODE." }
        } -ArgumentList $shimScript, $Configuration, $Version
    }

    try {
        $slnPath = Join-Path $RepoRoot 'OKO.sln'
        $targets = 'OKO_Core;OKO_ComInterop;OKO_Excel;OKO_Word;OKO_PowerPoint;OKO_Outlook;OKO_Tests;OKO_IntegrationTests'
        Write-Host "Building 8 managed & test projects in parallel via OKO.sln ($Configuration)..."
        & $msbuild @buildPrefix $slnPath /m "/t:$targets" "/p:Configuration=$Configuration" "/p:OkoVersion=$Version" "/p:OkoBuildDate=$BuildDate" /nologo /v:minimal
        if ($LASTEXITCODE -ne 0) {
            throw "MSBuild failed for OKO.sln with exit code $LASTEXITCODE."
        }

        if ($null -ne $shimJob) {
            Wait-Job -Job $shimJob | Out-Null
            Receive-Job -Job $shimJob -ErrorAction Stop
            if ($shimJob.State -ne 'Completed') {
                throw "Native COM shim build failed with state $($shimJob.State)."
            }
        }
    } finally {
        if ($null -ne $shimJob) { Remove-Job -Job $shimJob -Force -ErrorAction SilentlyContinue }
    }

    if ($SkipShims) {
        Write-Host ''
        Write-Host 'Fast managed build completed (-SkipShims; native shims and installer packaging skipped).'
        exit 0
    }
} else {
    $resolvedSignedDir = [IO.Path]::GetFullPath($SignedDllsDir)
    if (-not (Test-Path -LiteralPath $resolvedSignedDir -PathType Container)) {
        throw "SignedDllsDir not found: $resolvedSignedDir"
    }
    Write-Host "Repacking release artefacts using pre-signed DLLs from: $resolvedSignedDir"
}

# 2. Stage clean release payload + deterministic manifest.json + Payload.zip + portable ZIP (with native COM shims)
$distDir = Join-Path $RepoRoot 'dist'
$stageDir = Join-Path $distDir 'stage'
$portableStageDir = Join-Path $distDir 'stage-portable'
$setupPayloadDir = Join-Path $RepoRoot 'src\OKO.Setup\Payload'

foreach ($target in @($stageDir, $portableStageDir, $setupPayloadDir)) {
    Assert-SafeCleanupDirectory $target $true
}

foreach ($dir in @($stageDir, $portableStageDir, $setupPayloadDir)) {
    if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
}
New-Item -ItemType Directory -Path $distDir, $stageDir, $portableStageDir, (Join-Path $portableStageDir 'x86'), $setupPayloadDir -Force | Out-Null

try {
    $managedDlls = @(
        @{ Name = 'OKO.Core.dll';       BuildRel = "src\OKO.Core\bin\$Configuration\OKO.Core.dll" },
        @{ Name = 'OKO.ComInterop.dll'; BuildRel = "src\OKO.ComInterop\bin\$Configuration\OKO.ComInterop.dll" },
        @{ Name = 'OKO.Excel.dll';      BuildRel = "src\OKO.Excel\bin\$Configuration\OKO.Excel.dll" },
        @{ Name = 'OKO.Word.dll';       BuildRel = "src\OKO.Word\bin\$Configuration\OKO.Word.dll" },
        @{ Name = 'OKO.PowerPoint.dll'; BuildRel = "src\OKO.PowerPoint\bin\$Configuration\OKO.PowerPoint.dll" },
        @{ Name = 'OKO.Outlook.dll';    BuildRel = "src\OKO.Outlook\bin\$Configuration\OKO.Outlook.dll" }
    )
    $promptFiles = @(
        'src\OKO.Outlook\Prompts\Prompt_Email.txt',
        'src\OKO.Outlook\Prompts\Prompt_Review_Draft.txt',
        'src\OKO.Outlook\Prompts\Prompt_Change_Draft.txt'
    )
    $nativeShims = @(
        @{ Entry = 'OKO.Excel.x64.dll';          BuildRel = "src\OKO.ComShim\bin\$Configuration\x64\OKO.Excel.x64.dll";      SignedRel = 'OKO.Excel.x64.dll' },
        @{ Entry = 'OKO.Word.x64.dll';           BuildRel = "src\OKO.ComShim\bin\$Configuration\x64\OKO.Word.x64.dll";       SignedRel = 'OKO.Word.x64.dll' },
        @{ Entry = 'OKO.PowerPoint.x64.dll';     BuildRel = "src\OKO.ComShim\bin\$Configuration\x64\OKO.PowerPoint.x64.dll"; SignedRel = 'OKO.PowerPoint.x64.dll' },
        @{ Entry = 'OKO.Outlook.x64.dll';        BuildRel = "src\OKO.ComShim\bin\$Configuration\x64\OKO.Outlook.x64.dll";    SignedRel = 'OKO.Outlook.x64.dll' },
        @{ Entry = 'x86/OKO.Excel.x86.dll';      BuildRel = "src\OKO.ComShim\bin\$Configuration\x86\OKO.Excel.x86.dll";      SignedRel = 'x86\OKO.Excel.x86.dll' },
        @{ Entry = 'x86/OKO.Word.x86.dll';       BuildRel = "src\OKO.ComShim\bin\$Configuration\x86\OKO.Word.x86.dll";       SignedRel = 'x86\OKO.Word.x86.dll' },
        @{ Entry = 'x86/OKO.PowerPoint.x86.dll'; BuildRel = "src\OKO.ComShim\bin\$Configuration\x86\OKO.PowerPoint.x86.dll"; SignedRel = 'x86\OKO.PowerPoint.x86.dll' },
        @{ Entry = 'x86/OKO.Outlook.x86.dll';    BuildRel = "src\OKO.ComShim\bin\$Configuration\x86\OKO.Outlook.x86.dll";    SignedRel = 'x86\OKO.Outlook.x86.dll' }
    )

    $fileEntries = @()
    $payloadZipEntries = @()
    $portableZipEntries = @()

    foreach ($dll in $managedDlls) {
        $srcPath = if ($useSignedDlls) { Join-Path $resolvedSignedDir $dll.Name } else { Join-Path $RepoRoot $dll.BuildRel }
        if (-not (Test-Path -LiteralPath $srcPath -PathType Leaf)) {
            throw "Required managed DLL not found: $srcPath"
        }
        $destPath = Join-Path $stageDir $dll.Name
        Copy-Item -LiteralPath $srcPath -Destination $destPath -Force
        $hash = (Get-FileHash -LiteralPath $destPath -Algorithm SHA256).Hash.ToLowerInvariant()
        $len = (Get-Item -LiteralPath $destPath).Length
        $fileEntries += [ordered]@{
            FileName  = $dll.Name
            SizeBytes = $len
            Sha256    = $hash
        }
        $payloadZipEntries += @{ EntryName = $dll.Name; SourcePath = $destPath }
        $portableZipEntries += @{ EntryName = $dll.Name; SourcePath = $destPath }
    }

    foreach ($rel in $promptFiles) {
        $srcPath = Join-Path $RepoRoot $rel
        $name = Split-Path -Leaf $srcPath
        $destPath = Join-Path $stageDir $name
        Copy-Item -LiteralPath $srcPath -Destination $destPath -Force
        $hash = (Get-FileHash -LiteralPath $destPath -Algorithm SHA256).Hash.ToLowerInvariant()
        $len = (Get-Item -LiteralPath $destPath).Length
        $fileEntries += [ordered]@{
            FileName  = $name
            SizeBytes = $len
            Sha256    = $hash
        }
        $payloadZipEntries += @{ EntryName = $name; SourcePath = $destPath }
        $portableZipEntries += @{ EntryName = $name; SourcePath = $destPath }
    }

    $portableFileEntries = @()
    foreach ($shim in $nativeShims) {
        $srcPath = if ($useSignedDlls) { Join-Path $resolvedSignedDir $shim.SignedRel } else { Join-Path $RepoRoot $shim.BuildRel }
        if (-not (Test-Path -LiteralPath $srcPath -PathType Leaf)) {
            throw "Required native COM shim DLL not found: $srcPath"
        }
        $destPath = Join-Path $portableStageDir ($shim.Entry.Replace('/', '\'))
        Copy-Item -LiteralPath $srcPath -Destination $destPath -Force
        $hash = (Get-FileHash -LiteralPath $destPath -Algorithm SHA256).Hash.ToLowerInvariant()
        $len = (Get-Item -LiteralPath $destPath).Length
        $portableFileEntries += [ordered]@{
            FileName  = $shim.Entry
            SizeBytes = $len
            Sha256    = $hash
        }
        $portableZipEntries += @{ EntryName = $shim.Entry; SourcePath = $destPath }
    }

    # Include concise zero-.exe install instructions inside the portable ZIP
    $readmePortablePath = Join-Path $portableStageDir 'README-PORTABLE.txt'
    $readmePortableLines = @(
        "OKO $Version - Portable & Zero-.exe COM Add-in Package",
        "======================================================",
        "",
        "Option A: Install without running any .exe (via Office COM Add-ins)",
        "1. Right-click the downloaded ZIP -> Properties -> tick Unblock -> OK.",
        "2. Extract all files into a permanent local folder (e.g. %LOCALAPPDATA%\OKO\portable).",
        "   Keep all DLLs together in that folder - do not delete or move it after adding.",
        "3. Open Excel, Word, PowerPoint, or Classic Outlook (64-bit Office is default):",
        "   File -> Options -> Add-ins -> Manage: COM Add-ins -> Go... -> Add...",
        "   Select the matching shim DLL for that app:",
        "     - Excel:      OKO.Excel.x64.dll",
        "     - Word:       OKO.Word.x64.dll",
        "     - PowerPoint: OKO.PowerPoint.x64.dll",
        "     - Outlook:    OKO.Outlook.x64.dll",
        "   (If you use 32-bit Office, pick the matching DLL from the x86\ subfolder instead.)",
        "4. Click OK. The OKO tab appears immediately.",
        "",
        "Customising Brand Profile, Time Zone, or OKO XL inside Office",
        "- Brand Profile & Time Zone: click Settings (or Advanced -> OKO Settings... in Excel)",
        "  on the OKO tab. Changes apply immediately.",
        "- OKO XL audit tab (Excel): OKO tab -> Tools -> Advanced -> Show OKO XL tab.",
        "",
        "To remove: File -> Options -> Add-ins -> Manage: COM Add-ins -> Go... -> select OKO -> Remove."
    )
    [System.IO.File]::WriteAllLines($readmePortablePath, $readmePortableLines, (New-Object System.Text.UTF8Encoding($false)))
    $portableFileEntries += [ordered]@{
        FileName  = 'README-PORTABLE.txt'
        SizeBytes = (Get-Item -LiteralPath $readmePortablePath).Length
        Sha256    = (Get-FileHash -LiteralPath $readmePortablePath -Algorithm SHA256).Hash.ToLowerInvariant()
    }
    $portableZipEntries += @{ EntryName = 'README-PORTABLE.txt'; SourcePath = $readmePortablePath }

    # Optionally export all 14 signable DLLs (6 managed + 4 x64 shims + 4 x86 shims) for Stage 1 CI signing
    if (-not [string]::IsNullOrWhiteSpace($StageUnsignedDllsDir)) {
        Assert-SafeCleanupDirectory $StageUnsignedDllsDir $false
        $resolvedStageOut = [IO.Path]::GetFullPath($StageUnsignedDllsDir)
        if (Test-Path -LiteralPath $resolvedStageOut) { Remove-Item -LiteralPath $resolvedStageOut -Recurse -Force }
        New-Item -ItemType Directory -Path $resolvedStageOut, (Join-Path $resolvedStageOut 'x86') -Force | Out-Null
        foreach ($dll in $managedDlls) {
            Copy-Item -LiteralPath (Join-Path $stageDir $dll.Name) -Destination (Join-Path $resolvedStageOut $dll.Name) -Force
        }
        foreach ($shim in $nativeShims) {
            $srcStaged = Join-Path $portableStageDir ($shim.Entry.Replace('/', '\'))
            $dstStaged = Join-Path $resolvedStageOut $shim.SignedRel
            Copy-Item -LiteralPath $srcStaged -Destination $dstStaged -Force
        }
        Write-Host "Staged 14 unsigned DLLs for code signing at: $resolvedStageOut"
    }

    function Get-AsmFullName([string]$dllName) {
        return [System.Reflection.AssemblyName]::GetAssemblyName((Join-Path $stageDir $dllName)).FullName
    }

    $manifest = [ordered]@{
        ProductName    = 'OKO'
        Version        = $Version
        BuildDate      = $BuildDate
        RuntimeVersion = 'v4.0.30319'
        Files          = $fileEntries
        PortableFiles  = $portableFileEntries
        AddIns         = @(
            [ordered]@{
                HostKey      = 'Excel'
                OfficeSubKey = 'Software\Microsoft\Office\Excel\Addins\OKO.ExcelAddIn'
                ProgId       = 'OKO.ExcelAddIn'
                Clsid        = '{E220D4B2-8C3E-4D9F-8B22-000100000001}'
                ClassName    = 'OKO.Excel.ExcelAddIn'
                AssemblyName = (Get-AsmFullName 'OKO.Excel.dll')
                DllFileName  = 'OKO.Excel.dll'
                FriendlyName = 'OKO for Excel'
                Description  = 'Formatting, model styles, finance formats, OKO XL audit/visualisation, and Lambda library tools for desktop Excel.'
                ComControls  = @(
                    [ordered]@{
                        ProgId       = 'OKO.ExcelTaskPaneHost'
                        Clsid        = '{E220D4B2-8C3E-4D9F-8B22-000100000011}'
                        ClassName    = 'OKO.Excel.Audit.OkoXlSidePaneHost'
                        AssemblyName = (Get-AsmFullName 'OKO.Excel.dll')
                        DllFileName  = 'OKO.Excel.dll'
                    },
                    [ordered]@{
                        ProgId       = 'OKO.ExcelLambdaPaneHost'
                        Clsid        = '{E220D4B2-8C3E-4D9F-8B22-000100000012}'
                        ClassName    = 'OKO.Excel.Lambda.OkoLambdaSidePaneHost'
                        AssemblyName = (Get-AsmFullName 'OKO.Excel.dll')
                        DllFileName  = 'OKO.Excel.dll'
                    }
                )
            },
            [ordered]@{
                HostKey      = 'Word'
                OfficeSubKey = 'Software\Microsoft\Office\Word\Addins\OKO.WordAddIn'
                ProgId       = 'OKO.WordAddIn'
                Clsid        = '{E220D4B2-8C3E-4D9F-8B22-000200000002}'
                ClassName    = 'OKO.Word.WordAddIn'
                AssemblyName = (Get-AsmFullName 'OKO.Word.dll')
                DllFileName  = 'OKO.Word.dll'
                FriendlyName = 'OKO for Word'
                Description  = 'Application-level formatting, bullet geometry, and table cleanup add-in for desktop Word.'
            },
            [ordered]@{
                HostKey      = 'PowerPoint'
                OfficeSubKey = 'Software\Microsoft\Office\PowerPoint\Addins\OKO.PowerPointAddIn'
                ProgId       = 'OKO.PowerPointAddIn'
                Clsid        = '{E220D4B2-8C3E-4D9F-8B22-000300000003}'
                ClassName    = 'OKO.PowerPoint.PowerPointAddIn'
                AssemblyName = (Get-AsmFullName 'OKO.PowerPoint.dll')
                DllFileName  = 'OKO.PowerPoint.dll'
                FriendlyName = 'OKO for PowerPoint'
                Description  = 'Margins, bullets, alignment, and table cleanup add-in for desktop PowerPoint.'
            },
            [ordered]@{
                HostKey      = 'Outlook'
                OfficeSubKey = 'Software\Microsoft\Office\Outlook\Addins\OKO.OutlookAddIn'
                ProgId       = 'OKO.OutlookAddIn'
                Clsid        = '{E220D4B2-8C3E-4D9F-8B22-000400000004}'
                ClassName    = 'OKO.Outlook.OutlookAddIn'
                AssemblyName = (Get-AsmFullName 'OKO.Outlook.dll')
                DllFileName  = 'OKO.Outlook.dll'
                FriendlyName = 'OKO for Classic Outlook'
                Description  = 'Draft formatting, table styling, export, approval draft, and time copy tools for classic Outlook.'
            }
        )
    }

    $manifestJson = $manifest | ConvertTo-Json -Depth 6
    $manifestPath = Join-Path $setupPayloadDir 'manifest.json'
    [System.IO.File]::WriteAllText($manifestPath, $manifestJson, (New-Object System.Text.UTF8Encoding($false)))
    $distManifestPath = Join-Path $distDir 'manifest.json'
    Copy-Item -LiteralPath $manifestPath -Destination $distManifestPath -Force

    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $payloadZip = Join-Path $setupPayloadDir 'Payload.zip'
    Write-ZipFromEntries -ZipPath $payloadZip -Entries $payloadZipEntries

    Get-ChildItem -LiteralPath $distDir -Filter 'OKO-*-portable.zip' -File -ErrorAction SilentlyContinue | Remove-Item -Force
    $portableZip = Join-Path $distDir "OKO-$Version-portable.zip"
    $portableZipEntries += @{ EntryName = 'manifest.json'; SourcePath = $distManifestPath }
    Write-ZipFromEntries -ZipPath $portableZip -Entries $portableZipEntries

    # 3. Compile single-file Windows installer OKOSetup.exe with embedded Payload.zip & manifest.json
    $setupProj = Join-Path $RepoRoot 'src\OKO.Setup\OKO.Setup.csproj'
    Write-Host "Building single-file Windows installer OKOSetup.exe ($Configuration)..."
    & $msbuild @buildPrefix $setupProj /t:Rebuild "/p:Configuration=$Configuration" "/p:OkoVersion=$Version" "/p:OkoBuildDate=$BuildDate" /nologo /v:minimal
    if ($LASTEXITCODE -ne 0) {
        throw "MSBuild failed for OKO.Setup with exit code $LASTEXITCODE."
    }

    $setupOut = Join-Path $RepoRoot "src\OKO.Setup\bin\$Configuration\OKOSetup.exe"
    $distSetup = Join-Path $distDir 'OKOSetup.exe'
    Copy-Item -LiteralPath $setupOut -Destination $distSetup -Force
} finally {
    # Always clean transient staging directories and embedded build artifacts from src/ even on failure
    foreach ($dir in @($stageDir, $portableStageDir, $setupPayloadDir)) {
        if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
    }
}

Write-Host ""
Write-Host "Build completed cleanly!"
Write-Host "  Installer : $distSetup"
Write-Host "  Portable  : $portableZip"
Write-Host "  Manifest  : $(Join-Path $distDir 'manifest.json')"
