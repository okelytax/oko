[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [ValidatePattern('^[0-9A-Za-z._-]+$')]
    [string]$Version = '2026-12-15',
    [ValidatePattern('^\d{4}-\d{2}-\d{2}$')]
    [string]$BuildDate = ([DateTimeOffset]::UtcNow.ToString('yyyy-MM-dd')),
    [string]$DotNetPath = ''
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

$msbuild = Find-MSBuild
[string[]]$buildPrefix = if ([IO.Path]::GetFileNameWithoutExtension($msbuild) -eq 'dotnet') { @('msbuild') } else { @() }
Write-Host "Using MSBuild: $msbuild"

# 1. Build core libraries, all 4 desktop Office add-ins, and test projects
$projects = @(
    'src\OKO.Core\OKO.Core.csproj',
    'src\OKO.ComInterop\OKO.ComInterop.csproj',
    'src\OKO.Excel\OKO.Excel.csproj',
    'src\OKO.Word\OKO.Word.csproj',
    'src\OKO.PowerPoint\OKO.PowerPoint.csproj',
    'src\OKO.Outlook\OKO.Outlook.csproj',
    'tests\OKO.Tests\OKO.Tests.csproj',
    'tests\OKO.IntegrationTests\OKO.IntegrationTests.csproj'
)

foreach ($proj in $projects) {
    $fullProj = Join-Path $RepoRoot $proj
    Write-Host "Building $proj ($Configuration)..."
    & $msbuild @buildPrefix $fullProj /p:Configuration=$Configuration /p:OkoVersion=$Version /p:OkoBuildDate=$BuildDate /nologo /v:minimal
    if ($LASTEXITCODE -ne 0) {
        throw "MSBuild failed for $proj with exit code $LASTEXITCODE."
    }
}

# 2. Stage clean release payload + deterministic manifest.json + Payload.zip
$distDir = Join-Path $RepoRoot 'dist'
$stageDir = Join-Path $distDir 'stage'
$setupPayloadDir = Join-Path $RepoRoot 'src\OKO.Setup\Payload'

foreach ($target in @($stageDir, $setupPayloadDir)) {
    $resolvedTarget = [IO.Path]::GetFullPath($target)
    if (-not $resolvedTarget.StartsWith([IO.Path]::GetFullPath($RepoRoot).TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Build cleanup target is outside the repository.'
    }
    if ((Test-Path -LiteralPath $resolvedTarget) -and ((Get-Item -LiteralPath $resolvedTarget).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw 'Build cleanup target must not be a reparse point.'
    }
}

if (Test-Path -LiteralPath $stageDir) { Remove-Item -LiteralPath $stageDir -Recurse -Force }
if (Test-Path -LiteralPath $setupPayloadDir) { Remove-Item -LiteralPath $setupPayloadDir -Recurse -Force }
New-Item -ItemType Directory -Path $distDir -Force | Out-Null
New-Item -ItemType Directory -Path $stageDir -Force | Out-Null
New-Item -ItemType Directory -Path $setupPayloadDir -Force | Out-Null

try {
$payloadSources = @(
    "src\OKO.Core\bin\$Configuration\OKO.Core.dll",
    "src\OKO.ComInterop\bin\$Configuration\OKO.ComInterop.dll",
    "src\OKO.Excel\bin\$Configuration\OKO.Excel.dll",
    "src\OKO.Word\bin\$Configuration\OKO.Word.dll",
    "src\OKO.PowerPoint\bin\$Configuration\OKO.PowerPoint.dll",
    "src\OKO.Outlook\bin\$Configuration\OKO.Outlook.dll",
    "src\OKO.Outlook\Prompts\Prompt_Email.txt",
    "src\OKO.Outlook\Prompts\Prompt_Review_Draft.txt",
    "src\OKO.Outlook\Prompts\Prompt_Change_Draft.txt"
)

$fileEntries = @()
foreach ($rel in $payloadSources) {
    $srcPath = Join-Path $RepoRoot $rel
    $name = Split-Path -Leaf $srcPath
    $destPath = Join-Path $stageDir $name
    Copy-Item $srcPath $destPath -Force
    $hash = (Get-FileHash $destPath -Algorithm SHA256).Hash.ToLowerInvariant()
    $len = (Get-Item $destPath).Length
    $fileEntries += [ordered]@{
        FileName  = $name
        SizeBytes = $len
        Sha256    = $hash
    }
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
Copy-Item $manifestPath (Join-Path $distDir 'manifest.json') -Force

Add-Type -AssemblyName System.IO.Compression.FileSystem
$payloadZip = Join-Path $setupPayloadDir 'Payload.zip'
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageDir, $payloadZip, [System.IO.Compression.CompressionLevel]::Optimal, $false)

Get-ChildItem -LiteralPath $distDir -Filter 'OKO-*-portable.zip' -File -ErrorAction SilentlyContinue | Remove-Item -Force
$portableZip = Join-Path $distDir "OKO-$Version-portable.zip"
Copy-Item (Join-Path $distDir 'manifest.json') (Join-Path $stageDir 'manifest.json') -Force
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageDir, $portableZip, [System.IO.Compression.CompressionLevel]::Optimal, $false)

# 3. Compile single-file Windows installer OKOSetup.exe with embedded Payload.zip & manifest.json
$setupProj = Join-Path $RepoRoot 'src\OKO.Setup\OKO.Setup.csproj'
Write-Host "Building single-file Windows installer OKOSetup.exe ($Configuration)..."
& $msbuild @buildPrefix $setupProj /t:Rebuild /p:Configuration=$Configuration /p:OkoVersion=$Version /p:OkoBuildDate=$BuildDate /nologo /v:minimal
if ($LASTEXITCODE -ne 0) {
    throw "MSBuild failed for OKO.Setup with exit code $LASTEXITCODE."
}

$setupOut = Join-Path $RepoRoot "src\OKO.Setup\bin\$Configuration\OKOSetup.exe"
$distSetup = Join-Path $distDir 'OKOSetup.exe'
Copy-Item -LiteralPath $setupOut -Destination $distSetup -Force
} finally {
    # Always clean transient staging directory and embedded build artifacts from src/ even on failure
    if (Test-Path -LiteralPath $stageDir) { Remove-Item -LiteralPath $stageDir -Recurse -Force }
    if (Test-Path -LiteralPath $setupPayloadDir) { Remove-Item -LiteralPath $setupPayloadDir -Recurse -Force }
}

Write-Host ""
Write-Host "Build completed cleanly!"
Write-Host "  Installer : $distSetup"
Write-Host "  Portable  : $portableZip"
Write-Host "  Manifest  : $(Join-Path $distDir 'manifest.json')"
