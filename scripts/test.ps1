[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [switch]$Integration,
    [switch]$LiveOffice,
    [switch]$DirectOffice,
    [string]$Hosts = 'all',
    [string]$OutlookProfile = '',
    [string]$Filter = '',
    [switch]$List,
    [switch]$UseBuildOutputs
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot

if (-not $Integration -or [string]::IsNullOrWhiteSpace($Filter)) {
    Write-Host '=== 1. Unit Tests ==='
    $unitExe = Join-Path $RepoRoot "tests\OKO.Tests\bin\$Configuration\OKO.Tests.exe"
    if (-not (Test-Path $unitExe)) {
        throw "Unit test binary not found at $unitExe. Run scripts\build.ps1 first."
    }
    $unitArgs = @()
    if ($List) { $unitArgs += '--list' }
    if (-not [string]::IsNullOrWhiteSpace($Filter)) { $unitArgs += @('--filter', $Filter) }
    & $unitExe @unitArgs
    $unitExit = $LASTEXITCODE
    if ($unitExit -ne 0) {
        exit $unitExit
    }
}

if ($Integration) {
    Write-Host ''
    Write-Host '=== 2. Integration Tests (safe adapters by default) ==='
    $intExe = Join-Path $RepoRoot "tests\OKO.IntegrationTests\bin\$Configuration\OKO.IntegrationTests.exe"
    $setupExe = Join-Path $RepoRoot 'dist\OKOSetup.exe'
    if (-not (Test-Path $intExe)) {
        throw "Integration test runner not found at $intExe. Run scripts\build.ps1 first."
    }
    if (-not $UseBuildOutputs -and -not $List -and -not (Test-Path $setupExe)) {
        throw 'dist\OKOSetup.exe not found. Run scripts\build.ps1 first (or pass -UseBuildOutputs for fast inner-loop runs).'
    }
    $intArgs = @('--hosts', $Hosts)
    if (Test-Path $setupExe) { $intArgs += @('--setup-exe', $setupExe) }
    if ($UseBuildOutputs) { $intArgs += @('--repo-root', $RepoRoot, '--configuration', $Configuration) }
    if ($LiveOffice) { $intArgs += '--live-office' }
    if ($DirectOffice) { $intArgs += '--direct-office' }
    if ($List) { $intArgs += '--list' }
    if (-not [string]::IsNullOrWhiteSpace($Filter)) { $intArgs += @('--filter', $Filter) }
    if (-not [string]::IsNullOrWhiteSpace($OutlookProfile)) {
        $intArgs += @('--outlook-profile', $OutlookProfile)
    }
    & $intExe @intArgs
    $integrationExit = $LASTEXITCODE
    if ($integrationExit -ne 0) { exit $integrationExit }
    if (-not $List -and [string]::IsNullOrWhiteSpace($Filter) -and -not $UseBuildOutputs) {
        & (Join-Path $RepoRoot 'tests\OKO.IntegrationTests\ValidateRegression.ps1')
    }
}
