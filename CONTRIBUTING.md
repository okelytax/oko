# Contributing to OKO

Thank you for helping improve OKO. OKO is open source under the MIT licence and is built to stay small, offline, auditable, and safe for everyday finance, tax, and corporate Office work.

## Prerequisites

- Windows 10 or Windows 11
- Visual Studio 2022 or Visual Studio Build Tools with:
  - `.NET Framework 4.8` targeting pack and MSBuild
  - Desktop development with C++ (required for building the native COM shims in `src/OKO.ComShim`)
- PowerShell 7 (`pwsh`)

## Development Workflow

1. **Build managed projects quickly while iterating:**
   ```powershell
   pwsh -NoProfile -File .\scripts\build.ps1 -Configuration Release -SkipShims
   ```
2. **Run targeted unit or safe adapter integration tests:**
   ```powershell
   pwsh -NoProfile -File .\scripts\test.ps1 -Filter NumberFormat
   pwsh -NoProfile -File .\scripts\test.ps1 -Integration -UseBuildOutputs -Filter Excel
   ```
3. **Run the full build, test suite, and static/package validator before opening a PR:**
   ```powershell
   pwsh -NoProfile -File .\scripts\build.ps1 -Configuration Release
   pwsh -NoProfile -File .\scripts\test.ps1 -Configuration Release -Integration
   .\dist\OKOSetup.exe --validate
   pwsh -NoProfile -File .\scripts\validate.ps1
   ```

## Core Design Rules

- **Zero third-party packages:** Do not introduce NuGet packages, Office PIAs, or external runtime dependencies.
- **Strictly offline:** Do not add network calls, update checkers, or telemetry.
- **Per-user only (`HKCU`):** Installer and shim registration must never require Administrator rights or touch `HKLM`.
- **Explicit `.csproj` entries:** The solution uses non-SDK `.NET Framework 4.8` project files. Add any new `.cs` file to its `.csproj` explicitly.
- **Test your changes:** Add unit tests in `tests/OKO.Tests/` for pure logic and safe fault-injection tests in `tests/OKO.IntegrationTests/SafeRegressionTests.cs` for COM host adapter behaviour.
- **Never commit build outputs or local paths:** Keep `dist/`, `bin/`, `obj/`, and personal `profile.json` files out of Git.

For deeper architecture notes and subsystem entry points, see [AGENTS.md](AGENTS.md), [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md), and [docs/TESTING.md](docs/TESTING.md).
