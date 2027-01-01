# AGENTS.md

Guide for automated coding agents and contributors working in this repository.

## 1. Repository Architecture

OKO is a zero-dependency, offline, per-user (`HKCU`) COM add-in suite for Windows Desktop Microsoft Office (Excel, Word, PowerPoint, and Classic Outlook), targeting `.NET Framework 4.8` (`AnyCPU`) with optional native C++ COM shims (`x64` / `x86`).

| Project / Folder | Purpose |
|---|---|
| `src/OKO.Core/` | Host-independent pure logic: number formats (`Excel/NumberFormatEngine.cs`), references (`Excel/ReferenceFormatter.cs`), OKO XL audit/visualisation/compare (`Excel/Audit/`), Outlook draft/prompt/column helpers (`Outlook/`), profiles, table presets, settings, time zones, in-memory diagnostics (`OkoDiagnostics.cs`), and shared path/timezone helpers (`Shared/`). |
| `src/OKO.ComInterop/` | Late-bound Office COM interop (`ComHelper.cs`, `ComEventSink.cs`, `OfficeComConstants.cs`), cross-host Word/Outlook table formatting bridge (`WordTableFormatBridge.cs`), and shared WinForms dialogs (`Dialogs/`). |
| `src/OKO.Excel/` | Excel COM add-in (`ExcelAddIn.cs`, `ExcelController.cs`, `ExcelFormatCommands.cs`, `ExcelStyleCommands.cs`, `ExcelLambdaCommands.cs`), plus OKO XL side pane and workbench (`Audit/`). |
| `src/OKO.Word/` | Word COM add-in (`WordAddIn.cs`, `WordController.cs`, `WordTableAndBulletCommands.cs`). |
| `src/OKO.PowerPoint/` | PowerPoint COM add-in (`PowerPointAddIn.cs`, `PowerPointController.cs`, `PowerPointTableFormatBridge.cs`, `PowerPointTableAndBulletCommands.cs`). |
| `src/OKO.Outlook/` | Classic Outlook COM add-in (`OutlookAddIn.cs`, `OutlookController.cs`, `OutlookDraftFormatter.cs`, `OutlookWordEditorCommands.cs`, `OutlookExportAndApprovalCommands.cs`, `OutlookCopyDetailsCommands.cs`, `MailOutboxGuard.cs`). |
| `src/OKO.ComShim/` | Native C++ COM shims (`OkoComShim.cpp`, `.idl`, `.rc`, `.def`) for zero-`.exe` Office COM Add-in loading (`x64` and `x86`). |
| `src/OKO.Setup/` | Single-file per-user installer (`OKOSetup.exe`) embedding `Payload.zip` + `manifest.json`. Links `src/OKO.Core/Shared/LocalPathGuard.cs` and `TimeZoneLabelCatalog.cs` directly so there is no runtime DLL dependency. |
| `tests/OKO.Tests/` | Zero-dependency unit tests (`OKO.Tests.exe`). |
| `tests/OKO.IntegrationTests/` | Safe fault-injection host adapter regressions (`SafeRegressionTests.cs`), CLI/package checks (`ValidateRegression.ps1`), and optional `-DirectOffice` / `-LiveOffice` suites. |
| `scripts/` | Build (`build.ps1`, `build-shims.ps1`), test (`test.ps1`), and static/package validation (`validate.ps1`). |

## 2. Hard Invariants (Never Violate)

1. **Zero third-party packages:** No NuGet packages, no Office PIAs, no VSTO runtime. Use only `.NET Framework 4.8` BCL assemblies and late-bound COM (`dynamic` / `IDispatch`).
2. **100% offline, zero telemetry:** No outbound HTTP/socket calls, no update checks, no telemetry, and no disk diagnostic logs. Runtime diagnostics live only in the in-memory `OkoDiagnostics` ring buffer (copied on demand via `Build info`).
3. **Per-user (`HKCU`) only:** Never write to `HKLM`, `Program Files`, or require elevation. Never hijack `HKCU\Software\Classes\Interface\{B65AD801-ABAF-11D0-BB8B-00A0C90F2744}` (`IDTExtensibility2`).
4. **Legacy non-SDK `.csproj` files:** Every `.csproj` uses `ToolsVersion="15.0"` with explicit `<Compile Include="..." />` entries. Whenever you add, rename, or remove a `.cs` file, update the corresponding `.csproj` file in the same edit.
5. **Local path safety:** Route all user-supplied local file paths through `OKO.Shared.LocalPathGuard` (rejects UNC, mixed-slash UNC, `\??\`, ADS colons, DOS reserved device names, and reparse points / junctions).
6. **Outlook safety guards:** Keep `MailOutboxGuard` fail-closed. `Approval` and `Safe Reply All` must always add `[OKO-DO-NOT-SEND-GUARD]` (or a validated non-resolvable Bcc guard) to `Bcc`, verify `placeholder.Resolve()` returns `false`, and abort/discard the draft if it resolves or fails.
7. **Deterministic, clean artefacts:** Release builds strip PDBs and remap source paths (`PathMap`). Never embed local user profile paths in binaries, docs, or committed files.
8. **Writing style in user-facing UI and docs:** Avoid em dashes (`\u2014`) in user-facing text and documentation. Do not reference legacy Office macro formats (`.dotm`, `.xlam`, `.ppam`, VBA) or VSTO/PIAs in user-facing docs.
9. **Never force-close Office:** Do not terminate running `EXCEL`, `WINWORD`, `POWERPNT`, or `OUTLOOK` processes during local testing or installation.

## 3. Fast Development Inner Loop

```powershell
# Fast managed-only build (~3-5s; skips C++ shims and OKOSetup packaging)
pwsh -NoProfile -File .\scripts\build.ps1 -Configuration Release -SkipShims

# List or filter unit tests
pwsh -NoProfile -File .\scripts\test.ps1 -List
pwsh -NoProfile -File .\scripts\test.ps1 -Filter ReferenceFormatter

# Run filtered safe integration regressions directly against freshly built DLLs
pwsh -NoProfile -File .\scripts\test.ps1 -Integration -UseBuildOutputs -Filter SafeReplyAll
pwsh -NoProfile -File .\scripts\test.ps1 -Integration -UseBuildOutputs -Hosts outlook
```

## 4. Pre-Commit Verification Checklist

Before committing or opening a pull request, run the full verification pipeline:

```powershell
pwsh -NoProfile -File .\scripts\build.ps1 -Configuration Release
pwsh -NoProfile -File .\scripts\test.ps1 -Configuration Release -Integration
.\dist\OKOSetup.exe --validate
pwsh -NoProfile -File .\scripts\validate.ps1
```

`scripts\validate.ps1` must finish with `0 findings`. Clean up untracked build artefacts (`dist/`, `src/OKO.Setup/Payload/`, `bin/`, `obj/`) before pushing.
