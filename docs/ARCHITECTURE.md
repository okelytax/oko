# OKO Architecture

## 1. Component Overview

OKO is built as four **application-level native COM Add-ins** (`IDTExtensibility2` + `IRibbonExtensibility`) targeting `.NET Framework 4.8` (`AnyCPU`), backed by two shared internal libraries and a single-file installer:

| Project | Role | Office COM Dependency |
|---|---|---|
| `OKO.Core` | Pure business logic, catalogs, formatters, table sniffers, Outbox guard, and all `OKO XL` analysis/compare engines | **None** (100% unit-testable) |
| `OKO.ComInterop` | Self-contained COM interfaces, `IConnectionPoint` event wrappers, Win32 clipboard/folder helpers, shared Word/Outlook table bridge, and high-DPI WinForms dialogs | Minimal Win32 / COM |
| `OKO.Excel` | Excel COM add-in (`OKO.ExcelAddIn`) + per-user ActiveX Custom Task Panes (`OKO.ExcelTaskPaneHost` for `OKO XL`, `OKO.ExcelLambdaPaneHost` for `OKO LAMBDA`) | Late-bound Excel COM |
| `OKO.Word` | Application-level Word COM add-in (`OKO.WordAddIn`) | Late-bound Word COM |
| `OKO.PowerPoint` | PowerPoint COM add-in (`OKO.PowerPointAddIn`) | Late-bound PowerPoint COM |
| `OKO.Outlook` | Classic Outlook COM add-in (`OKO.OutlookAddIn`) | Late-bound Outlook + WordEditor COM |
| `OKO.ComShim` | Thin static-CRT (`/MT`) native C++ COM shims (`4 x64 + 4 x86`, embedded TypeLibs, `HKCU`-only `DllRegisterServer`) for zero-`.exe` installation via Office **COM Add-ins → Add…** | Win32 / COM (`mscoree.dll` via `LOAD_LIBRARY_SEARCH_SYSTEM32`) |
| `OKO.Setup` | Single-file per-user Windows installer (`OKOSetup.exe`) embedding `Payload.zip` and SHA-256 `manifest.json` | None |

### Key Capabilities by Layer

- **`OKO.Core`:**
  - *Excel formatting & modeling:* Multi-section number-format parser/transformer, 49-format Finance Silent (`Ctrl+1`) catalog, 26 `__` finance & 27 `_` model style catalogs, 12-slot `Page Layout > Colors` theme mapper, 29-entry `LAMBDA` defined-name catalog with parameter-signature extraction and call-formula builder, `CustomNameStore`, offline `LambdaPackStore` (ZIP SHA-256 verification + local folder linking for `okely-tax-review` and other packs), `LambdaRibbonMenuBuilder` (`<dynamicMenu>` CustomUI XML), and range-link / Threaded Comment reference formatter.
  - *`OKO XL` audit & compare engines:* Unified sheet-aware `ExcelFormulaReferenceParser`, `WorkbookRiskAnalyzer` (smart R1C1 bundling + iterative Tarjan circular-path detection), `FormulaMapBuilder`, `DependencyGraphBuilder`, `PrecedentDependentTracer`, `WorkbookHygieneAnalyzer`, CSP-hardened `OfflineDependencyHtmlExporter`, streaming DTD/ZIP-bomb-hardened `OpenXmlWorkbookReader` (canonical OPC uniqueness, dynamic-array `XLDAPR` awareness, `date1904`, `.xlsm` embedded code SHA-256 hashing), and shift-aware `WorkbookDiffEngine` (Myers `O((M+N)D)` + linear-space Hirschberg LCS).
  - *Shared & Outlook core:* Configurable civil-time/UTC service (`TimeService` + shared `TimeZoneLabelCatalog`), unified `LocalPathGuard` (linked directly into `OKO.Setup` to avoid drift), in-memory 200-entry `OkoDiagnostics` ring buffer (zero disk logs), JSON/`OfficeProfile.ini` loader (UNC-blocked), WCAG contrast engine, cm-to-pt & bullet geometry, alignment state machines, currency-amount converter, cross-host table sniffer & atomic preset store (`WordOpenXmlTableSniffer`, `TableZoneAnalyzer`, `TablePresetStore`), numeric-column & closing-bracket indent analyser (`NumericColumnAnalyzer`), one-shot `CellColorPainterState`, fail-closed `MailOutboxGuard`, Outlook draft formatter planner, and editable `.txt`/`.md` prompt templates with untrusted-source plain-text and HTML boundary verification.
- **`OKO.ComInterop`:** Self-contained COM definitions (`IDTExtensibility2`, `IRibbonExtensibility`, `ICustomTaskPaneConsumer`), shared `OfficeComConstants`, O(1) `ComIdentitySet` deduplication, `ComEventSubscription`, transient `WordSelectionEventsSink` (advised only while cell painter is armed), Win32 `HWND_MESSAGE` Unicode clipboard helper, `SHGetKnownFolderPath(FOLDERID_Downloads)`, native Windows `IFileOpenDialog` (`FOS_PICKFOLDERS`) folder picker, shared `WordTableFormatBridge` (single-pass table styling + `1st L / Rest R` column alignment with bracket-negative spacing), and high-DPI WinForms dialogs (including the shared in-Ribbon `OkoSettingsDialog` and `Build info` with on-demand `Copy Diagnostics`).
- **`OKO.Excel`:** Compact `Home` shortcuts + full `OKO` tab + dedicated `OKO LAMBDA` tab (dockable `OkoLambdaSidePaneHost` Function Panel, live `Install Name` and `Extension Packs` `<dynamicMenu>` catalogs, unified `Add New Name from Workbook`, and name lifecycle commands) + opt-in `OKO XL` tab (pairing the dockable `OkoXlSidePaneHost` with the wide `OkoXlWorkbenchForm` for Formula Map, Dependency Graph, and Live-Excel/File Compare), 9 native `<contextMenus>`, chunked read-only `ExcelWorkbookSnapshotter`, and formula-injection-sanitised `ExcelAuditReportExporter`.
- **`OKO.Word` / `OKO.PowerPoint` / `OKO.Outlook`:** Late-bound RibbonX controllers sharing `OKO.Core` and `OKO.ComInterop`. Classic Outlook hosts four context-specific Ribbons (`Mail.Compose`, `Explorer`, `Mail.Read`, `Appointment`), detached `.oft`/`.msg` Approval and Prompt exports, and stateless on-demand `OutlookTaskbarBadgeCleaner` (`ITaskbarList3::SetOverlayIcon`).
- **`OKO.ComShim`:** Compiles 4 `x64` (`OKO.<App>.x64.dll`) and 4 `x86` (`x86\OKO.<App>.x86.dll`) native COM shim DLLs packaged inside `OKO-<version>-portable.zip`. Each shim statically links the CRT (`/MT`, zero VC++ redistributable), enables `/GS`, `/guard:cf`, `/DYNAMICBASE`, `/NXCOMPAT`, `/DEPENDENTLOADFLAG:0x800`, `/BREPRO`, and `/DEBUG:NONE` (`/HIGHENTROPYVA` + `/CETCOMPAT` on x64, `/SAFESEH` on x86), embeds a per-host `1 TYPELIB` for Office's **COM Add-ins → Add…** picker, registers strictly under `HKCU` without overriding Office's `IDTExtensibility2` interface key, loads `System32\mscoree.dll` explicitly via `LOAD_LIBRARY_SEARCH_SYSTEM32`, and when Authenticode-signed enforces same-signer `WinVerifyTrust` + SHA-256 certificate thumbprint matching on the managed target DLL before CLR activation.
- **`OKO.Setup`:** Transactional `MutationJournal` file and `HKCU` registry backup/rollback, legacy and native-shim TypeLib cleanup, user data migration, optional `OKO XL` opt-in toggle (off by default), configurable Windows time zone, and full GUI + CLI.

## 2. Why Native `.NET Framework 4.8` COM Add-ins

- **Full desktop host coverage:** Desktop COM add-ins have direct local access to Classic Outlook `WordEditor` (`UndoRecord`, paragraph/table formatting, native `idMso` controls, Unicode `.msg` export with inline CID attachments, and store-aware Sent/Outbox detection), Word `Fields` / `ListTemplate` geometry, PowerPoint `TextFrame2` insets/bullets, and Excel's 9 `<contextMenus>`, `DisplayGridlines`/`DisplayPageBreaks`, and `Workbook.Styles` `Include*` granularity.
- **Zero external runtime prerequisites:** Pure per-user `HKCU\Software\Classes\CLSID` registration (both 64-bit and 32-bit views) uses `.NET Framework 4.8` built into Windows 10/11 with zero extra runtimes, zero NuGet packages, and zero administrator rights.

### Classic Outlook COM Details

- **Window isolation:** Every Ribbon callback uses `IRibbonControl.Context` to resolve the exact invoking `Inspector` (`Class == 35`) or `Explorer` (`Class == 34`).
- **Draft safety (`MailOutboxGuard`):** Unsaved compose drafts whose `Parent` transiently reports Outbox are allowed only when `Submitted=False`, `Sent=False`, `EntryID` is positively readable and empty, and the invoking window is verified as the matching compose `Inspector` (`WordEditor` active) or inline response in a non-Outbox `Explorer`. Persisted Outbox items, `Submitted=True`, and unreadable states fail closed. Outbox-sensitive `Explorer` paths inspect `CurrentFolder` before accessing `Selection` or `ActiveInlineResponse`.
- **Resiliency & statelessness:** `OnConnection` defers COM event hook setup to `OnStartupComplete` (or immediately on `ext_cm_AfterStartup`). `Clear Taskbar Badge` runs strictly on demand with zero background hooks, tray icons, or Outlook setting changes.

## 3. System Prerequisites

1. **Windows 10 (1903+)** or **Windows 11** (includes `.NET Framework 4.8`).
2. **Desktop Microsoft Office for Windows** (Microsoft 365, Office 2024, 2021, or 2019; 64-bit or 32-bit; Classic Outlook for Outlook features).
3. Install via **`OKOSetup.exe`** per user (no administrator elevation required), or load the matching native COM shim (`OKO.<App>.x64.dll` / `x86\OKO.<App>.x86.dll`) from `OKO-<version>-portable.zip` directly via Office's **COM Add-ins → Add…** dialog.

## 4. Clean-Room & Security Controls

- **Deterministic builds:** `Directory.Build.props` enables `<Deterministic>true</Deterministic>`, remaps workspace paths to `/oko/` via `<PathMap>`, and omits PDBs (`<DebugType>none</DebugType>`) in Release builds.
- **Per-user data isolation:** State lives under `%LOCALAPPDATA%\OKO\` (`settings.json`, `profile.json`, `table-presets.json`, `table-clipboard.json`, `custom-names.json`, `lambda-packs.json`, `packs\`, `Prompts\Prompt_*.txt`/`.md`), overridable via `OKO_DATA_DIR` for disposable tests. Headless automation hooks (`IsIsolatedTestSession`) activate only when both `OKO_HEADLESS=1` and a `%TEMP%` `OKO_DATA_DIR` are set.
- **Input & file hardening:** All XML parsing prohibits DTDs and external entities (`DtdProcessing.Prohibit`, `XmlResolver = null`), Ribbon dynamic labels strip XML 1.0 control characters, prompt exports quarantine untrusted `<head>` markup and verify both plain-text and HTML security boundaries, and `LocalPathGuard` rejects UNC/SMB (`\\`, `//`, mixed-slash `\/`, `/\`), device/pipe (`\??\`, `\\?\`, `\\.\`), NTFS Alternate Data Streams (`:`), DOS reserved device names, and reparse points to prevent outbound NTLM leaks and symlink attacks.
- **Clean-room audit:** `scripts\validate.ps1` audits source files, built binaries, portable archives, and the embedded installer payload for prohibited patterns and optional external private denylists.

## 5. External Profiles, Reinstalls & Enterprise IT Notes

### External Profiles and Clean Reinstalls
At startup, OKO resolves branding in strict order:
1. `OKO_PROFILE_PATH` environment variable (if set).
2. `ProfilePath` saved in `%LOCALAPPDATA%\OKO\settings.json` (when pointing to a validated local `.json` or `.ini` file).
3. `%LOCALAPPDATA%\OKO\profile.json` (imported via in-Ribbon **OKO Settings** or `OKOSetup.exe`).
4. `%LOCALAPPDATA%\OKO\OfficeProfile.ini` or legacy roaming `%APPDATA%\Okely\OfficeFormaters\OfficeProfile.ini` (`Schema=1`).
5. Built-in **Neutral** defaults (Brand Colour controls hidden).

Reinstalling or upgrading via `OKOSetup.exe` preserves existing profiles, `settings.json`, saved table presets, and custom prompts under `%LOCALAPPDATA%\OKO\` unless `--purge-settings` is explicitly passed on uninstall. Prior per-user registrations are cleaned up automatically during install so duplicate Ribbons do not occur.

### Managed Enterprise Endpoints
- **Per-user `HKCU` scope:** Installation writes only to `%LOCALAPPDATA%\OKO\bin` and `HKCU\Software\Classes` / `HKCU\Software\Microsoft\Office\*\Addins` (both 64-bit and 32-bit registry views). No `HKLM` keys or admin privileges are required.
- **Endpoint controls & code signing (SmartScreen / WDAC / AppLocker / Trust Center):** See [SECURITY.md](../SECURITY.md) for the SignPath Foundation two-stage CI signing pipeline (`OKO.*.dll`, native shims, and `OKOSetup.exe`) and current release signing status. On managed corporate endpoints, IT teams can verify `SHA256SUMS.txt` or review and sign binaries from source under internal policy. If Office Trust Center enforces *Require Application Add-ins to be signed by Trusted Publisher*, unsigned builds will not load until signed.
- **Outlook Resiliency:** Check Windows Event Viewer (`Application` log, source `Outlook`, Event ID `45`) and `HKCU\Software\Microsoft\Office\16.0\Outlook\Resiliency` if Classic Outlook ever disables or slows down an add-in on startup.
