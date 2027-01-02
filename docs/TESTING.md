# Testing and Verification

Build and run tests from local storage (keep `TEMP`/`TMP` and build caches outside OneDrive or SharePoint synced folders).

```powershell
pwsh -NoProfile -File .\scripts\build.ps1
pwsh -NoProfile -File .\scripts\test.ps1 -Integration
pwsh -NoProfile -File .\scripts\validate.ps1
.\dist\OKOSetup.exe --validate
```

Use **PowerShell 7 (`pwsh`)** for `test.ps1 -Integration` and `validate.ps1` (the negative CLI regression checks intentionally inspect non-zero stderr output). `build.ps1` accepts `-DotNetPath` for a local SDK and `-SkipShims` for a fast managed-only inner loop while continuing to target `.NET Framework 4.8` (`AnyCPU`), remapping compilation paths, and omitting Release PDBs. `test.ps1` supports `-List`, `-Filter <pattern>`, `-Hosts <list>`, and `-UseBuildOutputs` (runs safe regressions directly against freshly built DLLs without waiting for `OKOSetup.exe` packaging).

## Current Automated Baseline

- **Unit tests (`OKO.Tests`):** **89 passed, 0 failed**
- **Safe adapter & package integration tests (`OKO.IntegrationTests`):** **48 passed, 0 failed, 0 skipped**
- **Validator regressions (`ValidateRegression.ps1`):** **4 passed, 0 failed** (source, packaged/embedded binaries, neutral package, missing artefact)
- **Installer pre-flight & clean-room audit:** `OKOSetup.exe --validate` (all embedded payloads verified) and `validate.ps1` (**0 findings**, including `src/OKO.ComShim` C++ sources and all 8 native COM shim DLLs)

These safe tests extract a temporary installer payload in `%TEMP%`, load unregistered adapter objects, and inject deterministic faults. They never install/uninstall, alter `HKCU` registrations, start Office, or touch a mailbox.

## What the Safe Suite Covers

- **Excel core, formatting, styles & `OKO LAMBDA`:** Multi-section number formats (coloured DR/CR, arrows, bidirectional bps), `Finance Silent` (49 `Ctrl+1` custom formats with zero Cell Styles or palette edits), `Finance Styles` (26 `__*` styles), first-click setup prompt & remembered preference, `Insert model styles` colour-source chooser (`Page Layout > Colors` overwrite/adopt/styles-only + Custom XML restore backup + 15 built-in overwrites + 27 `_` styles + legacy `A_*` migration), Quick Style backup/rollback/underline signatures, 29-entry `LAMBDA` library rollback & calculated `Show Names`, dedicated `OKO LAMBDA` tab visibility & `<dynamicMenu>` XML validation, `LAMBDA` required/optional parameter extraction and formula builder, unified active-workbook capture to `CustomNameStore`, offline `LambdaPackStore` ZIP SHA-256 verification / tamper rejection / zip-slip blocking / folder linking (verified against `okely-tax-review`), dockable `OkoLambdaSidePaneHost` lifecycle & auto-install insertion, single-quote toggle + multi-area/grouped-sheet reference copy, and `SheetSelectionChange` toggle resets.
- **`OKO XL` audit, visualisation, compare & UI layout:**
  - Unified `ExcelFormulaReferenceParser` (scientific notation, whole-row/col refs, leading-zero IDs, 3D spans, nested structured table refs with apostrophes, `_xlfn.ANCHORARRAY`/`_xlfn.SINGLE` → `#`/`@`, `LET`/`LAMBDA` scoping).
  - `WorkbookRiskAnalyzer` (R1C1 range bundling, iterative Tarjan + BFS circular paths, date-header/cumulative-`SUM` false-positive suppression), `FormulaMapBuilder`, `DependencyGraphBuilder`, `PrecedentDependentTracer`, `WorkbookHygieneAnalyzer`, and CSP-hardened `OfflineDependencyHtmlExporter` (including cross-sheet hidden-formula redaction).
  - Hardened `OpenXmlWorkbookReader` (DTD prohibition, streaming ZIP-bomb byte budgets, canonical OPC duplicate-part rejection, decoy `/vbaProject` detection, OLE2/encrypted & `.xlsb` detection, `XLDAPR` dynamic-array spill preservation, chart-sheet exclusion, `date1904`, `<externalReferences>` `[1]..[N]` ordering, two-pass shared formulas, phonetic `<rPh>` filtering, and UNC/device/reparse-point path blocking).
  - `WorkbookDiffEngine` (Myers `O((M+N)D)` + linear-space Hirschberg LCS alignment, shifted formula projection catching inserted-row repointing bugs, lexical URL/UNC external-link matching, `date1904` diff, zero-tolerance `G17` precision, and live-session vs saved-file parity).
  - Host integration (`ExcelWorkbookSnapshotter` Edit Mode `0x800AC472` abort, literal `"#N/A"` text vs `VT_ERROR` HRESULTs, `JumpToCell` full-path folder isolation, `OnWorkbookClosing` cache eviction, central `SanitizeSpreadsheetCellText` / `SanitizeClipboardText`, `PasteRefToComment`, `OKO.ExcelTaskPaneHost` COM/ActiveX manifest contract, and programmatic **zero-overlap & zero-parent-clipping** WinForms checks on populated `OkoXlSidePaneHost` and `OkoXlWorkbenchForm` across default and minimum widths).
- **Word, PowerPoint & cross-host tools:** Cross-host `WordOpenXmlTableSniffer`, `TableZoneAnalyzer` (Total Row & First Column detection), `Apply Default` / smart `Set Default`, `1st L / Rest R` and `1st L / Rest R / Last L` table column alignment with automatic closing-bracket right spacing for parenthesised negatives, atomic `TablePresetStore`, one-shot `Cell Fill` / `Fill + Text` painters across all 4 hosts (with COM event sink `IDispatch` verification), field-protected Word currency conversion, story-safe table cleanup, alignment cycles, and PowerPoint selected-paragraph bullet offsets.
- **Classic Outlook guards & exports:** Fail-closed `MailOutboxGuard` regressions (transient unsaved compose drafts without Save/Move/Send, post-save Drafts transition, persisted/shared/localised Outbox blocking, `Submitted=True` blocking, unreadable/conflicting state, wrong-window isolation, Explorer folder pre-guard without touching `Selection` or `ActiveInlineResponse`, and mid-flight state-change aborts), `Approval` (current-user `Cc` removal + `[OKO-DO-NOT-SEND-GUARD]` `Bcc` guard with explicit `Resolve()` verification), `Safe Reply All`, `Paste Overwrite`, UTF-8 detached prompt `.msg` read-back verification, in-Outlook `.txt`/`.md` **Load Prompts**, `WindowsFolderPicker` (`IFileOpenDialog`), and stateless `OutlookTaskbarBadgeCleaner`.
- **Ribbon XML, in-Ribbon `OKO Settings`, native COM shims & Wave 1 security/speed hardening:** All host RibbonX schemas, unique control IDs, XML 1.0 control-char stripping, `OKO_HEADLESS` isolation gates, atomic store locking, shared `LocalPathGuard` path/ADS/UNC/reparse-point blocking, deep-nested M365 formula normalization, Open XML `<definedName>` / hidden-column bitmap / array propagation caps, HTML `<head>` quarantine & `VerifyPromptExportHtml`, formula-trigger sheet-name quoting & UNC/cloud-host link checks, prose-note rejection in `NumericColumnAnalyzer`, `OkoDiagnostics` 200-entry ring buffer, `PrecedentDependentTracer` reverse-index parity, `OKOSetup.exe` CLI invalid-flag exit code `2`, clipboard apostrophe formula sanitization, Outlook `Resolve()` fail-closed Bcc guard verification, in-Ribbon `OKO Settings` live Brand Profile import/reset & Time Zone reload with `IRibbonUI.Invalidate()` across all 4 hosts, portable ZIP native COM shim verification (PE machine headers `0x8664`/`0x014C`, ASLR/DEP/CFG flags, all 4 COM exports, embedded `LoadTypeLibEx`, and live in-process `IDTExtensibility2` COM activation), two-stage CI `-StageUnsignedDllsDir` / `-SignedDllsDir` repacking, and redacted external denylist detection in source, portable ZIP, and embedded installer payloads.

## Disposable Office API Tests (`-DirectOffice`)

```powershell
# Close selected target Office apps first; never force-close user documents.
pwsh -NoProfile -File .\scripts\test.ps1 -Integration -DirectOffice
# Or target a single host:
pwsh -NoProfile -File .\scripts\test.ps1 -Integration -DirectOffice -Hosts excel
```

Creates disposable Excel, Word, and PowerPoint instances with unregistered add-in objects in memory to exercise real Office COM APIs (including all 29 Excel `LAMBDA` formulas, live style ordering, and native conditional formats). Outlook draft formatting runs against a disposable standalone Word document without opening Outlook or any mailbox.

## Full Install/Uninstall Tests (`-LiveOffice`)

```powershell
pwsh -NoProfile -File .\scripts\test.ps1 -Integration -LiveOffice -OutlookProfile 'OkoDisposableTest'
```

Installs and uninstalls real `HKCU` registrations. Run **only** inside a separate disposable Windows account or VM with no existing OKO installation, all Office apps closed, and an offline disposable Outlook MAPI profile (never send or queue test mail in a live mailbox).

## Clean-Room Audit (`validate.ps1`)

`scripts\validate.ps1` scans source files, Release outputs, the portable ZIP, and `OKOSetup.exe`'s embedded `Payload.zip` for absolute paths, personal identities, secrets, and any private terms derived from a local user profile or an external `-DenyListPath` JSON file (`{"terms":["private value"]}`). Matching private terms are redacted in reports. Use `-SourceOnly` to audit before building.

## Enterprise & Endpoint Verification Checklist

Automated tests prove code, adapter, and layout correctness; before broad rollout on a managed corporate endpoint, verify these environment-specific items on a test machine:

- **Startup & signing policy:** Confirm unsigned (or internally signed) DLLs load with `LoadBehavior=3` under your endpoint's WDAC / AppLocker / Office Trust Center policy (64-bit and, if used, 32-bit Office).
- **Outlook startup & Resiliency:** Launch Classic Outlook and inspect Event Viewer (`Application` log, Event ID `45`) to confirm normal load time and no Resiliency disablement.
- **Live unsaved compose & Outbox safety:** Create a new recipient-free Outlook draft, run `Format Selection` before saving (verify it succeeds without saving or moving), then discard unsaved. Never queue or send real test mail.
- **Live Approval, Prompt export & Save Folder:** On a non-sensitive email, verify `Approval` creates a separate unsent draft with `[OKO-DO-NOT-SEND-GUARD]` in `Bcc` and attachments intact, `Save Folder` opens the standard Windows picker, and `Clear Taskbar Badge` clears any stuck overlay cleanly.
- **Live Excel `OKO XL` & Compare:** Open a local or OneDrive/SharePoint workbook, dock the Audit Side Pane, verify double-click jump, and run Compare against a saved `.xlsx` file.
- **Clean reinstall preservation:** Re-run `OKOSetup.exe --install` and confirm existing `%LOCALAPPDATA%\OKO\profile.json`, `settings.json`, `table-presets.json`, and `Prompts\` remain intact with no duplicate Ribbons.
