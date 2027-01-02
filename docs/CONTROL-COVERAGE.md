# OKO Control Coverage & Visual Feature Guide

This guide maps every section and control I built across **Excel** (`OKO` and `OKO XL`), **Word**, **PowerPoint**, and **Classic Outlook** to its host contexts and test coverage. Duplicate Ribbon placements share one command implementation and synchronised state.

## 1. Shared Behaviour (All Four Hosts)

| Capability | Supported Contexts | Test Coverage |
|---|---|---|
| Selection & invoking-window isolation | Excel, Word, PowerPoint, Classic Outlook | Unit + Integration |
| Host Undo / `UndoRecord` grouping | Word (`UndoRecord`), PowerPoint (`StartNewUndoEntry`), Outlook (`WordEditor.Application.UndoRecord`); Excel warns + writes a workbook backup sheet before COM mutations that clear Undo | Integration |
| Profile colours (`Text` & `Fill` toggles + 9 swatches: `Primary`, `Accent`, `Highlight`, `Dark accent`, `Light accent`, `Bright accent`, `Positive`, `Negative`, `Ink`) | Excel (`OKO` + `Home`), Word (`OKO`), PowerPoint (`OKO` + `Home`), Classic Outlook (Compose + Inline Reply); hidden until a valid external brand profile is loaded | `ProfileAndColorTests` + Integration |
| Configurable civil time & UTC | Defaults to Windows system time zone (configurable via in-Ribbon **OKO Settings** or `OKOSetup.exe` with optional short label); `Date` & `Time (<zone>)` on all 4 hosts; `Zulu (UTC)` on Excel; `UTC` & `Zulu (UTC)` on Classic Outlook | `TimeServiceTests` + `ProfileAndColorTests` + `SafeRegressionTests` |
| In-Ribbon `OKO Settings` (Brand Profile `.json` / Schema=1 `.ini` import/reset and civil Time Zone configuration with instant Ribbon refresh) | Excel (`OKO > Tools > Advanced > OKO Settings…`), Word (`Tools > Settings`), PowerPoint (`Tools > Settings`), Classic Outlook (`Explorer > Current Time & About > Settings`) | `ProfileAndColorTests` + `SafeRegressionTests` |
| Cross-Host Table Formats (`Apply Default`, smart `Set Default` sniffer for All or per-app defaults, `Copy Format`, `Paste Format`, dynamic `Table Presets`; sniffs distinct Total Row & First Column; automatic numeric right-alignment with closing-bracket spacing) | Word, PowerPoint, Classic Outlook (`Mail.Compose` + `Explorer` inline reply); stored in `%LOCALAPPDATA%\OKO\table-presets.json` | `TableFormatTests` + `OutlookCoreTests` + `SafeRegressionTests` |
| Table Column Alignment (`1st L / Rest R` and `1st L / Rest R / Last L` with automatic closing-bracket right spacing for parenthesised negatives) | Excel (`OKO` + `Home > Alignment`), Word (`Paragraph & Alignment`), PowerPoint (`Paragraph & Alignment`), Classic Outlook (`Bullets & Position` + `Table & Padding`) | `GeometryAndAlignmentTests` + `OutlookCoreTests` + `SafeRegressionTests` |
| One-shot Cell Colour Painter (`Cell Fill` and `Fill + Text` toggles; sniffs effective fill/No-Fill and text colour, pastes on next click, and auto-disarms) | Excel (`OKO > Cell Paint` + `Home > More`), Word (`Table Formats`), PowerPoint (`Table Formats`), Classic Outlook (`Table Tools` + `Table & Padding`) | `CellColorPainterTests` + `SafeRegressionTests` |
| Unicode clipboard copy & `Build info` | All hosts (`ClipboardHelper` + offline 200-entry in-memory `OkoDiagnostics` ring buffer with on-demand `Copy Diagnostics` button; zero disk logs) | Unit + Integration |

## 2. Excel (`OKO.Excel`: `OKO` Tab & `Home` Shortcuts)

**Excel `Home` tab (`OKO Formats` & `OKO Tools`):**
![Microsoft Excel Home tab showing OKO Formats and OKO Tools](images/excel-home-ribbon.png)

**Excel `OKO` tab:**
![Microsoft Excel OKO tab](images/excel-oko-ribbon.png)

Key `Home` & style behaviours:
- **Compact `Home` shortcuts:** `OKO Formats` sits after `Number` (`Thousands`, `Millions`, `Unscaled`, `Decimals`, `Negatives`, `Percent`, `Zeros`, `Alignment`, `More`), `Profile Colours` sits after `Styles` when a brand profile is loaded, and `OKO Tools` sits on the right (`Flags`, `Colour Scale`, `Clear All`, `Add Names`, `Finance Styles`, `Finance Silent`, `Prepare and Save`, `Gridlines`, `Inspect`). Moving to another cell resets click toggles and refreshes dynamic labels.
- **Silent formats vs Cell Styles:** `Finance Silent (Ctrl+1)` registers **49** custom finance number formats (monochrome and 4-section coloured variants, including `b` and `bn`) without adding Cell Styles or changing workbook palette slots; `Finance Styles (__*)` adds **26** number-format-only `__` styles.
- **Model Styles & Gallery Order:** Native Cell Styles orders all **26** `__` financial formats before all **27** `_` model styles, with WCAG 2.1 AA contrast enforcement (≥ 4.5:1 text / ≥ 3.0:1 borders).
- **Theme & built-in style safety:** `Insert model styles` offers a live-swatch colour-source chooser (overwrite `Page Layout > Colors`, adopt workbook theme colours, or apply OKO colours to styles only), overwrites Excel's 15 overlapping built-in model styles with a Custom XML restore backup, and migrates/removes legacy `A_*` styles on unprotected workbooks.

| Section | Controls / Options | Contexts | Test Coverage |
|---|---|---|---|
| Number formats & Scope | `Scope` (`Selection`, `Table Column`, `Pivot Value Field`), `Thousands`, `Millions`, `Billions` (`b` / `bn` / no suffix / unscaled), `Trillions`, `Unscaled`, `Decimals`, `Date`, `Negatives`, `Currency`, `Percent` (`0.00%` → `0%` → `0.0%`), `Zeros` (`0`, `Dash`, `Nil`, `Blank`, `Mixed`) | `OKO` tab + `Home` (`OKO Formats`) | `ExcelCoreTests` + `SafeRegressionTests` + `ExcelIntegrationTests` |
| `More` & Explicit Formats | `Suffix case (m / M)`, `Suffix spacing`, `Debit / Credit labels`, `Movement arrows`, `Basis points…` (with `OKO_Bps_Recovery`), `Centre Across`, `Finance Default`, `General`, `Number 0/2 dp`, `Currency 0/2 dp`, `Percent 0/2 dp`, `ISO Date`, `Convert amounts to text…` (preview + `OKO_Convert_Backup`), `Replace matching formats`, `All sheets` | `More` menu (`OKO` & `Home`) | `ExcelCoreTests` + `TableCleanupAndCurrencyTests` + `ExcelIntegrationTests` |
| Model Styles | Native `CellStylesGallery`, `Finance Formats` (`Finance Silent (Ctrl+1)`, `Finance Styles (__*)`, first-click prompt reset), `Insert model styles` (colour-source chooser + 15 built-in overwrites + 27 `_` styles + legacy `A_*` migration), `Style Options` (`Reset Cells to Workbook Normal`, `Reset Cells to Blank Excel Default`, `Apply Brand to Built-in Styles`, `Restore Built-in Excel Styles`), `Headings` (`Title`, `H1`–`H4`, `Table`), and `Model Roles` (`Input`/`Output`/`Calculation`, `Same-sheet`/`Other-sheet`/`External-workbook`, `Check Cell`/`Note`/`Explanatory Text`, `Normal`/`Total`/`Other roles`, `Good`/`Neutral`/`Bad`) | `OKO` tab; workbook-local | `ExcelCoreTests` + `ProfileAndColorTests` + `SafeRegressionTests` + `ExcelIntegrationTests` |
| Alignment | `Centre Across`, `Top Left`, `Centre`, `Top Right` (3-step vertical cycles), `1st L / Rest R`, `1st L / Rest R / Last L` (preserves native `WrapText`) | `OKO` tab + `Home` (`Alignment` menu) | `GeometryAndAlignmentTests` + `ExcelIntegrationTests` |
| Cell Paint | One-shot `Cell Fill` and `Fill + Text` painters (`DisplayFormat` sniffing + auto-paste on next cell click) | `OKO` (`Cell Paint`) + `Home` (`More`) | `CellColorPainterTests` + `SafeRegressionTests` |
| Profile Colours | `Text` / `Fill` toggles + 9 swatches (hidden unless brand profile loaded) | `OKO` tab + `Home` (after `Styles`) | `ProfileAndColorTests` |
| Conditional Formats | `Flags` (5-step sign cycle: `+Green/-Red` → `+Green/-Green` → `+Red/-Red` → `+Red/-Green` → `Off`; `0`/blanks unflagged), `Colour Scale` (matching 5-step sign-anchored fills + text movement rules), `Clear All` | `OKO` tab + `Home` (`OKO Tools`) | `ExcelCoreTests` + `ExcelIntegrationTests` |
| Tools & Right-Click | `Inspect`, `Prepare and Save`, `Zulu (UTC)`, `Gridlines`, `Breaks`, `Date`, `Time (<zone>)`, `Workbook palette`, `Copy sheet and cell reference` (single, multi-area, and grouped sheets), `Copy sheet and cell reference & link` (OneDrive/SharePoint `CopyLinkToRange` or local `file:///`), `Copy formula reference`, `Paste reference & link to comment` (Threaded Comments/replies + safe legacy-Note confirmation), `Single quotes around sheet name`, `Show OKO LAMBDA tab`, `Show OKO XL tab`, `OKO Settings…`, `Build info` | `OKO` (`Tools` + `Advanced`), `OKO XL` (`Ref to Comment`), all 9 native `<contextMenus>` | `ExcelCoreTests` + `ExcelAuditCoreTests` + `SafeRegressionTests` + `ExcelIntegrationTests` |

## 2a. Excel LAMBDA Library, Function Panel & Extension Packs (`OKO LAMBDA` Tab)

Dedicated **`OKO LAMBDA`** tab (visible by default; toggleable under **OKO > Tools > Advanced > Show OKO LAMBDA tab**, with the compact `Add Names` shortcut retained on `Home > OKO Tools`). Pairs a native dockable Excel Custom Task Pane (`OKO.ExcelLambdaPaneHost`, with automatic modeless fallback) with dynamic category dropdowns and an offline local Extension Packs loader (`%LOCALAPPDATA%\OKO\packs\`).

| Group | Controls & Capabilities | Surface | Test Coverage |
|---|---|---|---|
| **Insert Function** | `Function Panel` (dockable `OKO.ExcelLambdaPaneHost` with live search, category/installed filters, required vs `[optional]` parameter rows, per-argument `Sel` Excel selection pickers, live formula preview, underlying `LAMBDA` viewer, and auto-install `Insert Function`) | Dockable Excel Side Pane (`OKO.ExcelLambdaPaneHost`) | `WorkbookNameImporterTests` + `SafeRegressionTests` |
| **Install & Add** | `Install Name` (categorised `<dynamicMenu>` listing all 29 built-in names + saved custom names + extension-pack names with live `[OK] ... [Installed]` badges and one-click dependency-ordered install), `Add New Name from Workbook` (unified dialog capturing custom names from the active workbook into your OKO library OR importing names + companion sheets from another open/browsed `.xlsx`/`.xlsm`), `Multi-Select Picker`, `Saved Library` | `OKO LAMBDA` tab + `Home` (`Add Names`) | `ExcelCoreTests` + `WorkbookNameImporterTests` + `SafeRegressionTests` + `ExcelIntegrationTests` |
| **Extension Packs** | `Extension Packs` (dynamic menu for offline local packs such as `okely-tax-review`, offering one-click `Install All Names + Explanatory Sheet`, `Install Standalone LAMBDAs Only`, and individual function install), `Install Pack ZIP...` (offline `manifest.json` SHA-256 verification + zip-slip protection), `Link Pack Folder...`, `Manage Packs...` | `OKO LAMBDA` tab + `%LOCALAPPDATA%\OKO\packs\` | `WorkbookNameImporterTests` + `SafeRegressionTests` |
| **Manage & Audit** | `Show Names` (`OKO_Defined_Names` 8-column audit sheet), `Remove Names` (unused approved built-in, saved, and pack names), `Remove "OKO"` (strip `OKO_` prefix with rollback), `Embed Names` (preview + `OKO_Embedded_Backup`) | `OKO LAMBDA` tab (Microsoft 365 Excel) | `ExcelCoreTests` + `SafeRegressionTests` + `ExcelIntegrationTests` |

## 2b. Excel Audit & Visualisation (`OKO XL` Tab, Opt-In)

`OKO XL` stays strictly read-only on your active model and is off by default (enable in `OKOSetup.exe` or under **OKO > Tools > Advanced > Show OKO XL tab**). It pairs a **dockable Excel Custom Task Pane** (`OKO.ExcelTaskPaneHost`) for **Risks**, **Tracer**, and **Hygiene** with a **wide Visualise & Compare window**.

![Live Microsoft Excel with OKO XL tab, P&L model, and docked Audit Side Pane](images/excel-oko-xl-live.png)

### Dockable Audit Side Pane: Risks, Multi-Level Tracer & Pre-Share Hygiene
![OKO XL Dockable Side Pane: Risks & Sheet Matrix, Multi-Level Precedent Tracer, and Pre-Share Hygiene](images/oko-xl-side-pane-trio.png)

### Interactive 2D Formula Map
![OKO XL Interactive 2D Formula Map highlighting formula patterns and anomaly in P&L!E6](images/oko-xl-formula-map.png)

### Interactive Dependency Graph & Offline HTML5/SVG Map
![OKO XL Desktop Dependency Graph with cross-sheet link drill-down](images/oko-xl-dependency-graph.png)

![OKO XL Offline Interactive HTML5/SVG Dependency Map](images/oko-xl-html-graph.png)

### Workbook Compare (`.xlsx` / `.xlsm` vs Active Excel, or Two Files)
![OKO XL Workbook Compare showing live Excel vs saved file comparison with row-insert shift alignment](images/oko-xl-compare.png)

| Group | Controls & Capabilities | Surface | Test Coverage |
|---|---|---|---|
| **Check & Audit** | `Scan Workbook`, `Scan Active Sheet`, `Pre-Share Hygiene` (hidden/very-hidden sheets, hidden rows/cols, comments, external links, unused/broken names, bloated UsedRange, merged cells), `Circular Refs` (Tarjan SCC + shortest-cycle extraction) | Dockable Excel Side Pane (`OKO.ExcelTaskPaneHost`) | `ExcelAuditCoreTests` + `SafeRegressionTests` |
| **Visualise** | `Formula Map` (2D canvas + hover inspect + click-to-jump), `Dependency Graph` (layered DAG + node/edge drill-down), `Export HTML Graph` (offline CSP-hardened HTML5/SVG), `Export Map Book` (new unsaved 1:1 Excel workbook + Legend) | Wide Visualise & Compare window / Browser / New workbook | `ExcelAuditCoreTests` + `SafeRegressionTests` |
| **Trace** | `Trace Precedents`, `Trace Dependents` (multi-level cross-sheet & Defined Name tree with `[Circular]` markers, configurable depth, and double-click jump) | Dockable Side Pane (`Tracer` tab) | `ExcelAuditCoreTests` + `SafeRegressionTests` |
| **Compare** | `Compare Workbooks` (compare a local `.xlsx`/`.xlsm` file against the currently open live Excel workbook, including unsaved edits, `Book1`, and OneDrive/SharePoint files, or compare two saved files offline, with Myers/Hirschberg LCS row/column shift alignment, `⇄ Swap`, `Active` shortcut, formula/value/structure/name/link diffs, `.xlsm` embedded code SHA-256 check, and Excel Report export with optional hidden-sheet redaction) | Wide Visualise & Compare window (`3. Compare Workbooks`) | `ExcelAuditCoreTests` + `SafeRegressionTests` |
| **Comments & Reports** | `Ref to Comment` (Threaded Comment reference + link paste), `Export Audit Book`, `OKO XL Settings` (allowed constants, nested-IF/length thresholds, numeric tolerance), `Audit Side Pane` toggle | Active cell Comment / New workbook / Side Pane | `ExcelAuditCoreTests` + `SafeRegressionTests` |

## 3. Word (`OKO.Word`)

![Microsoft Word OKO tab with Table Formats and right-aligned numeric columns with closing-bracket spacing](images/word-oko-ribbon.png)

### `Set Default Table` Sniffer (Word, PowerPoint & Classic Outlook)
Clicking **`Set Default`** inside a table sniffs its applied formatting (including distinct Total Row and First Column detection) and lets you save and assign it as default for **All programs** or individual hosts in one dialog. **`Apply Default`** on the ribbon face applies it in one click:

![OKO Set Default Table dialog sniffing the selected table](images/table-set-default-dialog.png)

| Section | Controls / Options | Contexts | Test Coverage |
|---|---|---|---|
| Paragraph & Alignment | `Spacing 0`, `Indent 0`, `Top Left`, `Centre`, `Top Right` (T→M→B vertical cycles starting at Top), `1st L / Rest R`, `1st L / Rest R / Last L` (table column alignment with automatic closing-bracket right spacing for parenthesised negatives) | Selection, paragraphs, table cells, text boxes | `GeometryAndAlignmentTests` + `OutlookCoreTests` + `SafeRegressionTests` + `WordIntegrationTests` |
| Margins | `All 0`, `All 0.01`, `Set`, `Top +0.01`, `Bottom +0.01`, `L/R +0.01` | Selected cells, whole table, text boxes | `GeometryAndAlignmentTests` + `WordIntegrationTests` |
| Bullets | `Reset 0/0.1`, `Bullet ±0.1`, `Gap ±0.1`, `Off` (retains indents), `Profile default` (brand profile only) | Active paragraphs / text boxes | `GeometryAndAlignmentTests` + `WordIntegrationTests` |
| Profile Colours | `Text` / `Fill` toggles + 9 swatches | Selected text, table cells, text boxes | `ProfileAndColorTests` |
| Table Formats | `Apply Default`, `Set Default` (sniffs selected table or picks saved preset; sets All or per-host default), `Copy Format`, `Paste Format`, `Table Presets`, `Clean Table`, plus one-shot `Cell Fill` and `Fill + Text` painters | Active Word tables | `TableCleanupAndCurrencyTests` + `TableFormatTests` + `CellColorPainterTests` + `SafeRegressionTests` + `WordIntegrationTests` |
| Tools | `Convert` (field-protected currency conversion with preview, single `UndoRecord`), `Date`, `Time (<zone>)`, `Format Pane`, `Inspect`, `Settings`, `Build info` | Active Word document | `TableCleanupAndCurrencyTests` + `SafeRegressionTests` + `WordIntegrationTests` |

## 4. PowerPoint (`OKO.PowerPoint`)

![Microsoft PowerPoint OKO tab with Table Formats](images/ppt-oko-ribbon.png)

| Section | Controls / Options | Contexts | Test Coverage |
|---|---|---|---|
| Margins | `All 0`, `All 0.01`, `Set`, `Top +0.01`, `Bottom +0.01`, `L/R +0.01` (text insets/padding only; never resizes shapes) | Text boxes, cells, whole tables, confirmed multi-slide selection | `GeometryAndAlignmentTests` + `PowerPointIntegrationTests` |
| Bullets | `Reset 0/0.1`, `Bullet ±0.1`, `Gap ±0.1`, `Off` (retains indents) | Text boxes / table cells | `GeometryAndAlignmentTests` + `PowerPointIntegrationTests` |
| Paragraph & Alignment | `Spacing 0`, `Top Left` (T→M→B), `Centre` (M→B→T), `Top Right` (T→M→B), `1st L / Rest R`, `1st L / Rest R / Last L` (table column alignment with automatic closing-bracket right spacing for parenthesised negatives) | Text boxes, cells, whole tables | `GeometryAndAlignmentTests` + `OutlookCoreTests` + `SafeRegressionTests` + `PowerPointIntegrationTests` |
| Profile Colours | `Text` / `Fill` toggles + 9 swatches | `OKO` tab + `TabHome` | `ProfileAndColorTests` + `PowerPointIntegrationTests` |
| Table Formats | `Apply Default`, `Set Default`, `Copy Format`, `Paste Format`, `Table Presets`, `Clean Table` (1..Rows × 1..Cols), plus one-shot `Cell Fill` and `Fill + Text` painters | Selected slide tables | `TableCleanupAndCurrencyTests` + `TableFormatTests` + `CellColorPainterTests` + `SafeRegressionTests` + `PowerPointIntegrationTests` |
| Tools | `Date`, `Time (<zone>)`, `Format Pane`, `Inspect`, `Settings`, `Build info` | Active slide selection | `SafeRegressionTests` + `PowerPointIntegrationTests` |

## 5. Classic Outlook (`OKO.Outlook`)

| Section | Controls / Options | Contexts | Test Coverage |
|---|---|---|---|
| Context Isolation | Separate Ribbons for `Mail.Compose`, `Explorer` (Mail, Inline Reply, `TabCalendar`), `Mail.Read` (no editing controls), and `Appointment` / Meeting windows; strict `control.Context` isolation | Classic Outlook desktop windows | `OutlookIntegrationTests` + `SafeRegressionTests` |
| Draft Formatting | `Paste & Format`, `Paste Overwrite`, `Format Selection` (single spacing, smart table formatting & numeric alignment with closing-bracket spacing, preserves lists/sign-off/links/signatures; allows verified unsaved compose drafts while blocking Outbox and submitted items) | Editable HTML/RTF drafts (`Mail.Compose` + `Explorer` inline replies) | `OutlookCoreTests` + `SafeRegressionTests` + `OutlookIntegrationTests` |
| Native Font & Paragraph | `Font` group (`ClearFormatting` + native `Font`, `FontSize`, `ChangeCaseGallery`, colour/highlight, emphasis, `FontDialog`); `Paragraph` group (native bullets/numbering/alignment/borders/shading + `Spacing 0`, `Indent 0`) | `Mail.Compose` (`Explorer` inline exposes `Spacing 0`/`Indent 0`) | `SafeRegressionTests` Ribbon XML validation |
| Margins & Bullets | `All 0`, `All 0.01`, `Set`, `Top/Bottom/L/R +0.01`, `Fixed layout`, `Cell indents 0`; `Reset 0/0.1`, `Bullet ±0.1`, `Gap ±0.1`, `Off`, `Profile default`; fixed `Top Left`, `Centre`, `Top Right`, `1st L / Rest R`, and `1st L / Rest R / Last L` (with closing-bracket right spacing) | `Mail.Compose` & `Explorer` (`Table & Padding`) | `GeometryAndAlignmentTests` + `OutlookCoreTests` + `SafeRegressionTests` |
| Profile Colours | `Text` / `Fill` toggles + 9 swatches | `Mail.Compose` & `Explorer` inline replies | `ProfileAndColorTests` |
| Table & Inspection Tools | `Apply Default`, `Set Default`, `Copy Format`, `Paste Format`, `Table Presets`, `Clean Table`, one-shot `Cell Fill` & `Fill + Text` painters (document-isolated + pre-mutation Outbox/submitted revalidation), `Inspect` | `Mail.Compose` (`Table Tools`) & `Explorer` (`Inline Reply Formatting`) | `TableCleanupAndCurrencyTests` + `TableFormatTests` + `CellColorPainterTests` + `SafeRegressionTests` |
| Approval & Safe Reply All | `Approval` (unsent review draft with blank `To`/`Cc`, mandatory `[OKO-DO-NOT-SEND-GUARD]` `Bcc` guard verified not to resolve with automatic upgrade from legacy `"donotsend"`, draft discarded if `Resolve()` succeeds, current user excluded from proposed `Cc`, regular + inline CID attachments preserved) + `Safe Reply All` (keeps original `To`/`Cc` with `[OKO-DO-NOT-SEND-GUARD]` `Bcc` guard; never auto-sends) | `Mail.Read` & `Explorer` (omitted from `Mail.Compose`) | `OutlookCoreTests` + `SafeRegressionTests` |
| Prompts | `Respond`, `Review draft`, `Change draft` (detached Unicode `.msg` with untrusted-source boundary & attachments) + `Load Prompts` (`.txt`/`.md` loader with fallback to built-in defaults) | `Mail.Compose`, `Mail.Read`, `Explorer` (`Load Prompts` omitted from Explorer Home tab) | `OutlookCoreTests` + `SafeRegressionTests` |
| Save Email | `Save Email` (single or multi-select Unicode `.msg`), `Subject` (filename-only override), `Save Folder` (session-only; defaults to Downloads; uses standard Windows `IFileOpenDialog` picker with `Reset to Downloads`) | `Mail.Compose`, `Mail.Read`, `Explorer` | `OutlookCoreTests` + `SafeRegressionTests` |
| Copy Details | `Email time / Meeting time` (store-aware Sent vs Received; local zone + GMT), `Sender/Organiser + day`, `Sender/Organiser + time` | `Mail.Read`, `Explorer` (Mail + Calendar), `Appointment` | `OutlookCoreTests` |
| Taskbar Badge & Time | `Clear Taskbar Badge` (stateless `ITaskbarList3::SetOverlayIcon` reset; zero background hooks or mailbox access); `Date`, `Time (<zone>)`, `UTC`, `Zulu (UTC)`, `Settings`, `Build info` | `Explorer` (`Clear Taskbar Badge`, `Settings`); all Ribbons (Time/About) | `TimeServiceTests` + `SafeRegressionTests` |

## 6. Per-User Desktop Installer (`OKOSetup.exe`) & Zero-`.exe` COM Shims

Install via **`OKOSetup.exe`** (GUI or CLI) or directly inside Office via **File → Options → Add-ins → Manage: COM Add-ins → Go… → Add…** using the matching native COM shim (`OKO.<App>.x64.dll` or `x86\OKO.<App>.x86.dll`) from `OKO-<version>-portable.zip`.

![OKO Per-User Desktop Installer](images/oko-setup-installer.png)

## 7. Notes & Verification

- **Excel Undo after COM cell mutations:** Excel clears native Undo when a COM add-in edits cell values/formulas (`Convert amounts to text…`, `Basis points…` rate conversion, `Embed Names`). OKO warns first and writes a workbook backup sheet (`OKO_Convert_Backup`, `OKO_Bps_Recovery`, `OKO_Embedded_Backup`).
- **Verification & test modes:** See **[Testing, Verification & Clean-Room Audit](TESTING.md)** for unit tests, safe adapter regressions, disposable Office runs, and endpoint checks.
