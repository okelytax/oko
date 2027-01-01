# Acknowledgments, AI Disclosure, and Third-Party Notices

This document records the development transparency, third-party dependencies, open-source and community inspirations, credited public technical standards, and clean-room boundaries of **OKO**.

## 1. AI / Large Language Model (LLM) Assistance

I built OKO with the assistance of Large Language Models (AI coding assistants) working under my direct specification, direction, architecture review, and verification. LLMs assisted me with:

- Clean-room C# / `.NET Framework 4.8` implementation across the four Office host COM add-ins, shared core library, and standalone installer.
- Authoring deterministic unit tests, safe adapter fault-injection regressions, and clean-room validation scripts.
- Drafting and editing user guides and technical documentation.

All requirements, behavioural boundaries, security/Outbox guards, and acceptance decisions remain under my review and responsibility.

## 2. Open-Source Software & Package Dependencies

OKO ships with **zero third-party open-source runtime packages or NuGet dependencies**.

All six managed assemblies (`OKO.Core.dll`, `OKO.ComInterop.dll`, `OKO.Excel.dll`, `OKO.Word.dll`, `OKO.PowerPoint.dll`, `OKO.Outlook.dll`) and the single-file installer (`OKOSetup.exe`) compile strictly against standard **Microsoft .NET Framework 4.8** Base Class Library assemblies included with Windows 10 and Windows 11:

- `Microsoft.CSharp`
- `System`, `System.Core`, `System.Drawing`, `System.IO.Compression`, `System.IO.Compression.FileSystem`, `System.Runtime.Serialization`, `System.Web.Extensions`, `System.Windows.Forms`, `System.Xml`, `System.Xml.Linq`

The eight optional native COM shims (`src/OKO.ComShim`, `OKO.<App>.x64.dll` and `x86/OKO.<App>.x86.dll`) compile with static MSVC CRT (`/MT`, zero VC++ redistributable) strictly against standard Windows SDK COM/Win32 libraries (`advapi32`, `ole32`, `oleaut32`, `shlwapi`, `wintrust`, `crypt32`).

GitHub Actions automation (`.github/workflows/build-and-release.yml`) uses official GitHub-maintained actions (`actions/checkout`, `actions/upload-artifact`), the GitHub CLI (`gh`), and optional open-source code signing via `signpath/github-action-submit-signing-request` ([SignPath.io](https://signpath.io/) / [SignPath Foundation](https://signpath.org/); see [SECURITY.md](SECURITY.md)) on `windows-latest`.

## 3. Open-Source Projects, Academic Research & Community Educators

While every line of OKO is an original clean-room implementation (no third-party source code is copied or bundled), the design of **`OKO XL`** (spreadsheet model review, formula mapping, dependency visualisation, and workbook comparison) and the **`OKO_*` LAMBDA library** stands directly on the shoulders of open-source developers, spreadsheet-engineering researchers, and Excel community educators. I want to explicitly credit and thank them here:

### Excel Model Review, Auditing & Visualisation (`OKO XL`)

| Project / Researchers | Contribution & Influence on `OKO XL` |
|---|---|
| **[ExceLint](https://github.com/ExceLint/ExceLint)** *(Daniel Barowy, Emery Berger & Benjamin Zorn, Williams College, UMass Amherst PLASMA Lab & Microsoft Research)* | Pioneering open-source Excel add-in and research on detecting inconsistent formulas and rectangular reference anomalies in spreadsheets; directly inspired `OKO XL`'s R1C1 row/column consistency checks and anomaly highlighting on the 2D Formula Map. |
| **TU Delft Spreadsheet Lab & [XLParser](https://github.com/spreadsheetlab/XLParser)** *(Felienne Hermans, Martin Pinzger, Arie van Deursen & contributors)* | Foundational academic research into *spreadsheet code smells* (formula complexity, hardcoded constants, inter-worksheet smells, and dependency visualisation) and open-source C# Excel formula parsing; also the research group behind **PerfectXL**, whose public review workflow pillars (*Risks, Explore, Compare, Hygiene*) helped shape `OKO XL`'s structure. |
| **[workbook-trace](https://github.com/Driedsandwich/workbook-trace)** *(Driedsandwich)* | Open-source local Excel dependency-graph explorer and upstream/downstream formula tracer that inspired `OKO XL`'s 100%-offline interactive HTML5/SVG dependency map and trace workflows. |
| **[daff](https://github.com/paulfitz/daff)** *(Paul Fitzpatrick)*, **[git-xl](https://github.com/xltrail/git-xl)** *(xltrail)* & **[sheetmeld](https://github.com/noahsarkcc/sheetmeld)** | Open-source spreadsheet and tabular diff projects demonstrating row/column shift-aware alignment and embedded workbook script tracking; directly informed `OKO XL`'s Open XML and live-workbook Compare (Myers/Hirschberg LCS row/column shift alignment + embedded code SHA-256 checks). |
| **[Formualizer](https://github.com/PSU3D0/formualizer)**, **[Pycel](https://github.com/dgorissen/pycel)**, **[xlcalculator](https://github.com/bradbase/xlcalculator)** & **[Depends](https://github.com/dbarowy/Depends)** | Open-source spreadsheet parsing and formula dependency-graph engines across the broader spreadsheet-engineering ecosystem whose work proved how cleanly workbook dependency graphs can be extracted directly from Open XML. |
| **Spreadsheet Formula Map & Audit Conventions** | Classic 1:1 colour-coded sheet formula map notation (`F`, `>`, `v`, `+`, `C`, `T`) established across the financial-modeling auditing community (including the **Operis Analysis Kit (OAK)** convention) and Microsoft's **Spreadsheet Inquire** relationship-diagram concepts. |

### Excel `LAMBDA` Library (`OKO_*` Defined Names) & Financial Modeling Standards

| Educator / Community | Contribution & Influence on OKO |
|---|---|
| **Mark Proctor, [Excel Off The Grid](https://exceloffthegrid.com/) ([YouTube `@ExcelOffTheGrid`](https://www.youtube.com/@ExcelOffTheGrid))** | Mark's tutorials, YouTube walkthroughs, and *Quick Calc LAMBDA* / *Function Vault* patterns directly inspired several of my `OKO_*` dynamic-array and reusable `LAMBDA` helpers, including blank-row/column trimming (`OKO_Format_RemoveBlankRowsCols`), blank preservation in dynamic arrays (`OKO_Format_KeepBlank`), rolling window aggregations (`OKO_Rolling_Average`, `OKO_Rolling_Sum`), extended `XLOOKUP` wrapping (`OKO_SuperXLOOKUP`), text cleaning (`OKO_Format_CleanText`), and variance/movement commentary patterns (`OKO_Narrative_Movement`). |
| **Modern Excel `LAMBDA` & Dynamic Array Educators** | The wider Excel educator and Microsoft MVP community, including **Leila Gharani** ([XelPlus](https://www.xelplus.com/)), **Mynda Treacy** ([MyOnlineTrainingHub](https://www.myonlinetraininghub.com/)), **Craig Hatmaker** ([5G Modeling / Beyond Excel](https://gist.github.com/CHatmaker)), and the **Microsoft Excel Labs / Advanced Formula Environment** team, whose public guides and patterns pioneered readable, workbook-scoped `LAMBDA`/`LET`/`MAP`/`BYROW`/`BYCOL` libraries. |
| **Public Financial Modeling Standards** | Openly published financial-modeling guidance including the **[FAST Standard](https://www.fast-standard.org/)** and the **ICAEW Twenty Principles for Good Spreadsheet Practice**, which shaped OKO's visual hierarchy (Inputs, Calculations, Cross-Sheet Links, Outputs, Checks) and accounting number-format defaults. |

*(If you notice an open-source project, researcher, or Excel creator whose public work influenced an OKO pattern and deserves a shout-out here, please open a GitHub issue or pull request. I am always glad to add proper credit.)*

## 4. Credited Public Specifications, APIs, and Standards

Rather than copying third-party source code or bundling external Office interop packages, OKO implements clean-room bindings against publicly documented platform interfaces and standards:

| Area | Public Specification / Standard Credited | Where Used |
|---|---|---|
| Office Add-in Extensibility, Native CLR Hosting & RibbonX | Microsoft Office `IDTExtensibility2`, `IRibbonExtensibility`, `IRibbonUI`, `IRibbonControl`, `ICustomTaskPaneConsumer` / `ICTPFactory`, Office `2009/07/customui` RibbonX XML schema, Windows `.NET Framework 4` Unmanaged Hosting API (`CLRCreateInstance`, `ICLRMetaHost`, `ICLRRuntimeInfo`, `ICorRuntimeHost`), and Win32 Authenticode verification (`WinVerifyTrust`, `CryptQueryObject`, `CryptHashCertificate`) | `src/OKO.ComInterop/OfficeComInterfaces.cs`, `src/OKO.ComShim/OkoComShim.cpp`, `src/OKO.*/Ribbon/*.xml`, `src/OKO.Excel/Audit/OkoXlSidePaneHost.cs` |
| Office COM Connection Points | Microsoft Excel `AppEvents`, Word / Classic Outlook `WordEditor` `ApplicationEvents4` (`WindowSelectionChange`), PowerPoint `EApplication` (`WindowSelectionChange`), and Classic Outlook `ExplorersEvents` / `ExplorerEvents_10` DispIDs and `IConnectionPointContainer` / `IConnectionPoint` | `src/OKO.ComInterop/ComEventSink.cs`, `src/OKO.ComInterop/WordSelectionEventsSink.cs`, `src/OKO.Excel/ExcelAppEventsSink.cs`, `src/OKO.PowerPoint/PowerPointAppEventsSink.cs`, `src/OKO.Outlook/OutlookExplorerEventsSink.cs` |
| MAPI Message Timestamps & Detached Item Snapshots | Microsoft Open Specifications `[MS-OXPROPS]` (`PR_CLIENT_SUBMIT_TIME` `0x00390040`, `PR_MESSAGE_DELIVERY_TIME` `0x0E060040`, `PR_SMTP_ADDRESS` `0x39FE001E`, `PR_SENDER_SMTP_ADDRESS` `0x5D01001F`) and Classic Outlook Object Model `.oft` (`CreateItemFromTemplate`), `.msg` (`OpenSharedItem`), and `Forward()` inline-CID preservation | `src/OKO.Outlook/OutlookCopyDetailsCommands.cs`, `src/OKO.Outlook/OutlookExportAndApprovalCommands.cs` |
| Office Open XML (OOXML) | ECMA-376 / ISO/IEC 29500 `WordprocessingML` Flat OPC table sniffing, `SpreadsheetML` package parsing (`workbook.xml`, `sharedStrings.xml`, worksheet shared formulas `<f t="shared"/>`, defined names, external links, and `.xlsm` embedded code SHA-256 hashing), `DrawingML` `<a:clrScheme>` theme colours, and Excel `_xlfn.` / `_xlpm.` future-function formula prefixes | `src/OKO.Core/WordOpenXmlTableSniffer.cs`, `src/OKO.Core/Excel/Audit/OpenXmlWorkbookReader.cs`, `src/OKO.Core/Excel/WorkbookThemeColors.cs`, `src/OKO.Core/Excel/DefinedNameCatalog.cs` |
| Graph & Sequence Algorithms | Standard textbook graph and sequence algorithms implemented cleanly from first principles: iterative Tarjan Strongly Connected Components + BFS shortest-cycle extraction (circular references), layered DAG layout (sheet dependency graph), and Myers `O((M+N)D)` + linear-space Hirschberg Longest Common Subsequence (LCS) row/column shift alignment (workbook diffing) | `src/OKO.Core/Excel/Audit/WorkbookRiskAnalyzer.cs`, `src/OKO.Core/Excel/Audit/DependencyGraphBuilder.cs`, `src/OKO.Core/Excel/Audit/WorkbookDiffEngine.cs` |
| Windows Shell, Taskbar & Clipboard Win32 APIs | Microsoft Win32 `SHGetKnownFolderPath` (`FOLDERID_Downloads`), Common Item Dialog `IFileOpenDialog` (`FOS_PICKFOLDERS`) / `IShellItem` / `SHCreateItemFromParsingName`, `OpenClipboard` / `EmptyClipboard` / `SetClipboardData` / `GetClipboardData` (`CF_UNICODETEXT`) / `CloseClipboard` (`HWND_MESSAGE`), and `ITaskbarList3::SetOverlayIcon` / `IOleWindow` / `EnumWindows` | `src/OKO.ComInterop/KnownFolderHelper.cs`, `src/OKO.ComInterop/Dialogs/WindowsFolderPicker.cs`, `src/OKO.ComInterop/ClipboardHelper.cs`, `src/OKO.Outlook/OutlookTaskbarBadgeCleaner.cs` |
| Colour Contrast Mathematics | W3C WCAG 2.1 relative luminance & contrast ratio formula and ITU-R BT.601 perceptual luma (`0.299 R + 0.587 G + 0.114 B`) | `src/OKO.Core/ColorPalette.cs` |
| Financial Modeling & Accounting Conventions | Publicly established financial modeling style conventions (accounting number formats, half-away-from-zero rounding, input/calculation/link visual hierarchy) | `src/OKO.Core/Excel/ModelStyleCatalog.cs`, `FinanceStyleCatalog.cs`, `DefinedNameCatalog.cs` |

## 5. Clean-Room & Intellectual Property Boundary

- OKO is an original, clean-room codebase licensed under the [MIT License](LICENSE).
- No employer branding, proprietary palettes, internal URLs, tenant identifiers, sensitivity labels, or confidential prompt text are included in this repository or its release packages.
- Any organisation-specific colours, labels, typography, saved table presets, or email prompt templates live strictly outside the repository as optional per-user files (`%LOCALAPPDATA%\OKO\profile.json`, `OfficeProfile.ini`, `%LOCALAPPDATA%\OKO\table-presets.json`, and `%LOCALAPPDATA%\OKO\Prompts\Prompt_*.txt`/`.md`) created and controlled solely by each user.
- Every build can be audited with `.\scripts\validate.ps1` (including optional external `-DenyListPath` checks kept outside Git).
