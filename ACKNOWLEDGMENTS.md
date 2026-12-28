# Acknowledgments, AI Disclosure, and Third-Party Notices

This document records the development transparency, third-party dependencies, credited public technical standards, and clean-room boundaries of **OKO**.

## 1. AI / Large Language Model (LLM) Assistance

I built OKO with the assistance of Large Language Models (AI coding assistants) working under my direct specification, direction, architecture review, and verification. LLMs assisted me with:

- Clean-room C# / `.NET Framework 4.8` implementation across the four Office host COM add-ins, shared core library, and standalone installer.
- Authoring deterministic unit tests, safe adapter fault-injection regressions, and clean-room validation scripts.
- Drafting and editing user guides, architecture notes, and cutover runbooks.

All requirements, behavioural boundaries, security/Outbox guards, and acceptance decisions remain under my review and responsibility.

## 2. Open-Source Software & Package Dependencies

OKO ships with **zero third-party open-source runtime packages or NuGet dependencies**.

All six shipping assemblies (`OKO.Core.dll`, `OKO.ComInterop.dll`, `OKO.Excel.dll`, `OKO.Word.dll`, `OKO.PowerPoint.dll`, `OKO.Outlook.dll`) and the single-file installer (`OKOSetup.exe`) compile strictly against standard **Microsoft .NET Framework 4.8** Base Class Library assemblies included with Windows 10 and Windows 11:

- `Microsoft.CSharp`
- `System`, `System.Core`, `System.Drawing`, `System.IO.Compression`, `System.IO.Compression.FileSystem`, `System.Runtime.Serialization`, `System.Web.Extensions`, `System.Windows.Forms`, `System.Xml`, `System.Xml.Linq`

GitHub Actions automation (`.github/workflows/build-and-release.yml`) uses official GitHub-maintained actions (`actions/checkout`, `actions/upload-artifact`) and the GitHub CLI (`gh`) on `windows-latest`.

## 3. Credited Public Specifications, APIs, and Standards

Rather than copying third-party source code or bundling Primary Interop Assemblies (PIAs) or VSTO runtimes, OKO implements clean-room bindings against publicly documented platform interfaces and standards:

| Area | Public Specification / Standard Credited | Where Used |
|---|---|---|
| Office Add-in Extensibility & RibbonX | Microsoft Office `IDTExtensibility2`, `IRibbonExtensibility`, `IRibbonUI`, `IRibbonControl`, `ICustomTaskPaneConsumer` / `ICTPFactory`, and Office `2009/07/customui` RibbonX XML schema | `src/OKO.ComInterop/OfficeComInterfaces.cs`, `src/OKO.*/Ribbon/*.xml`, `src/OKO.Excel/Audit/OkoXlSidePaneHost.cs` |
| Office COM Connection Points | Microsoft Excel `AppEvents`, Word / Classic Outlook `WordEditor` `ApplicationEvents4` (`WindowSelectionChange`), PowerPoint `EApplication` (`WindowSelectionChange`), and Classic Outlook `ExplorersEvents` / `ExplorerEvents_10` DispIDs and `IConnectionPointContainer` / `IConnectionPoint` | `src/OKO.ComInterop/ComEventSink.cs`, `src/OKO.ComInterop/WordSelectionEventsSink.cs`, `src/OKO.Excel/ExcelAppEventsSink.cs`, `src/OKO.PowerPoint/PowerPointAppEventsSink.cs`, `src/OKO.Outlook/OutlookExplorerEventsSink.cs` |
| MAPI Message Timestamps & Detached Item Snapshots | Microsoft Open Specifications `[MS-OXPROPS]` (`PR_CLIENT_SUBMIT_TIME` `0x00390040`, `PR_MESSAGE_DELIVERY_TIME` `0x0E060040`) and Classic Outlook Object Model `.oft` (`CreateItemFromTemplate`), `.msg` (`OpenSharedItem`), and `Forward()` inline-CID preservation | `src/OKO.Outlook/OutlookCopyDetailsCommands.cs`, `src/OKO.Outlook/OutlookExportAndApprovalCommands.cs` |
| Office Open XML (OOXML) | ECMA-376 / ISO/IEC 29500 `WordprocessingML` Flat OPC table sniffing, `SpreadsheetML` package parsing (`workbook.xml`, `sharedStrings.xml`, worksheet shared formulas `<f t="shared"/>`, defined names, external links, and `vbaProject.bin` SHA-256 hashing), `DrawingML` `<a:clrScheme>` theme colours, and Excel `_xlfn.` / `_xlpm.` future-function formula prefixes | `src/OKO.Core/WordOpenXmlTableSniffer.cs`, `src/OKO.Core/Excel/Audit/OpenXmlWorkbookReader.cs`, `src/OKO.Core/Excel/WorkbookThemeColors.cs`, `src/OKO.Core/Excel/DefinedNameCatalog.cs` |
| Graph & Sequence Algorithms | Standard textbook graph and sequence algorithms implemented cleanly from first principles: iterative Tarjan Strongly Connected Components + BFS shortest-cycle extraction (circular references), layered DAG layout (sheet dependency graph), and Longest Common Subsequence (LCS) row/column shift alignment (workbook diffing) | `src/OKO.Core/Excel/Audit/WorkbookRiskAnalyzer.cs`, `src/OKO.Core/Excel/Audit/DependencyGraphBuilder.cs`, `src/OKO.Core/Excel/Audit/WorkbookDiffEngine.cs` |
| Windows Shell, Taskbar, Graphics, DWM & Clipboard Win32 APIs | Microsoft Win32 `SHGetKnownFolderPath` (`FOLDERID_Downloads`), Common Item Dialog `IFileOpenDialog` (`FOS_PICKFOLDERS`) / `IShellItem` / `SHCreateItemFromParsingName`, `OpenClipboard` / `EmptyClipboard` / `SetClipboardData` / `GetClipboardData` (`CF_UNICODETEXT`) / `CloseClipboard` (`HWND_MESSAGE`), `ITaskbarList3::SetOverlayIcon` / `IOleWindow` / `EnumWindows`, `CreateDIBSection` / `OleCreatePictureIndirect` (`IPictureDisp` 32bpp premultiplied-alpha Ribbon icons), and `DwmSetWindowAttribute` (`DWMWA_USE_IMMERSIVE_DARK_MODE`, `DWMWA_WINDOW_CORNER_PREFERENCE`) | `src/OKO.ComInterop/KnownFolderHelper.cs`, `src/OKO.ComInterop/Dialogs/WindowsFolderPicker.cs`, `src/OKO.ComInterop/Dialogs/ModernWinFormsTheme.cs`, `src/OKO.ComInterop/Ribbon/RibbonPictureHost.cs`, `src/OKO.ComInterop/ClipboardHelper.cs`, `src/OKO.Outlook/OutlookTaskbarBadgeCleaner.cs`, `src/OKO.Setup/SetupForm.cs` |
| Colour Contrast Mathematics | W3C WCAG 2.1 relative luminance & contrast ratio formula and ITU-R BT.601 perceptual luma (`0.299 R + 0.587 G + 0.114 B`) | `src/OKO.Core/ColorPalette.cs` |
| Financial Modeling & Accounting Conventions | Publicly established financial modeling style conventions (accounting number formats, half-away-from-zero rounding, input/calculation/link visual hierarchy) | `src/OKO.Core/Excel/ModelStyleCatalog.cs`, `FinanceStyleCatalog.cs`, `DefinedNameCatalog.cs` |

## 4. Clean-Room & Intellectual Property Boundary

- OKO is an original, clean-room codebase licensed under the [MIT License](LICENSE).
- No employer branding, proprietary palettes, internal URLs, tenant identifiers, sensitivity labels, or confidential prompt text are included in this repository or its release packages.
- Any organisation-specific colours, labels, typography, saved table presets, or email prompt templates live strictly outside the repository as optional per-user files (`%LOCALAPPDATA%\OKO\profile.json`, `OfficeProfile.ini`, `%LOCALAPPDATA%\OKO\table-presets.json`, and `%LOCALAPPDATA%\OKO\Prompts\Prompt_*.txt`/`.md`) created and controlled solely by each user.
- Every build can be audited with `.\scripts\validate.ps1` (including optional external `-DenyListPath` checks kept outside Git).
