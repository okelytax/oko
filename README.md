# OKO

I built **OKO** as a free, open-source Windows formatting and productivity add-in suite for **Microsoft Excel**, **Microsoft Word**, **Microsoft PowerPoint**, and **Classic Microsoft Outlook**.

It runs **100% locally on your Windows PC**, needs **no administrator rights**, makes **no internet or telemetry calls**, and adds one clean **OKO** tab to each desktop Office app (plus an optional dedicated **OKO XL** spreadsheet-checking & visualisation tab in Excel).

---

## Visual Tour

### Excel — `OKO XL` Audit, Visualisation, Tracing & Compare (Optional Tab)

`OKO XL` is off by default (tick **Enable Excel audit & visualisation** during install or toggle **OKO > Tools > Advanced > Show OKO XL tab** anytime). It is strictly read-only on your open model and pairs a **native dockable Excel Side Pane** for side-by-side editing with a **wide Visualise & Compare window** for diagrams and diffs:

![Live Microsoft Excel showing the OKO XL ribbon, P&L model with circular reference and error indicators, and the native docked OKO XL Audit Side Pane](docs/images/excel-oko-xl-live.png)

#### 1. Native Dockable Side Pane — Risks, Multi-Level Tracer & Pre-Share Hygiene
Docks beside your worksheet so you can double-click any risk, upstream/downstream formula node, or pre-share hygiene warning (very-hidden sheets, broken `#REF!` names, external links, hidden rows, comments) and jump straight to the cell while editing:

![OKO XL Dockable Side Pane showing Risks & Sheet Matrix, Multi-Level Precedent Tracer, and Pre-Share Hygiene](docs/images/oko-xl-side-pane-trio.png)

#### 2. Interactive 2D Formula Map
Instantly spot copied row/column consistency (`>`, `v`, `+`), hardcodes (`C`), cross-sheet links (`L`), formula errors (`E`), and broken-pattern anomalies (`!`) across an entire sheet — or export a standalone 1:1 colour-coded Excel Map Book:

![OKO XL Interactive 2D Formula Map highlighting an inconsistent formula anomaly in P&L!E6](docs/images/oko-xl-formula-map.png)

#### 3. Workbook Dependency Graph & 100%-Offline HTML5/SVG Export
Visualise `Input → Calculation → Output` worksheet flows, external workbooks, isolated/very-hidden sheets, and red risk badges — click any arrow inside Excel to drill down into every linking formula, or export a self-contained offline HTML5/SVG map with drag, zoom, search, and SVG/PNG download:

![OKO XL Offline Interactive HTML5/SVG Dependency Map with sheet summary and risk badges](docs/images/oko-xl-html-graph.png)

<details>
<summary>View Desktop Interactive Dependency Graph with Formula Drill-Down</summary>

![OKO XL Desktop Dependency Graph with Revenue to P&L formula link drill-down](docs/images/oko-xl-dependency-graph.png)

</details>

#### 4. Workbook Compare (File vs Active Excel, or Two Saved Files)
Compare any saved `.xlsx` / `.xlsm` file directly against your **currently open Excel workbook** (including unsaved edits, `Book1`, and OneDrive/SharePoint cloud files — in either direction via `⇄ Swap`), or compare any two closed files offline, with automatic row/column insert & delete shift alignment, formula/value/name/link diffs, and `vbaProject.bin` SHA-256 macro checks:

![OKO XL Open XML Workbook Compare showing row-insert alignment, defined-name additions, and formula/value diffs](docs/images/oko-xl-compare.png)

---

### Excel — `Home` Shortcuts & Dedicated `OKO` Tab

Fast accounting/finance number formatting (`k`/`m`/`b`/`bn`/`t`, `%`, `()`, DR/CR, arrows, bps), silent `Ctrl+1` number formats or `__*` styles, WCAG-checked model styles, one-shot `Cell Fill` / `Fill + Text` painters, 5-step sign-anchored conditional formats, and a 29-entry `LAMBDA` library:

**Excel `Home` tab (`OKO Formats` right after Number + `OKO Tools` on the right):**
![Real Microsoft Excel Home tab showing OKO Formats and OKO Tools](docs/images/excel-home-ribbon.png)

**Excel dedicated `OKO` tab:**
![Real Microsoft Excel OKO tab showing Formats, Model Styles, Headings, Model Roles, Alignment, Cell Paint, Conditional Formats, Lambda Library, and Tools](docs/images/excel-oko-ribbon.png)

---

### Word, PowerPoint & Cross-Host Table Formats

Unified bullet ruler and cell/shape margins, one-click **`Apply Default`** right on the ribbon face, smart **`Set Default`** (sniffs the selected table and assigns it as default for **All programs** or individual Word/PowerPoint/Classic Outlook apps in a single dialog), cross-host `Copy Format` / `Paste Format`, saved toolbar `Table Presets`, and single-cell `Cell Fill` / `Fill + Text` painters:

**Microsoft Word (`OKO` tab):**
![Real Microsoft Word OKO tab showing Paragraph & Alignment, Margins, Bullets, revamped Table Formats with prominent Apply Default and Set Default, and Tools](docs/images/word-oko-ribbon.png)

**Microsoft PowerPoint (`OKO` tab):**
![Real Microsoft PowerPoint OKO tab showing Margins, Bullets, Paragraph & Alignment, revamped Table Formats, and Tools](docs/images/ppt-oko-ribbon.png)

**Smart `Set Default Table` dialog (sniffs the selected table and sets All / per-app defaults in one step):**
![OKO Set Default Table dialog sniffing the selected table with formatting options and per-program default checkboxes](docs/images/table-set-default-dialog.png)

> Want the full control-by-control visual breakdown (including Classic Outlook ribbons and controls)? See **[Control-by-Control Feature Coverage](docs/CONTROL-COVERAGE.md)**.

---

## Easy Install

You do **not** need Git, Visual Studio, PowerShell, or administrator rights to install OKO.

### 1. Download the Installer
Go to the **[Releases](https://github.com/okelytax/oko/releases)** page on GitHub and download **`OKOSetup.exe`** from the latest release.

> **Using a work laptop?** Because `OKOSetup.exe` is an unsigned open-source installer, Windows SmartScreen or your IT endpoint policy may warn or block it. If SmartScreen shows *"Windows protected your PC"*, click **More info → Run anyway** (or ask your IT team to review my source code and `SHA256SUMS.txt` first; never bypass corporate security policies).

### 2. Close Microsoft Office
Close all open windows of **Excel**, **Word**, **PowerPoint**, and **Classic Outlook**.

### 3. Run the Installer

![OKO Per-User Desktop Installer showing desktop app selection, optional OKO XL audit toggle, and automatic time zone setting](docs/images/oko-setup-installer.png)

1. Double-click **`OKOSetup.exe`**.
2. Leave the default install folder and host checkboxes as they are (or untick any Office app you do not want).
3. *(Optional)* Tick **Enable Excel audit & visualisation (OKO XL tab)** if you want Excel risk checks, formula maps, dependency graphs, tracing, hygiene, and workbook comparison enabled right away (**off by default**; you can also toggle it anytime inside Excel under **OKO > Tools > Advanced > Show OKO XL tab**).
4. Under **Time zone**, leave **`Follow Windows system time zone (Automatic)`** selected (or pick a pinned Windows time zone and optional short display label for timestamps and Outlook Copy Details).
5. Click **Install** (if upgrading from a prior installation, `OKOSetup.exe` automatically cleans up prior per-user registrations to prevent duplicate Ribbons and migrates your existing profile, settings, and custom prompts).
6. Wait for `[OK] Mutation journal committed cleanly.` in the log box, then close the installer.

### 4. Reopen Office
Open Excel, Word, PowerPoint, or Classic Outlook. You will see the new **OKO** tab on the Ribbon!

---

## Optional customisation with your brand's Colours & Writing Style

By default, OKO uses a clean **Neutral** colour palette and hides Brand Colour buttons so it stays completely generic.

Want OKO to match your organisation's brand palette, fonts, bullet spacing, and writing style?

1. Open my ready-to-use **[Work AI / LLM Brand Profile Prompt](docs/CREATE-BRAND-PROFILE-PROMPT.md)**.
2. Copy the prompt into your **work AI assistant** (ChatGPT Enterprise, Copilot, Claude, or Gemini) and attach your brand guidelines, writing guide, or company website.
3. Save the generated JSON as **`profile.json`**.
4. Open **`OKOSetup.exe`**, click **Import Brand Profile (.json)...**, pick your `profile.json`, and restart Office!

You can also inspect [docs/profile.example.json](docs/profile.example.json) to edit a profile by hand (legacy roaming `OfficeProfile.ini` with `Schema=1` is also supported). Your profile stays strictly local on your computer (`%LOCALAPPDATA%\OKO\profile.json`) and is never uploaded to GitHub.

**Reinstalling an existing setup?** External profiles and customised prompts are preserved. A valid existing profile can automatically restore your organisation's colour labels and swatches after reinstalling the generic suite. A computer without a valid external profile uses the neutral defaults. See [profile discovery and clean reinstalls](docs/WINDOWS-CUTOVER.md#external-profiles-and-clean-reinstalls).

---

## Customise Classic Outlook AI Prompts (`.txt` or `.md`)

Classic Outlook's **Respond**, **Review draft**, and **Change draft** buttons export a standalone `.msg` brief with an untrusted-source security boundary for your AI assistant. By default, OKO uses built-in neutral prompts — and you can load your own `.txt` or `.md` prompt files directly inside Outlook:

1. In Classic Outlook, open the **OKO** tab (in the main window, Reading window, or Mail Drafting window) — or the **Message** tab while drafting an email — and click **Load Prompts**.
2. Click **Load .txt / .md...** next to **Respond**, **Review draft**, or **Change draft** and choose your prompt file.
3. Click **Reset** at any time to fall back to the built-in default prompt.

Loaded files are copied locally into `%LOCALAPPDATA%\OKO\Prompts\` (surviving updates and never uploaded anywhere). See my full **[Custom Outlook AI Prompts Guide](docs/OUTLOOK-CUSTOM-PROMPTS.md)** for formatting tips and a ready-to-paste Work AI prompt to generate all three files from your writing guide.

---

## How to Uninstall or Reset

- **Remove your custom brand profile:** Open `OKOSetup.exe` → click **Reset Brand Profile to Neutral** → restart Office.
- **Uninstall OKO completely:** Close Office, then either open `OKOSetup.exe` → click **Uninstall**, or go to **Windows Settings → Apps → Installed apps → OKO → Uninstall**.

Uninstalling removes only OKO's own files and per-user (`HKCU`) registrations; your documents, emails, Office settings, and other add-ins are never touched.

---

## System Requirements

- **Windows 10 (1903 or later)** or **Windows 11** (64-bit or 32-bit; `.NET Framework 4.8` is already built into Windows).
- **Desktop Microsoft Office for Windows:** Microsoft 365 Apps, Office 2024, Office 2021, or Office 2019.
- **Outlook features require Classic Outlook (`OUTLOOK.EXE`).** Microsoft's web-based *New Outlook* does not support desktop COM add-ins or `WordEditor`.
- **Excel `LAMBDA` Library** requires Microsoft 365 Excel (`LAMBDA`, `LET`, `MAP`, `BYROW`, `BYCOL`, `XLOOKUP`, `XMATCH`, `TEXTSPLIT`).

---

## Privacy, License, AI Disclosure & Credits

- **License:** Released under the **[MIT License](LICENSE)**.
- **AI, Open-Source & Creator Credits:** See **[ACKNOWLEDGMENTS.md](ACKNOWLEDGMENTS.md)** for full disclosure of LLM/AI assistance, confirmation of **zero third-party runtime dependencies**, credits to the open-source spreadsheet-engineering developers & researchers (`ExceLint`, TU Delft `XLParser`, `workbook-trace`, `daff`, `git-xl`, and more) behind `OKO XL`'s concepts, Excel community educators (including **Mark Proctor / Excel Off The Grid**) who inspired several `OKO_*` `LAMBDA` patterns, credited Microsoft/ECMA/W3C specifications, and my clean-room IP boundary.
- **Local-only & Safe by Design:** Zero network calls, zero telemetry, zero automatic email sending (`donotsend` Bcc guard on Approval and Safe Reply All drafts, fail-closed Outbox/submitted-message protection), and zero macro-enabled templates (`.xlam`/`.dotm`/`.ppam`).

---

## For Developers & IT Administrators

I built OKO as four **per-user `.NET Framework 4.8` AnyCPU COM Add-ins (`IDTExtensibility2` + `IRibbonExtensibility`)** with **zero PIA**, **zero VSTO**, and **zero NuGet dependencies**, backed by a pure Office-independent core library (`OKO.Core`) and a single-file transactional installer (`OKOSetup.exe`).

### Build, Test, and Audit from Source

Prerequisites: Windows, `.NET Framework 4.8`, Visual Studio Build Tools / MSBuild (or a .NET SDK via `-DotNetPath`), and **PowerShell 7 (`pwsh`)** for running the full validator regression suite.

```powershell
# 1. Build all 4 COM add-ins, tests, portable ZIP, manifest.json, and OKOSetup.exe
pwsh -NoProfile -File .\scripts\build.ps1

# 2. Run unit tests + safe adapter/package regressions + validator regressions (no install or Office startup)
pwsh -NoProfile -File .\scripts\test.ps1 -Integration

# 3. Run read-only installer validation and clean-room audit (source, binaries, ZIP, embedded installer payload)
.\dist\OKOSetup.exe --validate
pwsh -NoProfile -File .\scripts\validate.ps1
```

### Installer CLI Options

```powershell
.\dist\OKOSetup.exe --validate                           # Read-only pre-flight (zero file/registry writes)
.\dist\OKOSetup.exe --install                            # Per-user HKCU install into %LOCALAPPDATA%\OKO\bin
.\dist\OKOSetup.exe --install --hosts excel,outlook      # Limit install to selected desktop Office hosts
.\dist\OKOSetup.exe --install --enable-excel-audit       # Opt in to the Excel OKO XL audit tab on install (off by default)
.\dist\OKOSetup.exe --disable-excel-audit                # Hide the Excel OKO XL audit tab
.\dist\OKOSetup.exe --install --timezone system          # Follow Windows system time zone (or pass a Windows TZ ID)
.\dist\OKOSetup.exe --timezone "AUS Eastern Standard Time" --timezone-label "Sydney"
.\dist\OKOSetup.exe --status                             # Show registered hosts, OKO XL state, Brand Profile, and time zone
.\dist\OKOSetup.exe --import-profile profile.json        # Validate & import a brand profile JSON/INI
.\dist\OKOSetup.exe --remove-profile                     # Remove local profile.json
.\dist\OKOSetup.exe --uninstall [--purge-settings]       # Clean removal of OKO files and HKCU keys only
```

### Technical Documentation

- [Create Your Brand Profile Using Your Work AI](docs/CREATE-BRAND-PROFILE-PROMPT.md)
- [Customise Classic Outlook AI Prompts (.txt / .md)](docs/OUTLOOK-CUSTOM-PROMPTS.md)
- [Architecture & COM Design](docs/ARCHITECTURE.md)
- [Control-by-Control Feature Coverage](docs/CONTROL-COVERAGE.md)
- [Testing Modes, Safe Regressions & Live Acceptance](docs/TESTING.md)
- [Windows Cutover & Rollback Runbook](docs/WINDOWS-CUTOVER.md)
- [Acknowledgments, AI Disclosure & Third-Party Notices](ACKNOWLEDGMENTS.md)
