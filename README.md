# OKO

I built **OKO** as a free, open-source Windows formatting and productivity add-in suite for **Microsoft Excel**, **Microsoft Word**, **Microsoft PowerPoint**, and **Classic Microsoft Outlook**.

It runs **100% locally on your Windows PC**, needs **no administrator rights**, makes **no internet or telemetry calls**, ships with a clean **Modern UI** (custom host-accented Fluent Duotone Ribbon icons, live Brand Swatch & Excel Model Role mini-cell previews, and Office Light/Dark theme-matched dialogs — with an instant Classic Office UI fallback toggle), and adds one clean **OKO** tab to each desktop Office app (plus an optional dedicated **OKO XL** spreadsheet-checking & visualisation tab in Excel).

---

## Visual Tour (Real Screenshots)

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

#### 4. Offline Open XML Workbook Compare
Compare any two saved `.xlsx` / `.xlsm` files offline with automatic row/column insert & delete shift alignment, formula/value/name/link diffs, and `vbaProject.bin` SHA-256 macro checks:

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

## What It Does

- **Excel (`OKO` + `OKO XL` tabs)** — One-click accounting/finance number formats (scaled `k`/`m`/`b`/`bn`/`t`, percentage, currency, parentheses, DR/CR, movement arrows, basis points), **Finance Silent** (registers **49** custom finance number formats including `b`/`bn` into `Ctrl+1 → Custom` with zero Cell Styles or palette changes) or **Finance Styles** (26 `__*` number-only styles), **Insert model styles** (live-swatch colour-source chooser to overwrite `Page Layout → Colors`, adopt the workbook's existing theme colours, or apply OKO colours to styles only; overwrites Excel's 15 overlapping built-in model styles with automatic restore backup, adds 27 `_` styles, and migrates legacy `A_*` styles), reversible **Apply/Restore Brand on Built-in Styles**, one-shot **Cell Paint** (`Cell Fill` and `Fill + Text` auto-painters that sniff effective `DisplayFormat` fill/No-Fill/text colours and apply automatically on the next clicked cell), 5-step sign-anchored native conditional formats, **Paste reference & link to comment** (pastes the last copied OKO sheet/cell reference + clickable SharePoint/OneDrive or local `file:///` range link straight into the active cell's modern Threaded Comment or reply from right-click menus, `OKO XL`, or `OKO > Tools > Advanced`), a 29-entry `LAMBDA` formula library (5 constants + 24 functions), and the optional dedicated **`OKO XL`** tab (off by default — opt in during install in `OKOSetup.exe` or toggle anytime under `OKO > Tools > Advanced > Show OKO XL tab`) combining a **native dockable Excel Side Pane** (for side-by-side **Workbook Risk & Formula Checking**, **Multi-Level Cross-Sheet Precedent/Dependent Tracing**, and **Pre-Share Hygiene Audits** while editing) with a **wide Visualise & Compare window** for **Visual Sheet Formula Maps** (interactive 2D canvas + 1:1 Formula Map Workbook export), **Workbook Dependency Visualisation** (interactive Input/Calculation/Output graph + 100%-offline HTML5/SVG export), and **Offline Open XML Workbook Compare** (automatic row/column insert & delete alignment + `vbaProject.bin` SHA-256 hash diff on saved `.xlsx`/`.xlsm` files). *(My Australian Tax Review & case-law regex templates live in my separate companion `okely-tax-review` project.)*
- **Word** — Unified **Paragraph & Alignment**, clean bullet spacing (`Reset 0/0.1`, `Bullet ±0.1`, `Gap ±0.1`, `Off`, `Profile default`), table and text-box cell margins, table cleanup (preserving lists), field-safe currency amount conversion (e.g. `$1,250,000` → `$1.3m`), **Format Pane**, dynamic `Time (<zone>)`, **template-free Table Formats** (prominent one-click **`Apply Default`**, smart **`Set Default`** that sniffs the selected table and picks All / per-app defaults in one dialog, `Copy Format`, `Paste Format`, and saved toolbar **Table Presets**), and one-shot single-cell **Cell Fill** / **Fill + Text** painters (sniffing effective style-inherited or direct cell fill/text colours and pasting onto only the next table cell you click).
- **PowerPoint** — Shape and table cell margins, unified bullet ruler positioning (`Reset 0/0.1`, `Bullet ±0.1`, `Gap ±0.1`, `Off`), alignment cycling, table cleanup, **Format Pane**, dynamic `Time (<zone>)`, **template-free Table Formats** (one-click **`Apply Default`**, smart **`Set Default`**, `Copy Format`, `Paste Format`, and saved toolbar **Table Presets**, shared with Word and Outlook; plus confirmed slide-thumbnail bulk formatting for margins, bullets, alignment, colours, and table cleanup), and one-shot single-cell **Cell Fill** / **Fill + Text** painters.
- **Classic Outlook** — Draft formatting (`Paste & Format`, `Paste Overwrite` / *Paste & Format (Overwrite)* to replace selected text or paste at the cursor, and `Format Selection` with executive or custom default table styling and single-step Undo), shared **template-free Table Formats** (one-click **`Apply Default`** on Compose `Table Tools` and Explorer inline replies, smart **`Set Default`** that sniffs an editable draft table without touching Outbox/submitted items, `Copy Format`, `Paste Format`, and live **Table Presets** menu) plus one-shot single-cell **Cell Fill** / **Fill + Text** painters, safe **Approval** draft preparation and one-click **Safe Reply All** in Reading and Explorer windows (both attach a `donotsend` Bcc safety guard and never auto-send), detached `.msg` **Prompt Exports** (`Respond`, `Review draft`, `Change draft`) with in-Outlook `.txt`/`.md` **Load Prompts** and untrusted-source boundaries, **Save Email** with ISO timestamps and standard Windows folder picking (including OneDrive navigation), `UTC` / `Zulu (UTC)` / local **Copy Details**, and an on-demand **Clear Taskbar Badge** button (`OKO` tab — clears a stuck unread-mail overlay badge on the Outlook taskbar button without background hooks, tray overrides, Office setting changes, or marking any email as read).

---

## Excel Home Shortcuts and Style Ordering

The compact **Home > OKO Formats** group (right after Number) provides a 3×3 grid of Thousands, Millions, Unscaled, Decimals, Negatives, **Percent** (`0.00%` → `0%` → `0.0%`), Zeros, Alignment, and More (with Billions, Trillions, Currency, and ISO Date available in **Home > OKO Formats > More** and directly on the **OKO** tab; moving to another cell automatically resets click toggles and refreshes dynamic button labels). On your first **OKO Formats** click in a fresh workbook (OKO Formats buttons stay enabled rather than greying out), OKO prompts you once to choose between **Number Formats Only (Ctrl+1)** (registers 49 custom finance formats silently, zero Cell Styles, untouched palette), **Finance Styles (`__*`)**, or **Format Selection Only** — with an optional *"Remember my choice for future workbooks"* checkbox (resettable anytime under **OKO > Model Styles > Finance Formats**). When a brand profile is loaded, **Profile Colours** (`Text`, `Fill`, `Swatches`) sits directly after **Styles**, and **Home > OKO Tools** (`Flags`, `Colour Scale`, `Clear All`, `Add Names`, `Finance Styles`, `Finance Silent`, `Prepare and Save`, `Gridlines`, `Inspect`) appears at the right of the Home tab.

On the **OKO** tab, **Model Styles** places the full-height native **Cell Styles** gallery alongside compact **Finance Formats** (`Finance Silent (Ctrl+1)`, `Finance Styles (__*)`, and first-click default reset), **Insert model styles** (prompts with a live colour preview to either overwrite `Page Layout > Colors` with OKO profile colours, adopt this workbook's existing `Page Layout > Colors` for Headings/Table/Borders/Accents while keeping semantic Good/Bad/Neutral/Input/Links readable, or apply OKO colours to styles only; overwrites Excel's 15 overlapping built-in model styles with an automatic restore backup, adds/updates the 27 compact `_` styles, and migrates/removes legacy `A_*` styles), and **Style Options** (`Reset Cells to Workbook Normal`, `Reset Cells to Blank Excel Default`, `Apply Brand to Built-in Styles`, and `Restore Built-in Excel Styles`), followed by **Headings** and an expanded **Model Roles** grid (`Input`/`Output`/`Calculation`, `Same-sheet`/`Other-sheet`/`External-workbook` links, `Check Cell`/`Note`/`Explanatory Text`, `Normal`/`Total`/`Other roles`, and `Good`/`Neutral`/`Bad`). All model and built-in style colours automatically enforce WCAG 2.1 AA readability (≥ 4.5:1 text contrast and ≥ 3.0:1 border contrast), darkening overly bright brand colours while preserving hue. Excel's native alphabetical ordering places double underscores first (`__0.00`, `__0.0m`, then `_H1`, `_Input`), while Excel's native `Titles and Headings`, `Data and Model`, and `Good, Bad and Neutral` gallery entries match OKO's colours and can be reverted (along with any overwritten `Page Layout > Colors` theme) anytime via **Restore Built-in Excel Styles**.

The **OKO** tab uses Office's default appended position. It does not overwrite a customised ribbon order or reposition tabs loaded later by another add-in (such as Power Pivot, Analysis, or a user's `Custom` tab). To move it to the far right in an existing Excel setup, use **File > Options > Customize Ribbon**, select **OKO**, and click **Move Down** (Excel saves this order permanently across restarts and upgrades). Do not reset all ribbon customisations.

See [Microsoft's tab-position specification](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-customui/141f881c-a5a4-473f-9449-55d3d36579ed) and [Excel's alphabetical style collection](https://learn.microsoft.com/en-us/office/vba/api/excel.style).

---

## Easy Install (No Technical Knowledge Required)

You do **not** need Git, Visual Studio, PowerShell, or administrator rights to install OKO.

### 1. Download the Installer
Go to the **[Releases](https://github.com/okelytax/oko/releases)** page on GitHub and download **`OKOSetup.exe`** from the latest release.

> **Using a work laptop?** Because `OKOSetup.exe` is an unsigned open-source installer, Windows SmartScreen or your IT endpoint policy may warn or block it. If SmartScreen shows *"Windows protected your PC"*, click **More info → Run anyway** (or ask your IT team to review my source code and `SHA256SUMS.txt` first; never bypass corporate security policies).

### 2. Close Microsoft Office
Close all open windows of **Excel**, **Word**, **PowerPoint**, and **Classic Outlook**.

### 3. Run the Installer

![OKO Per-User Desktop Installer showing desktop app selection, optional OKO XL audit toggle, Modern UI option, and automatic time zone setting](docs/images/oko-setup-installer.png)

1. Double-click **`OKOSetup.exe`**.
2. Leave the default install folder and host checkboxes as they are (or untick any Office app you do not want).
3. *(Optional)* Tick **Enable Excel audit & visualisation (OKO XL tab)** if you want Excel risk checks, formula maps, dependency graphs, tracing, hygiene, and workbook comparison enabled right away (**off by default**; you can also toggle it anytime inside Excel under **OKO > Tools > Advanced > Show OKO XL tab**).
4. Under **UI appearance**, leave **Modern UI (custom Fluent Ribbon icons & themed dialogs)** checked (on by default; auto-adapts to your Office Light/Dark theme), or uncheck it to use **Classic Office UI** (you can also switch anytime from **Build info** in any Office app, or in Excel under **OKO > Tools > Advanced > Modern UI**).
5. Under **Time zone**, leave **`Follow Windows system time zone (Automatic)`** selected (or pick a pinned Windows time zone and optional short display label for timestamps and Outlook Copy Details).
6. Click **Install** (if upgrading from a prior installation, `OKOSetup.exe` automatically cleans up prior per-user registrations to prevent duplicate Ribbons and migrates your existing profile, settings, and custom prompts).
7. Wait for `[OK] Mutation journal committed cleanly.` in the log box, then close the installer.

### 4. Reopen Office
Open Excel, Word, PowerPoint, or Classic Outlook. You will see the new **OKO** tab on the Ribbon!

---

## Customise with Your Company's Colours & Writing Style (Optional — 3 Minutes)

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
- **AI / Open-Source Transparency:** See **[ACKNOWLEDGMENTS.md](ACKNOWLEDGMENTS.md)** for full disclosure of LLM/AI assistance during my development of OKO, confirmation of **zero third-party runtime dependencies**, credited Microsoft/ECMA/W3C specifications, and my clean-room IP boundary.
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
.\dist\OKOSetup.exe --modern-ui                          # Enable Modern UI (Fluent Ribbon icons & themed dialogs; default)
.\dist\OKOSetup.exe --classic-ui                         # Switch to Classic Office UI (native Office icons & standard dialogs)
.\dist\OKOSetup.exe --ui modern                          # Explicitly set UI mode ('modern' or 'classic')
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
