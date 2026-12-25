# OKO

**OKO** is a free, open-source Windows formatting and productivity add-in suite for **Microsoft Excel**, **Microsoft Word**, **Microsoft PowerPoint**, and **Classic Microsoft Outlook**.

It runs **100% locally on your Windows PC**, needs **no administrator rights**, makes **no internet or telemetry calls**, and adds one clean **OKO** tab to each desktop Office app (plus an optional dedicated **OKO XL** spreadsheet-checking & visualisation tab in Excel).

---

## What It Does

- **Excel (`OKO` + `OKO XL` tabs)** — One-click accounting/finance number formats (scaled `k`/`m`/`b`/`bn`/`t`, percentage, currency, parentheses, DR/CR, movement arrows, basis points), **Finance Silent** (registers **49** custom finance number formats including `b`/`bn` into `Ctrl+1 → Custom` with zero Cell Styles or palette changes) or **Finance Styles** (26 `__*` number-only styles), **Insert model styles** (live-swatch colour-source chooser to overwrite `Page Layout → Colors`, adopt the workbook's existing theme colours, or apply OKO colours to styles only; overwrites Excel's 15 overlapping built-in model styles with automatic restore backup, adds 27 `_` styles, and migrates legacy `A_*` styles), reversible **Apply/Restore Brand on Built-in Styles**, one-shot **Cell Paint** (`Cell Fill` and `Fill + Text` auto-painters that sniff effective `DisplayFormat` fill/No-Fill/text colours and apply automatically on the next clicked cell), 5-step sign-anchored native conditional formats, **Paste reference & link to comment** (pastes the last copied OKO sheet/cell reference + clickable SharePoint/OneDrive or local `file:///` range link straight into the active cell's modern Threaded Comment or reply from right-click menus, `OKO XL`, or `OKO > Tools > Advanced`), a 29-entry `LAMBDA` formula library (5 constants + 24 functions), and the optional dedicated **`OKO XL`** tab (off by default — opt in during install in `OKOSetup.exe` or toggle anytime under `OKO > Tools > Advanced > Show OKO XL tab`) combining a **native dockable Excel Side Pane** (for side-by-side **Workbook Risk & Formula Checking**, **Multi-Level Cross-Sheet Precedent/Dependent Tracing**, and **Pre-Share Hygiene Audits** while editing) with a **wide Visualise & Compare window** for **Visual Sheet Formula Maps** (interactive 2D canvas + 1:1 Formula Map Workbook export), **Workbook Dependency Visualisation** (interactive Input/Calculation/Output graph + 100%-offline HTML5/SVG export), and **Offline Open XML Workbook Compare** (automatic row/column insert & delete alignment + `vbaProject.bin` SHA-256 hash diff on saved `.xlsx`/`.xlsm` files). *(Australian Tax Review & case-law regex templates live in the companion `okely-tax-review` project.)*
- **Word** — Unified **Paragraph & Alignment**, clean bullet spacing (`Reset 0/0.1`, `Bullet ±0.1`, `Gap ±0.1`, `Off`, `Profile default`), table and text-box cell margins, table cleanup (preserving lists), field-safe currency amount conversion (e.g. `$1,250,000` → `$1.3m`), **Format Pane**, dynamic `Time (<zone>)`, **template-free Table Formats** (`Copy Format`, `Paste Format`, saved toolbar **Table Presets**, and **Set Default** globally or per program), and one-shot single-cell **Cell Fill** / **Fill + Text** painters (sniffing effective style-inherited or direct cell fill/text colours and pasting onto only the next table cell you click).
- **PowerPoint** — Shape and table cell margins, unified bullet ruler positioning (`Reset 0/0.1`, `Bullet ±0.1`, `Gap ±0.1`, `Off`), alignment cycling, table cleanup, **Format Pane**, dynamic `Time (<zone>)`, **template-free Table Formats** (`Copy Format`, `Paste Format`, saved toolbar **Table Presets**, and **Set Default**, shared with Word and Outlook; plus confirmed slide-thumbnail bulk formatting for margins, bullets, alignment, colours, and table cleanup), and one-shot single-cell **Cell Fill** / **Fill + Text** painters.
- **Classic Outlook** — Draft formatting (`Paste & Format`, `Paste Overwrite` / *Paste & Format (Overwrite)* to replace selected text or paste at the cursor, and `Format Selection` with executive or custom default table styling and single-step Undo), shared **template-free Table Formats** (`Copy Format`, `Paste Format`, live **Table Presets** menu, and **Set Default** for All programs or individual apps) plus one-shot single-cell **Cell Fill** / **Fill + Text** painters (Compose `Table Tools` and Explorer inline `Table & Padding`), safe **Approval** draft preparation and one-click **Safe Reply All** in Reading and Explorer windows (both attach a `donotsend` Bcc safety guard and never auto-send), detached `.msg` **Prompt Exports** (`Respond`, `Review draft`, `Change draft`) with in-Outlook `.txt`/`.md` **Load Prompts** and untrusted-source boundaries, **Save Email** with ISO timestamps and standard Windows folder picking (including OneDrive navigation), `UTC` / `Zulu (UTC)` / local **Copy Details**, and an on-demand **Clear Taskbar Badge** button (`OKO` tab — clears a stuck unread-mail overlay badge on the Outlook taskbar button without background hooks, tray overrides, Office setting changes, or marking any email as read).

---

## Excel Home shortcuts and style ordering

The compact **Home > OKO Formats** group (right after Number) provides a 3×3 grid of Thousands, Millions, Unscaled, Decimals, Negatives, **Percent** (`0.00%` → `0%` → `0.0%`), Zeros, Alignment, and More (with Billions, Trillions, Currency, and ISO Date available in **Home > OKO Formats > More** and directly on the **OKO** tab; moving to another cell automatically resets click toggles and refreshes dynamic button labels). On your first **OKO Formats** click in a fresh workbook (OKO Formats buttons stay enabled rather than greying out), OKO prompts you once to choose between **Number Formats Only (Ctrl+1)** (registers 49 custom finance formats silently, zero Cell Styles, untouched palette), **Finance Styles (`__*`)**, or **Format Selection Only** — with an optional *"Remember my choice for future workbooks"* checkbox (resettable anytime under **OKO > Model Styles > Finance Formats**). When a brand profile is loaded, **Profile Colours** (`Text`, `Fill`, `Swatches`) sits directly after **Styles**, and **Home > OKO Tools** (`Flags`, `Colour Scale`, `Clear All`, `Add Names`, `Finance Styles`, `Finance Silent`, `Prepare and Save`, `Gridlines`, `Inspect`) appears at the right of the Home tab.

On the **OKO** tab, **Model Styles** places the full-height native **Cell Styles** gallery alongside compact **Finance Formats** (`Finance Silent (Ctrl+1)`, `Finance Styles (__*)`, and first-click default reset), **Insert model styles** (prompts with a live colour preview to either overwrite `Page Layout > Colors` with OKO profile colours, adopt this workbook's existing `Page Layout > Colors` for Headings/Table/Borders/Accents while keeping semantic Good/Bad/Neutral/Input/Links readable, or apply OKO colours to styles only; overwrites Excel's 15 overlapping built-in model styles with an automatic restore backup, adds/updates the 27 compact `_` styles, and migrates/removes legacy `A_*` styles), and **Style Options** (`Reset Cells to Workbook Normal`, `Reset Cells to Blank Excel Default`, `Apply Brand to Built-in Styles`, and `Restore Built-in Excel Styles`), followed by **Headings** and an expanded **Model Roles** grid (`Input`/`Output`/`Calculation`, `Same-sheet`/`Other-sheet`/`External-workbook` links, `Check Cell`/`Note`/`Explanatory Text`, `Normal`/`Total`/`Other roles`, and `Good`/`Neutral`/`Bad`). All model and built-in style colours automatically enforce WCAG 2.1 AA readability (≥ 4.5:1 text contrast and ≥ 3.0:1 border contrast), darkening overly bright brand colours while preserving hue. Excel's native alphabetical ordering places double underscores first (`__0.00`, `__0.0m`, then `_H1`, `_Input`), while Excel's native `Titles and Headings`, `Data and Model`, and `Good, Bad and Neutral` gallery entries match OKO's colours and can be reverted (along with any overwritten `Page Layout > Colors` theme) anytime via **Restore Built-in Excel Styles**.

The **OKO** tab uses Office's default appended position. It does not overwrite a customised ribbon order or reposition tabs loaded later by another add-in (such as Power Pivot, Analysis, or a user's `Custom` tab). To move it to the far right in an existing Excel setup, use **File > Options > Customize Ribbon**, select **OKO**, and click **Move Down** (Excel saves this order permanently across restarts and upgrades). Do not reset all ribbon customisations.

See [Microsoft's tab-position specification](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-customui/141f881c-a5a4-473f-9449-55d3d36579ed) and [Excel's alphabetical style collection](https://learn.microsoft.com/en-us/office/vba/api/excel.style).

## Easy Install (No Technical Knowledge Required)

You do **not** need Git, Visual Studio, PowerShell, or administrator rights to install OKO.

### 1. Download the Installer
Go to the **[Releases](https://github.com/okelytax/oko/releases)** page on GitHub and download **`OKOSetup.exe`** from the latest release.

> **Using a work laptop?** Because `OKOSetup.exe` is an unsigned open-source installer, Windows SmartScreen or your IT endpoint policy may warn or block it. If SmartScreen shows *"Windows protected your PC"*, click **More info → Run anyway** (or ask your IT team to review the source code and `SHA256SUMS.txt` first; never bypass corporate security policies).

### 2. Close Microsoft Office
Close all open windows of **Excel**, **Word**, **PowerPoint**, and **Classic Outlook**.

### 3. Run the Installer
1. Double-click **`OKOSetup.exe`**.
2. Leave the default install folder and host checkboxes as they are (or untick any Office app you do not want).
3. *(Optional)* Tick **Enable Excel audit & visualisation (OKO XL tab)** if you want Excel risk checks, formula maps, dependency graphs, tracing, hygiene, and workbook comparison enabled right away (**off by default**; you can also toggle it anytime inside Excel under **OKO > Tools > Advanced > Show OKO XL tab**).
4. Under **Time zone**, leave **`Follow Windows system time zone (Automatic)`** selected (or pick a pinned Windows time zone and optional short display label for timestamps and Outlook Copy Details).
5. Click **Install** (if upgrading from a prior installation, `OKOSetup.exe` automatically cleans up prior per-user registrations to prevent duplicate Ribbons and migrates your existing profile, settings, and custom prompts).
6. Wait for `[OK] Mutation journal committed cleanly.` in the log box, then close the installer.

### 4. Reopen Office
Open Excel, Word, PowerPoint, or Classic Outlook. You will see the new **OKO** tab on the Ribbon!

---

## Customise with Your Company's Colours & Writing Style (Optional — 3 Minutes)

By default, OKO uses a clean **Neutral** colour palette and hides Brand Colour buttons so it stays completely generic.

Want OKO to match your organisation's brand palette, fonts, bullet spacing, and writing style?

1. Open our ready-to-use **[Work AI / LLM Brand Profile Prompt](docs/CREATE-BRAND-PROFILE-PROMPT.md)**.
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

Loaded files are copied locally into `%LOCALAPPDATA%\OKO\Prompts\` (surviving updates and never uploaded anywhere). See the full **[Custom Outlook AI Prompts Guide](docs/OUTLOOK-CUSTOM-PROMPTS.md)** for formatting tips and a ready-to-paste Work AI prompt to generate all three files from your writing guide.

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
- **AI / Open-Source Transparency:** See **[ACKNOWLEDGMENTS.md](ACKNOWLEDGMENTS.md)** for full disclosure of LLM/AI assistance during development, confirmation of **zero third-party runtime dependencies**, credited Microsoft/ECMA/W3C specifications, and our clean-room IP boundary.
- **Local-only & Safe by Design:** Zero network calls, zero telemetry, zero automatic email sending (`donotsend` Bcc guard on Approval and Safe Reply All drafts, fail-closed Outbox/submitted-message protection), and zero macro-enabled templates (`.xlam`/`.dotm`/`.ppam`).

---

## For Developers & IT Administrators

OKO is built as four **per-user `.NET Framework 4.8` AnyCPU COM Add-ins (`IDTExtensibility2` + `IRibbonExtensibility`)** with **zero PIA**, **zero VSTO**, and **zero NuGet dependencies**, backed by a pure Office-independent core library (`OKO.Core`) and a single-file transactional installer (`OKOSetup.exe`).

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
.\dist\OKOSetup.exe --install --timezone system          # Follow Windows system time zone (or pass a Windows TZ ID)
.\dist\OKOSetup.exe --timezone "AUS Eastern Standard Time" --timezone-label "Sydney"
.\dist\OKOSetup.exe --status                             # Show registered hosts, active Brand Profile, and time zone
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
