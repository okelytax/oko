# OKO

I built **OKO** as a free, open-source Windows formatting and productivity add-in suite for **Microsoft Excel**, **Microsoft Word**, **Microsoft PowerPoint**, and **Classic Microsoft Outlook**.

It runs locally on Windows, needs no administrator rights, makes no internet or telemetry calls, and adds one **OKO** tab to each desktop Office app (plus an optional **OKO XL** audit and visualisation tab in Excel).

---

## Visual Tour

### Excel: `OKO XL` Audit, Visualisation, Tracing & Compare (Optional Tab)

`OKO XL` is off by default (tick **Enable Excel audit & visualisation** during install or toggle **OKO > Tools > Advanced > Show OKO XL tab** anytime). It is strictly read-only on your open workbook and pairs a **dockable Excel Side Pane** with a **wide Visualise & Compare window**:

![Live Microsoft Excel showing the OKO XL ribbon, P&L model with circular reference and error indicators, and the native docked OKO XL Audit Side Pane](docs/images/excel-oko-xl-live.png)

> **Try `OKO XL` immediately with sample workbooks:** Download [Northwind_Model_FY26.xlsx](docs/samples/Northwind_Model_FY26.xlsx) (includes intentional formula anomalies, a 2-cell circular loop, a `#DIV/0!` error, and a broken `#REF!` defined name) and [Northwind_Model_FY26_v2.xlsx](docs/samples/Northwind_Model_FY26_v2.xlsx) (inserted row + added defined name + updated tariffs for testing **Compare Workbooks**).

#### 1. Dockable Side Pane: Risks, Multi-Level Tracer & Pre-Share Hygiene
Docks beside your sheet so you can double-click any risk, upstream/downstream formula node, or hygiene check (very-hidden sheets, broken `#REF!` names, external links, hidden rows, comments) and jump straight to the cell:

![OKO XL Dockable Side Pane showing Risks & Sheet Matrix, Multi-Level Precedent Tracer, and Pre-Share Hygiene](docs/images/oko-xl-side-pane-trio.png)

#### 2. Interactive 2D Formula Map
Spot copied row/column consistency (`>`, `v`, `+`), hardcodes (`C`), cross-sheet links (`L`), formula errors (`E`), and broken-pattern anomalies (`!`) across a sheet, or export a standalone 1:1 colour-coded Excel Map Book:

![OKO XL Interactive 2D Formula Map highlighting an inconsistent formula anomaly in P&L!E6](docs/images/oko-xl-formula-map.png)

#### 3. Workbook Dependency Graph & Offline HTML5/SVG Export
Visualise `Input → Calculation → Output` worksheet flows, external workbooks, hidden sheets, and risk badges. Click any arrow inside Excel to inspect linking formulas, or export a self-contained offline HTML5/SVG map:

![OKO XL Offline Interactive HTML5/SVG Dependency Map with sheet summary and risk badges](docs/images/oko-xl-html-graph.png)

<details>
<summary>View Desktop Interactive Dependency Graph with Formula Drill-Down</summary>

![OKO XL Desktop Dependency Graph with Revenue to P&L formula link drill-down](docs/images/oko-xl-dependency-graph.png)

</details>

#### 4. Workbook Compare (File vs Active Excel, or Two Saved Files)
Compare a saved `.xlsx` or `.xlsm` file directly against your **currently open Excel workbook** (including unsaved edits, `Book1`, and OneDrive/SharePoint files, in either direction via `⇄ Swap`), or compare two saved files offline with automatic row/column shift alignment, formula/value/name/link diffs, and `.xlsm` embedded code SHA-256 checks:

![OKO XL Workbook Compare showing live Excel vs saved file comparison, row-insert alignment, defined-name additions, and formula/value diffs](docs/images/oko-xl-compare.png)

---

### Excel: `Home` Shortcuts & Dedicated `OKO` Tab

Accounting and finance number formatting (`k`/`m`/`b`/`bn`/`t`, `%`, `()`, DR/CR, arrows, bps), silent `Ctrl+1` number formats or `__*` styles, WCAG-checked model styles, one-shot `Cell Fill` / `Fill + Text` painters, and 5-step sign-anchored conditional formats:

**Excel `Home` tab (`OKO Formats` after Number + `OKO Tools` on the right):**
![Microsoft Excel Home tab showing OKO Formats and OKO Tools](docs/images/excel-home-ribbon.png)

**Excel dedicated `OKO` tab:**
![Microsoft Excel OKO tab showing Formats, Model Styles, Headings, Model Roles, Alignment, Cell Paint, Conditional Formats, and Tools](docs/images/excel-oko-ribbon.png)

### Excel: Dedicated `OKO LAMBDA` Tab, Function Insert Panel & Extension Packs

Excel `LAMBDA` tools live in their own **`OKO LAMBDA`** tab (visible by default; toggle anytime under **OKO -> Tools -> Advanced -> Show OKO LAMBDA tab**):

- **Dockable `Function Panel` (`OKO.ExcelLambdaPaneHost`):** Search built-in OKO LAMBDAs, saved custom names, and extension-pack functions; fill required and `[optional]` arguments with one-click `Sel` range pickers; preview the live formula; and insert directly into the active cell (auto-installing missing dependencies and companion sheets).
- **Categorised `Install Name` Dropdown:** Live `<dynamicMenu>` listing every installable built-in, saved custom, and pack name grouped by category, showing `[OK] ... [Installed]` markers for names already in the active workbook, plus one-click `Select Multiple Names...` and `Install All Built-in Names (29)`.
- **Unified `Add New Name from Workbook`:** Capture custom workbook-scoped LAMBDAs from the currently active workbook straight into your local OKO LAMBDA library, or import LAMBDAs and companion sheets from another open or downloaded `.xlsx`/`.xlsm` workbook.
- **Offline `Extension Packs` (including [`okely-tax-review`](https://github.com/okelytax/okely-tax-review)):** Install any local pack release `.zip` (with offline `manifest.json` SHA-256 verification and zip-slip protection) or link a local template folder for automatic discovery of new `.xlsx` modules, with one-click installation of all names + explanatory sheet or standalone zero-sheet LAMBDAs.
- **Manage & Audit:** `Show Names` (`OKO_Defined_Names`), `Remove Names`, `Remove "OKO"`, `Embed Names` (`OKO_Embedded_Backup`), `Saved Library`, and `Manage Packs...`.

---

### Word, PowerPoint & Cross-Host Table Formats

Unified bullet ruler and cell/shape margins, **`1st L / Rest R`** and **`1st L / Rest R / Last L`** table column alignment (right-aligning numeric columns with automatic closing-bracket spacing for parenthesised negatives), one-click **`Apply Default`** on the ribbon face, **`Set Default`** (sniffs the selected table and sets it as default for **All programs** or individual Word, PowerPoint, and Classic Outlook hosts), cross-host `Copy Format` / `Paste Format`, saved `Table Presets`, and single-cell `Cell Fill` / `Fill + Text` painters:

**Microsoft Word (`OKO` tab with right-aligned numeric columns and bracket spacing):**
![Microsoft Word OKO tab showing Paragraph & Alignment with 1st L / Rest R, Margins, Bullets, Table Formats with Apply Default and Set Default, and a right-aligned financial table with closing-bracket spacing](docs/images/word-oko-ribbon.png)

**Microsoft PowerPoint (`OKO` tab):**
![Microsoft PowerPoint OKO tab showing Margins, Bullets, Paragraph & Alignment, Table Formats, and Tools](docs/images/ppt-oko-ribbon.png)

**`Set Default Table` dialog (sniffs the selected table and sets All or per-app defaults):**
![OKO Set Default Table dialog sniffing the selected table with formatting options and per-program default checkboxes](docs/images/table-set-default-dialog.png)

---

### Classic Outlook

Context-specific ribbons for **Mail Compose**, **Mail Read**, **Main Window (Explorer & Inline Replies)**, and **Calendar / Appointments**:

- **Draft Formatting:** `Paste & Format`, `Paste Overwrite`, `Format Selection` (single spacing, smart table styling & numeric right-alignment with closing-bracket spacing, preserves lists, links, and signatures; works on unsaved compose drafts while blocking Outbox and submitted mail), `1st L / Rest R` & `1st L / Rest R / Last L` table alignment, cross-host Table Formats, and one-shot Cell Colour Painters.
- **Safe Review Drafts:** `Approval` (unsent review draft with blank `To`/`Cc`, mandatory `[OKO-DO-NOT-SEND-GUARD]` `Bcc` guard verified not to resolve, current user removed from proposed `Cc`, and inline attachments preserved) and `Safe Reply All` (keeps original `To`/`Cc` with the `[OKO-DO-NOT-SEND-GUARD]` `Bcc` guard; never auto-sends).
- **AI Prompt Exports & Archiving:** `Respond`, `Review draft`, and `Change draft` export standalone Unicode `.msg` briefs with an untrusted-source security boundary and in-Outlook `.txt`/`.md` **Load Prompts**; `Save Email` exports timestamped `.msg` files via the standard Windows folder picker.
- **Copy Details & Taskbar Badge:** Store-aware `Email/Meeting time` and `Sender/Organiser` timestamps in your configured local time zone + GMT, plus a stateless `Clear Taskbar Badge` button for stuck unread-mail taskbar overlays.

> For the complete control-by-control matrix across all four apps, see **[Control-by-Control Feature Coverage](docs/CONTROL-COVERAGE.md)**.

---

## Easy Install

You do not need Git, Visual Studio, PowerShell, or administrator rights to install OKO. Choose whichever option fits your environment:

### Option 1: Single-File Installer (`OKOSetup.exe`), Recommended

1. Go to the **[Releases](https://github.com/okelytax/oko/releases)** page and download **`OKOSetup.exe`** from the latest release.
2. Close all open windows of **Excel**, **Word**, **PowerPoint**, and **Classic Outlook**.
3. Double-click **`OKOSetup.exe`**:

![OKO Per-User Desktop Installer showing desktop app selection, optional OKO XL audit toggle, and automatic time zone setting](docs/images/oko-setup-installer.png)

   - Leave the default install folder and host checkboxes as they are (or untick any app you do not need).
   - *(Optional)* Tick **Enable Excel audit & visualisation (OKO XL tab)** if you want Excel risk checks, formula maps, dependency graphs, tracing, hygiene, and workbook comparison enabled right away (off by default; toggleable anytime in Excel under **OKO > Tools > Advanced > Show OKO XL tab**).
   - Under **Time zone**, leave **`Follow Windows system time zone (Automatic)`** selected, or pick a pinned Windows time zone and optional display label.
   - Click **Install**, wait for `[OK] Mutation journal committed cleanly.`, then close the installer.
4. Reopen Excel, Word, PowerPoint, or Classic Outlook to see the **OKO** tab on the Ribbon.

### Option 2: Zero-`.exe` Install (Office COM Add-ins, No Installer Required)

If you prefer not to run an `.exe` installer, you can load OKO directly through Microsoft Office's built-in COM Add-ins dialog:

1. Download **`OKO-<version>-portable.zip`** from **[Releases](https://github.com/okelytax/oko/releases)**.
2. Right-click the ZIP → **Properties** → tick **Unblock** → **OK**, then extract all files into a permanent local folder (for example `%LOCALAPPDATA%\OKO\portable`). Keep all DLLs together in that folder.
3. In each Office app you want, open **File → Options → Add-ins → Manage: COM Add-ins → Go… → Add…** and select the matching shim DLL for that app (64-bit Office is default; use the `x86\` subfolder for 32-bit Office):
   - **Excel:** `OKO.Excel.x64.dll`
   - **Word:** `OKO.Word.x64.dll`
   - **PowerPoint:** `OKO.PowerPoint.x64.dll`
   - **Classic Outlook:** `OKO.Outlook.x64.dll`
4. Click **OK** and the **OKO** tab appears immediately. Use **Settings** on the **OKO** tab (or **OKO → Tools → Advanced → OKO Settings…** in Excel) to import a Brand Profile or set your time zone without running `OKOSetup.exe`.

| Step 2: Unblock ZIP in Windows Properties | Step 3: Add Shim via Office COM Add-ins |
|---|---|
| ![Windows Properties dialog for OKO-portable.zip showing the Unblock checkbox](docs/images/install-unblock-zip.png) | ![Microsoft Excel COM Add-ins dialog showing OKO for Excel loaded and the Add button](docs/images/install-com-addins.png) |

> **Switching cleanly:** Switching later between `OKOSetup.exe` and the native COM shims automatically cleans up prior per-user registrations so you never get duplicate Ribbons.
>
> **Code signing & SmartScreen:** Free code signing provided by [SignPath.io](https://signpath.io/), certificate by [SignPath Foundation](https://signpath.org/) (see **[SECURITY.md](SECURITY.md)** for my Code Signing Policy, current signing status, and `SHA256SUMS.txt` verification guidance). Never bypass corporate security controls: if SmartScreen or endpoint policy blocks a release, have your IT team review my source code and checksums first.

---

## Optional customisation with your brand's Colours & Writing Style

By default, OKO uses a **Neutral** colour palette and hides Brand Colour buttons. To match your organisation's palette, fonts, bullet spacing, and writing style:

1. Open my **[Work AI / LLM Brand Profile Prompt](docs/CREATE-BRAND-PROFILE-PROMPT.md)**.
2. Paste it into your **work AI assistant** (ChatGPT Enterprise, Copilot, Claude, or Gemini) alongside your brand guidelines, writing guide, or website.
3. Save the output as **`profile.json`**.
4. Import `profile.json` directly inside any Office app via **Settings** on the **OKO** tab (**OKO → Tools → Advanced → OKO Settings…** in Excel) for immediate Ribbon refresh, or click **Import Brand Profile (.json)…** inside **`OKOSetup.exe`**.

You can also edit [docs/profile.example.json](docs/profile.example.json) by hand (legacy roaming `OfficeProfile.ini` with `Schema=1` is also supported). Your profile stays local (`%LOCALAPPDATA%\OKO\profile.json`) and is preserved across upgrades and reinstalls; see [profile discovery and clean reinstalls](docs/ARCHITECTURE.md#external-profiles-and-clean-reinstalls).

---

## Customise Classic Outlook AI Prompts (`.txt` or `.md`)

Classic Outlook's **Respond**, **Review draft**, and **Change draft** buttons use built-in neutral prompts by default. To load your own `.txt` or `.md` files:

1. Click **Load Prompts** on the **OKO** tab in Classic Outlook (or on the **Message** tab while drafting an email).
2. Click **Load .txt / .md...** next to **Respond**, **Review draft**, or **Change draft** and choose your file.
3. Click **Reset** anytime to revert to the built-in default.

Files are stored locally in `%LOCALAPPDATA%\OKO\Prompts\` and survive updates. See **[Customise Classic Outlook AI Prompts](docs/OUTLOOK-CUSTOM-PROMPTS.md)** for details and a prompt template.

---

## How to Uninstall or Reset

- **Remove your brand profile:** Open **Settings** on the **OKO** tab (or **OKO → Tools → Advanced → OKO Settings…** in Excel) → **Reset to Neutral** (also available in `OKOSetup.exe`).
- **Uninstall (`OKOSetup.exe`):** Close Office, then run `OKOSetup.exe` → **Uninstall** (or use **Windows Settings → Apps → Installed apps → OKO → Uninstall**).
- **Remove (Zero-`.exe` COM shim):** In each Office app, go to **File → Options → Add-ins → Manage: COM Add-ins → Go…** → select **OKO** → **Remove** (then delete the extracted folder once Office is closed).

Uninstalling removes only OKO's files and per-user (`HKCU`) registrations; your documents, emails, and other add-ins are untouched.

---

## System Requirements

- **Windows 10 (1903+)** or **Windows 11** (64-bit or 32-bit; `.NET Framework 4.8` is built into Windows).
- **Desktop Microsoft Office for Windows:** Microsoft 365 Apps, Office 2024, Office 2021, or Office 2019.
- **Classic Outlook (`OUTLOOK.EXE`)** is required for Outlook features (Microsoft's web-based *New Outlook* does not support desktop COM add-ins or `WordEditor`).
- **Excel `OKO LAMBDA` Tab & Library** require Microsoft 365 Excel (`LAMBDA`, `LET`, `MAP`, `BYROW`, `BYCOL`, `XLOOKUP`, `XMATCH`, `TEXTSPLIT`, and `REGEXTEST`/`REGEXEXTRACT` for regex extension packs such as `okely-tax-review`).

---

## Privacy, Licence, Philosophy & Credits

- **Why Free & Open Source?** Inspired by an impoverished upbringing thankful for **Linus Torvalds's** pragmatic open-source movement, and tuned by **Alex O'Connor's** first-principles philosophical consistency: modern AI makes building software dramatically faster *because* LLMs were trained on decades of public open-source code, so giving OKO away under MIT closes that reciprocity loop. Applied at scale, treating corporate tax execution and compliance plumbing like Linux kernel infrastructure (open reference engines, unit-tested statutory rules, and reproducible audit trails) can make global tax systems clearer, faster, and more accurate for authorities and service providers alike. Read the full essay in **[docs/PHILOSOPHY.md](docs/PHILOSOPHY.md)**.
- **Licence:** [MIT License](LICENSE).
- **Security & Code Signing Policy:** See **[SECURITY.md](SECURITY.md)** for vulnerability reporting and my open-source code signing policy.
- **AI, Open-Source & Creator Credits:** See **[ACKNOWLEDGMENTS.md](ACKNOWLEDGMENTS.md)** for LLM assistance disclosure, zero third-party runtime dependency confirmation, open-source spreadsheet-engineering credits (`ExceLint`, TU Delft `XLParser`, `workbook-trace`, `daff`, `git-xl`, and others), Excel community educator credits (including **Mark Proctor / Excel Off The Grid**), credited platform specifications, and my clean-room IP boundary.
- **Local-only & Safe by Design:** Zero network calls, zero telemetry, mandatory `[OKO-DO-NOT-SEND-GUARD]` `Bcc` guard on Approval and Safe Reply All drafts (verified not to resolve before showing the draft), in-memory-only diagnostics (`Build info` -> `Copy Diagnostics`), and fail-closed Outbox/submitted-message protection.

---

## For Developers & IT Administrators

OKO is built as four **per-user `.NET Framework 4.8` AnyCPU COM Add-ins (`IDTExtensibility2` + `IRibbonExtensibility`)** with **zero NuGet or third-party runtime dependencies**, backed by a pure core library (`OKO.Core`), thin static-CRT native C++ COM shims (`OKO.ComShim`, `x64` + `x86`), and a transactional single-file installer (`OKOSetup.exe`).

> **Need IT / InfoSec sign-off?** Send your IT or security team the **[1-Page IT & InfoSec Summary](docs/IT-SECURITY-SUMMARY.md)** (covers MIT licence, zero telemetry/network calls, zero third-party packages, `HKCU`-only footprint, zero-`.exe` COM shims, `SHA256SUMS.txt`, and `scripts/validate.ps1`).

> **Contributing or automating edits?** See **[CONTRIBUTING.md](CONTRIBUTING.md)** and **[AGENTS.md](AGENTS.md)** for repository architecture, invariants, and fast inner-loop build/test flags (`-SkipShims`, `-Filter`, `-UseBuildOutputs`).

### Build, Test, and Audit from Source

Prerequisites: Windows, `.NET Framework 4.8`, Visual Studio Build Tools (MSBuild + C++ `x64`/`x86` build tools), and **PowerShell 7 (`pwsh`)**.

```powershell
# 1. Build all 4 COM add-ins, 8 native COM shims (x64 + x86), tests, portable ZIP, manifest.json, and OKOSetup.exe
pwsh -NoProfile -File .\scripts\build.ps1

# 2. Run unit tests + safe adapter/package regressions + validator regressions (no install or Office startup)
pwsh -NoProfile -File .\scripts\test.ps1 -Integration

# 3. Run read-only installer validation and clean-room audit
.\dist\OKOSetup.exe --validate
pwsh -NoProfile -File .\scripts\validate.ps1
```

### Installer CLI Options

```powershell
.\dist\OKOSetup.exe --validate                           # Read-only pre-flight (zero writes)
.\dist\OKOSetup.exe --install                            # Per-user HKCU install into %LOCALAPPDATA%\OKO\bin
.\dist\OKOSetup.exe --install --hosts excel,outlook      # Install selected Office hosts only
.\dist\OKOSetup.exe --install --enable-excel-audit       # Enable the Excel OKO XL tab on install (default off)
.\dist\OKOSetup.exe --disable-excel-audit                # Hide the Excel OKO XL tab
.\dist\OKOSetup.exe --install --timezone system          # Follow Windows system time zone (or pass a Windows TZ ID)
.\dist\OKOSetup.exe --timezone "AUS Eastern Standard Time" --timezone-label "Sydney"
.\dist\OKOSetup.exe --status                             # Show hosts, OKO XL state, brand profile, and time zone
.\dist\OKOSetup.exe --import-profile profile.json        # Validate & import a brand profile JSON/INI
.\dist\OKOSetup.exe --remove-profile                     # Remove local profile.json
.\dist\OKOSetup.exe --uninstall [--purge-settings]       # Remove OKO files and HKCU keys only
```

### Technical Documentation

- [Sample Excel Workbooks for Testing OKO & OKO XL](docs/samples/)
- [Create Your Brand Profile Using Your Work AI](docs/CREATE-BRAND-PROFILE-PROMPT.md)
- [Customise Classic Outlook AI Prompts (.txt / .md)](docs/OUTLOOK-CUSTOM-PROMPTS.md)
- [Why Free & Open Source? (Philosophy)](docs/PHILOSOPHY.md)
- [IT & InfoSec One-Page Summary](docs/IT-SECURITY-SUMMARY.md)
- [Architecture, Profile Discovery & IT Notes](docs/ARCHITECTURE.md)
- [Control-by-Control Feature Coverage](docs/CONTROL-COVERAGE.md)
- [Testing, Verification & Clean-Room Audit](docs/TESTING.md)
- [Security & Code Signing Policy](SECURITY.md)
- [Contributing Guide](CONTRIBUTING.md) and [Agent & Developer Architecture Guide](AGENTS.md)
- [Acknowledgments, AI Disclosure & Third-Party Notices](ACKNOWLEDGMENTS.md)
