# OKO: IT & InfoSec One-Page Summary

This one-page handoff gives IT, Endpoint Management, and Information Security reviewers the facts needed to evaluate **OKO** (`https://github.com/okelytax/oko`) for Windows desktop Microsoft Office environments.

---

## 1. At-a-Glance Profile

| Control Area | Summary |
|---|---|
| **Licence & Source** | **[MIT License](../LICENSE)**: 100% public, clean-room source code with zero proprietary or closed-source binaries. |
| **Network & Telemetry** | **100% offline**: zero outbound HTTP/HTTPS calls, zero telemetry, zero analytics, zero cloud backends, zero disk diagnostic logs (200-entry in-memory ring buffer copied only on demand via `Build info`), and zero background auto-updaters. |
| **Runtime Dependencies** | Built-in Windows **`.NET Framework 4.8`** + static-CRT Win32 C++ shims (`/MT`). **Zero NuGet / third-party runtime packages** and zero VC++ redistributables required. |
| **Privileges & Scope** | Strictly **per-user** (`HKCU` + `%LOCALAPPDATA%\OKO`). **Zero administrator rights**, zero `HKLM` modifications, zero Windows services, and zero scheduled tasks. |
| **Install Options** | 1. **`OKOSetup.exe`**: single-file per-user installer with transactional rollback journal and read-only `--validate` pre-flight.<br>2. **Zero-`.exe` Portable ZIP**: 8 native COM shims (`OKO.<App>.x64.dll` / `x86\OKO.<App>.x86.dll`) loaded directly via Office **File → Options → Add-ins → COM Add-ins → Add…** (no `.exe` or script required). |
| **Supported Hosts** | Desktop Microsoft **Excel**, **Word**, **PowerPoint**, and **Classic Outlook** (Microsoft 365, Office 2024, 2021, 2019; 64-bit and 32-bit Windows). |
| **Build Provenance** | Built publicly on GitHub-hosted `windows-latest` runners via [`.github/workflows/build-and-release.yml`](../.github/workflows/build-and-release.yml) with deterministic Release builds (`<Deterministic>true</Deterministic>`, `/BREPRO`, PDBs omitted), `manifest.json`, and **`SHA256SUMS.txt`**. |

---

## 2. Exact Filesystem & Registry Footprint

- **Binaries (`OKOSetup.exe` install):** `%LOCALAPPDATA%\OKO\bin\` (6 managed DLLs: `OKO.Core.dll`, `OKO.ComInterop.dll`, `OKO.Excel.dll`, `OKO.Word.dll`, `OKO.PowerPoint.dll`, `OKO.Outlook.dll`, plus 3 default plain-text prompt templates). Portable zero-`.exe` installs reside in whichever local user folder the user extracts `OKO-<version>-portable.zip` into.
- **Per-user data:** `%LOCALAPPDATA%\OKO\` (`settings.json`, optional local `profile.json`, `table-presets.json`, `table-clipboard.json`, `Prompts\`, `Journals\`).
- **Registry (strictly `HKCU`, zero `HKLM` keys):**
  - `HKCU\Software\Classes\OKO.*` and `HKCU\Software\Classes\CLSID\{E220D4B2-8C3E-4D9F-8B22-000100000001..000400000004}` (plus Excel's dockable task pane host `OKO.ExcelTaskPaneHost`, `{E220D4B2-8C3E-4D9F-8B22-000100000011}`, and per-user `TypeLib` entries if using the native COM shims).
  - `HKCU\Software\Microsoft\Office\{Excel,Word,PowerPoint,Outlook}\Addins\OKO.*AddIn` (`LoadBehavior = 3`).
  - `HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\OKO` (when installed via `OKOSetup.exe`).
- **Clean removal:** Run `OKOSetup.exe --uninstall` (or Windows **Settings → Apps → OKO → Uninstall**), or remove via Office **COM Add-ins → Remove**. Uninstalling touches only OKO's files and `HKCU` keys.

---

## 3. Built-In Security & Data-Safety Controls

- **No outbound NTLM / symlink attacks:** Shared `LocalPathGuard` routes all local file, brand-profile, prompt, and Open XML workbook paths to reject UNC/SMB (`\\`, `//`, mixed-slash `\/`, `/\`), device/pipe (`\??\`, `\\?\`, `\\.\`), NTFS Alternate Data Streams (`:`), DOS reserved names, and reparse points/symlinks before reading or writing.
- **Hardened XML & spreadsheet parsing:** All XML/Open XML readers enforce `DtdProcessing.Prohibit` and `XmlResolver = null`, streaming ZIP-bomb byte limits, canonical OPC duplicate-part checks, formula-injection sanitisation on exported audit books and clipboard text, and a strict Content Security Policy (CSP) on offline HTML dependency graphs.
- **Hardened native C++ COM shims (`src/OKO.ComShim`):** Compiled with `/MT /W4 /WX /GS /guard:cf /sdl` and linked with `/DYNAMICBASE /NXCOMPAT /GUARD:CF /DEPENDENTLOADFLAG:0x800 /BREPRO /DEBUG:NONE` (`/HIGHENTROPYVA` + `/CETCOMPAT` on x64, `/SAFESEH` on x86). Loads `System32\mscoree.dll` explicitly via `LOAD_LIBRARY_SEARCH_SYSTEM32`, avoids overriding Office's `IDTExtensibility2` interface key, and when Authenticode-signed enforces same-signer `WinVerifyTrust` + SHA-256 certificate thumbprint matching on the managed target DLL before CLR activation.
- **Classic Outlook send & Outbox protection:** Fail-closed `MailOutboxGuard` blocks persisted Outbox and `Submitted=True` items across formatting, Approval, and exports; `Approval` and `Safe Reply All` drafts always add a non-send `Bcc` guard (`[OKO-DO-NOT-SEND-GUARD]`), verify `Resolve()` returns `false`, discard the draft on failure, and never auto-send; `.msg` prompt exports run 100% locally, quarantine untrusted `<head>` markup, and verify both plain-text and HTML untrusted-source boundaries on read-back.
- **Read-only Excel audit (`OKO XL`):** Disabled by default on install; never modifies the active workbook (all reports and formula maps write to brand-new unsaved workbooks).

---

## 4. Independent IT Verification & Internal Signing

IT teams can verify a release or rebuild and sign internally in under five minutes:

```powershell
# 1. Verify downloaded release files against SHA256SUMS.txt
Get-Content .\SHA256SUMS.txt
Get-FileHash .\OKOSetup.exe, .\OKO-*-portable.zip, .\manifest.json -Algorithm SHA256

# 2. Read-only pre-flight check (zero filesystem or registry writes)
.\OKOSetup.exe --validate

# 3. Full clean-room build, 135 automated tests, and deep binary/archive audit from source
pwsh -NoProfile -File .\scripts\build.ps1
pwsh -NoProfile -File .\scripts\test.ps1 -Integration
pwsh -NoProfile -File .\scripts\validate.ps1
```

- **Custom private denylist check:** Run `.\scripts\validate.ps1 -DenyListPath C:\path\outside\repo\deny.json` (`{"terms":["..."]}`) to verify zero prohibited strings appear in source, managed assemblies, native shims, portable archives, or `OKOSetup.exe`'s embedded payload.
- **WDAC / AppLocker / Office Trust Center signing:** See [SECURITY.md](../SECURITY.md) for current release signing status and Code Signing Policy. Organisations requiring internal certificates can use the built-in two-stage hooks (`scripts\build.ps1 -StageUnsignedDllsDir <dir>` → sign the 14 DLLs → `scripts\build.ps1 -SignedDllsDir <dir>` → sign `OKOSetup.exe`) to produce an internally trusted package with zero code changes.

---

## 5. Further Documentation

- [Security & Code Signing Policy](../SECURITY.md)
- [Architecture & Registry Details](ARCHITECTURE.md)
- [Testing, Verification & Clean-Room Audit](TESTING.md)
- [Acknowledgments, AI Disclosure & Third-Party Notices](../ACKNOWLEDGMENTS.md)
