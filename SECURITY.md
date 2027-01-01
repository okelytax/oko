# Security Policy

## Supported Versions

Security fixes are delivered on the latest tagged release on `main`:

| Version | Supported |
| --- | --- |
| Latest `v*` release | Yes |
| Older releases | No (upgrade to latest) |

## Reporting a Vulnerability

If you discover a security vulnerability in OKO (including COM registration, Open XML parsing, path handling, Outlook export/Outbox guards, or native COM shim behaviour), please report it privately through GitHub Security Advisories:

- **Report privately:** <https://github.com/okelytax/oko/security/advisories/new>

Please include:
- A clear description of the issue and affected host (`Excel`, `Word`, `PowerPoint`, `Classic Outlook`, `OKOSetup.exe`, or `OKO.ComShim`).
- Minimal reproduction steps or a synthetic test fixture (do not attach confidential or production documents).
- Any suggested mitigation or patch.

Do not open a public GitHub issue for undisclosed security vulnerabilities. I will acknowledge reports promptly and coordinate a fix and release advisory before public disclosure.

## Code Signing Policy

Free code signing is provided by [SignPath.io](https://signpath.io/), certificate by [SignPath Foundation](https://signpath.org/) (once project enrolment is active; each GitHub Release notes its signing status and always publishes `SHA256SUMS.txt`).

### Scope & Build Provenance
- **License & source transparency:** OKO is open-source software licensed under the MIT License in the public repository `https://github.com/okelytax/oko`.
- **Signed artefacts:** Official release builds sign the 6 managed assemblies (`OKO.Core.dll`, `OKO.ComInterop.dll`, `OKO.Excel.dll`, `OKO.Word.dll`, `OKO.PowerPoint.dll`, `OKO.Outlook.dll`), the 8 native COM shim DLLs (`OKO.*.x64.dll` and `x86/OKO.*.x86.dll`), and the single-file installer (`OKOSetup.exe`) in a two-stage pipeline so both the inner binaries and outer installer carry verified Authenticode signatures.
- **Automated CI-only builds:** Signed release binaries are built exclusively on GitHub-hosted `windows-latest` runners directly from tagged commits (`v*`) on `main` via `.github/workflows/build-and-release.yml` (SHA-pinned actions, `persist-credentials: false`, least-privilege `contents: read` default permissions, tag-restricted `release-signing` environment, and automated Authenticode + timestamp + certificate thumbprint parity verification on all 14 DLLs and `OKOSetup.exe`). Locally compiled binaries are never submitted for signing.
- **Mandatory pre-signing gates:** Every release build must pass:
  1. Full unit test suite (`OKO.Tests`).
  2. Safe adapter and package integration regression suite (`OKO.IntegrationTests` + `ValidateRegression.ps1`).
  3. Read-only installer integrity verification (`OKOSetup.exe --validate`).
  4. Deep multi-encoding source, binary, archive, and embedded-payload clean-room audit (`scripts/validate.ps1`, 0 findings required).

### Team Roles & Governance
- **Committers, Reviewers, and Release Approvers:** Repository maintainer (`@okelytax`), secured with multi-factor authentication (2FA) on GitHub and SignPath.
- **Contribution model:** External contributions arrive via pull requests, require maintainer review and passing CI before merging to `main`, and cannot trigger signing or release workflows.

### Privacy & Offline Guarantee
- OKO operates **100% offline** with zero network requests, zero telemetry, zero analytics, zero disk diagnostic logs (diagnostics stay in a 200-entry in-memory ring buffer copied only on demand via **Build info → Copy Diagnostics**), and zero background auto-updaters.
- All document formatting, OKO XL workbook audits, Open XML comparisons, and Outlook `.msg` exports execute strictly on the local machine.
- Installation is strictly per-user (`HKCU` and `%LOCALAPPDATA%\OKO`) with zero administrator rights required.
