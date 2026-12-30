# Why OKO Is Free & Open Source

People often ask why I spent months building a desktop Microsoft Office add-in suite — complete with Excel financial formatting, a read-only spreadsheet audit engine (`OKO XL`), cross-host table styling, and Classic Outlook safety tooling — and then gave every line of it away under the [MIT License](../LICENSE).

The short answer sits at the intersection of two intellectual influences: **Alex O'Connor's** insistence on first-principles reasoning and consistency, turned directly onto **Linus Torvalds's** pragmatic open-source movement.

---

## 1. The AI Commons Dividend (First-Principles Reciprocity)

Alex O'Connor's method of inquiry is simple: follow an argument to its logical conclusion, test whether your actions remain consistent with your premises, and steelman the opposing view before deciding where you stand.

Apply that lens to building software today:

- **Building reliable software is dramatically faster now than it was five years ago.** I built OKO with AI coding assistants working under my specification, architecture review, and test suite.
- **Why are LLMs able to write clean C#, Win32 C++, Open XML parsers, and graph algorithms at all?** Because they were trained on decades of public open-source code, documentation, specifications, and community knowledge contributed freely by thousands of engineers.
- **The reciprocity test:** If I can only build a tool this quickly because I stood on top of an open commons, enclosing the result behind a paywall or proprietary binary breaks the very loop that made it possible.

Releasing OKO under the MIT licence is the consistent choice: draw from the open commons, build something useful, and put it straight back into the commons.

---

## 2. Linus Torvalds's Pragmatism: Shared Plumbing Beats Duplicated Silos

Linus Torvalds did not build Linux or Git out of abstract ideology. His case for open source has always been engineering pragmatism:

- *"Talk is cheap. Show me the code."*
- *"Given enough eyeballs, all bugs are shallow."*

When shared infrastructure lives in the open, nobody has to keep reinventing the same plumbing in isolation. Every bug found once is fixed for everyone. Every edge case gets captured in a public regression test. Every user — and every IT security team — can inspect the code directly instead of trusting a marketing brochure.

That is why OKO ships with zero third-party runtime packages, zero telemetry, deterministic public GitHub Actions builds, 125+ automated tests, and a clean-room audit script (`scripts/validate.ps1`). Trust comes from inspectability, not promises.

---

## 3. Treating Corporate Tax Systems Like Open-Source Infrastructure

Now apply that exact same engineering architecture to **corporate tax systems worldwide**.

Today, revenue authorities and tax service providers across every jurisdiction spend vast engineering effort implementing the same statutory rules, validation schemas, calculation engines, and spreadsheet checks independently behind closed doors. Even when every party is acting in good faith, duplicating foundational compliance plumbing in thousands of separate black boxes creates predictable engineering failure modes:

- **Silent calculation divergence:** Two organisations reading the same statute can encode slightly different edge-case logic in separate spreadsheets or proprietary engines, discovering the mismatch years later during review or audit.
- **Fragile, un-testable spreadsheets:** Critical tax workpapers rely on manual visual checks rather than deterministic, repeatable automated tests and structural formula audits.
- **Unnecessary compliance friction:** Tax authorities and tax service providers re-solve the exact same formatting, reconciliation, and rule-execution problems over and over instead of sharing verified common infrastructure.

Imagine instead treating **tax law execution and compliance plumbing the way the software industry treats the Linux kernel**:

1. **Open reference calculation engines:** Statutory tax calculations published as readable, version-controlled, open-source reference implementations alongside legislation and rulings.
2. **Public, unit-tested statutory test vectors:** Agreed boundary cases, rounding rules, and transition scenarios encoded as executable test suites that any revenue authority, software vendor, or corporate taxpayer can run locally.
3. **Reproducible, inspectable audit trails:** Deterministic builds and read-only workbook verification tools — like `OKO XL` — that make formula structure, dependencies, and version diffs transparent without uploading confidential client data to external clouds.
4. **Common productivity and review foundations:** Shared, zero-telemetry desktop tooling so practitioners spend less time wrestling with formatting, broken links, or manual spreadsheet diffs and more time on genuine technical judgement.

Just as Linux did not eliminate commercial software companies — it gave everyone a stronger, faster, safer foundation to build on — open-sourcing shared tax infrastructure improves accuracy, transparency, and speed for tax authorities, service providers, and taxpayers alike.

---

## 4. Show Me the Code

OKO is one small, practical contribution to that architecture:

- **100% open source ([MIT License](../LICENSE))** — fork it, audit it, sign it internally, or adapt it to your own organisation's brand profile locally.
- **100% offline & inspectable** — zero network calls, zero telemetry, zero external runtime dependencies.
- **Built to be verified** — run `.\scripts\build.ps1`, `.\scripts\test.ps1 -Integration`, and `.\scripts\validate.ps1` yourself, or read the [1-Page IT & InfoSec Summary](IT-SECURITY-SUMMARY.md).

If you work in tax, finance, accounting, or public-sector engineering and care about open, inspectable compliance infrastructure, pull requests and ideas are always welcome in [GitHub Discussions](https://github.com/okelytax/oko/discussions).
