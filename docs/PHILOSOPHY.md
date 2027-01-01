# Why OKO Is Free & Open Source

Inspired by an impoverished upbringing thankful for Linus Torvalds's pragmatic open-source movement, and tuned by Alex O'Connor's first-principles philosophical consistency, I built **OKO** as a free, open-source desktop Microsoft Office suite (Excel financial formatting, the read-only `OKO XL` audit engine, cross-host table styling, and Classic Outlook safety tooling) and released every line under the [MIT License](../LICENSE).

---

## 1. The AI Commons Dividend (First-Principles Reciprocity)

Alex O'Connor's approach to reasoning is straightforward: trace an argument from first principles, test whether your actions stay consistent with your premises, and steelman the opposing view before deciding where you stand.

Apply that lens to building software today:

- **Building reliable software is dramatically faster now than it was five years ago.** I built OKO with AI coding assistants working under my specification, architecture review, and automated test suite.
- **Why can modern LLMs write clean C#, Win32 C++, Open XML parsers, and graph algorithms at all?** Because they were trained on decades of public open-source code, documentation, specifications, and community knowledge contributed freely by thousands of engineers.
- **The reciprocity test:** If I can only build a tool this quickly because I stood on top of an open commons, locking the result behind a paywall or closed binary breaks the very loop that made it possible.

Releasing OKO under the MIT licence is the consistent choice: draw from the open commons, build something practical, and put it straight back into the commons.

---

## 2. Linus Torvalds's Pragmatism: Shared Plumbing Beats Duplicated Silos

Growing up without spare money to spend on proprietary software teaches you quickly how much open-source tools matter. Linus Torvalds did not build Linux or Git out of abstract ideology; his case for open source has always been engineering pragmatism:

- *"Talk is cheap. Show me the code."*
- *"Given enough eyeballs, all bugs are shallow."*

When shared infrastructure lives in the open, nobody has to keep reinventing the same plumbing in isolation. Every bug found once is fixed for everyone. Every edge case gets captured in a public regression test. Every user and every IT security team can inspect the code directly instead of trusting a marketing brochure.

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
3. **Reproducible, inspectable audit trails:** Deterministic builds and read-only workbook verification tools (such as `OKO XL`) that make formula structure, dependencies, and version diffs transparent without uploading confidential client data to external clouds.
4. **Common productivity and review foundations:** Shared, zero-telemetry desktop tooling so practitioners spend less time wrestling with formatting, broken links, or manual spreadsheet diffs and more time on genuine technical judgement.

Just as Linux gave the entire software industry a stronger, faster, safer foundation to build on, open-sourcing shared tax infrastructure improves accuracy, transparency, and speed for tax authorities, service providers, and taxpayers alike.

---

## 4. Show Me the Code

OKO is one small, practical contribution to that architecture:

- **100% open source ([MIT License](../LICENSE)):** Fork it, audit it, sign it internally, or adapt it to your own organisation's brand profile locally.
- **100% offline and inspectable:** Zero network calls, zero telemetry, zero external runtime dependencies.
- **Built to be verified:** Run `.\scripts\build.ps1`, `.\scripts\test.ps1 -Integration`, and `.\scripts\validate.ps1` yourself, try the sample workbooks in [docs/samples/](samples/), or read the [1-Page IT & InfoSec Summary](IT-SECURITY-SUMMARY.md).

If you work in tax, finance, accounting, or public-sector engineering and care about open, inspectable compliance infrastructure, pull requests and ideas are always welcome in [GitHub Discussions](https://github.com/okelytax/oko/discussions).
