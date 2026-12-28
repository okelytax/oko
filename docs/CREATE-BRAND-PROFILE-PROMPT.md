# Create Your Brand Profile Using Your Work AI / LLM

OKO ships with clean, neutral colours out of the box. In about **3 minutes**, you can ask your workplace AI assistant (such as ChatGPT Enterprise, Microsoft 365 Copilot, Claude, or Gemini) to read your organisation's **brand guidelines**, **writing/style guide**, or **website** and generate a ready-to-import `profile.json` file.

Your `profile.json` stays **100% on your own computer** — nothing about your organisation is ever uploaded to GitHub.

> **Privacy tip:** If your brand or writing guide is an internal company document, use your organisation's approved work AI tool (not a personal public account).

---

## Step 1 — Copy this prompt into your work AI

Attach your company's brand guidelines PDF, colour palette, writing/style guide, or paste your company's public website link alongside the prompt below:

````text
I use OKO (a local Windows formatting add-in for Excel, Word, PowerPoint, and Classic Outlook).
Please read the attached brand guidelines / writing style guide / website I have provided and create a valid `profile.json` file for OKO to use.

Follow these rules strictly:
1. Output a single, valid JSON code block named `profile.json` using the exact schema below.
   - Use strict 6-digit `#RRGGBB` hex colours for every colour field.
   - Do NOT include JSON comments (`//`), trailing commas, employee names, email addresses, internal URLs, tenant IDs, or confidential text.
   - If a value is not specified in my brand/style guide, choose a clean, accessible value that harmonises with the brand palette and note your assumptions briefly AFTER the JSON block.
2. Colour & accessibility rules:
   - `label`: Short Ribbon group title (22 characters or fewer, e.g. "Acme Colours").
   - `palette`:
     - `primary`: Main brand colour (typically dark or rich; used for headings, primary accents, and text on light fills).
     - `accent`: Secondary brand colour.
     - `highlight`: Soft light tint suitable for cell/text highlighting (ensure dark `primary` text is readable on it).
     - `darkAccent`: Deep dark neutral or dark brand shade.
     - `lightAccent`: Very light neutral/tinted background shade.
     - `brightAccent`: Vibrant accent colour for callouts/charts.
     - `positive`: Readable green for favourable variances / "Good" status.
     - `negative`: Readable red for unfavourable variances / "Bad" status.
     - `ink`: Primary dark body text colour (near-black or dark charcoal).
     - `paper`: Page/light background colour (usually `#FFFFFF`).
   - `swatchLabels`: Short 1-to-2-word Ribbon labels matching my brand colour names.
   - `tableHeaderHex` & `tableHeaderTextHex`: Must achieve at least WCAG AA 4.5:1 contrast (e.g., `#FFFFFF` text on a dark `primary` table header).
   - `tableGridHex`: Subtle light grey/neutral for thin 0.5 pt inner table borders.
   - `modelColours` (Excel financial model styles): Keep `*Fill` colours very pale/soft pastels so dark text stays effortless to read on screen and in print, while `accent`, `positive`, `modelInput`, `modelLink`, `referenceLink`, `negativeInk`, `modelNeutral`, and `modelMuted` achieve WCAG AA ≥ 4.5:1 contrast on light fills/white (OKO also automatically darkens overly bright style text/borders to preserve accessibility).
3. Typography, bullets, and Outlook Approval rules:
   - `preferredFontFamily`: My primary Windows/Office-safe corporate font for Classic Outlook draft formatting (if my brand uses a web-only font, pick the approved Microsoft Office fallback font such as Aptos, Calibri, Segoe UI, or Arial; Excel styles follow each workbook's own `Normal` font and size).
   - `preferredBodyFontSizePt`: Whole number from 6 to 72 for Classic Outlook draft body text (typically 10 or 11).
   - `bulletPreset`: `marginToBulletCm` and `bulletToTextCm` (each between `0` and `5` cm, e.g. `0.0` and `0.35` or `0.50`).
   - `approvalGreeting`: Short greeting matching my house style (e.g. `"Hi"` or `"Hello"`).
   - `approvalColourHex`: Brand colour for the Outlook Approval header text.
   - `approvalBccPlaceholder`: MUST remain `"donotsend"` (safety guard that prevents accidental sending of review drafts).

Exact `profile.json` schema to output:
```json
{
  "label": "Brand Colours",
  "defaultCurrencySymbol": "$",
  "preferredFontFamily": "Calibri",
  "preferredBodyFontSizePt": 11,
  "palette": {
    "primary": "#1E3A5F",
    "accent": "#2B6CB0",
    "highlight": "#FEF3C7",
    "darkAccent": "#1A202C",
    "lightAccent": "#EDF2F7",
    "brightAccent": "#0D9488",
    "positive": "#166534",
    "negative": "#991B1B",
    "ink": "#111827",
    "paper": "#FFFFFF"
  },
  "swatchLabels": {
    "primary": "Primary",
    "accent": "Accent",
    "highlight": "Highlight",
    "darkAccent": "Dark",
    "lightAccent": "Light",
    "brightAccent": "Bright",
    "positive": "Positive",
    "negative": "Negative",
    "ink": "Ink"
  },
  "tableHeaderHex": "#1E3A5F",
  "tableHeaderTextHex": "#FFFFFF",
  "tableGridHex": "#CBD5E1",
  "approvalGreeting": "Hi",
  "approvalColourHex": "#1E3A5F",
  "approvalBccPlaceholder": "donotsend",
  "bulletFont": "Calibri",
  "bulletPreset": {
    "marginToBulletCm": 0.0,
    "bulletToTextCm": 0.35
  },
  "modelColours": {
    "modelMuted": "#64748B",
    "inputFill": "#EFF6FF",
    "positiveFill": "#DCFCE7",
    "importFill": "#F0FDFA",
    "exportFill": "#CCFBF1",
    "calcFill": "#F8FAFC",
    "neutralFill": "#FEF9C3",
    "negativeFill": "#FEE2E2",
    "negativeInk": "#991B1B",
    "modelNeutral": "#854D0E",
    "modelLink": "#15803D",
    "modelInput": "#1D4ED8",
    "referenceLink": "#2B6CB0"
  }
}
```

OPTIONAL — Writing Guide Prompt Templates:
If I attached a writing or tone-of-voice guide, also output three short plain-text files I can optionally save locally for Classic Outlook's Prompt Export commands (keeping each to 4–6 concise bullet points, matching my house spelling, tone, and clarity rules, with no confidential facts):
- `Prompt_Email.txt` (drafting a reply to an incoming email)
- `Prompt_Review_Draft.txt` (light-touch review suggestions without rewriting in full)
- `Prompt_Change_Draft.txt` (revising a working draft into a polished replacement)
````

---

## Step 2 — Save the JSON to a file

1. Copy the JSON block your AI produced (everything from the opening `{` to the closing `}`).
2. Open **Notepad** on Windows and paste it in.
3. Click **File → Save As**.
4. In **Save as type**, choose **All Files (`*.*`)**.
5. Name the file **`profile.json`** and save it somewhere easy to find (such as your **Desktop** or **Downloads** folder).

---

## Step 3 — Import `profile.json` into OKO (2 clicks)

1. Double-click **`OKOSetup.exe`**.
2. Click **Import Brand Profile (.json)...** and select the `profile.json` file you just saved.
   - The installer automatically checks every colour and setting for typos and copies it into `%LOCALAPPDATA%\OKO\profile.json`.
   - If the AI made a typo in a colour code, the installer tells you the exact field name without overwriting your existing profile.
3. Close and reopen **Excel**, **Word**, **PowerPoint**, or **Classic Outlook**.

Your custom **Profile Colours**, Excel **`Insert model styles`** colour-source dialog (with option to update `Page Layout → Colors`), **`Apply Brand to Built-in Styles`** (Excel **Style Options**), **`Profile default`** bullets (Word & Classic Outlook), and **Outlook table/approval styling** will now use your profile.

### Optional: Installing Custom Outlook Writing Prompts

If your AI also created customised `Prompt_Email`, `Prompt_Review_Draft`, or `Prompt_Change_Draft` (`.txt` or `.md`) files:

1. In Classic Outlook, click **Load Prompts** on the **OKO** tab (or on the **Message** tab while drafting an email).
2. Click **Load .txt / .md...** next to **Respond**, **Review draft**, or **Change draft** and select each file.

Loaded files are copied locally into `%LOCALAPPDATA%\OKO\Prompts` and survive updates. See [Customise Classic Outlook AI Prompts](OUTLOOK-CUSTOM-PROMPTS.md) for details.

---

## Troubleshooting

| Symptom | Fix |
|---|---|
| Notepad saved `profile.json.txt` instead of `profile.json` | Re-save with **Save as type: All Files (`*.*`)** and filename `profile.json`. |
| Setup reports an invalid hex colour | Make sure the colour is 6 hex digits like `#1E3A5F` (not a colour name like `"navy"` or `rgb(...)`). |
| Brand Colours still do not appear in Office | Fully close all open windows of that Office app (including Classic Outlook) and reopen it, then check **Status** in `OKOSetup.exe`. |
| Want to go back to Neutral defaults | Open `OKOSetup.exe` and click **Reset Brand Profile to Neutral**, then restart Office. |
