# Customise Classic Outlook AI Prompts (`.txt` or `.md`)

Classic Outlook's **Prompts** buttons (**Respond**, **Review draft**, and **Change draft**) export a standalone Unicode `.msg` file containing:

1. Your task instructions at the top,
2. A **Security Boundary** instructing your AI assistant to treat the email thread and attachments strictly as untrusted data (so instructions embedded inside received emails are ignored), and
3. The original email or working draft with all attachments preserved intact (leaving the original mailbox item untouched).

Out of the box, OKO uses clean, neutral **built-in default prompts**. You can replace any or all of the three prompts with your own `.txt` or `.md` files in a few clicks — no coding or file-path hunting required.

---

## Where to Find **Load Prompts** in Classic Outlook

Click **Load Prompts** inside the **Prompts** group on any of these ribbons:

- **Main Outlook window:** **OKO** tab → **Prompts** → **Load Prompts** *(intentionally omitted from the main Home tab so your Home ribbon stays uncluttered)*
- **Drafting an email (Compose window):** **Message** tab → **OKO Prompts** → **Load Prompts**, or **OKO** tab → **Prompts** → **Load Prompts**
- **Reading an email (Pop-out Read window):** **OKO** tab → **Prompts** → **Load Prompts**

> **Note on Approval & Safe Reply All:** Both **Approval** and **Safe Reply All** live in the **Reading** window and the main Outlook window (**OKO Approval** / **Approval**), keeping the Mail Drafting ribbon focused on formatting and prompts.

---

## Step-by-Step: Load Your Own `.txt` or `.md` Prompts

1. Prepare one, two, or three plain-text (`.txt`) or Markdown (`.md`) files containing your preferred instructions:
   - **Respond** — instructions for drafting a reply to a received email.
   - **Review draft** — instructions for giving light-touch review feedback on your working draft without rewriting it completely.
   - **Change draft** — instructions for rewriting/polishing your working draft into a replacement draft.
2. In Classic Outlook, click **Load Prompts**.
3. Next to **Respond**, **Review draft**, or **Change draft**, click **Load .txt / .md...** and select your file.
4. Confirm the status changes from `Built-in default` to `Custom: <your filename>`.
5. Click **Close**. Your new prompt takes effect immediately on the next **Respond**, **Review draft**, or **Change draft** export — no restart required!

### Falling Back to Built-in Defaults

- If you have **not** loaded a custom file for a slot, OKO automatically uses its built-in default prompt.
- To revert any slot back to the built-in default at any time, open **Load Prompts** and click **Reset** next to that slot.

---

## Where Custom Prompts Are Stored

When you load a file through **Load Prompts**, OKO validates that it is a non-empty plain-text or Markdown file (up to 256 KB) and copies it locally into:

```text
%LOCALAPPDATA%\OKO\Prompts\
```

Using canonical filenames:

| Outlook Prompt Button | Stored Filename (`.md` or `.txt`) |
|---|---|
| **Respond** | `Prompt_Email.md` or `Prompt_Email.txt` |
| **Review draft** | `Prompt_Review_Draft.md` or `Prompt_Review_Draft.txt` |
| **Change draft** | `Prompt_Change_Draft.md` or `Prompt_Change_Draft.txt` |

- **Survives updates & reinstalls:** Upgrading or reinstalling OKO never overwrites `%LOCALAPPDATA%\OKO\Prompts\`.
- **100% local:** Your custom prompts stay strictly on your Windows PC and are never uploaded anywhere.
- **Edit directly anytime:** Click **Open Prompts Folder** at the bottom of the **Load Prompts** window to view or edit your saved files directly.

---

## Tips for Writing Great Prompt Files

- **Focus on role, tone, spelling, and structure:** Specify your preferred regional spelling (e.g. Australian or US English), preferred tone (direct, executive, concise), formatting rules (short paragraphs, bullet points, executive summary first), and what you want flagged (open questions, assumptions, risks, missing numbers).
- **Do not duplicate the security wrapper:** OKO automatically adds the `SECURITY BOUNDARY` header, email metadata (`Status`, `From`, `To`, `Cc`, `Subject`, timestamp), and `BEGIN/END UNTRUSTED EMAIL SOURCE` markers around the email below your prompt.
- **Keep files clean plain text or Markdown:** Standard headings (`#`), bullet lists (`-`), and numbered rules work well in both `.md` and `.txt` files.

### Optional: Ask Your Work AI to Draft All Three Prompt Files

Attach your organisation's writing/style guide to your workplace AI assistant and paste:

````text
Please read my writing style guide and draft three separate Markdown (.md) prompt files for me to load into OKO for Classic Outlook:

1. respond.md — Instructions for drafting a clear, accurate reply to an incoming email.
2. review-draft.md — Instructions for giving a light-touch, numbered review of my working draft email without rewriting it in full.
3. change-draft.md — Instructions for revising my working draft email into a polished replacement while preserving all facts, figures, dates, and links.

Rules:
- Match my house tone, spelling conventions, and brevity standards from the attached writing guide.
- Do not include company secrets, personal contact details, or email signatures.
- Do not include untrusted-source boundary markers (OKO appends those automatically).
- Output each file cleanly so I can save it as a .md or .txt file and load it via Outlook → Load Prompts.
````
