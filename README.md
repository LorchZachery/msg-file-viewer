# MSG File Viewer: Open .msg, winmail.dat, PST and OLM Files Without Outlook, Convert MSG to PDF

An open-source **AI agent skill** that opens, searches and converts Outlook files. Give your AI assistant a `.msg` email, a `winmail.dat` attachment, an Outlook for Mac `.olm` archive or an Outlook `.pst` / `.ost` data file and ask in plain words: let me read this email on my Mac, convert these .msg files to PDF, get the attachments out of winmail.dat, put every email in this PST into a spreadsheet, find the email from the landlord in 2019.

Outlook's formats are binary files a chat assistant can't read, and pasting your email into an online converter isn't a good idea. This skill gives your assistant **tested Python scripts** that run on your computer, read the real file and report exactly what happened: emails read and exported, folders, attachments saved, and anything damaged or left out.

Works with **Claude Code, Claude.ai, ChatGPT, OpenAI Codex, Cursor, GitHub Copilot, Gemini CLI** and any agent that supports the open [Agent Skills](https://agentskills.io) format. The scripts are plain Python 3.9+ with no dependencies, need no Outlook, and work offline.

**Guide and FAQ:** [lorchlabs.com/skills/msg-file-viewer](https://lorchlabs.com/skills/msg-file-viewer)

## What you get

One command (`export.py backup.pst -o my-email`) makes a folder with:

- **`index.html`: a searchable email viewer.** Double-click it: it opens in any browser, offline, with no server and nothing to install. Search (`from:`, `to:`, `folder:`, `has:attachment`, `after:`, `before:`, `"exact phrase"`), filter by folder, year or sender, read whole conversations, open attachments.
- **`messages.csv`: one row per email** (date, from, to, cc, subject, folder, attachments, text) for Excel, Numbers or Google Sheets.
- **`threads/`: print-ready conversations.** Open one and Print > Save as PDF.
- **`attachments/`: every attachment**, in a folder per email with its real name (including the files hidden inside winmail.dat), plus an index.
- **`pdf/`** (with `--pdf` or `--only pdf`): a PDF per conversation, per email, or one PDF for everything, optionally with the attachments embedded in the PDF.

## Questions it answers

### How do I open a .msg file without Outlook?
A .msg file is one Outlook email saved as a file. `export.py "Quarterly report.msg" -o out` turns it into `out/index.html`, which opens in Chrome, Safari, Edge or Firefox, with the sender, recipients, date, text and attachments. It works the same for a folder of hundreds of .msg files, and replies are grouped into conversations across files.

### How do I open a .msg file on a Mac?
Outlook for Mac doesn't always open .msg files, and Apple Mail can't. The skill runs on macOS with the Python that ships with the developer tools (or any Python 3.9+): ask your assistant to open the file, or run `export.py FILE.msg -o out` and open `out/index.html` in Safari.

### How do I convert MSG to PDF?
`export.py FILE.msg -o out --only pdf` writes a PDF. For a folder of .msg files, `--print-mode message` makes one PDF per email and `--print-mode single` one PDF with everything. If Chrome, Edge or Chromium is installed it prints through the browser, so every language and emoji comes out right; otherwise a built-in PDF writer handles English and Western European text. Add `--embed-attachments` to put each email's attachments inside its PDF.

### How do I convert EML to PDF?
The same way: `export.py message.eml -o out --only pdf`. .eml, .msg and .mbox files can be mixed in one run.

### What is winmail.dat and how do I open it?
When someone using Outlook sends "Rich Text" email to Gmail, Apple Mail or a phone, the attachments arrive wrapped in a file called `winmail.dat` (sometimes `ATT00001.dat`). `export.py winmail.dat -o out --only attachments` saves the real files with their real names. When you export a whole email or mailbox, winmail.dat attachments inside it are opened automatically.

### How do I open a PST file without Outlook?
A .pst file is a whole Outlook mailbox: every folder, email, calendar item and contact. `info.py backup.pst` shows what's inside (folders, years, senders, attachments); `export.py backup.pst -o out` makes the viewer, the spreadsheet and the attachments folder, with every email's folder kept. It reads Outlook 97-2002 (ANSI) and Outlook 2003-2024 (Unicode) .pst files and Outlook 2013+ .ost files.

### How do I export Outlook emails to Excel?
`export.py backup.pst -o out --only csv` writes `messages.csv` with one row per email: date (in the email's time zone and in UTC), sender name and address, recipients, subject, folder, attachment names and the text. It's UTF-8 so accents show correctly in Excel, long emails are cut at Excel's cell limit (and counted), and cells that look like spreadsheet formulas are neutralized.

### How do I open an OLM file?
An .olm is Outlook for Mac's archive. `export.py "Outlook for Mac Archive.olm" -o out` reads the mail inside directly, keeps the folder names and saves the attachments, on Mac, Windows or Linux.

### How do I extract attachments from MSG files?
`export.py FOLDER -o out --only attachments` saves every attachment from every .msg in the folder with its original name, one folder per email, plus `attachments/index.csv` listing which email each came from. `--type pdf,xlsx` keeps only those types; logos and signature images are skipped unless you add `--include-inline`. An email attached to an email is saved as an .eml that any mail app opens.

### How do I search a PST file?
Open the viewer and type in the search box, or ask your assistant: it runs `search.py backup.pst --from landlord --search "deposit"`, lists the matches and reads the one you want with `--show NUMBER`, or the whole conversation with `--thread NUMBER`. `--count-by sender` (or `domain`, `year`, `month`, `folder`) answers "who emailed me most" and "how many emails per year".

### Is it safe? Does my email get uploaded?
No upload. The scripts run on your computer (or in your AI tool's sandbox) and make no network requests. The viewer shows email as text: it never runs scripts from emails or loads remote images and tracking pixels, and its security policy blocks every network request. Most "MSG viewer online" and "PST to PDF converter" sites ask you to upload your mailbox; this one is free, open source and offline.

A free **MSG file viewer**, **MSG to PDF converter**, **winmail.dat opener**, **PST viewer** and **Outlook to Excel exporter** your AI assistant can run, with no upload and no Outlook.

## Example output

`info.py backup.pst`:

```text
## Email files: 3 message(s)

|  |  |
|---|---|
| Type | .pst/.ost (Outlook data file) |
| Messages | 3 |
| Conversations (threads) | 3 |
| Date range | 2024-03-05 to 2024-03-06 |
| Attachments | 3 (4.6 KB) |

**Folders:** Inbox (2), Deleted Items (1)

**Outlook items that aren't emails:** calendar items (1)

**Attachment types:** .eml (1), .pdf (1), .txt (1)

### Issues found

- Skipped 1 Outlook system item(s) (free/busy data, contact caches and settings), which hold no mail.
- The file includes Deleted Items (1).

### Suggested next steps

- Add `--exclude-folder "Deleted Items"` to leave those folders out.
- Make the viewer, CSV and printable threads: `export.py INPUT -o mail-export/`.
```

## Install

### Claude Code

```text
/plugin marketplace add LorchZachery/msg-file-viewer
/plugin install msg-file-viewer@msg-file-viewer
```

### Codex, Cursor, GitHub Copilot, Gemini CLI and other agents

```bash
npx skills add LorchZachery/msg-file-viewer
```

This uses the open-source [`skills`](https://github.com/vercel-labs/skills) installer (needs Node.js) and asks which agents to install for.

### Claude.ai and the Claude desktop app

1. Download `msg-file-viewer.zip` from this repo's [Releases](https://github.com/LorchZachery/msg-file-viewer/releases) page.
2. In Claude, open **Customize > Skills** (on some plans and versions this is under **Settings**), choose **Add**, then **Upload skill**, and select the zip.
3. Turn the skill on. Skills need code execution enabled; on Team and Enterprise plans an admin may need to allow uploads.

### ChatGPT

1. Download `msg-file-viewer.zip` from [Releases](https://github.com/LorchZachery/msg-file-viewer/releases).
2. In ChatGPT, open **Skills** (at the time of writing: **Plugins** in the sidebar, then the **Skills** tab), choose **Add**, then **Upload from your computer**.
3. Skills in ChatGPT are currently available on Business, Enterprise, Healthcare and Edu workspaces, and a workspace admin may need to enable skill uploads. Menu names change; check OpenAI's help center if yours differ.

Cloud chat apps have upload size limits, so for a multi-gigabyte .pst use a local agent (Claude Code, Codex, Cursor, Gemini CLI) or run the scripts yourself.

### Remote MCP server: ChatGPT, Claude and other apps, nothing to install

The same scripts also run as a free remote MCP server. No account, no sign-in:

```text
https://msg-mcp.lorchlabs.com/mcp
```

- **ChatGPT**: open **Plugins**, choose **+**, then **Add custom MCP server**, paste the URL and pick **No authentication**.
- **Claude**: **Customize > Connectors > Add custom connector**, paste the URL, choose **No sign-in**.
- **Claude Code**: `claude mcp add --transport http msg-file-viewer https://msg-mcp.lorchlabs.com/mcp`
- **Codex**: `codex mcp add msg-file-viewer --url https://msg-mcp.lorchlabs.com/mcp`

Files are processed in memory and deleted when the tool finishes. Setup for VS Code, Cursor and other clients: [lorchlabs.com/mcp](https://lorchlabs.com/mcp).

### Manual install

Copy the `skills/msg-file-viewer` folder into your agent's skills folder (for example `~/.claude/skills/` for Claude Code).

## How to use it

Point to your file and just ask, for example:

- "Someone sent me a .msg file and I'm on a Mac. What does it say?"
- "Convert all the .msg files in this folder to PDF, one per email."
- "There's a winmail.dat attached instead of the contract. Get the contract out."
- "Open my old archive.pst and make it searchable."
- "Put every email in this PST from 2021 into a spreadsheet."
- "I exported my Outlook for Mac mail as an .olm. Save all the PDF attachments."
- "Find the email from the landlord about the deposit in backup.pst."

## The scripts

All in `skills/msg-file-viewer/scripts/`, Python 3.9+ standard library only, each with `--help`, a markdown report by default and `--json`:

| Script | What it does |
|---|---|
| `info.py` | Inspect files: formats, emails, conversations, folders, date range, senders, attachments, Outlook items that aren't email, problems; suggests next steps |
| `export.py` | Make the offline viewer, the CSV, print-ready conversations, PDFs and the attachments folder |
| `search.py` | Search, read one email or a whole conversation, count by sender, domain, year, month or folder |

Inputs: `.msg`, `winmail.dat` (TNEF), `.olm`, `.pst`, `.ost`, `.eml` and `.mbox` files, a `.zip` of any of these, or a folder. Filters in every script: `--after`, `--before`, `--from`, `--to`, `--subject`, `--folder`, `--exclude-folder`, `--emails-only`, `--has-attachment`, `--search`, `--dedupe`.

The files are only read, never changed, and `export.py` won't write into a folder that already has files unless you pass `--overwrite`.

Run the tests with `python3 -m pytest -q tests` (or `python3 -m unittest discover -s tests`). They build made-up .msg, winmail.dat, .olm and .pst files byte by byte and cover HTML, RTF-only and plain bodies, compressed RTF, code pages, recipients and Exchange-only addresses, attached emails, attachments stored outside the main record, inline images, signed and encrypted S/MIME, encrypted and damaged .pst files, system folders, calendar items and contacts, unsafe attachment names, and the shared .eml/.mbox reader. All test emails are made up.

## FAQ

**Which Outlook versions does it read?**
.msg files from any Outlook version, .pst files from Outlook 97 to Microsoft 365, .ost files including Outlook 2013+ (4K pages, compressed), and .olm files from Outlook for Mac 2011 and later.

**Does it show calendar items and contacts?**
Yes, as entries in the viewer: calendar items with their start and end time, contacts with their company, phones and address. `info.py` counts them separately from email.

**Can it open encrypted email?**
Signed email (S/MIME) opens normally. Encrypted email needs the recipient's certificate in Outlook; the scripts say which ones are encrypted. Password-protected .pst files and both of Outlook's .pst encryption settings (compressible and high) open fine.

**Does it show the email's original formatting?**
It shows the text of every email, with links, lists and quotes kept, and converts HTML and RTF email to text. That is what makes it safe to open offline and what prints cleanly; images inside emails are not shown (image attachments are saved).

**Can it convert PST to MBOX or OLM to PST?**
No: it reads those files but doesn't write mailbox formats. It turns them into a viewer, CSV, PDFs and attachments, and saves attached emails as .eml files any mail app opens. For mbox files there's a sibling skill: [mbox-viewer](https://github.com/LorchZachery/mbox-viewer).

**Does it change my files?**
No. Everything is written to a new output folder.

## License

[MIT](LICENSE)

More free skills from Lorch Labs: [MBOX viewer (Gmail Takeout, convert MBOX to PDF)](https://github.com/LorchZachery/mbox-viewer) · [CSV to ICS converter](https://github.com/LorchZachery/csv-to-ics-converter) · [Wrapped for any app](https://github.com/LorchZachery/wrapped-anything) · [Photo date fixer (Google Takeout photo dates)](https://github.com/LorchZachery/photo-date-fixer) · [VCF contacts converter (CSV to VCF, merge duplicates)](https://github.com/LorchZachery/vcf-contacts-converter) · [Spotify all-time stats](https://github.com/LorchZachery/spotify-all-time-stats) · [GPX file fixer (merge, convert, reduce points)](https://github.com/LorchZachery/gpx-file-fixer) · [Printable topo map (GPX to PDF map)](https://github.com/LorchZachery/printable-topo-map) · [Backcountry trip planner (hiking time calculator)](https://github.com/LorchZachery/backcountry-trip-planner) · [App store age verification (Texas SB 2420, California AB 1043)](https://github.com/LorchZachery/app-store-age-verification) · [App business review (legal review and launch checklist)](https://github.com/LorchZachery/app-business-review) · [Android developer verification (package name and signing key)](https://github.com/LorchZachery/android-developer-verification)

<sub>Made by Lorch Labs LLC · [lorchlabs.com](https://lorchlabs.com) · [admin@lorchlabs.com](mailto:admin@lorchlabs.com)</sub>
