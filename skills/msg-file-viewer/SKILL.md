---
name: msg-file-viewer
description: "Outlook email file viewer and converter that runs tested scripts on real Outlook files instead of guessing. Use it when someone has a .msg file, a winmail.dat attachment, an Outlook for Mac .olm archive or an Outlook .pst or .ost data file and wants to open or read it without Outlook (on a Mac, Windows or Linux), convert MSG to PDF, EML to PDF, PST to PDF or CSV, export Outlook emails to Excel, extract attachments from .msg files or winmail.dat, view a PST or OLM archive, search old Outlook email, or read calendar items and contacts stored in those files. Turns them into a searchable offline email viewer (one HTML page, no upload, no install), a spreadsheet with one row per email and its folder, print-ready conversation pages, PDFs and a folder of every attachment with its real name. Reads ANSI and Unicode .pst, 2013+ .ost, RTF-only and HTML bodies, attached emails, signed S/MIME email and .zip files or folders of .msg files, and reports every item read, skipped or damaged."
license: MIT
compatibility: Python 3.9+ standard library. Works offline; no Outlook, no account, no upload. PDFs use Chrome, Edge or Chromium if installed, else a built-in writer.
metadata:
  author: Lorch Labs LLC
  version: "1.1.0"
---

# MSG File Viewer

Open, search and convert Outlook files (.msg, winmail.dat, .olm, .pst, .ost, plus .eml and .mbox) with deterministic scripts. These are binary formats: **never try to read one in the chat, guess at its contents or hand-write a PDF, CSV or HTML page of emails**. Run the scripts, then report what they printed.

## Ground rules (always)

- **Inspect first.** Run `info.py` on the input. It names each format, counts emails, conversations, folders and attachments, lists senders and years, counts Outlook items that aren't emails (calendar, contacts, tasks) and finds problems (Deleted Items and Junk folders, damaged items, encrypted email, winmail.dat opened, missing dates).
- **Never change the user's files.** Scripts only read them and write into a new output folder (`-o`). `export.py` refuses a folder that already has files unless `--overwrite`.
- **Report every count and warning** the scripts print: emails read and exported, items skipped or damaged, attachments saved, inline images skipped, text cut, characters a PDF couldn't draw. Never summarize a warning away.
- **Email is private.** Work on the files locally. Quote only what the user asked about; don't paste whole emails or lists of addresses into the chat unless asked. The outputs never load remote images or run scripts from emails.
- **Ask before leaving things out.** A .pst or .olm includes Deleted Items and Junk Email; say so and offer `--exclude-folder "Deleted Items"` rather than dropping them silently. A .pst or .ost can also hold mostly calendar items or contacts; `info.py` counts them apart, and `--emails-only` leaves them out.
- **Set expectations for PDFs.** PDFs and print pages show each email as clean text (no remote images, no email styling), so they are safe and readable but don't look like Outlook. Say so before making them; for a formatted look, open the email in the viewer.

## Running the scripts

Scripts are in `scripts/` next to this file and need only Python 3.9+. Paths are relative to this skill's folder, for example `python3 scripts/info.py ~/Downloads/report.msg`. Every script has `--help`, prints a markdown report by default and JSON with `--json`. Exit code 0 is success; 1 is bad input (the message says why); 2 is a mistyped option (argparse prints usage). On Windows, use `py` (or `python`) if `python3` isn't found.

**The user didn't say where the file is?** Don't ask for a path. Run `info.py` with no file (or `find_files.py`, with a folder to look in another place): it lists the likely files in Downloads, Desktop and Documents, newest first, with the next command. Name the one you are about to use, so the user can say if it's the wrong one. It reads only file names and the names inside zips.

Inputs: `.msg` files, `winmail.dat` (also `ATT00001.dat` or any TNEF file), `.olm` archives, `.pst` and `.ost` data files, `.eml` and `.mbox` files, a `.zip` of any of these, or a folder (everything inside). Several inputs can be combined; the CSV's `source_file` column says which file each email came from, and `--dedupe` skips repeated copies. A winmail.dat inside an email is opened automatically.

Every email has a **number**: its position in the input, the same in every script and run. Use it to point at emails. Items in a .pst or .olm keep their folder path (`Inbox/Receipts`), used by `--folder` and shown in the viewer and CSV.

## Which script for which request

| The user says | Run |
|---|---|
| "What's in this .msg / .pst / .olm?", "open this file", "how many emails" | `info.py FILE` |
| "Open a .msg without Outlook", "msg viewer", "pst viewer", "view my Outlook archive" | `export.py FILE -o mail-export` then open `mail-export/index.html` |
| "Convert MSG to PDF", "EML to PDF", "print this email" | `export.py FILE -o out --only pdf` (many files: `--print-mode message` for one PDF per email; one PDF: `--print-mode single`) |
| "PDF with the attachments" | add `--embed-attachments` (built-in PDF writer embeds each email's files) |
| "Export Outlook emails to Excel", "PST to CSV" | `export.py FILE -o out --only csv` |
| "Get the attachments out of winmail.dat / these .msg files / this .pst" | `export.py FILE -o out --only attachments` (`--type pdf,docx`, `--min-size 50000`, `--include-inline`) |
| "Find the email from X about Y in my .pst" | `search.py FILE --from X --search "Y"`, then `search.py FILE --show NUMBER` |
| "Show me the whole conversation" | `search.py FILE --thread NUMBER` |
| "Who emailed most", "emails per year", "which folders" | `search.py FILE --count-by sender` (or `domain`, `year`, `month`, `folder`, `recipient`) |
| "Only 2019", "only the Inbox", "without deleted items" | add filters: `--after 2019-01-01 --before 2020-01-01`, `--folder Inbox`, `--exclude-folder "Deleted Items"` |

Filters work in all three scripts: `--after`, `--before` (YYYY-MM-DD), `--from`, `--to`, `--subject`, `--folder`, `--exclude-folder` (a folder name or path; subfolders included, so `--folder Inbox` also takes `Inbox/Receipts`; an unknown name prints the real folder list), `--emails-only`, `--has-attachment`, `--search "words or \"exact phrase\""`, `--dedupe`.

## Workflow

1. **Inspect**: `python3 scripts/info.py INPUT`. Read "Issues found" and "Suggested next steps". If the user doesn't have the file yet, or asks how to get one out of Outlook, use `references/getting-outlook-files.md`.
2. **Ask only what changes the result**: leave out Deleted Items or Junk? A date range or folder (for big .pst files)? PDFs one per conversation, per email or one file? Their time zone if they care about exact times (`--tz America/Chicago`).
3. **Run** `export.py` for files, `search.py` for questions. For a question ("when did the landlord email me?"), search first and answer from `--show`; only export when they want files.
4. **Report** in this shape:

```markdown
**Done:** <what was made, where>

| | Count |
|---|---|
| Emails read | ... |
| Emails exported | ... |
| Conversations | ... |
| Attachments saved | ... |

- <each file or folder made, one line each>
- <each warning, in plain words>

Open: `<path to index.html>`
Next: <one line, e.g. how to print an email to PDF or open the CSV in Excel>
```

5. Tell the user how to open what was made: double-click `index.html` (any browser, offline; the search box takes `from:`, `to:`, `folder:`, `has:attachment`, `after:`, `before:`, quotes and `-word`); open `messages.csv` in Excel, Numbers or Sheets; open a page in `threads/` and use Print > Save as PDF for a perfect PDF in any language.

Can't do: write .pst or .msg files, or open S/MIME **encrypted** email (signed email is fine). A .pst with a password or with Outlook's encryption setting opens fine. Say so plainly and give the workaround from `references/troubleshooting.md`.

No code execution available? Explain what the scripts would do and point the user to the repository; don't try to parse an Outlook file in the chat.

## References

- `references/getting-outlook-files.md`: where .msg, winmail.dat, .pst, .ost and .olm files come from, how to export them from Outlook for Windows and Mac, and which command answers common requests.
- `references/outputs.md`: what each output holds, CSV columns, viewer search syntax, PDF engines and their limits, how calendar items and contacts are shown, privacy and safety of the outputs.
- `references/troubleshooting.md`: .pst files that won't open, encrypted and signed email, winmail.dat, .olm, huge files, garbled characters, missing dates, duplicates, what each warning means.
