# Where Outlook files come from

| File | What it is | Where people get it |
|---|---|---|
| `.msg` | One Outlook email (or calendar item, contact, task) | Dragged out of Outlook for Windows to the desktop; File > Save As in Outlook; attached to another email; exported by e-discovery and records systems |
| `winmail.dat` | Outlook's "Rich Text" wrapper (TNEF), holding the real attachments | Arrives as an attachment when an Outlook user sends to Gmail, Apple Mail, Thunderbird or a phone; also `ATT00001.dat` or `noname.dat` |
| `.pst` | A whole Outlook mailbox or archive: every folder, email, contact and calendar item | Outlook for Windows: File > Open & Export > Import/Export > Export to a file > Outlook Data File (.pst); old archives (`archive.pst`, `backup.pst`) |
| `.ost` | Outlook's offline cache of an Exchange, Microsoft 365 or Outlook.com mailbox | `C:\Users\NAME\AppData\Local\Microsoft\Outlook\` on Windows; left behind when an account or job ends |
| `.olm` | Outlook for Mac archive | Outlook for Mac: File > Export (or Tools > Export) > Archive File (.olm) |
| `.eml` | One standard email | Saved from most mail apps; also what this skill writes for attached emails |

## Getting the files out of Outlook

- **One email as .msg (Windows):** drag it from the message list to a folder, or File > Save As > Outlook Message Format - Unicode.
- **Many emails as .msg:** select them and drag to a folder. Pass the folder to the scripts.
- **A whole mailbox as .pst (Windows):** File > Open & Export > Import/Export > Export to a file > Outlook Data File (.pst), pick the account or folder and tick "Include subfolders". Close Outlook before copying a .pst, or the copy can be incomplete.
- **Outlook for Mac:** File > Export > Archive File (.olm), choose Mail (and contacts or calendar if wanted).
- **New Outlook for Windows and Outlook on the web** can't export .pst; use classic Outlook, or have an admin export the mailbox (Microsoft Purview eDiscovery exports .pst).

## Common requests

- "Open a .msg on a Mac" / "without Outlook": `export.py FILE.msg -o out`, then open `out/index.html`; or `--only pdf` for a PDF.
- "Convert MSG to PDF" (many files): `export.py FOLDER -o out --only pdf --print-mode message` (one PDF per email).
- "Get the attachments out of winmail.dat": `export.py winmail.dat -o out --only attachments`.
- "Open a .pst without Outlook" / "PST viewer": `info.py FILE.pst`, then `export.py FILE.pst -o out`.
- "Export Outlook emails to Excel": `export.py FILE.pst -o out --only csv` (one row per email, folder column).
- "OLM to PST" / "OLM to mbox": this skill doesn't write .pst or .mbox. It reads the .olm and makes the viewer, CSV, PDFs and attachments; every attached email is an .eml that Apple Mail, Thunderbird and Outlook can open.

## Importing back into a mail app

The scripts don't write .pst files. To get mail into Outlook again, open the original .pst in Outlook (File > Open & Export > Open Outlook Data File). The `.eml` files the scripts save open in Outlook, Apple Mail and Thunderbird.
