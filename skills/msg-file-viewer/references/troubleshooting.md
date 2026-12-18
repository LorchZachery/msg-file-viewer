# Troubleshooting

## The archive is huge (several GB)

The scripts read one email at a time, so size is not a problem for `info.py` and `search.py`. `export.py` keeps the text of the exported emails in memory to build conversations: about the size of the text, not of the attachments. For tens of GB or 100,000+ emails, export a year or a folder at a time (`--after`, `--before`, `--folder`) into separate folders, or build the viewer with `--no-bodies`. Attachments are written to disk as they are read.

## A .pst file won't open

- "too small" / "isn't one" / "a data block is outside the file": the file was cut short while copying or downloading. Copy it again with Outlook closed (Outlook keeps .pst files open and locked).
- Encryption: both of Outlook's .pst encryption settings ("compressible" and "high") open fine, and so does a .pst with a password. An "unknown encryption method" error means the file header is damaged.
- An .ost file from Outlook 2013 or later opens like a .pst. An .ost is only a cached copy: if the account still exists, its mail is also on the server.
- A few items "could not be read": those items are damaged inside the file; everything else is read, and `info.py` lists the item numbers and folders.

## A .msg file won't open

- "not an Outlook message": the file is a different Office file (Word, Excel) renamed to .msg, or an Outlook template saved oddly.
- Signed emails (S/MIME) open normally; the signature is listed as smime.p7s. **Encrypted** emails can only be opened in Outlook with the recipient's certificate; the scripts say so and keep the encrypted smime.p7m.
- Very old .msg files from Outlook 97-2002 store text in the sender's code page; the scripts read the code page from the file, so accents should be right. If not, the report counts the fallbacks.

## winmail.dat

A winmail.dat attachment means an Outlook user sent "Rich Text" email to someone whose mail app doesn't read Outlook's format. The real attachments are inside it. Run `export.py winmail.dat -o out --only attachments`, or export the whole email (.eml) or mailbox: winmail.dat attachments inside emails are opened automatically and their files saved under their real names. A winmail.dat on its own often has no date; the email it came in has it.

## .olm (Outlook for Mac)

An .olm is a zip of the whole Outlook for Mac account: mail, contacts, calendar. The scripts read the mail from it directly, keep the folder names, and count attachments that Outlook listed but didn't include. If it says "No emails inside", the archive holds only contacts or calendar items.

## Several .msg files

Pass the folder, or a .zip of the files: every .msg, .eml and winmail.dat inside is read, and replies are grouped into conversations across files.

## "This doesn't look like an email file"

The file isn't a .msg, winmail.dat, .olm, .pst, .eml or .mbox. Common causes: an incomplete download, a different program's file with an email-like extension, or a .zip renamed. See `getting-outlook-files.md` for where each file comes from.

## Strange characters (Ã©, �, ?)

- In the viewer, CSV or HTML pages: the email declared the wrong character set. The scripts try the declared set, then UTF-8, then Windows-1252, and count the fallbacks in the report. A few odd characters in those emails are expected.
- In built-in PDFs: `?` stands for characters the built-in font can't draw (non-Western scripts, emoji). Use the browser engine or print the `threads/` page from a browser.
- In Excel: open `messages.csv` by double-clicking (it has a UTF-8 marker). If an old Excel still garbles it, use Data > From Text/CSV and pick UTF-8.

## Dates are missing or wrong

Outlook items use the sent time, then the received time; drafts that were never sent use the time they were created (`date_source` in `search.py --json` says which). Emails with saved internet headers use their `Date` header. Emails with no date at all sort last and are left out by `--after`/`--before`. `info.py` and the CSV `date` column show each email's own time zone; use `--tz Area/City` to see everything in one zone.

## The same email appears twice

Combining overlapping files (two .pst backups, or a .pst and the .msg files saved from it) repeats emails. `info.py` counts repeated Message-IDs; add `--dedupe` to any script to keep the first copy. 

## Conversations are split or merged wrongly

Mail is grouped by `References`/`In-Reply-To` headers, and a reply ("Re:") with no such headers joins the latest earlier email with the same subject. Emails that share only a subject without "Re:" stay separate.

## What the warnings mean

| Warning | Meaning |
|---|---|
| The file includes Deleted Items (N) / Junk Email (N) | A .pst or .olm keeps those folders; leave them out with `--exclude-folder`. |
| Skipped N Outlook system item(s) | Free/busy data, contact caches and settings: not mail. |
| N item(s) could not be read | A damaged item or file; it is skipped and numbered so the rest still work. |
| N email(s) are encrypted | S/MIME encrypted: only Outlook with the recipient's certificate opens them. |
| Opened N winmail.dat attachment(s) | The files inside were saved under their real names. |
| N attachment(s) are listed in the .olm but missing | Outlook for Mac didn't include them in the export. |
| inline image(s) not saved | Logos and signature images; `--include-inline` saves them. |
| cut to 32,000 characters in the CSV | Excel's cell limit; the viewer and printable pages have the full text. |
| printed as '?' in the built-in PDFs | Characters outside Western European text; use a browser for PDFs. |
| index.html is over 300 MB | Browsers get slow; export by date range or folder, or `--no-bodies`. |
