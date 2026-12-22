#!/usr/bin/env python3
"""Turn Outlook email files (.msg, winmail.dat, .olm, .pst/.ost, also .eml and .mbox) into files you can use.

Writes into the output folder:
  index.html     searchable email viewer: open it in any browser, works offline, no server, no Outlook
  messages.csv   one row per email (date, from, to, subject, folder, attachments, body) for Excel or Sheets
  threads/       one print-ready page per conversation (or per email, or one file): print or save as PDF
  attachments/   every attachment, in a folder per email, plus attachments/index.csv
  pdf/           with --pdf: a PDF per conversation/email (headless Chrome/Edge if installed, else built-in)

Examples:
  python3 export.py "Quarterly report.msg" -o out --only pdf
  python3 export.py ~/Downloads/emails/ -o emails-export          (every .msg/.eml in a folder)
  python3 export.py winmail.dat -o out --only attachments
  python3 export.py "Outlook for Mac Archive.olm" -o olm-export --exclude-folder "Deleted Items"
  python3 export.py backup.pst -o pst-export --only csv
  python3 export.py backup.pst -o out --pdf --print-mode message --from bank.com
"""
import argparse
import csv
import datetime as _dt
import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.parse

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import mailkit as mk  # noqa: E402
import minipdf  # noqa: E402

PARTS = ("html", "csv", "threads", "attachments", "pdf")
DEFAULT_PARTS = ("html", "csv", "threads", "attachments")
EXCEL_CELL_LIMIT = 32000
HERE = os.path.dirname(os.path.abspath(__file__))


def parse_args(argv):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("inputs", nargs="+", help=".msg, winmail.dat, .olm, .pst/.ost, .eml or .mbox files, .zip files of them, or folders")
    ap.add_argument("-o", "--output", required=True, help="output folder (created; must be empty unless --overwrite)")
    ap.add_argument("--only", help=f"comma list of what to write: {','.join(PARTS)} (default: {','.join(DEFAULT_PARTS)})")
    ap.add_argument("--pdf", action="store_true", help="also write PDFs (same as adding pdf to --only)")
    ap.add_argument("--print-mode", choices=("thread", "message", "single"), default="thread",
                    help="printable pages and PDFs: one per conversation (default), one per email, or one file for everything")
    ap.add_argument("--pdf-engine", choices=("auto", "browser", "builtin"), default="auto",
                    help="auto: headless Chrome/Edge/Chromium if found (full Unicode), else the built-in writer (Western text only)")
    ap.add_argument("--embed-attachments", action="store_true", help="built-in PDFs: embed each email's attachments inside the PDF")
    ap.add_argument("--page", choices=("letter", "a4"), default="letter", help="paper size for PDFs (default letter)")
    ap.add_argument("--type", metavar="EXTS", help="attachments: only these extensions, e.g. pdf,jpg,docx")
    ap.add_argument("--include-inline", action="store_true", help="attachments: also save inline images (logos, signatures)")
    ap.add_argument("--min-size", type=int, default=0, metavar="BYTES", help="attachments: skip files smaller than this")
    ap.add_argument("--no-bodies", action="store_true", help="viewer and CSV without message text (smaller, for huge archives)")
    ap.add_argument("--body-limit", type=int, default=100000, metavar="CHARS", help="viewer: longest message text kept (default 100000)")
    ap.add_argument("--tz", metavar="ZONE", help="show dates in this time zone, e.g. America/New_York (default: each email's own)")
    ap.add_argument("--no-formula-guard", action="store_true", help="CSV: don't prefix cells that start with = + - @ (spreadsheet formula injection guard)")
    ap.add_argument("--title", help="title shown in the viewer (default: the input file name)")
    ap.add_argument("--overwrite", action="store_true", help="write into an output folder that already has files")
    ap.add_argument("--json", action="store_true", help="print the report as JSON")
    mk.add_filter_args(ap)
    args = ap.parse_args(argv)
    parts = set(DEFAULT_PARTS)
    if args.only:
        parts = {p.strip().lower() for p in args.only.split(",") if p.strip()}
        bad = parts - set(PARTS)
        if bad:
            ap.error(f"--only: unknown part(s) {', '.join(sorted(bad))}; choose from {', '.join(PARTS)}")
    if args.pdf:
        parts.add("pdf")
    args.parts = parts
    return args


def get_tz(name):
    if not name:
        return None
    try:
        from zoneinfo import ZoneInfo
        return ZoneInfo(name)
    except Exception:
        raise mk.InputError(f"Unknown time zone {name!r}. Use a name like America/New_York or Europe/London "
                            "(on Windows, add the tzdata package from PyPI).")


def show_date(m, tz):
    if not m.date:
        return ""
    if tz:
        d = m.date.astimezone(tz)
        return d.strftime("%Y-%m-%d %H:%M ") + (d.tzname() or d.strftime("%z"))
    z = m.date.strftime("%z")
    return m.date.strftime("%Y-%m-%d %H:%M ") + (f"{z[:3]}:{z[3:]}" if z else "")


def csv_date(m, tz):
    """('2024-01-15 09:30:00', '-07:00'): a date Excel and Sheets recognize, and its offset from UTC."""
    if not m.date:
        return "", ""
    d = m.date.astimezone(tz) if tz else m.date
    z = d.strftime("%z")
    return d.strftime("%Y-%m-%d %H:%M:%S"), (f"UTC{z[:3]}:{z[3:]}" if z else "")


# ----------------------------------------------------------------------------- browser PDF


def find_browser():
    env = os.environ.get("MSG_VIEWER_BROWSER")
    if env:
        return env if os.path.exists(env) else shutil.which(env)
    cands = [
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
    ]
    for base in (os.environ.get("PROGRAMFILES"), os.environ.get("PROGRAMFILES(X86)"), os.environ.get("LOCALAPPDATA")):
        if base:
            cands += [os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"),
                      os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe")]
    for c in cands:
        if os.path.exists(c):
            return c
    for name in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "microsoft-edge", "brave-browser", "chrome", "msedge"):
        p = shutil.which(name)
        if p:
            return p
    return None


def browser_pdf(browser, html_path, pdf_path):
    cmd = [browser, "--headless=new", "--disable-gpu", "--no-first-run", "--disable-extensions",
           "--disable-background-networking", "--disable-component-update", "--disable-sync", "--no-default-browser-check",
           "--no-pdf-header-footer", f"--print-to-pdf={pdf_path}", "file://" + urllib.parse.quote(os.path.abspath(html_path).replace(os.sep, "/"), safe="/:")]
    if os.name == "posix" and hasattr(os, "geteuid") and os.geteuid() == 0:
        cmd.insert(1, "--no-sandbox")  # Chrome refuses to run as root without it (containers)
    with tempfile.TemporaryDirectory() as prof:
        cmd.insert(1, f"--user-data-dir={prof}")
        try:
            subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120, check=False)
        except (OSError, subprocess.TimeoutExpired):
            return False
    return os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0


# ----------------------------------------------------------------------------- printable HTML

PRINT_CSS = """
:root{color-scheme:light}
body{font:15px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,"Noto Sans",Helvetica,Arial,sans-serif;color:#1a1a1a;max-width:820px;margin:24px auto;padding:0 20px}
h1{font-size:22px;margin:0 0 4px}
.meta{color:#555;font-size:13px;margin-bottom:18px}
.msg{border-top:1px solid #ccc;padding-top:12px;margin-top:18px}
.hdr{font-size:13px;margin-bottom:10px;break-inside:avoid}
.hdr div{margin:1px 0}.hdr b{display:inline-block;min-width:64px;color:#444}
.body{white-space:pre-wrap;overflow-wrap:anywhere;font-size:14px}
.q{color:#666}
.att{font-size:13px;margin:8px 0;padding:6px 10px;background:#f4f4f4;border-radius:6px}
.att a{color:#0b57d0}
.note{color:#777;font-size:12px}
@media print{body{margin:0;max-width:none}.msg{break-inside:auto}a{color:inherit;text-decoration:none}}
@page{margin:16mm}
"""


URL_RE = re.compile(r"\bhttps?://[^\s<>\"')\]]+")


def _linkify(line):
    out, last = [], 0
    for mt in URL_RE.finditer(line):
        out.append(html.escape(line[last:mt.start()]))
        u = html.escape(mt.group(0))
        out.append(f'<a href="{u}" rel="noopener noreferrer">{u}</a>')
        last = mt.end()
    out.append(html.escape(line[last:]))
    return "".join(out)


def _body_html(text):
    out = []
    for line in text.split("\n"):
        e = _linkify(line)
        out.append(f'<span class="q">{e}</span>' if line.lstrip().startswith(">") else e)
    return "\n".join(out)


def msg_block_html(m, tz, att_links, show_subject=True):
    rows = [("From", ", ".join(mk.fmt_addr(a) for a in m.from_))]
    if m.to:
        rows.append(("To", ", ".join(mk.fmt_addr(a) for a in m.to)))
    if m.cc:
        rows.append(("Cc", ", ".join(mk.fmt_addr(a) for a in m.cc)))
    rows.append(("Date", show_date(m, tz) or "(no date)"))
    if show_subject:
        rows.append(("Subject", m.subject or "(no subject)"))
    hdr = "".join(f"<div><b>{k}:</b> {html.escape(v)}</div>" for k, v in rows)
    att = ""
    files = [a for a in m.attachments if not a["inline"]]
    if files:
        items = []
        for i, a in enumerate(m.attachments):
            if a["inline"]:
                continue
            link = att_links.get((m.num, i))
            label = f"{html.escape(a['name'])} ({mk.human_size(a['size'])})"
            items.append(f'<a href="{html.escape(link)}">{label}</a>' if link else label)
        att = f'<div class="att">&#128206; {len(files)} attachment(s): ' + ", ".join(items) + "</div>"
    body = _body_html(m.text) if m.text else '<span class="note">(no text)</span>'
    return f'<div class="msg" id="m{m.num}"><div class="hdr">{hdr}</div>{att}<div class="body">{body}</div></div>'


def page_html(title, meta, blocks):
    return ("<!DOCTYPE html><html lang=\"en\"><head><meta charset=\"utf-8\">"
            "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'; img-src data:\">"
            f"<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>{html.escape(title)}</title>"
            f"<style>{PRINT_CSS}</style></head><body><h1>{html.escape(title)}</h1><div class=\"meta\">{html.escape(meta)}</div>"
            + "".join(blocks) + "</body></html>")


def thread_meta(msgs, tz):
    dates = [m for m in msgs if m.date]
    people = []
    for m in msgs:
        for n, a in m.from_:
            v = n or a
            if v and v not in people:
                people.append(v)
    span = ""
    if dates:
        a, b = show_date(dates[0], tz)[:10], show_date(dates[-1], tz)[:10]
        span = a if a == b else f"{a} to {b}"
    return f"{len(msgs)} message(s) · {span} · {', '.join(people[:6])}{' and others' if len(people) > 6 else ''}"


# ----------------------------------------------------------------------------- built-in PDF


def add_msg_pdf(pdf, m, tz, show_subject=True, embed=False):
    pdf.text("From: " + ", ".join(mk.fmt_addr(a) for a in m.from_), size=9, bold=True, gap=0)
    if m.to:
        pdf.text("To: " + ", ".join(mk.fmt_addr(a) for a in m.to), size=9, gap=0)
    if m.cc:
        pdf.text("Cc: " + ", ".join(mk.fmt_addr(a) for a in m.cc), size=9, gap=0)
    pdf.text("Date: " + (show_date(m, tz) or "(no date)"), size=9, gap=0)
    if show_subject:
        pdf.text("Subject: " + (m.subject or "(no subject)"), size=9, gap=0)
    files = [(i, a) for i, a in enumerate(m.attachments) if not a["inline"]]
    if files:
        pdf.text("Attachments: " + ", ".join(f"{a['name']} ({mk.human_size(a['size'])})" for _, a in files)
                 + (" (embedded in this PDF)" if embed else ""), size=9, gray=True, gap=0)
        if embed:
            for i, a in files:
                pdf.attach(mk.safe_filename(a["name"], "attachment"), mk.attachment_bytes(m, i))
    pdf.text("", size=4, gap=0)
    pdf.text(m.text or "(no text)", size=10)


# ----------------------------------------------------------------------------- viewer

def viewer_html(title, data, stats_line):
    with open(os.path.join(HERE, "viewer_template.html"), encoding="utf-8") as f:
        tpl = f.read()
    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    payload = payload.replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    values = {"TITLE": html.escape(title), "STATS": html.escape(stats_line), "DATA": payload}
    return re.sub(r"\{\{(TITLE|STATS|DATA)\}\}", lambda m: values[m.group(1)], tpl)


# ----------------------------------------------------------------------------- main


def rel_url(path):
    return "/".join(urllib.parse.quote(p) for p in path.replace(os.sep, "/").split("/"))


def main(argv=None):
    args = parse_args(argv)
    mk.stdout_utf8()
    try:
        with tempfile.TemporaryDirectory(prefix="msg-file-viewer-att-") as spool:
            return run(args, spool)
    except mk.InputError as e:
        mk.fail(str(e), args.json)


def run(args, spool):
    tz = get_tz(args.tz)
    out = os.path.abspath(os.path.expanduser(args.output))
    in_abs = {os.path.abspath(os.path.expanduser(p)) for p in args.inputs}
    if out in in_abs:
        raise mk.InputError("The output folder can't be the same as an input.")
    if any(os.path.isdir(p) and (out + os.sep).startswith(p.rstrip(os.sep) + os.sep) for p in in_abs):
        raise mk.InputError("The output folder can't be inside an input folder (the next run would read the exported "
                            "attachments as emails). Pick a folder outside it.")
    if os.path.exists(out) and not os.path.isdir(out):
        raise mk.InputError(f"{out} exists and is a file; -o needs a folder.")
    if os.path.isdir(out) and os.listdir(out) and not args.overwrite:
        raise mk.InputError(f"The output folder {out} already has files. Pick a new folder or add --overwrite.")
    os.makedirs(out, exist_ok=True)
    types = {("." + t.strip().lower().lstrip(".")) for t in args.type.split(",")} if args.type else None

    stats = {}
    mails = []
    att_links = {}  # (num, index) -> path relative to the output folder
    att_rows = []
    saved = saved_bytes = skipped_inline = skipped_filter = 0
    taken = set()
    att_dir = os.path.join(out, "attachments")
    need_bytes_later = "pdf" in args.parts and args.embed_attachments
    for m in mk.iter_mails(args.inputs, args, stats):
        if "attachments" in args.parts and m.attachments:
            folder = None
            for i, a in enumerate(m.attachments):
                ext = os.path.splitext(a["name"])[1].lower()
                if a["inline"] and not args.include_inline:
                    skipped_inline += 1
                    continue
                if (types and ext not in types) or a["size"] < args.min_size:
                    skipped_filter += 1
                    continue
                if folder is None:
                    day = m.date.strftime("%Y-%m-%d") if m.date else "no-date"
                    folder = os.path.join(att_dir, f"{m.num:05d}_{day}_{mk.slug(m.subject, 40)}")
                    os.makedirs(folder, exist_ok=True)
                path = mk.unique_path(os.path.join(folder, mk.safe_filename(a["name"], "attachment")), taken)
                with open(path, "wb") as f:
                    f.write(mk.attachment_bytes(m, i))
                rel = os.path.relpath(path, out)
                att_links[(m.num, i)] = rel
                saved += 1
                saved_bytes += a["size"]
                att_rows.append([m.num, show_date(m, tz), mk.fmt_addr(m.from_[0]) if m.from_ else "", m.subject,
                                 a["name"], rel.replace(os.sep, "/"), a["size"], a["type"]])
        if not need_bytes_later:
            m._att_parts = []
        else:  # keep only what the PDFs embed, on disk, so a multi-GB archive doesn't fill memory
            for i, a in enumerate(m.attachments):
                data, m._att_parts[i] = m._att_parts[i], ""
                if not a["inline"]:
                    m._att_parts[i] = os.path.join(spool, f"{m.num}-{i}")
                    with open(m._att_parts[i], "wb") as f:
                        f.write(data)
        if len(m.text) > 2_000_000:
            m.text = m.text[:2_000_000] + "\n\n[... message text cut at 2,000,000 characters ...]"
            stats["huge_bodies"] = stats.get("huge_bodies", 0) + 1
        mails.append(m)

    if stats["read"] == 0:
        raise mk.InputError(mk.no_messages(stats))
    threads = mk.assign_threads(mails)
    mails.sort(key=lambda m: (m.date is None, m.date or _dt.datetime.min.replace(tzinfo=_dt.timezone.utc), m.num))
    files_written, warnings = [], []
    guard = not args.no_formula_guard

    if att_rows:
        p = os.path.join(att_dir, "index.csv")
        with open(p, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["number", "date", "from", "subject", "attachment", "file", "size_bytes", "type"])
            for r in att_rows:
                w.writerow([mk.csv_cell(c, guard) for c in r])
        files_written.append(("Attachments", f"attachments/ ({saved:,} files, {mk.human_size(saved_bytes)}) and attachments/index.csv"))

    # printable pages: thread / message / single
    page_of = {}  # num -> relative path of its printable page (with #anchor)
    printable = []  # (relpath, title, [mails])
    if "threads" in args.parts or "pdf" in args.parts:
        if args.print_mode == "thread":
            for tid, msgs in threads.items():
                first = msgs[0]
                name = f"{tid[1:]}_{first.date.strftime('%Y-%m-%d') if first.date else 'no-date'}_{mk.slug(first.subject)}"
                printable.append((f"threads/{name}.html", first.subject or "(no subject)", msgs))
        elif args.print_mode == "message":
            for m in mails:
                name = f"{m.num:05d}_{m.date.strftime('%Y-%m-%d') if m.date else 'no-date'}_{mk.slug(m.subject)}"
                printable.append((f"threads/{name}.html", m.subject or "(no subject)", [m]))
        else:
            printable.append(("threads/all-emails.html", args.title or "All emails", mails))
        for rel, _, msgs in printable:
            for m in msgs:
                page_of[m.num] = rel_url(rel) + f"#m{m.num}"

    if "threads" in args.parts:
        os.makedirs(os.path.join(out, "threads"), exist_ok=True)
        links_from_threads = {k: os.pardir + "/" + rel_url(v) for k, v in att_links.items()}
        for rel, title, msgs in printable:
            if args.print_mode == "single":
                blocks = [msg_block_html(m, tz, links_from_threads) for m in msgs]
                meta = f"{len(msgs):,} message(s)"
            else:
                blocks = [msg_block_html(m, tz, links_from_threads, show_subject=(m.subject != title)) for m in msgs]
                meta = thread_meta(msgs, tz)
            with open(os.path.join(out, rel), "w", encoding="utf-8") as f:
                f.write(page_html(title, meta, blocks))
        files_written.append(("Printable pages", f"threads/ ({len(printable):,} {'file' if len(printable) == 1 else 'files'}, one per {'conversation' if args.print_mode == 'thread' else 'email' if args.print_mode == 'message' else 'archive'}): open and print, or Save as PDF"))

    pdf_engine_used = None
    if "pdf" in args.parts:
        os.makedirs(os.path.join(out, "pdf"), exist_ok=True)
        engine = args.pdf_engine
        browser = None
        if args.embed_attachments:
            if engine == "browser":
                raise mk.InputError("--embed-attachments needs the built-in PDF writer (a browser can't embed files in a PDF). "
                                    "Drop --pdf-engine browser, or drop --embed-attachments and keep the files in attachments/.")
            if engine == "auto":
                engine = "builtin"
                warnings.append("Used the built-in PDF writer because --embed-attachments needs it (a browser can't embed files).")
        if engine in ("auto", "browser"):
            browser = find_browser()
            if not browser and engine == "browser":
                raise mk.InputError("No Chrome, Edge, Chromium or Brave found for --pdf-engine browser. Install one, set "
                                    "MSG_VIEWER_BROWSER to its path, or use --pdf-engine builtin.")
            engine = "browser" if browser else "builtin"
        made = failed = 0
        unprintable = embedded = 0
        tmpdir = None  # a TemporaryDirectory, cleaned up below
        if engine == "browser" and "threads" not in args.parts:
            tmpdir = tempfile.TemporaryDirectory(prefix="msg-file-viewer-")
        if engine == "browser" and len(printable) > 300:
            warnings.append(f"Printing {len(printable):,} PDFs with the browser takes about a second each. Use filters or --print-mode single to make fewer.")
        for rel, title, msgs in printable:
            pdf_path = os.path.join(out, "pdf", os.path.splitext(os.path.basename(rel))[0] + ".pdf")
            if engine == "browser":
                src = os.path.join(out, rel)
                if tmpdir:
                    src = os.path.join(tmpdir.name, os.path.basename(rel))
                    blocks = [msg_block_html(m, tz, {}, show_subject=(m.subject != title)) for m in msgs]
                    with open(src, "w", encoding="utf-8") as f:
                        f.write(page_html(title, thread_meta(msgs, tz), blocks))
                if browser_pdf(browser, src, pdf_path):
                    made += 1
                    continue
                failed += 1  # fall back to the built-in writer for this one
            pdf = minipdf.TextPDF(page=args.page, title=title)
            pdf.text(title, size=15, bold=True, gap=2)
            pdf.text(thread_meta(msgs, tz) if args.print_mode != "single" else f"{len(msgs):,} message(s)", size=9, gray=True, gap=6)
            for j, m in enumerate(msgs):
                if j:
                    pdf.rule()
                add_msg_pdf(pdf, m, tz, show_subject=(m.subject != title), embed=args.embed_attachments)
            pdf.save(pdf_path)
            unprintable += pdf.unprintable
            embedded += len(pdf.files)
            made += 1
        if tmpdir:
            tmpdir.cleanup()
        pdf_engine_used = "browser (" + os.path.basename(browser) + ")" if engine == "browser" else "built-in"
        if failed and engine == "browser":
            warnings.append(f"The browser failed on {failed} file(s); those PDFs were made with the built-in writer.")
            pdf_engine_used += f", built-in for {failed}"
        if unprintable:
            warnings.append(f"{unprintable:,} character(s) outside Western European text (e.g. Chinese, emoji) printed as '?' in the built-in PDFs. "
                            "Install Chrome or Edge and rerun with --pdf-engine browser, or open the threads/ pages and Save as PDF.")
        files_written.append(("PDFs", f"pdf/ ({made:,} files, {pdf_engine_used}"
                              + (f", {embedded:,} attachment(s) embedded" if args.embed_attachments else "") + ")"))
        stats["embedded"] = embedded

    if "csv" in args.parts:
        p = os.path.join(out, "messages.csv")
        truncated = 0
        with open(p, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            head = ["number", "date", "utc_offset", "date_utc", "from_name", "from_email", "to", "cc", "subject", "folder", "thread",
                    "attachment_count", "attachments", "size_bytes", "message_id", "source_file"]
            if not args.no_bodies:
                head.append("body")
            w.writerow(head)
            for m in mails:
                d = m.as_dict()
                files = [a["name"] for a in m.attachments if not a["inline"]]
                local, offset = csv_date(m, tz)
                row = [m.num, local, offset, d["date_utc"], d["from_name"], d["from_email"], d["to"], d["cc"], m.subject,
                       m.labels, m.thread, len(files), files, m.size, m.message_id, os.path.basename(m.source)]
                if not args.no_bodies:
                    body = m.text
                    if len(body) > EXCEL_CELL_LIMIT:
                        body = body[:EXCEL_CELL_LIMIT] + " [... cut: Excel cells hold 32,767 characters]"
                        truncated += 1
                    row.append(body)
                w.writerow([mk.csv_cell(c, guard) for c in row])
        files_written.append(("Spreadsheet", f"messages.csv ({len(mails):,} rows, UTF-8, opens in Excel, Numbers, Google Sheets)"))
        if truncated:
            warnings.append(f"{truncated} long message(s) cut to 32,000 characters in the CSV (Excel's cell limit); the viewer has the full text.")

    if "html" in args.parts:
        title = args.title or os.path.basename(os.path.normpath(args.inputs[0]))
        rows = []
        cut = 0
        for m in mails:
            body = "" if args.no_bodies else m.text
            if len(body) > args.body_limit:
                body = body[: args.body_limit] + "\n\n[... cut here; the printable page has the full text ...]"
                cut += 1
            atts = [[a["name"], rel_url(att_links[(m.num, i)]) if (m.num, i) in att_links else "", a["size"]]
                    for i, a in enumerate(m.attachments) if not a["inline"]]
            rows.append([m.num, m.date.isoformat() if m.date else "", show_date(m, tz),
                         [[n, a] for n, a in m.from_], [[n, a] for n, a in m.to], [[n, a] for n, a in m.cc],
                         m.subject, m.labels, m.thread, atts, body, page_of.get(m.num, "") if "threads" in args.parts else ""])
        first = next((m.date for m in mails if m.date), None)
        last = next((m.date for m in reversed(mails) if m.date), None)
        stats_line = f"{len(mails):,} emails · {len(threads):,} conversations" + (f" · {first.date()} to {last.date()}" if first and last else "")
        doc = viewer_html(title, {"v": 1, "messages": rows}, stats_line)
        with open(os.path.join(out, "index.html"), "w", encoding="utf-8") as f:
            f.write(doc)
        size = len(doc.encode("utf-8"))
        files_written.insert(0, ("Viewer", f"index.html ({mk.human_size(size)}): open in any browser, search, filter by folder/sender/date"))
        if size > 300 * 1024 ** 2:
            warnings.append(f"index.html is {mk.human_size(size)}; browsers get slow above ~300 MB. Rebuild with a date range, a folder, or --no-bodies.")
        if cut:
            warnings.append(f"{cut} very long message(s) cut to {args.body_limit:,} characters in the viewer.")

    labels = {}
    for m in mails:
        for l in m.labels:
            labels[l] = labels.get(l, 0) + 1
    if not args.exclude_label and (labels.get("Spam") or labels.get("Trash")):
        warnings.append(f"Includes Spam ({labels.get('Spam', 0)}) and Trash ({labels.get('Trash', 0)}) from Gmail. Rerun with --exclude-label Spam --exclude-label Trash to leave them out.")
    if stats.get("unreadable"):
        warnings.append(f"{stats['unreadable']} message(s) could not be read and were skipped (numbers {stats['unreadable_numbers'][:10]}).")
    if stats.get("charset_fallbacks"):
        warnings.append(f"{stats['charset_fallbacks']} message part(s) had a wrong character set and were decoded as Windows-1252.")
    nodate = sum(1 for m in mails if not m.date)
    if nodate:
        warnings.append(f"{nodate} message(s) have no date; they are listed last.")
    if "attachments" in args.parts and not saved:
        warnings.append("No attachments matched, so nothing was saved" + (f" (--type {args.type})" if args.type else "")
                        + (f"; {skipped_filter:,} other attachment(s) were skipped by --type/--min-size." if skipped_filter else "."))
    if skipped_inline and "attachments" in args.parts:
        warnings.append(f"{skipped_inline:,} small inline image(s) (logos, signature images, spacers) not saved; add --include-inline to save them.")
    if stats.get("huge_bodies"):
        warnings.append(f"{stats['huge_bodies']} message(s) had more than 2,000,000 characters of text; cut there.")

    report = {
        "output": out,
        "messages_read": stats["read"],
        "messages_exported": len(mails),
        "duplicates_skipped": stats.get("duplicates_skipped", 0),
        "threads": len(threads),
        "attachments_saved": saved,
        "attachments_embedded": stats.get("embedded", 0),
        "attachments_bytes": saved_bytes,
        "attachments_skipped_by_filter": skipped_filter,
        "inline_images_skipped": skipped_inline,
        "printable_files": len(printable) if "threads" in args.parts else 0,
        "pdf_engine": pdf_engine_used,
        "files": [{"what": a, "path": b} for a, b in files_written],
        "warnings": warnings,
    }
    if args.json:
        mk.emit_json(report)
        return 0
    rows = [["Emails read", f"{stats['read']:,}"], ["Emails matching filters", f"{len(mails):,}"], ["Conversations", f"{len(threads):,}"]]
    n_other = sum(1 for m in mails if m.item_type)
    if n_other:
        rows.insert(2, ["Of those, Outlook items that aren't emails", f"{n_other:,} (calendar, contacts, tasks, notes; --emails-only leaves them out)"])
    if "attachments" in args.parts:
        rows.append(["Attachments saved", f"{saved:,} ({mk.human_size(saved_bytes)})"])
    if stats.get("embedded"):
        rows.append(["Attachments embedded in PDFs", f"{stats['embedded']:,}"])
    if stats.get("duplicates_skipped"):
        rows.insert(2, ["Repeated copies skipped", f"{stats['duplicates_skipped']:,}"])
    made_what = ", ".join(a.lower() for a, _ in files_written) or "nothing"
    lines = [f"**Done:** {made_what} for {len(mails):,} email(s) in `{out}`", "", mk.md_table(["", "Count"], rows), "", "**Files**", ""]
    lines += [f"- {a}: {b}" for a, b in files_written]
    lines += ["", "**Warnings**", ""] + ([f"- {w}" for w in warnings] or ["- None."])
    if "html" in args.parts:
        lines += ["", f"Open: `{os.path.join(out, 'index.html')}`"]
    print("\n".join(lines))
    return 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):  # Windows pipes default to cp1252, which can't print emoji
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
