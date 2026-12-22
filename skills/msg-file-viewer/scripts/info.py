#!/usr/bin/env python3
"""Inspect Outlook email files: .msg, winmail.dat, .olm, .pst/.ost (also .eml, .mbox, and .zip files of them).

Reports messages, date range, top senders, folders, conversations, attachments and problems found,
and suggests the next command. Reads the files once; never changes them.

Examples:
  python3 info.py "Quarterly report.msg"
  python3 info.py ~/Downloads/emails/          (a folder: every .msg, .eml and winmail.dat in it)
  python3 info.py winmail.dat
  python3 info.py "Outlook for Mac Archive.olm"
  python3 info.py backup.pst
"""
import argparse
import collections
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import mailkit as mk  # noqa: E402

SYSTEM_LABELS = {"Opened", "Unread", "Important", "Starred", "Sent", "Inbox", "Archived", "Spam", "Trash", "Drafts", "Chat"}
DELETED = ("deleted items", "trash", "deleted messages", "junk email", "junk e-mail", "junk", "spam")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("inputs", nargs="*", help=".msg, winmail.dat, .olm, .pst/.ost, .eml or .mbox files, .zip files of them, or folders")
    ap.add_argument("--top", type=int, default=10, help="how many top senders/labels to list (default 10)")
    ap.add_argument("--json", action="store_true", help="print JSON instead of markdown")
    mk.add_filter_args(ap)
    args = ap.parse_args(argv)
    mk.stdout_utf8()
    if not args.inputs:
        import find_files
        return find_files.main(["--json"] if args.json else [])

    stats = {}
    senders = collections.Counter()
    sender_names = {}
    labels = collections.Counter()
    years = collections.Counter()
    att_types = collections.Counter()
    sources = collections.Counter()
    n = att_n = att_bytes = inline_n = total_bytes = no_date = no_subject = 0
    first = last = None
    ids = collections.Counter()
    largest = []
    mails_for_threads = []
    try:
        for m in mk.iter_mails(args.inputs, args, stats):
            n += 1
            total_bytes += m.size
            sources[m.source] += 1
            if m.from_:
                addr = (m.from_[0][1] or m.from_[0][0]).lower()
                senders[addr] += 1
                if m.from_[0][0]:
                    sender_names.setdefault(addr, m.from_[0][0])
            for l in m.labels:
                labels[l] += 1
            if m.date:
                years[m.date.year] += 1
                first = m.date if first is None or m.date < first else first
                last = m.date if last is None or m.date > last else last
            else:
                no_date += 1
            if not m.subject:
                no_subject += 1
            for a in m.attachments:
                if a["inline"]:
                    inline_n += 1
                else:
                    att_n += 1
                    att_bytes += a["size"]
                    ext = os.path.splitext(a["name"])[1].lower() or a["type"]
                    att_types[ext] += 1
            if m.message_id:
                ids[m.message_id] += 1
            largest.append((m.size, m.num, m.subject))
            largest = sorted(largest, reverse=True)[:5]
            m._att_parts = []  # free attachment bytes; info only needs counts
            m.text = ""
            mails_for_threads.append(m)
    except mk.InputError as e:
        mk.fail(str(e), args.json)

    if stats["read"] == 0:
        mk.fail(mk.no_messages(stats), args.json)
    threads = mk.assign_threads(mails_for_threads)
    dup_ids = sum(c - 1 for c in ids.values() if c > 1)
    kinds = stats.get("kinds") or {}
    outlook_store = bool(kinds.get("pst") or kinds.get("olm"))
    spam = labels.get("Spam", 0)
    trash = labels.get("Trash", 0)
    is_gmail = bool(labels) and not outlook_store
    junk = {l: c for l, c in labels.items() if outlook_store and l.lower().rsplit("/", 1)[-1] in DELETED}

    issues, fixes = [], []
    issues += stats.get("folder_warnings", [])
    if stats.get("unreadable"):
        bad = stats.get("unreadable_items") or []
        detail = "; ".join(f"#{b['number']} {b['file']}{(' ' + b['item']) if b['item'] else ''}: {b['reason']}" for b in bad[:5])
        issues.append(f"{stats['unreadable']} item(s) could not be read and are skipped" + (f" ({detail})" if detail else
                      f" (numbers: {stats['unreadable_numbers'][:10]})") + ".")
    if stats.get("encrypted"):
        issues.append(f"{stats['encrypted']} email(s) are encrypted (S/MIME). Only Outlook with the recipient's certificate can open them.")
    if stats.get("winmail_dat_opened"):
        issues.append(f"Opened {stats['winmail_dat_opened']} winmail.dat attachment(s): the files inside are listed as normal attachments.")
    if stats.get("missing_attachments"):
        issues.append(f"{stats['missing_attachments']} attachment(s) are listed in the .olm but missing from it (Outlook didn't export them).")
    for st in stats.get("stores") or []:
        for w in st.get("warnings", []):
            issues.append(w)
    if stats.get("system_items_skipped"):
        issues.append(f"Skipped {stats['system_items_skipped']:,} Outlook system item(s) (free/busy data, contact caches and "
                      "settings), which hold no mail.")
    if no_date and kinds.get("tnef"):
        issues.append("A winmail.dat file often has no date of its own: the email that carried it has the date.")
    if junk:
        issues.append("The file includes " + ", ".join(f"{l} ({c:,})" for l, c in junk.items()) + ".")
        fixes.append("Add " + " ".join(f'`--exclude-folder "{l}"`' for l in junk) + " to leave those folders out.")
    if no_date:
        issues.append(f"{no_date} message(s) have no usable date; they sort last and are left out of date filters.")
    if stats.get("charset_fallbacks"):
        issues.append(f"{stats['charset_fallbacks']} message part(s) had a wrong or missing character set; decoded as Windows-1252, so a few characters may look odd.")
    if dup_ids:
        issues.append(f"{dup_ids} repeated copies of messages (same Message-ID), usually from combining overlapping exports.")
        fixes.append("Add `--dedupe` to skip repeated copies.")
    if spam or trash:
        issues.append(f"The export includes Spam ({spam}) and Trash ({trash}). Gmail Takeout always includes them.")
        fixes.append("Add `--exclude-label Spam --exclude-label Trash` to leave them out.")
    big = total_bytes > 2 * 1024 ** 3
    if big or n > 50000:
        fixes.append("This is a large archive: build the viewer for a date range or label first (`--after`, `--folder`), or use `--no-bodies`.")
    fixes.append("Make the viewer, CSV and printable threads: `export.py INPUT -o mail-export/`.")
    if att_n:
        fixes.append("Only the attachments: `export.py INPUT -o mail-export/ --only attachments`.")

    report = {
        "inputs": [{"source": s, "messages": c} for s, c in sources.items()],
        "messages_read": stats["read"],
        "messages_matching_filters": n,
        "non_email_items": sum(1 for m in mails_for_threads if m.item_type),
        "archive_type": "Gmail (Takeout)" if is_gmail else mk.kinds_text(stats),
        "item_types": stats.get("item_types", {}),
        "encrypted": stats.get("encrypted", 0),
        "unreadable_items": stats.get("unreadable_items", []),
        "first_date": first.isoformat() if first else None,
        "last_date": last.isoformat() if last else None,
        "messages_per_year": dict(sorted(years.items())),
        "threads": len(threads),
        "total_size_bytes": total_bytes,
        "attachments": att_n,
        "attachments_bytes": att_bytes,
        "inline_images": inline_n,
        "attachment_types": dict(att_types.most_common(args.top)),
        "top_senders": [{"address": a, "name": sender_names.get(a, ""), "messages": c} for a, c in senders.most_common(args.top)],
        "labels": dict(labels.most_common()),
        "largest_messages": [{"number": num, "size_bytes": sz, "subject": subj} for sz, num, subj in largest],
        "no_date": no_date,
        "no_subject": no_subject,
        "duplicate_copies": dup_ids,
        "unreadable": stats.get("unreadable", 0),
        "issues": issues,
        "suggested_next_steps": fixes,
    }
    if args.json:
        mk.emit_json(report)
        return 0

    n_other = sum(1 for m in mails_for_threads if m.item_type)
    head = f"{n:,} message(s)" if not n_other else f"{n:,} item(s): {n - n_other:,} email(s) + {n_other:,} other Outlook item(s)"
    out = [f"## Email files: {head}" + (f" matching filters (of {stats['read']:,})" if n != stats["read"] else "")]
    out.append("")
    rows = [
        ["Type", report["archive_type"]],
        ["Messages", f"{n:,}"] if not n_other else ["Emails", f"{n - n_other:,}"],
    ] + ([["Other Outlook items", f"{n_other:,} (calendar, contacts, tasks, notes; --emails-only leaves them out)"]] if n_other else []) + [
        ["Conversations (threads)", f"{len(threads):,}"],
        ["Date range", f"{first.date() if first else '?'} to {last.date() if last else '?'}"],
        ["Size", mk.human_size(total_bytes)],
        ["Attachments", f"{att_n:,} ({mk.human_size(att_bytes)})" + (f", plus {inline_n:,} inline images" if inline_n else "")],
    ]
    out.append(mk.md_table(["", ""], rows))
    if len(sources) > 1:
        out += ["", "**Inputs**", ""] + [f"- {s}: {c:,}" for s, c in sources.items()]
    if years:
        out += ["", "**Messages per year:** " + ", ".join(f"{y}: {c:,}" for y, c in sorted(years.items()))]
    if senders:
        out += ["", "**Top senders**", "", mk.md_table(["Sender", "Messages"],
                [[(f"{sender_names[a]} <{a}>" if a in sender_names and sender_names[a].lower() != a else sender_names.get(a, a)), f"{c:,}"] for a, c in senders.most_common(args.top)])]
    if labels and outlook_store:
        out += ["", "**Folders:** " + ", ".join(f"{l} ({c:,})" for l, c in sorted(labels.items(), key=lambda x: (-x[1], x[0]))[: args.top * 3])]
    elif labels:
        user = [(l, c) for l, c in labels.most_common() if l not in SYSTEM_LABELS and not l.startswith("Category ")]
        sysl = [(l, c) for l, c in labels.most_common() if l in SYSTEM_LABELS or l.startswith("Category ")]
        out += ["", "**Gmail labels:** " + ", ".join(f"{l} ({c:,})" for l, c in sysl)]
        if user:
            out += ["", "**Your labels:** " + ", ".join(f"{l} ({c:,})" for l, c in user[: args.top * 2])]
    if stats.get("item_types"):
        out += ["", "**Outlook items that aren't emails:** " + ", ".join(f"{t} ({c:,})" for t, c in stats["item_types"].items())]
    if att_types:
        out += ["", "**Attachment types:** " + ", ".join(f"{t} ({c:,})" for t, c in att_types.most_common(args.top))]
    if largest:
        out += ["", "**Largest messages:** " + "; ".join(f"#{num} {mk.human_size(sz)} \"{(subj or '(no subject)')[:60]}\"" for sz, num, subj in largest)]
    out += ["", "### Issues found", ""] + ([f"- {i}" for i in issues] or ["- None."])
    out += ["", "### Suggested next steps", ""] + [f"- {f}" for f in fixes]
    print("\n".join(out))
    return 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):  # Windows pipes default to cp1252, which can't print emoji
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
