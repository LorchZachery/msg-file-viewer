#!/usr/bin/env python3
"""Search Outlook email files (.msg, winmail.dat, .olm, .pst/.ost, .eml) and read emails, without exporting anything.

Lists matching emails (number, date, sender, subject, snippet). Use --show NUMBER to print one email
in full, or --thread NUMBER for its whole conversation. Numbers are each email's position in the
input, the same in every script, so they stay valid between runs.

Examples:
  python3 search.py backup.pst --search "flight confirmation" --after 2023-01-01
  python3 search.py ~/Downloads/emails/ --from airbnb --has-attachment
  python3 search.py "Outlook for Mac Archive.olm" --folder Inbox --search invoice
  python3 search.py backup.pst --show 1234
  python3 search.py backup.pst --thread 1234
  python3 search.py backup.pst --count-by sender      (or year, month, folder, domain, recipient)
"""
import argparse
import collections
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import mailkit as mk  # noqa: E402


def snippet(text, terms, width=160):
    flat = " ".join(text.split())
    low = flat.lower()
    pos = min([p for p in (low.find(t) for t in terms) if p >= 0], default=0)
    start = max(0, pos - 40)
    s = flat[start:start + width]
    return ("..." if start else "") + s + ("..." if start + width < len(flat) else "")


def full_message(m, limit):
    lines = [f"### #{m.num}: {m.subject or '(no subject)'}", ""]
    lines.append(f"- **From:** {', '.join(mk.fmt_addr(a) for a in m.from_)}")
    if m.to:
        lines.append(f"- **To:** {', '.join(mk.fmt_addr(a) for a in m.to)}")
    if m.cc:
        lines.append(f"- **Cc:** {', '.join(mk.fmt_addr(a) for a in m.cc)}")
    lines.append(f"- **Date:** {m.date.isoformat() if m.date else '(no date)'}")
    if m.labels:
        lines.append(f"- **Folder:** {', '.join(m.labels)}")
    files = [a for a in m.attachments if not a["inline"]]
    if files:
        lines.append("- **Attachments:** " + ", ".join(f"{a['name']} ({mk.human_size(a['size'])})" for a in files))
    body = m.text or "(no text)"
    if limit and len(body) > limit:
        body = body[:limit] + f"\n\n[... {len(m.text) - limit:,} more characters; rerun with --limit 0 for all]"
    lines += ["", "```text", body.replace("```", "'''"), "```"]
    return "\n".join(lines)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("inputs", nargs="+", help=".msg, winmail.dat, .olm, .pst/.ost, .eml or .mbox files, .zip files of them, or folders")
    ap.add_argument("--show", type=int, action="append", metavar="NUMBER", help="print this email in full (repeatable)")
    ap.add_argument("--thread", type=int, metavar="NUMBER", help="print the whole conversation this email belongs to")
    ap.add_argument("--count-by", choices=("sender", "domain", "year", "month", "folder", "label", "recipient"),
                    help="count matching emails by sender, domain, year, month, folder or recipient")
    ap.add_argument("--max", type=int, default=50, help="most results to list (default 50; 0 = all)")
    ap.add_argument("--limit", type=int, default=20000, help="--show/--thread: longest body printed (default 20000; 0 = all)")
    ap.add_argument("--json", action="store_true", help="print JSON instead of markdown")
    mk.add_filter_args(ap)
    args = ap.parse_args(argv)
    mk.stdout_utf8()
    stats = {}
    try:
        if args.show or args.thread:
            return show(args, stats)
        terms = mk.search_terms(args.search)
        counts = collections.Counter()
        hits = []
        total = 0
        for m in mk.iter_mails(args.inputs, args, stats):
            total += 1
            if args.count_by:
                for k in keys_for(m, args.count_by):
                    counts[k] += 1
                continue
            if args.max == 0 or len(hits) < args.max:
                hits.append(m)
            m._att_parts = []
    except mk.InputError as e:
        mk.fail(str(e), args.json)
    if args.count_by:
        rows = counts.most_common(args.max or None)
        if args.count_by in ("year", "month"):
            rows = sorted(counts.items())
        if args.json:
            mk.emit_json({"matching": total, "read": stats["read"], "count_by": args.count_by,
                          "counts": [{"key": k, "emails": c} for k, c in rows]})
            return 0
        print(f"**{total:,} matching email(s)** (of {stats['read']:,}), counted by {args.count_by}:\n")
        print(mk.md_table([args.count_by.capitalize(), "Emails"], [[k, f"{c:,}"] for k, c in rows]))
        return 0
    if args.json:
        mk.emit_json({"matching": total, "read": stats["read"], "listed": len(hits),
                      "results": [{**{k: v for k, v in m.as_dict().items() if k != "body"}, "snippet": snippet(m.text, terms)} for m in hits]})
        return 0
    print(f"**{total:,} matching email(s)** (of {stats['read']:,})" + (f"; showing the first {len(hits)}" if len(hits) < total else ""))
    if hits:
        print()
        print(mk.md_table(["#", "Date", "From", "Subject", "Att", "Snippet"],
              [[m.num, m.date.strftime("%Y-%m-%d") if m.date else "", (m.from_[0][0] or m.from_[0][1]) if m.from_ else "",
                (m.subject or "(no subject)")[:80], sum(1 for a in m.attachments if not a["inline"]) or "", snippet(m.text, terms, 110)]
               for m in hits]))
        print("\nRead one in full: `search.py INPUT --show NUMBER`; whole conversation: `--thread NUMBER`.")
    return 0


def keys_for(m, by):
    if by == "sender":
        return [(m.from_[0][1] or m.from_[0][0]).lower()] if m.from_ else ["(none)"]
    if by == "domain":
        return [(m.from_[0][1].rsplit("@", 1)[-1].lower() if m.from_ and "@" in m.from_[0][1] else "(none)")]
    if by == "recipient":
        return sorted({(a or n).lower() for n, a in m.to + m.cc}) or ["(none)"]
    if by == "year":
        return [str(m.date.year) if m.date else "(no date)"]
    if by == "month":
        return [m.date.strftime("%Y-%m") if m.date else "(no date)"]
    return m.labels or ["(no folder)"]


def show(args, stats):
    wanted = set(args.show or [])
    mails = []
    found = {}
    # --show/--thread ignore the filters for locating the email itself
    for m in mk.iter_mails(args.inputs, None, stats):
        m._att_parts = []
        if args.thread:
            mails.append(m)
        if m.num in wanted:
            found[m.num] = m
    if args.thread:
        mk.assign_threads(mails)
        target = next((m for m in mails if m.num == args.thread), None)
        if not target:
            mk.fail(f"No email number {args.thread}; the archive has {stats['read']:,}.", args.json)
        conv = sorted((m for m in mails if m.thread == target.thread), key=lambda m: (m.date is None, m.date or 0, m.num))
        if args.json:
            mk.emit_json({"thread": target.thread, "messages": [m.as_dict(args.limit or None) for m in conv]})
            return 0
        print(f"## Conversation: {target.subject or '(no subject)'} ({len(conv)} message(s))\n")
        print("\n\n".join(full_message(m, args.limit) for m in conv))
        return 0
    missing = sorted(wanted - set(found))
    if missing and not found:
        mk.fail(f"No email number {', '.join(map(str, missing))}; the archive has {stats['read']:,}.", args.json)
    if args.json:
        mk.emit_json({"messages": [found[n].as_dict(args.limit or None) for n in sorted(found)], "missing": missing})
        return 0
    print("\n\n".join(full_message(found[n], args.limit) for n in sorted(found)))
    if missing:
        print(f"\nNot found: {', '.join(map(str, missing))}")
    return 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):  # Windows pipes default to cp1252, which can't print emoji
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
