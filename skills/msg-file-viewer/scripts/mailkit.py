"""Shared reader and helpers for the msg-file-viewer scripts. Python 3.9+ standard library only.

Reads Outlook .msg files, winmail.dat (TNEF), Outlook for Mac .olm archives, Outlook .pst/.ost
data files, .eml files and .mbox files, plus .zip files of any of these, one message at a time.
Outlook formats are turned into ordinary email first (outlook.py, pst.py).
"""
import csv
import datetime as _dt
import gzip
import html
import io
import json
import os
import re
import sys
import tarfile
import zipfile
from email import message_from_bytes
from email.header import Header, decode_header, make_header
from email.policy import compat32
from email.utils import getaddresses, parsedate_to_datetime
from html.parser import HTMLParser

import outlook as ol

VERSION = "1.0.0"
INLINE_IMAGE_MAX = 100 * 1024  # inline images bigger than this are treated as real photos

# A "From " separator line: "From <sender> <weekday> <month> <day> <hh:mm[:ss]> [zone] <year>".
# Gmail: "From 1789012345678901234@xxx Thu Dec 12 10:00:00 +0000 2024"; Thunderbird: "From - Thu Dec 12 10:00:00 2024".
FROM_LINE = re.compile(rb"^From \S*\s+.*\b\d{1,2}:\d{2}(?::\d{2})?\b.*\b\d{4}\s*$")
HEADER_LINE = re.compile(rb"^[\x21-\x39\x3b-\x7e]+:")
ESCAPED_FROM = re.compile(rb"^>+From ")
PST_MAGIC = b"!BDN"
OUTLOOK_EXT = (".msg", ".oft", ".dat", ".tnef", ".olm", ".pst", ".ost")


class InputError(Exception):
    """Bad input the user can fix; the message says how."""


# ----------------------------------------------------------------------------- reading


def _split_mbox(stream):
    """Yield (from_line, raw_message_bytes) from a binary mbox stream.

    A "From " line starts a new message only when it follows a blank line (or starts the file),
    looks like a real separator, and the next line looks like a header. That keeps an unescaped
    "From here on..." line in a body from splitting a message. ">From " lines are unescaped (mboxrd).
    """
    buf, from_line, prev_blank, pending = [], None, True, None
    started = False
    for line in stream:
        if pending is not None:
            if HEADER_LINE.match(line):
                if started:
                    yield from_line, _join(buf)
                from_line, buf, started = pending, [], True
            else:
                buf.append(pending)
            pending = None
        if prev_blank and line.startswith(b"From ") and FROM_LINE.match(line.rstrip(b"\r\n")):
            pending = line
            prev_blank = False
            continue
        if not started:
            if line.strip() == b"":
                prev_blank = True
                continue
            if HEADER_LINE.match(line):  # no From_ line at all: treat as one message (an .eml)
                started, from_line = True, None
            else:
                raise InputError("This doesn't look like an email file: not a .msg, winmail.dat, .olm, .pst, .eml or .mbox (no email headers at the start).")
        if ESCAPED_FROM.match(line):
            line = line[1:]
        buf.append(line)
        prev_blank = line.strip() == b""
    if pending is not None:
        buf.append(pending)
    if started:
        yield from_line, _join(buf)


def _join(lines):
    data = b"".join(lines)
    # The blank line before the next separator belongs to the mbox, not the message.
    if data.endswith(b"\r\n\r\n"):
        data = data[:-2]
    elif data.endswith(b"\n\n"):
        data = data[:-1]
    return data


def _sniff(path):
    with open(path, "rb") as f:
        return f.read(4096)


def expand_inputs(paths):
    """Turn user paths into a list of (label, opener) sources. Folders are searched for mail files."""
    sources = []
    for p in paths:
        p = os.path.expanduser(p)
        if not os.path.exists(p):
            raise InputError(f"File not found: {p}")
        if os.path.isdir(p):
            found = _find_in_dir(p)
            if not found:
                raise InputError(f"No .msg, .eml, winmail.dat, .olm, .pst or .mbox files found in the folder {p}.")
            sources.extend(found)
            continue
        sources.extend(_sources_for_file(p))
    return sources


def _find_in_dir(d):
    # Apple Mail exports "Inbox.mbox/" folders that hold a file called "mbox".
    if os.path.isfile(os.path.join(d, "mbox")):
        return [(d, _file_opener(os.path.join(d, "mbox")), "mbox")]
    out = []
    for root, dirs, files in os.walk(d):
        dirs.sort()
        if os.path.isfile(os.path.join(root, "mbox")) and root != d:
            out.append((root, _file_opener(os.path.join(root, "mbox")), "mbox"))
            dirs[:] = []
            continue
        for name in sorted(files):
            full = os.path.join(root, name)
            low = name.lower()
            if low.endswith((".mbox", ".mbx", ".eml", ".mbox.gz", ".msg", ".oft", ".tnef", ".olm", ".pst", ".ost")) \
                    or low == "winmail.dat" or (low.endswith(".dat") and _sniff(full)[:4] == ol.TNEF_MAGIC):
                out.extend(_sources_for_file(full))
            elif low.endswith((".zip", ".tgz", ".tar.gz")):
                try:  # Takeout parts in a folder: read the ones that hold mail
                    out.extend(_sources_for_file(full))
                except InputError:
                    pass
            elif "." not in name and not name.startswith(".") and _looks_like_mbox(full):
                out.extend(_sources_for_file(full))  # Thunderbird folders have no extension
    return out


def _looks_like_mbox(path):
    try:
        head = _sniff(path)
    except OSError:
        return False
    return head.startswith(b"From ") and bool(FROM_LINE.match(head.split(b"\n", 1)[0].rstrip(b"\r")))


def _file_opener(path):
    if path.lower().endswith(".gz"):
        return lambda: gzip.open(path, "rb")
    return lambda: open(path, "rb")


def _sources_for_file(p):
    """A file -> list of sources (label, opener, kind). kind: mbox, eml, msg, tnef, olm, pst."""
    low = p.lower()
    head = _sniff(p)
    if head.startswith(PST_MAGIC) or low.endswith((".pst", ".ost")):
        if not head.startswith(PST_MAGIC):
            raise InputError(f"{os.path.basename(p)} is named like an Outlook data file but isn't one (it may be damaged or "
                             "only partly copied).")
        return [(p, (lambda: p), "pst")]
    if head.startswith(ol.OLE_MAGIC) or low.endswith((".msg", ".oft")):
        return [(p, _file_opener(p), "msg")]
    if head.startswith(ol.TNEF_MAGIC):
        return [(p, _file_opener(p), "tnef")]
    if low.endswith(".olm"):
        if not head.startswith(b"PK"):
            raise InputError(f"{os.path.basename(p)} is named .olm but isn't an Outlook for Mac archive (it may be damaged).")
        return _zip_sources(p)
    if head.startswith(b"PK\x03\x04") or low.endswith(".zip"):
        return _zip_sources(p)
    if low.endswith((".tgz", ".tar.gz", ".tar")):
        return _tar_sources(p)
    if low.endswith(".dat") and low.rsplit("/", 1)[-1].startswith("winmail"):
        raise InputError(f"{os.path.basename(p)} is not a readable winmail.dat (TNEF) file.")
    return [(p, _file_opener(p), "eml" if low.endswith(".eml") else "mbox")]


def _member_kind(name):
    low = name.lower()
    base = low.rsplit("/", 1)[-1]
    if low.endswith((".msg", ".oft")):
        return "msg"
    if low.endswith(".tnef") or base == "winmail.dat":
        return "tnef"
    if low.endswith(".eml"):
        return "eml"
    if low.endswith((".mbox", ".mbx")) or base == "mbox":
        return "mbox"
    return None


def _is_mail_member(name):
    return _member_kind(name) is not None


def _zip_sources(p):
    try:
        zf = zipfile.ZipFile(p)
    except zipfile.BadZipFile:
        raise InputError(f"{os.path.basename(p)} is not a readable zip file (it may be incomplete; download or export it again).")
    if ol.is_olm_zip(zf):
        return [(p, (lambda: zf), "olm")]
    names = [n for n in zf.namelist() if _is_mail_member(n) and not n.endswith("/")]
    if not names:
        if p.lower().endswith(".olm"):
            raise InputError(f"No emails inside {os.path.basename(p)}. It may hold only contacts or calendar items.")
        raise InputError(f"No .msg, .eml, winmail.dat or .mbox files inside {os.path.basename(p)}.")
    return [(f"{p}:{n}", (lambda n=n: zf.open(n)), _member_kind(n)) for n in names]


def _tar_sources(p):
    try:
        tf = tarfile.open(p)
    except tarfile.TarError:
        raise InputError(f"{os.path.basename(p)} is not a readable .tgz/.tar archive.")
    members = [m for m in tf.getmembers() if m.isfile() and _is_mail_member(m.name)]
    if not members:
        raise InputError(f"No .msg, .eml or .mbox files inside {os.path.basename(p)}.")
    return [(f"{p}:{m.name}", (lambda m=m: tf.extractfile(m)), _member_kind(m.name)) for m in members]


def iter_raw(paths, stats=None):
    """Yield (number, source_label, from_line, raw_bytes) for every message, numbered from 1 across inputs.
    Outlook items are converted to email bytes here; ones that can't be read are counted in stats["unreadable"]."""
    n = 0
    stats = stats if stats is not None else {}
    kinds = stats.setdefault("kinds", {})
    for label, opener, kind in expand_inputs(paths):
        kinds[kind] = kinds.get(kind, 0) + 1
        if kind == "pst":
            import pst
            try:
                store = pst.PstFile(opener())
            except pst.PstError as e:
                raise InputError(f"{os.path.basename(label)}: {e}")
            summary = store.summary()
            stats.setdefault("stores", []).append(summary)
            for folder, raw, err in store.iter_messages():
                n += 1
                if err:
                    _bad(stats, n, label, folder, err)
                    continue
                yield n, label, None, raw
            if store.skipped_system:
                stats["system_items_skipped"] = stats.get("system_items_skipped", 0) + store.skipped_system
            continue
        if kind == "olm":
            zf = opener()
            stats.setdefault("stores", []).append({"file": os.path.basename(label), "format": ".olm", "warnings": []})
            for name in ol.olm_message_names(zf):
                n += 1
                try:
                    raw, missing = ol.olm_message(zf, name)
                except Exception as e:  # noqa: BLE001 - one bad item must not stop the archive
                    _bad(stats, n, label, name, str(e))
                    continue
                if missing:
                    stats["missing_attachments"] = stats.get("missing_attachments", 0) + missing
                yield n, label, None, raw
            continue
        stream = opener()
        try:
            if kind in ("eml", "msg", "tnef"):
                data = stream.read()
                n += 1
                if kind == "eml":
                    yield n, label, None, data
                    continue
                try:
                    raw = ol.msg_to_eml(data) if kind == "msg" else ol.tnef_to_eml(data)
                except Exception as e:  # noqa: BLE001
                    _bad(stats, n, label, "", str(e))
                    continue
                yield n, label, None, raw
                continue
            reader = io.BufferedReader(stream) if not hasattr(stream, "peek") else stream
            for from_line, raw in _split_mbox(reader):
                n += 1
                yield n, label, from_line, raw
        finally:
            stream.close()


def no_messages(stats):
    k = stats.get("kinds") or {}
    if stats.get("system_items_skipped"):
        return "No emails in the input: it holds only Outlook system items (free/busy data, settings)."
    if k.get("pst") or k.get("olm"):
        return "No emails in the input: its folders are empty."
    bad = stats.get("unreadable_items") or []
    if bad:
        shown = "; ".join(f"{b['file']}: {b['reason']}" for b in bad[:3])
        more = f" (and {len(bad) - 3} more)" if len(bad) > 3 else ""
        return f"No readable messages: {shown}{more}."
    return "No messages found in the input."


KIND_NAMES = {"msg": ".msg (Outlook message)", "tnef": "winmail.dat (TNEF)", "olm": ".olm (Outlook for Mac archive)",
              "pst": ".pst/.ost (Outlook data file)", "eml": ".eml", "mbox": ".mbox"}


def kinds_text(stats):
    k = stats.get("kinds") or {}
    return ", ".join(f"{KIND_NAMES.get(x, x)}" + (f" x{n}" if n > 1 else "") for x, n in k.items()) or "email"


def _bad(stats, num, label, item, err):
    stats["unreadable"] = stats.get("unreadable", 0) + 1
    stats.setdefault("unreadable_numbers", []).append(num)
    stats.setdefault("unreadable_items", []).append(
        {"number": num, "file": os.path.basename(label), "item": item, "reason": err[:200]})


# ----------------------------------------------------------------------------- decoding


def _fix_surrogates(s):
    if any("\udc80" <= c <= "\udcff" for c in s):
        b = s.encode("utf-8", "surrogateescape")
        try:
            return b.decode("utf-8")
        except UnicodeDecodeError:
            return b.decode("cp1252", "replace")
    return s


def header_str(v):
    """A header value as text. compat32 hands back a Header object for raw 8-bit (unencoded UTF-8 or Latin-1)
    headers, and str() of that turns the accents into replacement characters; decode the bytes ourselves."""
    if isinstance(v, Header):
        out = []
        for part, cs in decode_header(v):
            if isinstance(part, str):
                out.append(part)
                continue
            if cs and cs not in ("unknown-8bit", "us-ascii"):
                try:
                    out.append(part.decode(cs, "replace"))
                    continue
                except LookupError:
                    pass
            try:
                out.append(part.decode("utf-8"))
            except UnicodeDecodeError:
                out.append(part.decode("cp1252", "replace"))
        return "".join(out)
    return str(v)


def decode_text_header(raw):
    if raw is None:
        return ""
    raw = header_str(raw)
    try:
        s = str(make_header(decode_header(raw)))
    except (LookupError, UnicodeError, ValueError, AssertionError, TypeError):
        s = raw
    s = _fix_surrogates(s)
    return re.sub(r"\s*[\r\n]+\s*", " ", s).strip()


OBFUSCATED_AT = re.compile(r"([\w.+'-]+) at ([\w-]+(?:\.[\w-]+)*\.[A-Za-z]{2,})\b")


def parse_addresses(msg, name):
    vals = msg.get_all(name) or []
    vals = [_fix_surrogates(header_str(v)) for v in vals]
    # Mailing-list archives (Pipermail/Mailman) hide addresses as "user at example.org (Name)".
    vals = [v if "@" in v else OBFUSCATED_AT.sub(r"\1@\2", v) for v in vals]
    out = []
    for disp, addr in getaddresses(vals):
        disp = decode_text_header(disp) if disp else ""
        addr = addr.strip()
        if not addr and not disp:
            continue
        out.append((disp, addr))
    return out


def fmt_addr(pair):
    disp, addr = pair
    if disp and addr and disp != addr:
        return f"{disp} <{addr}>"
    return addr or disp


def decode_payload(part, stats=None):
    payload = part.get_payload(decode=True)
    if payload is None:
        p = part.get_payload()
        return p if isinstance(p, str) else ""
    charset = (part.get_content_charset() or "").lower().strip()
    if charset in ("", "us-ascii", "ascii", "unknown-8bit", "x-unknown", "default", "8bit"):
        charset = "utf-8"
    aliases = {"iso-8859-8-i": "iso-8859-8", "ks_c_5601-1987": "cp949", "x-sjis": "shift_jis", "gb2312": "gb18030", "gbk": "gb18030"}
    charset = aliases.get(charset, charset)
    try:
        return payload.decode(charset)
    except LookupError:
        pass
    except UnicodeDecodeError:
        if charset in ("iso-8859-1", "latin-1", "latin1"):
            return payload.decode("cp1252", "replace")
    try:
        return payload.decode("utf-8")
    except UnicodeDecodeError:
        if stats is not None:
            stats["charset_fallbacks"] = stats.get("charset_fallbacks", 0) + 1
        return payload.decode("cp1252", "replace")


class _HTMLToText(HTMLParser):
    BLOCK = {"p", "div", "br", "tr", "h1", "h2", "h3", "h4", "h5", "h6", "table", "blockquote", "hr", "pre", "section", "article", "ul", "ol"}
    SKIP = {"script", "style", "head", "title", "noscript", "template"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.out, self.skip, self.links, self.pre = [], 0, [], 0

    def handle_starttag(self, tag, attrs):
        if tag in self.SKIP:
            self.skip += 1
            return
        a = dict(attrs)
        if tag == "pre":
            self.pre += 1
        if tag in self.BLOCK:
            self.out.append("\n")
        if tag == "li":
            self.out.append("\n- ")
        elif tag == "td" or tag == "th":
            self.out.append(" ")
        elif tag == "a":
            self.links.append((a.get("href") or "", len(self.out)))
        elif tag == "img" and a.get("alt"):
            self.out.append(f"[{a['alt']}]")
        elif tag == "blockquote":
            self.out.append("> ")

    def handle_endtag(self, tag):
        if tag in self.SKIP:
            self.skip = max(0, self.skip - 1)
            return
        if tag == "pre":
            self.pre = max(0, self.pre - 1)
        if tag == "a" and self.links:
            href, start = self.links.pop()
            text = "".join(self.out[start:]).strip()
            if href.lower().startswith(("http://", "https://")) and href not in text and len(href) < 300:
                self.out.append(f" ({href})")
        if tag in self.BLOCK:
            self.out.append("\n")

    def handle_data(self, data):
        if self.skip:
            return
        if not self.pre:
            data = re.sub(r"[ \t\r\n\f\u00a0]+", " ", data)
        self.out.append(data)

    def text(self):
        s = "".join(self.out)
        s = re.sub(r"[ \t]+\n", "\n", s)
        s = re.sub(r"\n[ \t]+", "\n", s)
        s = re.sub(r"\n{3,}", "\n\n", s)
        return s.strip()


def html_to_text(s):
    p = _HTMLToText()
    try:
        p.feed(s)
        p.close()
    except Exception:  # malformed HTML: fall back to stripping tags
        return html.unescape(re.sub(r"<[^>]+>", " ", s)).strip()
    return p.text()


# ----------------------------------------------------------------------------- message model


def _filename(part):
    name = part.get_filename()
    if name:
        return decode_text_header(name)
    ctype = part.get_content_type()
    if ctype == "message/rfc822":
        return "attached-message.eml"
    if ctype == "text/calendar":
        return "invite.ics"
    return ""


def _is_attachment(part):
    disp = (part.get("Content-Disposition") or "").split(";")[0].strip().lower()
    ctype = part.get_content_type()
    if disp == "attachment":
        return True
    if ctype in ("text/plain", "text/html") and not part.get_filename():
        return False
    if ctype.startswith("multipart/"):
        return False
    return True  # images, PDFs, calendar invites, inline files with names


def _walk(part, out_text, out_html, out_atts, depth=0):
    ctype = part.get_content_type()
    if part.is_multipart() and ctype != "message/rfc822":
        subs = part.get_payload() or []
        if ctype == "multipart/alternative":
            # Use the plain text if there is one, else the last (richest) part; keep attachments from all.
            plain = [s for s in subs if s.get_content_type() == "text/plain" and not _is_attachment(s)]
            chosen = plain[0] if plain else (subs[-1] if subs else None)
            for s in subs:
                if s is chosen:
                    _walk(s, out_text, out_html, out_atts, depth + 1)
                elif s.is_multipart() or _is_attachment(s):
                    _walk_attachments_only(s, out_atts)
            # keep the html too, for HTML-only fallbacks and the viewer's "formatted" note
            for s in subs:
                if s.get_content_type() == "text/html" and s is not chosen and not _is_attachment(s):
                    out_html.append(s)
            return
        for s in subs:
            _walk(s, out_text, out_html, out_atts, depth + 1)
        return
    if _is_attachment(part):
        out_atts.append(part)
    elif ctype == "text/html":
        out_html.append(part)
        out_text.append(("html", part))
    else:
        out_text.append(("text", part))


def _walk_attachments_only(part, out_atts):
    if part.is_multipart() and part.get_content_type() != "message/rfc822":
        for s in part.get_payload() or []:
            _walk_attachments_only(s, out_atts)
    elif _is_attachment(part):
        out_atts.append(part)


def parse_labels(msg):
    raw = msg.get("X-Gmail-Labels")
    if not raw:
        return []
    raw = decode_text_header(raw)
    try:
        row = next(csv.reader([raw], skipinitialspace=True))
    except (csv.Error, StopIteration):
        row = raw.split(",")
    return [r.strip() for r in row if r.strip()]


def _from_line_date(from_line):
    if not from_line:
        return None
    s = from_line.decode("latin-1").strip()
    m = re.search(r"(\w{3} \w{3} +\d{1,2} \d{1,2}:\d{2}(?::\d{2})?)(?: ([+-]\d{4}))? (\d{4})", s)
    if not m:
        return None
    fmt = "%a %b %d %H:%M:%S %Y" if m.group(1).count(":") == 2 else "%a %b %d %H:%M %Y"
    try:
        dt = _dt.datetime.strptime(re.sub(" +", " ", m.group(1)) + " " + m.group(3), fmt)
    except ValueError:
        return None
    tz = _dt.timezone.utc
    if m.group(2):
        sign = 1 if m.group(2)[0] == "+" else -1
        tz = _dt.timezone(sign * _dt.timedelta(hours=int(m.group(2)[1:3]), minutes=int(m.group(2)[3:5])))
    return dt.replace(tzinfo=tz)


def parse_date(msg, from_line):
    raw = msg.get("Date")
    if raw:
        try:
            dt = parsedate_to_datetime(str(raw))
            if dt is not None:
                if dt.tzinfo is None:
                    dt = dt.replace(tzinfo=_dt.timezone.utc)
                if 1971 <= dt.year <= 2100:
                    return dt, "Date"
        except (TypeError, ValueError, IndexError, OverflowError):
            pass
    dt = _from_line_date(from_line)
    if dt:
        return dt, "mbox From line"
    for rec in msg.get_all("Received") or []:
        tail = str(rec).rsplit(";", 1)
        if len(tail) == 2:
            try:
                dt = parsedate_to_datetime(tail[1].strip())
                if dt.tzinfo is None:
                    dt = dt.replace(tzinfo=_dt.timezone.utc)
                return dt, "Received header"
            except (TypeError, ValueError, IndexError, OverflowError):
                continue
    return None, "missing"


SUBJECT_PREFIX = re.compile(r"^\s*((re|fw|fwd|aw|sv|vs|wg|tr|rv|ref|antw|odp|r)\s*(\[\d+\])?\s*:\s*)+", re.I)


def normalize_subject(s):
    s = SUBJECT_PREFIX.sub("", s or "")
    s = re.sub(r"^\s*\[[^\]]{1,40}\]\s*", "", s)  # mailing-list tags
    return re.sub(r"\s+", " ", s).strip().lower()


def _ids(value):
    return re.findall(r"<([^<>\s]+)>", str(value or ""))


class Mail:
    """One parsed message. Attachment payloads are decoded only when asked for."""

    __slots__ = ("num", "source", "from_", "to", "cc", "bcc", "reply_to", "subject", "date", "date_source",
                 "message_id", "in_reply_to", "references", "labels", "gm_thread", "text", "had_html",
                 "attachments", "size", "_att_parts", "thread", "headers_raw", "list_id", "item_type")

    def as_dict(self, body_limit=None):
        body = self.text if body_limit is None or len(self.text) <= body_limit else self.text[:body_limit]
        return {
            "number": self.num,
            "date": self.date.isoformat() if self.date else "",
            "date_utc": self.date.astimezone(_dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ") if self.date else "",
            "date_source": self.date_source,
            "from": fmt_addr(self.from_[0]) if self.from_ else "",
            "from_name": self.from_[0][0] if self.from_ else "",
            "from_email": self.from_[0][1].lower() if self.from_ else "",
            "to": [fmt_addr(a) for a in self.to],
            "cc": [fmt_addr(a) for a in self.cc],
            "subject": self.subject,
            "labels": self.labels,
            "thread": self.thread,
            "message_id": self.message_id,
            "attachments": [{"name": a["name"], "type": a["type"], "size": a["size"]} for a in self.attachments],
            "size": self.size,
            "body": body,
            "body_truncated": body is not self.text and len(body) < len(self.text),
            "source": self.source,
        }


ITEM_TYPES = {"appointment": "calendar items", "schedule": "meeting requests", "contact": "contacts", "task": "tasks",
              "stickynote": "notes", "activity": "journal entries", "distlist": "contact groups", "post": "posts",
              "note": "emails", "microsoft mail": "emails", "report": "delivery reports", "recall": "recall requests", "ole": "other items"}


def _unwrap_opaque_smime(msg):
    """An opaque-signed S/MIME email (application/pkcs7-mime) holds the readable email inside."""
    if msg.get_content_type() not in ("application/pkcs7-mime", "application/x-pkcs7-mime"):
        return msg, ""
    data = msg.get_payload(decode=True) or b""
    inner, kind = ol.smime_content(data)
    if not inner:
        return msg, kind
    new = message_from_bytes(inner.lstrip(b"\r\n"), policy=compat32)
    for k, v in msg.items():
        if not k.lower().startswith(("content-", "mime-")):
            new[k] = v
    return new, "signed"


def parse_message(num, source, from_line, raw, stats=None):
    msg = message_from_bytes(raw, policy=compat32)
    msg, smime = _unwrap_opaque_smime(msg)
    if smime == "encrypted" and stats is not None:
        stats["encrypted"] = stats.get("encrypted", 0) + 1
    item = str(msg.get("X-Outlook-Item-Type") or "")
    nice = ""
    if item:
        key = item.split(".")[1].lower() if item.count(".") else item.lower()
        nice = ITEM_TYPES.get(key, "read receipts" if "read receipt" in item.lower() else "other items")
        if stats is not None:
            it = stats.setdefault("item_types", {})
            it[nice] = it.get(nice, 0) + 1
    m = Mail()
    m.item_type = nice
    m.num, m.source, m.size = num, source, len(raw)
    m.from_ = parse_addresses(msg, "From") or parse_addresses(msg, "Sender")
    m.to = parse_addresses(msg, "To")
    m.cc = parse_addresses(msg, "Cc")
    m.bcc = parse_addresses(msg, "Bcc")
    m.reply_to = parse_addresses(msg, "Reply-To")
    m.subject = decode_text_header(msg.get("Subject"))
    m.date, m.date_source = parse_date(msg, from_line)
    ids = _ids(msg.get("Message-ID") or msg.get("Message-Id"))
    m.message_id = ids[0] if ids else ""
    m.in_reply_to = _ids(msg.get("In-Reply-To"))
    m.references = _ids(msg.get("References"))
    m.labels = parse_labels(msg)
    m.gm_thread = str(msg.get("X-GM-THRID") or "").strip()
    m.list_id = decode_text_header(msg.get("List-Id"))
    m.thread = None
    texts, htmls, atts = [], [], []
    try:
        _walk(msg, texts, htmls, atts)
    except Exception:  # a broken MIME tree: keep what we have
        if stats is not None:
            stats["mime_errors"] = stats.get("mime_errors", 0) + 1
    parts = []
    m.had_html = bool(htmls)
    for kind, part in texts:
        try:
            body = decode_payload(part, stats)
        except Exception:
            body = ""
        if kind == "html":
            body = html_to_text(body)
        body = body.replace("\r\n", "\n").replace("\r", "\n")
        if body.strip():
            parts.append(body.strip("\n"))
    m.text = "\n\n".join(parts)
    m.attachments, m._att_parts = [], []
    html_cids = set()
    for part in htmls:
        try:
            html_cids.update(re.findall(r"cid:([^\"'\s>)]+)", decode_payload(part), re.I))
        except Exception:
            pass
    expanded = []
    for part in atts:
        ctype = part.get_content_type()
        if ctype == "application/ms-tnef" or (_filename(part) or "").lower() == "winmail.dat":
            try:
                t_text, t_html, t_atts = ol.tnef_attachments(part.get_payload(decode=True) or b"")
            except Exception:
                expanded.append(part)
                continue
            if stats is not None:
                stats["winmail_dat_opened"] = stats.get("winmail_dat_opened", 0) + 1
            if not m.text.strip():
                m.text = (t_text or html_to_text(t_html)).replace("\r\n", "\n").strip("\n")
                m.had_html = m.had_html or bool(t_html)
            for ta in t_atts:
                sub = message_from_bytes(ol.build_message({"attachments": [ta]}), policy=compat32)
                expanded.extend(sub.get_payload()[1:])
            continue
        expanded.append(part)
    for part in expanded:
        name = _filename(part)
        ctype = part.get_content_type()
        if ctype == "message/rfc822":
            sub = part.get_payload()
            data = sub[0].as_bytes() if isinstance(sub, list) and sub else (part.get_payload(decode=True) or b"")
        else:
            try:
                data = part.get_payload(decode=True)
            except Exception:
                data = None
            if data is None:
                p = part.get_payload()
                data = p.encode("utf-8", "surrogateescape") if isinstance(p, str) else b""
        disp = (part.get("Content-Disposition") or "").split(";")[0].strip().lower()
        cid = _ids(part.get("Content-ID"))
        # "Inline" means decoration: small images shown inside the HTML (logos, signature images, spacers).
        # Inline PDFs, documents and full-size photos are real attachments.
        inline = (ctype.startswith("image/") and disp != "attachment" and len(data) < INLINE_IMAGE_MAX
                  and (disp == "inline" or bool(cid)) and (bool(cid and cid[0] in html_cids) or not name or disp == "inline"))
        m.attachments.append({"name": name or _default_name(ctype), "type": ctype, "size": len(data), "inline": inline,
                              "content_id": cid[0] if cid else ""})
        m._att_parts.append(data)
    attached = [i for i, a in enumerate(m.attachments) if a["type"] == "message/rfc822"]
    if attached:
        _open_attached_emails(m, attached)
    return m


_ATTACHED_DEPTH = [0]


def _open_attached_emails(m, indexes):
    """Make attached emails useful: their text becomes searchable (appended to the body), and the files
    inside them are saved too, flagged with "in_email" naming the attached email they came from."""
    if _ATTACHED_DEPTH[0] >= 3:
        return
    _ATTACHED_DEPTH[0] += 1
    try:
        for i in indexes:
            outer = m.attachments[i]
            try:
                inner = parse_message(0, m.source, None, m._att_parts[i])
            except Exception:  # noqa: BLE001 - a broken attached email must not lose the outer one
                continue
            who = ", ".join(fmt_addr(a) for a in inner.from_)
            when = inner.date.strftime("%Y-%m-%d %H:%M") if inner.date else ""
            head = f"---------- Attached email: {inner.subject or '(no subject)'} ----------"
            meta = "\n".join(x for x in (f"From: {who}" if who else "", f"Date: {when}" if when else "") if x)
            m.text = (m.text.rstrip("\n") + "\n\n" + head + "\n" + (meta + "\n\n" if meta else "\n") + inner.text).strip("\n")
            for a, data in zip(inner.attachments, inner._att_parts):
                if a.get("inline"):
                    continue
                a = dict(a, in_email=a.get("in_email") or outer["name"])
                m.attachments.append(a)
                m._att_parts.append(data)
    finally:
        _ATTACHED_DEPTH[0] -= 1


def _default_name(ctype):
    ext = {"image/jpeg": ".jpg", "image/png": ".png", "image/gif": ".gif", "application/pdf": ".pdf",
           "text/plain": ".txt", "text/html": ".html", "text/calendar": ".ics"}.get(ctype, ".bin")
    return "attachment" + ext


def attachment_bytes(mail, i):
    data = mail._att_parts[i]
    if isinstance(data, str):  # spooled to a temp file to keep big archives out of memory
        with open(data, "rb") as f:
            return f.read()
    return data


# ----------------------------------------------------------------------------- filters


def add_filter_args(ap):
    g = ap.add_argument_group("filters (combine freely; all must match)")
    g.add_argument("--after", metavar="DATE", help="only messages on or after DATE (YYYY-MM-DD)")
    g.add_argument("--before", metavar="DATE", help="only messages before DATE (YYYY-MM-DD)")
    g.add_argument("--from", dest="from_", metavar="TEXT", action="append", help="sender name or address contains TEXT (repeatable: any)")
    g.add_argument("--to", metavar="TEXT", action="append", help="To/Cc/Bcc contains TEXT (repeatable: any)")
    g.add_argument("--subject", metavar="TEXT", help="subject contains TEXT")
    g.add_argument("--folder", "--label", dest="label", metavar="FOLDER", action="append",
                   help="only messages in this .pst/.olm folder and its subfolders (or Gmail label); a name or path, e.g. Inbox or \"Inbox/Receipts\" (repeatable: any)")
    g.add_argument("--exclude-folder", "--exclude-label", dest="exclude_label", metavar="FOLDER", action="append",
                   help="drop messages in this folder and its subfolders, e.g. \"Deleted Items\" or \"Junk Email\"")
    g.add_argument("--emails-only", action="store_true",
                   help="leave out calendar items, contacts, tasks, notes and other Outlook items that aren't emails")
    g.add_argument("--has-attachment", action="store_true", help="only messages with attachments")
    g.add_argument("--search", metavar="WORDS", help="every word appears in subject, people or body; \"quoted phrase\" for exact")
    g.add_argument("--dedupe", action="store_true", help="skip repeated copies of a message (same Message-ID) across inputs")


def _date_arg(s, name):
    try:
        return _dt.datetime.strptime(s, "%Y-%m-%d").date()
    except ValueError:
        raise InputError(f"--{name} must be a date like 2024-03-31, not {s!r}.")


def search_terms(q):
    return [t.lower() for t in re.findall(r'"([^"]+)"|(\S+)', q or "") for t in t if t]


def folder_matches(want, folder):
    """True when folder (a path like "Top/Inbox/Receipts") is the folder named want or inside it.
    want can be a full path or any part of one: "Inbox", "Inbox/Receipts", "Personal"."""
    want = want.strip("/").lower()
    return bool(want) and f"/{want}/" in f"/{folder.lower()}/"


def make_filter(args):
    after = _date_arg(args.after, "after") if getattr(args, "after", None) else None
    before = _date_arg(args.before, "before") if getattr(args, "before", None) else None
    froms = [f.lower() for f in (args.from_ or [])]
    tos = [t.lower() for t in (args.to or [])]
    subj = (args.subject or "").lower()
    labels = {l.lower() for l in (args.label or [])}
    excl = {l.lower() for l in (args.exclude_label or [])}
    terms = search_terms(args.search)

    def ok(m):
        if after or before:
            if not m.date:
                return False
            d = m.date.date()
            if after and d < after:
                return False
            if before and d >= before:
                return False
        if froms:
            hay = " ".join(f"{n} {a}" for n, a in m.from_).lower()
            if not any(f in hay for f in froms):
                return False
        if tos:
            hay = " ".join(f"{n} {a}" for n, a in m.to + m.cc + m.bcc).lower()
            if not any(t in hay for t in tos):
                return False
        if subj and subj not in m.subject.lower():
            return False
        ml = [l.lower() for l in m.labels]
        if labels and not any(folder_matches(f, l) for f in labels for l in ml):
            return False
        if excl and any(folder_matches(f, l) for f in excl for l in ml):
            return False
        if getattr(args, "emails_only", False) and m.item_type:
            return False
        if args.has_attachment and not any(not a["inline"] for a in m.attachments):
            return False
        if terms:
            hay = " ".join([m.subject, " ".join(f"{n} {a}" for n, a in m.from_ + m.to + m.cc),
                            " ".join(a["name"] for a in m.attachments), m.text]).lower()
            if not all(t in hay for t in terms):
                return False
        return True

    return ok


def iter_mails(paths, args=None, stats=None):
    """Yield parsed Mail objects that pass the filters. stats collects counts for the report."""
    stats = stats if stats is not None else {}
    stats.setdefault("read", 0)
    stats.setdefault("matched", 0)
    stats.setdefault("duplicates_skipped", 0)
    stats.setdefault("unreadable", 0)
    ok = make_filter(args) if args is not None else (lambda m: True)
    seen = set()
    dedupe = bool(getattr(args, "dedupe", False))
    all_folders = {}
    for num, src, from_line, raw in iter_raw(paths, stats):
        stats["read"] += 1
        try:
            m = parse_message(num, src, from_line, raw, stats)
        except Exception:  # never let one bad message stop a 50,000-message archive
            stats["unreadable"] += 1
            stats.setdefault("unreadable_numbers", []).append(num)
            continue
        if dedupe and m.message_id:
            if m.message_id in seen:
                stats["duplicates_skipped"] += 1
                continue
            seen.add(m.message_id)
        for l in m.labels:
            all_folders[l] = all_folders.get(l, 0) + 1
        if ok(m):
            stats["matched"] += 1
            yield m
    _check_folder_filters(args, all_folders, stats)


def _check_folder_filters(args, folders, stats):
    """Say so when a --folder or --exclude-folder names no folder in the input, instead of silently doing nothing."""
    if args is None:
        return
    names = sorted(folders, key=lambda f: -folders[f])
    listing = ", ".join(f'"{f}"' for f in names[:15]) + (" ..." if len(names) > 15 else "") if names else "(none)"
    missing_in = [f for f in (getattr(args, "label", None) or []) if not any(folder_matches(f, l) for l in folders)]
    missing_ex = [f for f in (getattr(args, "exclude_label", None) or []) if not any(folder_matches(f, l) for l in folders)]
    if missing_in and not stats.get("matched"):
        raise InputError(f"No folder named {', '.join(repr(f) for f in missing_in)} in the input. Folders: {listing}")
    for f in missing_in + missing_ex:
        stats.setdefault("folder_warnings", []).append(f"No folder named {f!r}, so that filter changed nothing. Folders: {listing}")
        print(f"Note: no folder named {f!r}; that filter changed nothing. Folders: {listing}", file=sys.stderr)


# ----------------------------------------------------------------------------- threads


def assign_threads(mails):
    """Group messages into conversations. Sets m.thread to a short id; returns {thread_id: [mails by date]}."""
    parent = {}

    def find(x):
        while parent.setdefault(x, x) != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    keys = {}
    for m in mails:
        k = f"gm:{m.gm_thread}" if m.gm_thread else (f"id:{m.message_id}" if m.message_id else f"n:{m.num}")
        keys[m.num] = k
        find(k)
        if not m.gm_thread:
            for ref in m.references + m.in_reply_to:
                union(k, f"id:{ref}")
    # Replies without References: join the latest earlier message with the same subject.
    by_subject = {}
    for m in sorted(mails, key=lambda m: (m.date or _dt.datetime.min.replace(tzinfo=_dt.timezone.utc), m.num)):
        ns = normalize_subject(m.subject)
        if not ns:
            continue
        if not m.gm_thread and not m.references and not m.in_reply_to and SUBJECT_PREFIX.match(m.subject or "") and ns in by_subject:
            union(by_subject[ns], keys[m.num])
        by_subject[ns] = keys[m.num]
    groups = {}
    for m in mails:
        groups.setdefault(find(keys[m.num]), []).append(m)
    out = {}
    epoch = _dt.datetime.min.replace(tzinfo=_dt.timezone.utc)
    ordered = sorted(groups.values(), key=lambda g: min((x.date or epoch) for x in g))
    for i, g in enumerate(ordered, 1):
        tid = f"t{i:05d}"
        g.sort(key=lambda x: (x.date or epoch, x.num))
        for x in g:
            x.thread = tid
        out[tid] = g
    return out


# ----------------------------------------------------------------------------- output helpers

WINDOWS_RESERVED = {"con", "prn", "aux", "nul", *(f"com{i}" for i in range(1, 10)), *(f"lpt{i}" for i in range(1, 10))}


def safe_filename(name, default="file", maxlen=120):
    name = _fix_surrogates(name or "")
    name = name.replace("\\", "/").rsplit("/", 1)[-1]
    name = re.sub(r'[\x00-\x1f\x7f<>:"|?*]', "_", name).strip(" .")
    if not name:
        name = default
    stem, dot, ext = name.rpartition(".")
    if not dot:
        stem, ext = name, ""
    if stem.lower() in WINDOWS_RESERVED:
        stem = "_" + stem
    ext = ext[:16]
    stem = stem[: max(1, maxlen - len(ext) - 1)]
    return f"{stem}.{ext}" if ext else stem


def slug(s, maxlen=50):
    s = re.sub(r"[^\w\s-]", "", (s or "").lower(), flags=re.UNICODE)
    s = re.sub(r"[\s_-]+", "-", s).strip("-")
    return s[:maxlen].strip("-") or "no-subject"


def unique_path(path, taken):
    base, ext = os.path.splitext(path)
    cand, i = path, 2
    while cand.lower() in taken:  # only this run's files: --overwrite replaces the last run's copies
        cand = f"{base} ({i}){ext}"
        i += 1
    taken.add(cand.lower())
    return cand


CSV_FORMULA = ("=", "+", "-", "@", "\t", "\r")


def csv_cell(v, guard=True):
    if isinstance(v, (list, tuple)):
        v = "; ".join(str(x) for x in v)
    v = "" if v is None else str(v)
    if guard and v.startswith(CSV_FORMULA):
        v = "'" + v
    return v


def human_size(n):
    for unit in ("bytes", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:,.0f} {unit}" if unit == "bytes" else f"{n:,.1f} {unit}"
        n /= 1024


def md_table(headers, rows):
    def esc(x):
        return str(x).replace("|", "\\|").replace("\n", " ")
    out = ["| " + " | ".join(headers) + " |", "|" + "|".join("---" for _ in headers) + "|"]
    out += ["| " + " | ".join(esc(c) for c in r) + " |" for r in rows]
    return "\n".join(out)


def emit_json(obj):
    json.dump(obj, sys.stdout, indent=2, ensure_ascii=False, default=str)
    sys.stdout.write("\n")


def fail(msg, as_json=False):
    if as_json:
        emit_json({"error": msg})
    else:
        print(f"**Error:** {msg}", file=sys.stderr)
    sys.exit(1)


def stdout_utf8():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass
