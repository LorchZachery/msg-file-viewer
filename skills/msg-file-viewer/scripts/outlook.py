"""Readers for Outlook file formats, Python 3.9+ standard library only.

Each reader turns Outlook's format into ordinary RFC 822 email bytes, so the rest of the
scripts (viewer, CSV, PDF, attachments, search) treat every input the same way.

- .msg            Outlook message (OLE2 compound file with MAPI properties)
- winmail.dat     TNEF attachment (application/ms-tnef), also when found inside an email
- .olm            Outlook for Mac archive (zip of XML files)
- RTF bodies      compressed RTF (LZFu) and HTML/text wrapped in RTF (\\fromhtml, \\fromtext)

.pst/.ost files are read by pst.py, which uses the property and RTF helpers here.
"""
import datetime as _dt
import re
import struct
import zipfile
import xml.etree.ElementTree as ET
from email.header import Header
from email.mime.base import MIMEBase
from email.mime.message import MIMEMessage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.parser import HeaderParser
from email.utils import format_datetime, formataddr
from email import encoders

OLE_MAGIC = bytes.fromhex("d0cf11e0a1b11ae1")
TNEF_MAGIC = bytes.fromhex("789f3e22")


SNIFF = [(bytes.fromhex("89") + b"PNG", "a PNG image"), (bytes.fromhex("ffd8ff"), "a JPEG image"), (b"%PDF", "a PDF"),
         (b"PK" + bytes.fromhex("0304"), "a zip-based file (for example .docx, .xlsx or .zip)"), (b"GIF8", "a GIF image"),
         (b"{\\rtf", "an RTF document"), (b"version https://git-lfs", "a Git LFS pointer, not the real file"),
         (b"<!DOCTYPE html", "a web page"), (b"<html", "a web page")]


def not_outlook_reason(data):
    """Why bytes that should be a .msg aren't: name the real file type when it's recognizable."""
    head = bytes(data[:64])
    if not head.strip(b"\x00"):
        return "the file is empty or all zeros, not an Outlook message"
    for magic, what in SNIFF:
        if head.lstrip().lower().startswith(magic.lower()):
            return f"this is {what}, not an Outlook message"
    if b"\x00" not in head and all(32 <= c < 127 or c in (9, 10, 13) for c in head):
        return "this is a plain text file, not an Outlook message"
    return "not an Outlook message (not an OLE2 compound file)"


class FormatError(Exception):
    """The file is damaged or not in the format its name says."""


# ============================================================================ OLE2 compound files

FREESECT, ENDOFCHAIN, FATSECT, DIFSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFC
NOSTREAM = 0xFFFFFFFF


class OleFile:
    """Minimal reader for OLE2 / Compound File Binary files (what .msg files are)."""

    def __init__(self, data):
        if data[:8] != OLE_MAGIC:
            raise FormatError(not_outlook_reason(data))
        if len(data) < 512:
            raise FormatError("the file is cut short (damaged or not fully downloaded)")
        self.data = data
        (minor, major, bom, sec_shift, mini_shift) = struct.unpack_from("<HHHHH", data, 0x18)
        self.sec_size = 1 << sec_shift
        self.mini_size = 1 << mini_shift
        if self.sec_size not in (512, 4096) or self.mini_size != 64:
            raise FormatError("unsupported sector size")
        (n_dir, n_fat, first_dir, _sig, self.cutoff, first_minifat, n_minifat, first_difat, n_difat) = \
            struct.unpack_from("<IIIIIIIII", data, 0x28)
        difat = list(struct.unpack_from("<109I", data, 0x4C))
        sec = first_difat
        guard = 0
        per = self.sec_size // 4 - 1
        while sec not in (ENDOFCHAIN, FREESECT) and guard < 100000:
            vals = struct.unpack_from("<%dI" % (per + 1), self._sector(sec))
            difat.extend(vals[:per])
            sec = vals[per]
            guard += 1
        fat_secs = [s for s in difat if s < 0xFFFFFFFA][:max(n_fat, 0) or None]
        fat = []
        for s in fat_secs:
            fat.extend(struct.unpack("<%dI" % (self.sec_size // 4), self._sector(s)))
        self.fat = fat
        minifat_bytes = self._chain_bytes(first_minifat) if first_minifat < 0xFFFFFFFA else b""
        self.minifat = list(struct.unpack("<%dI" % (len(minifat_bytes) // 4), minifat_bytes[: len(minifat_bytes) // 4 * 4]))
        dir_bytes = self._chain_bytes(first_dir)
        self.entries = []
        for off in range(0, len(dir_bytes) - 127, 128):
            e = dir_bytes[off:off + 128]
            name_len = struct.unpack_from("<H", e, 64)[0]
            name = e[:max(0, min(name_len, 64) - 2)].decode("utf-16-le", "replace")
            etype = e[66]
            left, right, child = struct.unpack_from("<III", e, 68)
            start = struct.unpack_from("<I", e, 116)[0]
            size = struct.unpack_from("<Q", e, 120)[0]
            if self.sec_size == 512:
                size &= 0xFFFFFFFF
            self.entries.append({"name": name, "type": etype, "left": left, "right": right, "child": child,
                                 "start": start, "size": size})
        if not self.entries or self.entries[0]["type"] != 5:
            raise FormatError("no root entry")
        root = self.entries[0]
        self.ministream = self._chain_bytes(root["start"], root["size"]) if root["start"] < 0xFFFFFFFA else b""
        self._children = {}

    def _sector(self, n):
        off = (n + 1) * self.sec_size
        if off + self.sec_size > len(self.data):
            chunk = self.data[off:off + self.sec_size]
            if not chunk:
                raise FormatError("the file is damaged or cut short (a part points past the end of the file)")
            return chunk + b"\0" * (self.sec_size - len(chunk))
        return self.data[off:off + self.sec_size]

    def _chain_bytes(self, start, size=None):
        out, sec, seen = [], start, set()
        while sec < 0xFFFFFFFA:
            if sec in seen or sec >= len(self.fat) + 1_000_000:
                break
            seen.add(sec)
            out.append(self._sector(sec))
            if sec >= len(self.fat):
                break
            sec = self.fat[sec]
        data = b"".join(out)
        return data if size is None else data[:size]

    def _mini_bytes(self, start, size):
        out, sec, seen = [], start, set()
        while sec < 0xFFFFFFFA and sec not in seen and sec < len(self.minifat):
            seen.add(sec)
            off = sec * self.mini_size
            out.append(self.ministream[off:off + self.mini_size])
            sec = self.minifat[sec]
        return b"".join(out)[:size]

    def children(self, idx):
        """Directory entries directly inside storage idx, as {name: idx}."""
        if idx in self._children:
            return self._children[idx]
        out, stack, seen = {}, [self.entries[idx]["child"]], set()
        while stack:
            i = stack.pop()
            if i == NOSTREAM or i >= len(self.entries) or i in seen:
                continue
            seen.add(i)
            e = self.entries[i]
            out[e["name"]] = i
            stack.append(e["left"])
            stack.append(e["right"])
        self._children[idx] = out
        return out

    def read(self, idx):
        e = self.entries[idx]
        if e["type"] != 2:
            raise FormatError("not a stream")
        if e["size"] < self.cutoff:
            return self._mini_bytes(e["start"], e["size"])
        return self._chain_bytes(e["start"], e["size"])


# ============================================================================ MAPI property helpers

PT_SHORT, PT_LONG, PT_FLOAT, PT_DOUBLE, PT_CURRENCY, PT_APPTIME = 0x0002, 0x0003, 0x0004, 0x0005, 0x0006, 0x0007
PT_ERROR, PT_BOOLEAN, PT_OBJECT, PT_I8, PT_STRING8, PT_UNICODE = 0x000A, 0x000B, 0x000D, 0x0014, 0x001E, 0x001F
PT_SYSTIME, PT_CLSID, PT_BINARY = 0x0040, 0x0048, 0x0102

# property ids used here
PR_MESSAGE_CLASS = 0x001A
PR_SUBJECT = 0x0037
PR_CLIENT_SUBMIT_TIME = 0x0039
PR_SENT_REPRESENTING_NAME = 0x0042
PR_SENT_REPRESENTING_EMAIL = 0x0065
PR_TRANSPORT_HEADERS = 0x007D
PR_SENDER_NAME = 0x0C1A
PR_SENDER_ADDRTYPE = 0x0C1E
PR_SENDER_EMAIL = 0x0C1F
PR_RECIPIENT_TYPE = 0x0C15
PR_DISPLAY_BCC, PR_DISPLAY_CC, PR_DISPLAY_TO = 0x0E02, 0x0E03, 0x0E04
PR_DELIVERY_TIME = 0x0E06
PR_BODY = 0x1000
PR_RTF_COMPRESSED = 0x1009
PR_HTML = 0x1013
PR_INTERNET_MESSAGE_ID = 0x1035
PR_REFERENCES = 0x1039
PR_IN_REPLY_TO = 0x1042
PR_DISPLAY_NAME = 0x3001
PR_ADDRTYPE = 0x3002
PR_EMAIL_ADDRESS = 0x3003
PR_CREATION_TIME = 0x3007
PR_ATTACH_DATA = 0x3701
PR_ATTACH_FILENAME = 0x3704
PR_ATTACH_METHOD = 0x3705
PR_ATTACH_LONG_FILENAME = 0x3707
PR_ATTACH_MIME_TAG = 0x370E
PR_ATTACH_CONTENT_ID = 0x3712
PR_ATTACH_FLAGS = 0x3714
PR_SMTP_ADDRESS = 0x39FE
PR_INTERNET_CPID = 0x3FDE
PR_MESSAGE_CODEPAGE = 0x3FFD
PR_SENDER_SMTP = 0x5D01
PR_SENT_REPRESENTING_SMTP = 0x5D02
PR_ATTACHMENT_HIDDEN = 0x7FFE
ATTACH_EMBEDDED_MSG = 5


def filetime_to_dt(v):
    """FILETIME (100 ns ticks since 1601) to an aware UTC datetime, or None."""
    if not v or v <= 0:
        return None
    try:
        dt = _dt.datetime(1601, 1, 1, tzinfo=_dt.timezone.utc) + _dt.timedelta(microseconds=v // 10)
    except OverflowError:
        return None
    return dt if 1971 <= dt.year <= 2100 else None


def codec_for_cpid(cp):
    if not cp:
        return "cp1252"
    if cp in (65001,):
        return "utf-8"
    if cp == 1200:
        return "utf-16-le"
    if cp == 20127:
        return "ascii"
    if cp in (28591, 28592, 28595, 28597, 28599, 28605):
        return "iso-8859-%d" % {28591: 1, 28592: 2, 28595: 5, 28597: 7, 28599: 9, 28605: 15}[cp]
    if cp == 50220 or cp == 50221 or cp == 50222:
        return "iso2022_jp"
    if cp == 51932:
        return "euc_jp"
    if cp == 936:
        return "gbk"
    if cp == 949:
        return "cp949"
    if cp == 950:
        return "big5"
    if cp == 932:
        return "cp932"
    name = "cp%d" % cp
    try:
        "".encode(name)
        return name
    except LookupError:
        return "cp1252"


def decode_string8(b, codec):
    b = b.split(b"\0", 1)[0] if b.endswith(b"\0") else b
    try:
        return b.decode(codec)
    except (UnicodeDecodeError, LookupError):
        try:
            return b.decode("utf-8")
        except UnicodeDecodeError:
            return b.decode("cp1252", "replace")


def decode_unicode(b):
    s = b.decode("utf-16-le", "replace")
    return s.rstrip("\0")


class Props:
    """MAPI properties of one object, keyed by property id: {id: (type, value)}."""

    def __init__(self, props=None, codec="cp1252"):
        self.p = props or {}
        self.codec = codec

    def raw(self, pid):
        v = self.p.get(pid)
        return v[1] if v else None

    def str(self, pid):
        v = self.p.get(pid)
        if not v:
            return ""
        t, val = v
        if isinstance(val, str):
            return val.rstrip("\0")
        if isinstance(val, (bytes, bytearray)):
            if t == PT_UNICODE:
                return decode_unicode(val)
            if t == PT_STRING8:
                return decode_string8(bytes(val), self.codec)
            return decode_string8(bytes(val), self.codec)
        return str(val)

    def bin(self, pid):
        v = self.p.get(pid)
        if not v:
            return b""
        t, val = v
        if isinstance(val, (bytes, bytearray)):
            return bytes(val)
        if isinstance(val, str):
            return val.encode("utf-8")
        return b""

    def int(self, pid, default=None):
        v = self.p.get(pid)
        if not v:
            return default
        val = v[1]
        return val if isinstance(val, int) else default

    def time(self, pid):
        v = self.p.get(pid)
        if not v or v[0] != PT_SYSTIME:
            return None
        return filetime_to_dt(v[1])


def fixed_value(t, b):
    """Decode an 8-byte fixed-size property value (from a .msg properties stream)."""
    if t in (PT_LONG, PT_ERROR):
        return struct.unpack_from("<i", b)[0]
    if t == PT_SHORT:
        return struct.unpack_from("<h", b)[0]
    if t == PT_BOOLEAN:
        return 1 if struct.unpack_from("<H", b)[0] else 0
    if t in (PT_I8, PT_SYSTIME, PT_CURRENCY):
        return struct.unpack_from("<q", b)[0]
    if t in (PT_DOUBLE, PT_APPTIME):
        return struct.unpack_from("<d", b)[0]
    if t == PT_FLOAT:
        return struct.unpack_from("<f", b)[0]
    return None


# ============================================================================ compressed RTF and RTF bodies

_RTF_PREBUF = (b"{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript "
               b"\\fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par "
               b"\\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx")


def decompress_rtf(data):
    """Decompress PR_RTF_COMPRESSED (MS-OXRTFCP). Returns RTF bytes, or b"" if unreadable."""
    if len(data) < 16:
        return b""
    comp_size, raw_size, magic, _crc = struct.unpack_from("<IIII", data, 0)
    body = data[16:4 + comp_size] if comp_size >= 12 else data[16:]
    if magic == 0x414C454D:  # "MELA": stored uncompressed
        return body[:raw_size]
    if magic != 0x75465A4C:  # "LZFu"
        return b""
    dic = bytearray(4096)
    dic[:len(_RTF_PREBUF)] = _RTF_PREBUF
    wpos = len(_RTF_PREBUF)
    out = bytearray()
    i, n = 0, len(body)
    limit = raw_size + 4096
    while i < n and len(out) < limit:
        flags = body[i]
        i += 1
        for bit in range(8):
            if i >= n:
                break
            if flags & (1 << bit):
                if i + 1 >= n:
                    i = n
                    break
                ref = (body[i] << 8) | body[i + 1]
                i += 2
                off, length = ref >> 4, (ref & 0xF) + 2
                if off == wpos:
                    return bytes(out[:raw_size] if raw_size else out)
                for k in range(length):
                    c = dic[(off + k) & 0xFFF]
                    out.append(c)
                    dic[wpos] = c
                    wpos = (wpos + 1) & 0xFFF
            else:
                c = body[i]
                i += 1
                out.append(c)
                dic[wpos] = c
                wpos = (wpos + 1) & 0xFFF
    return bytes(out[:raw_size] if raw_size else out)


_SKIP_DESTS = {"fonttbl", "colortbl", "stylesheet", "info", "pict", "header", "footer", "headerl", "headerr",
               "headerf", "footerl", "footerr", "footerf", "listtable", "listoverridetable", "rsidtbl", "generator",
               "xmlnstbl", "themedata", "colorschememapping", "latentstyles", "datastore", "mmathPr", "filetbl",
               "revtbl", "object", "objdata", "fldinst", "bkmkstart", "bkmkend", "pgdsctbl", "operator", "author",
               "title", "company", "nonshppict", "blipuid", "shpinst", "sp", "sn", "sv"}
_RTF_TOKEN = re.compile(rb"\\([a-zA-Z]+)(-?\d+)? ?|\\'([0-9a-fA-F]{2})|\\(.)|([{}])|(\r\n|\r|\n)|([^\\{}\r\n]+)", re.S)


def rtf_to_body(rtf):
    """Turn RTF bytes into ("html", text) for HTML wrapped in RTF, else ("text", text)."""
    if not rtf:
        return ("text", "")
    head = rtf[:2048]
    mode = "html" if b"\\fromhtml" in head else "text"
    m = re.search(rb"\\ansicpg(\d+)", head)
    codec = codec_for_cpid(int(m.group(1))) if m else "cp1252"
    out = []
    pending = bytearray()

    def flush():
        if pending:
            out.append(decode_string8(bytes(pending), codec))
            pending.clear()

    # state: skip, htmlrtf, htmltag, uc ; stack of states
    st = {"skip": False, "htmlrtf": False, "tag": False, "uc": 1}
    stack = []
    first_in_group = False
    star = False
    unicode_skip = 0
    for mt in _RTF_TOKEN.finditer(rtf):
        word, param, hexb, sym, brace, nl, text = mt.groups()
        if brace == b"{":
            flush()
            stack.append(dict(st))
            first_in_group, star = True, False
            unicode_skip = 0
            continue
        if brace == b"}":
            flush()
            if stack:
                st = stack.pop()
            first_in_group, star = False, False
            unicode_skip = 0
            continue
        if nl:
            continue
        emit = (not st["skip"]) and (st["tag"] or not st["htmlrtf"] or mode == "text")
        if word is not None:
            w = word.decode("ascii")
            if first_in_group:
                if star:
                    if mode == "html" and w == "htmltag":
                        st["tag"] = True
                    else:
                        st["skip"] = True
                elif w in _SKIP_DESTS:
                    st["skip"] = True
                first_in_group = False
                star = False
                if st["skip"] or w == "htmltag":
                    continue
            if w == "htmlrtf":
                flush()
                st["htmlrtf"] = param is None or param != b"0"
                continue
            if w == "uc":
                st["uc"] = int(param) if param else 1
                continue
            if w == "u" and param is not None:
                if emit:
                    flush()
                    cp = int(param)
                    if cp < 0:
                        cp += 65536
                    out.append(chr(cp) if cp < 0xD800 or cp > 0xDFFF else "\ufffd")
                unicode_skip = st["uc"]
                continue
            if not emit:
                continue
            if w in ("par", "line") and not (mode == "html" and st["tag"] and w == "par" and False):
                flush()
                out.append("\r\n" if mode == "html" else "\n")
            elif w == "tab":
                flush()
                out.append("\t")
            elif w in ("emdash",):
                flush()
                out.append("\u2014")
            elif w in ("endash",):
                flush()
                out.append("\u2013")
            elif w in ("bullet",):
                flush()
                out.append("\u2022")
            elif w in ("lquote", "rquote"):
                flush()
                out.append("'")
            elif w in ("ldblquote", "rdblquote"):
                flush()
                out.append('"')
            elif w == "cell" and mode == "text":
                flush()
                out.append("\t")
            elif w == "row" and mode == "text":
                flush()
                out.append("\n")
            continue
        if sym is not None:
            if sym == b"*":
                star = True
                continue
            first_in_group = False
            if not emit:
                continue
            if unicode_skip:
                unicode_skip -= 1
                continue
            if sym in (b"\\", b"{", b"}"):
                pending.extend(sym)
            elif sym == b"~":
                flush()
                out.append("\u00a0")
            elif sym in (b"\n", b"\r"):
                flush()
                out.append("\n")
            elif sym == b"_":
                pending.extend(b"-")
            continue
        first_in_group = False
        if hexb is not None:
            if unicode_skip:
                unicode_skip -= 1
                continue
            if emit:
                pending.append(int(hexb, 16))
            continue
        if text is not None:
            if not emit:
                continue
            if unicode_skip:
                drop = min(unicode_skip, len(text))
                text = text[drop:]
                unicode_skip -= drop
            pending.extend(text)
    flush()
    s = "".join(out)
    if mode == "text":
        s = re.sub(r"[ \t]+\n", "\n", s).strip("\n")
    return (mode, s)


# ============================================================================ building RFC 822 messages


def _hdr(s):
    s = (s or "").replace("\r", " ").replace("\n", " ").strip()
    try:
        s.encode("ascii")
        return s
    except UnicodeEncodeError:
        return Header(s, "utf-8").encode()


def _addr(name, email):
    name = (name or "").replace("\r", " ").replace("\n", " ").strip().strip("'\"")
    email = (email or "").strip()
    if email.upper().startswith(("/O=", "EX:")) or (email and "@" not in email):
        email = ""  # Exchange internal (X.500) address: no use outside the company
    if name and email and name.lower() == email.lower():
        name = ""
    if not email:
        return _name_only(name) if name else ""
    try:
        return formataddr((name, email), charset="utf-8")
    except Exception:
        return email


def _name_only(name):
    """A sender or recipient with a name but no usable address, written so it reads back as a name."""
    name = name.replace('"', "'").strip()
    try:
        name.encode("ascii")
        return '"%s" <>' % name
    except UnicodeEncodeError:
        return Header(name, "utf-8").encode() + " <>"


def _unfold(v):
    return re.sub(r"\r?\n[ \t]+", " ", v or "").strip()


_KEEP_HEADERS = ("From", "Sender", "Reply-To", "To", "Cc", "Date", "Message-ID", "In-Reply-To", "References",
                 "Subject", "List-Id", "X-Gmail-Labels")


def parse_transport_headers(text):
    """Header block saved by Outlook (PR_TRANSPORT_HEADERS) -> {Name: value} for the headers we use."""
    if not text or ":" not in text:
        return {}
    try:
        h = HeaderParser().parsestr(text.replace("\r\n", "\n").strip("\n") + "\n\n", headersonly=True)
    except Exception:
        return {}
    out = {}
    for k in _KEEP_HEADERS:
        v = h.get(k)
        if v:
            out[k] = _unfold(str(v))
    return out


def _guess_type(name):
    ext = (name.rsplit(".", 1)[-1].lower() if "." in name else "")
    return {
        "pdf": "application/pdf", "jpg": "image/jpeg", "jpeg": "image/jpeg", "png": "image/png", "gif": "image/gif",
        "bmp": "image/bmp", "tif": "image/tiff", "tiff": "image/tiff", "txt": "text/plain", "htm": "text/html",
        "html": "text/html", "csv": "text/csv", "ics": "text/calendar", "vcf": "text/vcard", "zip": "application/zip",
        "doc": "application/msword", "xls": "application/vnd.ms-excel", "ppt": "application/vnd.ms-powerpoint",
        "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        "eml": "message/rfc822", "msg": "application/vnd.ms-outlook", "rtf": "application/rtf",
        "mp3": "audio/mpeg", "mp4": "video/mp4", "mov": "video/quicktime", "heic": "image/heic", "xml": "application/xml",
        "json": "application/json",
    }.get(ext, "application/octet-stream")


def build_message(d):
    """Build email bytes from a dict:
    subject, from (formatted), to/cc/bcc (lists of formatted), date (datetime), message_id, in_reply_to,
    references, headers (dict of raw header values that win), text, html, attachments [
    {name, type, data, content_id, inline, message (nested dict, for attached emails)}], folder, msg_class.
    """
    h = dict(d.get("headers") or {})
    text, html_body = d.get("text") or "", d.get("html") or ""
    if html_body and text:
        body = MIMEMultipart("alternative")
        body.attach(MIMEText(text, "plain", "utf-8"))
        body.attach(MIMEText(html_body, "html", "utf-8"))
    elif html_body:
        body = MIMEText(html_body, "html", "utf-8")
    else:
        body = MIMEText(text, "plain", "utf-8")
    atts = d.get("attachments") or []
    if d.get("mime_body"):
        from email import message_from_bytes
        from email.policy import compat32
        msg = message_from_bytes(d["mime_body"].lstrip(b"\r\n"), policy=compat32)
        for k in ("From", "Sender", "Reply-To", "To", "Cc", "Bcc", "Subject", "Date", "Message-ID", "In-Reply-To",
                  "References", "List-Id"):
            del msg[k]
    elif atts:
        msg = MIMEMultipart("mixed")
        msg.attach(body)
        for a in atts:
            msg.attach(_attachment_part(a))
    else:
        msg = body

    def put(name, value):
        if value:
            msg[name] = value

    put("From", h.get("From") or d.get("from") or "")
    put("Sender", h.get("Sender") or "")
    put("Reply-To", h.get("Reply-To") or "")
    put("To", h.get("To") or ", ".join(x for x in d.get("to") or [] if x))
    put("Cc", h.get("Cc") or ", ".join(x for x in d.get("cc") or [] if x))
    if d.get("bcc"):
        put("Bcc", ", ".join(x for x in d["bcc"] if x))
    put("Subject", h.get("Subject") or _hdr(d.get("subject") or ""))
    date = d.get("date")
    put("Date", h.get("Date") or (format_datetime(date) if date else ""))
    put("Message-ID", h.get("Message-ID") or _hdr(d.get("message_id") or ""))
    put("In-Reply-To", h.get("In-Reply-To") or _hdr(d.get("in_reply_to") or ""))
    put("References", h.get("References") or _hdr(d.get("references") or ""))
    put("List-Id", h.get("List-Id") or "")
    if d.get("folder"):
        put("X-Gmail-Labels", _hdr('"%s"' % d["folder"].replace('"', "'")))
    if d.get("msg_class") and not d["msg_class"].upper().startswith(("IPM.NOTE", "IPM.MICROSOFT MAIL.NOTE")) \
            and d["msg_class"].upper() != "IPM":
        put("X-Outlook-Item-Type", _hdr(d["msg_class"]))
    if d.get("date_note"):
        put("X-Date-Source", d["date_note"])
    return msg.as_bytes()


def _attachment_part(a):
    from email import message_from_bytes
    from email.policy import compat32
    name = a.get("name") or "attachment.bin"
    if a.get("message") is not None:
        sub = message_from_bytes(build_message(a["message"]), policy=compat32)
        part = MIMEMessage(sub)
        part.add_header("Content-Disposition", "attachment", filename=("utf-8", "", name) if not name.isascii() else name)
        return part
    ctype = (a.get("type") or "").strip().lower() or _guess_type(name)
    if "/" not in ctype or ctype.startswith("multipart/") or ctype == "message/rfc822":
        ctype = _guess_type(name) if ctype != "message/rfc822" else "message/rfc822"
    if ctype == "message/rfc822":
        ctype = "application/octet-stream" if not name.lower().endswith(".eml") else "message/rfc822"
    maintype, subtype = ctype.split("/", 1)
    if maintype in ("message",):
        maintype, subtype = "application", "octet-stream"
    part = MIMEBase(maintype, subtype)
    part.set_payload(a.get("data") or b"")
    encoders.encode_base64(part)
    disp = "inline" if a.get("inline") else "attachment"
    if name.isascii():
        part.add_header("Content-Disposition", disp, filename=name)
        part.set_param("name", name)
    else:
        part.add_header("Content-Disposition", disp, filename=("utf-8", "", name))
        part.set_param("name", ("utf-8", "", name))
    if a.get("content_id"):
        part["Content-ID"] = "<%s>" % a["content_id"].strip("<>")
    return part


def bodies_from_props(props, codec):
    """(text, html) from MAPI body properties, preferring HTML, then RTF, then plain text."""
    text = props.str(PR_BODY)
    html_b = props.bin(PR_HTML) if props.p.get(PR_HTML, (0,))[0] == PT_BINARY else b""
    html_s = props.str(PR_HTML) if props.p.get(PR_HTML, (0,))[0] in (PT_UNICODE, PT_STRING8) else ""
    html_body = ""
    if html_b:
        m = re.search(rb"charset=[\"']?([\w-]+)", html_b[:4096], re.I)
        cs = m.group(1).decode("ascii", "ignore") if m else codec
        try:
            html_body = html_b.decode(cs)
        except (LookupError, UnicodeDecodeError):
            html_body = decode_string8(html_b, codec)
    elif html_s:
        html_body = html_s
    if not html_body:
        rtf = props.bin(PR_RTF_COMPRESSED)
        if rtf:
            try:
                mode, s = rtf_to_body(decompress_rtf(rtf))
            except Exception:
                mode, s = "text", ""
            if mode == "html" and s.strip():
                html_body = s
            elif not text.strip() and s.strip():
                text = s
    return text, html_body


def addresses_from_props(props, recips):
    """Sender and recipient lists (formatted) from message props and recipient props."""
    sender_email = (props.str(PR_SENDER_SMTP) or props.str(PR_SENT_REPRESENTING_SMTP)
                    or props.str(PR_SENDER_EMAIL) or props.str(PR_SENT_REPRESENTING_EMAIL))
    sender_name = props.str(PR_SENDER_NAME) or props.str(PR_SENT_REPRESENTING_NAME)
    frm = _addr(sender_name, sender_email)
    to, cc, bcc = [], [], []
    for r in recips:
        email = r.str(PR_SMTP_ADDRESS) or r.str(PR_EMAIL_ADDRESS)
        a = _addr(r.str(PR_DISPLAY_NAME), email)
        if not a:
            continue
        kind = r.int(PR_RECIPIENT_TYPE, 1) & 0x0F
        (cc if kind == 2 else bcc if kind == 3 else to).append(a)
    if not recips:  # only the display strings are known
        for field, lst in ((PR_DISPLAY_TO, to), (PR_DISPLAY_CC, cc), (PR_DISPLAY_BCC, bcc)):
            for n in props.str(field).split(";"):
                if n.strip():
                    lst.append(_name_only(n.strip()))
    return frm, to, cc, bcc


_CONTACT_FIELDS = ((0x3A16, "Company"), (0x3A17, "Job title"), (0x3A18, "Department"), (0x3A08, "Business phone"),
                   (0x3A1C, "Mobile phone"), (0x3A09, "Home phone"), (0x3A24, "Business fax"), (0x3A29, "Business address"),
                   (0x3A59, "Home address street"), (0x3A27, "City"), (0x3A28, "State"), (0x3A26, "Country"),
                   (0x3A51, "Web page"), (0x3A42, "Birthday"))


def item_summary(props, msg_class):
    """Readable lines for calendar items and contacts, whose details aren't in a message body."""
    cls = (msg_class or "").upper()
    lines = []
    if cls.startswith(("IPM.APPOINTMENT", "IPM.SCHEDULE.MEETING")):
        start, end = props.time(0x0060), props.time(0x0061)
        if start:
            lines.append("When: %s%s UTC" % (start.strftime("%Y-%m-%d %H:%M"),
                                             (" to " + end.strftime("%Y-%m-%d %H:%M")) if end else ""))
    elif cls.startswith("IPM.CONTACT") or cls.startswith("IPM.DISTLIST"):
        name = props.str(PR_DISPLAY_NAME) or props.str(PR_SUBJECT)
        if name:
            lines.append("Name: " + name)
        for pid, label in _CONTACT_FIELDS:
            v = props.time(pid) if pid == 0x3A42 else props.str(pid)
            if v:
                lines.append("%s: %s" % (label, v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else v))
    elif cls.startswith("IPM.TASK"):
        due = props.time(0x0063)
        if due:
            lines.append("Due: " + due.strftime("%Y-%m-%d"))
    return "\n".join(lines)


def message_dict(props, recips, attachments, codec, folder=""):
    """Common MAPI message -> build_message() dict, used by .msg, TNEF and .pst readers."""
    headers = parse_transport_headers(props.str(PR_TRANSPORT_HEADERS))
    text, html_body = bodies_from_props(props, codec)
    frm, to, cc, bcc = addresses_from_props(props, recips)
    date = props.time(PR_CLIENT_SUBMIT_TIME) or props.time(PR_DELIVERY_TIME)
    note = ""
    if not date:
        date = props.time(PR_CREATION_TIME)
        note = "created time (never sent)" if date else ""
    msg_class = props.str(PR_MESSAGE_CLASS)
    if not (text.strip() or html_body.strip()):
        text = item_summary(props, msg_class)
    elif msg_class.upper().startswith(("IPM.APPOINTMENT", "IPM.SCHEDULE.MEETING")):
        extra = item_summary(props, msg_class)
        if extra:
            text = extra + "\n\n" + text if text else text
    return {
        "headers": headers, "subject": props.str(PR_SUBJECT), "from": frm, "to": to, "cc": cc, "bcc": bcc,
        "date": date, "message_id": props.str(PR_INTERNET_MESSAGE_ID), "in_reply_to": props.str(PR_IN_REPLY_TO),
        "references": props.str(PR_REFERENCES), "text": text, "html": html_body, "attachments": attachments,
        "folder": folder, "msg_class": msg_class, "date_note": note,
    }


def attachment_from_props(a, data=None, message=None):
    name = (a.str(PR_ATTACH_LONG_FILENAME) or a.str(PR_ATTACH_FILENAME) or a.str(PR_DISPLAY_NAME)).strip()
    name = name.replace("\0", "")
    if message is not None and not name:
        name = "attached-message.eml"
    elif message is not None and not name.lower().endswith((".eml", ".msg")):
        name = name + ".eml"
    elif message is not None and name.lower().endswith(".msg"):
        name = name[:-4] + ".eml"
    cid = a.str(PR_ATTACH_CONTENT_ID).strip().strip("<>")
    # Inline only when Outlook marks it so (hidden, or ATT_MHTML_REF); a content ID alone isn't enough,
    # or real photos that happen to carry one would be dropped as "inline images".
    hidden = bool(a.int(PR_ATTACHMENT_HIDDEN, 0))
    flags = a.int(PR_ATTACH_FLAGS, 0) or 0
    return {"name": name or "attachment.bin", "type": a.str(PR_ATTACH_MIME_TAG), "data": data,
            "content_id": cid, "inline": bool(cid) and (hidden or bool(flags & 4)), "message": message}


# ============================================================================ .msg


def _msg_props(ole, idx, header_size, codec_hint=None):
    kids = ole.children(idx)
    props = {}
    if "__properties_version1.0" in kids:
        data = ole.read(kids["__properties_version1.0"])
        for off in range(header_size, len(data) - 15, 16):
            t, pid = struct.unpack_from("<HH", data, off)
            if t & 0x1000:
                continue
            if t in (PT_SHORT, PT_LONG, PT_FLOAT, PT_DOUBLE, PT_CURRENCY, PT_APPTIME, PT_ERROR, PT_BOOLEAN, PT_I8,
                     PT_SYSTIME):
                props[pid] = (t, fixed_value(t, data[off + 8:off + 16]))
    for name, i in kids.items():
        if not name.startswith("__substg1.0_") or len(name) < 20:
            continue
        try:
            pid, t = int(name[12:16], 16), int(name[16:20], 16)
        except ValueError:
            continue
        if t & 0x1000:
            continue
        if ole.entries[i]["type"] == 2:
            if t in (PT_UNICODE, PT_STRING8, PT_BINARY):
                # unicode wins over string8 for the same id
                if pid in props and props[pid][0] == PT_UNICODE and t == PT_STRING8:
                    continue
                props[pid] = (t, ole.read(i))
        elif t == PT_OBJECT:
            props[pid] = (t, ("storage", i))
    p = Props(props)
    cp = p.int(PR_INTERNET_CPID) or p.int(PR_MESSAGE_CODEPAGE) or codec_hint
    p.codec = codec_for_cpid(cp) if isinstance(cp, int) else (cp or "cp1252")
    return p


def _msg_object(ole, idx, header_size, codec_hint=None, depth=0):
    props = _msg_props(ole, idx, header_size, codec_hint)
    kids = ole.children(idx)
    recips, atts = [], []
    for name in sorted(kids):
        i = kids[name]
        if name.startswith("__recip_version1.0_#"):
            recips.append(_msg_props(ole, i, 8, props.codec))
        elif name.startswith("__attach_version1.0_#"):
            a = _msg_props(ole, i, 8, props.codec)
            method = a.int(PR_ATTACH_METHOD, 1)
            obj = a.raw(PR_ATTACH_DATA)
            if isinstance(obj, tuple) and obj and obj[0] == "storage":
                if depth < 8 and (method == ATTACH_EMBEDDED_MSG or "__properties_version1.0" in ole.children(obj[1])):
                    try:
                        sub = _msg_object(ole, obj[1], 24, props.codec, depth + 1)
                        atts.append(attachment_from_props(a, message=sub))
                        continue
                    except Exception:
                        pass
                atts.append(attachment_from_props(a, data=b""))  # OLE object we can't show
                continue
            atts.append(attachment_from_props(a, data=a.bin(PR_ATTACH_DATA)))
    d = message_dict(props, recips, atts, props.codec)
    unwrap_smime(d)
    return d


def unwrap_smime(d):
    """Signed Outlook items keep the real email inside smime.p7m. Put it back in place."""
    cls = (d.get("msg_class") or "").upper()
    atts = d.get("attachments") or []
    if not cls.startswith("IPM.NOTE.SMIME") or len(atts) != 1 or not atts[0].get("data"):
        return
    data = atts[0]["data"]
    head = data[:2048].lstrip()
    if head[:8].lower() in (b"content-", b"mime-ver") or b"\ncontent-type:" in head.lower():
        d["mime_body"], d["attachments"] = data, []
        return
    inner, kind = smime_content(data)
    if inner:
        d["mime_body"], d["attachments"] = inner, []
    elif kind == "encrypted":
        d["text"] = ("[This email is encrypted (S/MIME). Only Outlook with the recipient's certificate can open it. "
                     "The encrypted file is kept as smime.p7m.]\n\n" + (d.get("text") or "")).strip()


def msg_to_eml(data):
    """Outlook .msg bytes -> RFC 822 email bytes."""
    ole = OleFile(data)
    kids = ole.children(0)
    if "__properties_version1.0" not in kids and not any(k.startswith("__substg1.0_") for k in kids):
        raise FormatError("this OLE file is not an Outlook message (it may be a Word or Excel file)")
    return build_message(_msg_object(ole, 0, 32))


# ============================================================================ TNEF / winmail.dat

ATT_FROM = 0x8000
ATT_SUBJECT = 0x8004
ATT_DATE_SENT = 0x8005
ATT_DATE_RECD = 0x8006
ATT_MESSAGE_ID = 0x8009
ATT_BODY = 0x800C
ATT_MSG_PROPS = 0x9003
ATT_ATTACH_RENDDATA = 0x9002
ATT_ATTACH_DATA = 0x800F
ATT_ATTACH_TITLE = 0x8010
ATT_ATTACHMENT = 0x9005
ATT_OEM_CODEPAGE = 0x9007
ATT_MESSAGE_CLASS = 0x8008


def _tnef_date(b):
    if len(b) < 12:
        return None
    y, mo, d, h, mi, s = struct.unpack_from("<6H", b)
    try:
        return _dt.datetime(y, mo, d, h, mi, s, tzinfo=_dt.timezone.utc)
    except ValueError:
        return None


_FIXED_SIZES = {PT_SHORT: 4, PT_LONG: 4, PT_FLOAT: 4, PT_ERROR: 4, PT_BOOLEAN: 4, PT_DOUBLE: 8, PT_CURRENCY: 8,
                PT_APPTIME: 8, PT_I8: 8, PT_SYSTIME: 8, PT_CLSID: 16}


def parse_mapi_props(b, codec="cp1252"):
    """TNEF attMAPIProps / attAttachment block -> Props."""
    props = {}
    if len(b) < 4:
        return Props(props, codec)
    count = struct.unpack_from("<I", b)[0]
    off = 4
    n = len(b)
    for _ in range(min(count, 100000)):
        if off + 4 > n:
            break
        t, pid = struct.unpack_from("<HH", b, off)
        off += 4
        if pid >= 0x8000:  # named property: GUID, kind, id or name
            if off + 20 > n:
                break
            kind = struct.unpack_from("<I", b, off + 16)[0]
            off += 20
            if kind == 0:
                off += 4
            else:
                ln = struct.unpack_from("<I", b, off)[0]
                off += 4 + ((ln + 3) & ~3)
        multi = bool(t & 0x1000)
        base = t & ~0x1000
        vals = []
        if multi:
            if off + 4 > n:
                break
            nvals = struct.unpack_from("<I", b, off)[0]
            off += 4
        else:
            nvals = 1
        if base in _FIXED_SIZES:
            size = _FIXED_SIZES[base]
            for _ in range(min(nvals, 100000)):
                chunk = b[off:off + size]
                off += size
                if base == PT_SHORT:
                    vals.append(struct.unpack_from("<h", chunk)[0] if len(chunk) >= 2 else 0)
                elif base == PT_CLSID:
                    vals.append(chunk)
                else:
                    vals.append(fixed_value(base, chunk + b"\0" * (8 - len(chunk))) if len(chunk) >= 4 else None)
        elif base in (PT_STRING8, PT_UNICODE, PT_BINARY, PT_OBJECT):
            if not multi:
                if off + 4 > n:
                    break
                nvals = struct.unpack_from("<I", b, off)[0]
                off += 4
            for _ in range(min(nvals, 100000)):
                if off + 4 > n:
                    break
                ln = struct.unpack_from("<I", b, off)[0]
                off += 4
                vals.append(b[off:off + ln])
                off += (ln + 3) & ~3
        else:
            break  # unknown type: the rest can't be found reliably
        if not multi and vals and pid < 0x8000:
            props[pid] = (base, vals[0])
    return Props(props, codec)


def parse_tnef(data, depth=0):
    """TNEF bytes -> build_message() dict (body, subject, attachments)."""
    if len(data) < 6 or data[:4] != TNEF_MAGIC:
        raise FormatError("not a TNEF (winmail.dat) file")
    off, n = 6, len(data)
    codec = "cp1252"
    msg_props = Props({}, codec)
    subject = body = msg_id = msg_class = ""
    date = None
    atts = []
    cur = None
    tnef_from = ""
    while off + 9 <= n:
        level = data[off]
        attr = struct.unpack_from("<I", data, off + 1)[0]
        ln = struct.unpack_from("<I", data, off + 5)[0]
        val = data[off + 9:off + 9 + ln]
        off += 9 + ln + 2
        aid = attr & 0xFFFF
        if level not in (1, 2):
            break
        if aid == ATT_OEM_CODEPAGE and len(val) >= 4:
            codec = codec_for_cpid(struct.unpack_from("<I", val)[0])
        elif level == 1:
            if aid == ATT_SUBJECT:
                subject = decode_string8(val, codec)
            elif aid == ATT_BODY:
                body = decode_string8(val, codec)
            elif aid == ATT_DATE_SENT:
                date = _tnef_date(val) or date
            elif aid == ATT_DATE_RECD and not date:
                date = _tnef_date(val)
            elif aid == ATT_MESSAGE_ID:
                msg_id = decode_string8(val, codec)
            elif aid == ATT_FROM and len(val) >= 8:
                _id, _cbgrb, cch, cb = struct.unpack_from("<HHHH", val)
                nm = decode_string8(val[8:8 + cch], codec)
                ad = decode_string8(val[8 + cch:8 + cch + cb], codec)
                ad = ad.split(":", 1)[1] if ad.upper().startswith("SMTP:") else ad
                tnef_from = _addr(nm, ad)
            elif aid == ATT_MESSAGE_CLASS:
                msg_class = decode_string8(val, codec)
            elif aid == ATT_MSG_PROPS:
                msg_props = parse_mapi_props(val, codec)
        else:
            if aid == ATT_ATTACH_RENDDATA:
                cur = {"title": "", "data": None, "props": None}
                atts.append(cur)
            elif cur is None:
                cur = {"title": "", "data": None, "props": None}
                atts.append(cur)
            if aid == ATT_ATTACH_TITLE:
                cur["title"] = decode_string8(val, codec)
            elif aid == ATT_ATTACH_DATA:
                cur["data"] = val
            elif aid == ATT_ATTACHMENT:
                cur["props"] = parse_mapi_props(val, codec)
    out_atts = []
    for a in atts:
        p = a["props"] or Props({}, codec)
        data_b = a["data"]
        message = None
        obj = p.raw(PR_ATTACH_DATA)
        if p.p.get(PR_ATTACH_DATA, (0,))[0] == PT_OBJECT and isinstance(obj, (bytes, bytearray)):
            inner = bytes(obj[16:])  # skip the interface GUID
            if inner[:4] == TNEF_MAGIC and depth < 5:
                try:
                    message = parse_tnef(inner, depth + 1)
                except FormatError:
                    message = None
            if message is None and data_b is None:
                data_b = inner
        if data_b is None and message is None:
            data_b = p.bin(PR_ATTACH_DATA)
        att = attachment_from_props(p, data=data_b, message=message)
        if att["name"] in ("attachment.bin", "") and a["title"]:
            att["name"] = a["title"]
        if not data_b and message is None and not p.p and not a["title"]:
            continue
        out_atts.append(att)
    d = message_dict(msg_props, [], out_atts, msg_props.codec or codec)
    if not d["subject"]:
        d["subject"] = subject
    if not d["text"] and not d["html"]:
        d["text"] = body
    if not d["date"]:
        d["date"] = date
    if not d["message_id"]:
        d["message_id"] = msg_id
    if not d["msg_class"]:
        d["msg_class"] = msg_class
    if not d["from"]:
        d["from"] = tnef_from
    unwrap_smime(d)
    return d


def tnef_to_eml(data):
    return build_message(parse_tnef(data))


def tnef_attachments(data):
    """For a winmail.dat inside an email: (text, html, [attachment dicts]) it holds."""
    d = parse_tnef(data)
    return d.get("text") or "", d.get("html") or "", d["attachments"]


# ============================================================================ .olm (Outlook for Mac)

_OLM_MSG = re.compile(r"(^|/)message_\d+\.xml$", re.I)


def olm_message_names(zf):
    return [n for n in zf.namelist() if _OLM_MSG.search(n) and "com.microsoft.__messages" in n.lower()]


def _olm_folder(name):
    i = name.lower().find("com.microsoft.__messages/")
    if i < 0:
        return ""
    rest = name[i + len("com.microsoft.__Messages/"):]
    return rest.rsplit("/", 1)[0] if "/" in rest else ""


def _olm_time(s):
    s = (s or "").strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M:%S.%f"):
        try:
            return _dt.datetime.strptime(s.rstrip("Z"), fmt).replace(tzinfo=_dt.timezone.utc)
        except ValueError:
            continue
    return None


def _olm_addrs(el):
    out = []
    if el is None:
        return out
    for a in el.iter("emailAddress"):
        out.append(_addr(a.get("OPFContactEmailAddressName") or "", a.get("OPFContactEmailAddressAddress") or ""))
    return [x for x in out if x]


def olm_message(zf, name):
    """One Outlook for Mac message XML (inside the .olm zip) -> RFC 822 bytes."""
    raw = zf.read(name)
    try:
        root = ET.fromstring(raw)
    except ET.ParseError as e:
        raise FormatError("damaged message XML (%s)" % e)
    em = root.find("email") if root.tag != "email" else root
    if em is None:
        em = root[0] if len(root) else root

    def txt(tag):
        e = em.find(tag)
        return (e.text or "") if e is not None else ""

    frm = _olm_addrs(em.find("OPFMessageCopySenderAddress")) or _olm_addrs(em.find("OPFMessageCopyFromAddresses"))
    atts = []
    lst = em.find("OPFMessageCopyAttachmentList")
    missing = 0
    if lst is not None:
        for a in lst.iter("messageAttachment"):
            path = a.get("OPFAttachmentURL") or ""
            data = b""
            if path:
                try:
                    data = zf.read(path)
                except KeyError:
                    missing += 1
            cid = (a.get("OPFAttachmentContentID") or "").strip("<>")
            atts.append({"name": a.get("OPFAttachmentName") or (path.rsplit("/", 1)[-1] if path else "attachment.bin"),
                         "type": a.get("OPFAttachmentContentType") or "", "data": data, "content_id": cid,
                         "inline": bool(cid)})
    meeting = txt("OPFMessageCopyMeetingData").strip()
    if meeting and meeting.lower().endswith(".ics"):
        try:
            atts.append({"name": "invite.ics", "type": "text/calendar", "data": zf.read(meeting)})
        except KeyError:
            missing += 1
    folder = _olm_folder(name)
    d = {
        "subject": txt("OPFMessageCopySubject"), "from": frm[0] if frm else "",
        "to": _olm_addrs(em.find("OPFMessageCopyToAddresses")), "cc": _olm_addrs(em.find("OPFMessageCopyCCAddresses")),
        "bcc": _olm_addrs(em.find("OPFMessageCopyBCCAddresses")),
        "date": _olm_time(txt("OPFMessageCopySentTime")) or _olm_time(txt("OPFMessageCopyReceivedTime")),
        "message_id": txt("OPFMessageCopyMessageID").strip(), "in_reply_to": txt("OPFMessageCopyInReplyTo").strip(),
        "references": txt("OPFMessageCopyReferences").strip(), "text": txt("OPFMessageCopyBody"),
        "html": txt("OPFMessageCopyHTMLBody"), "attachments": atts, "folder": folder,
    }
    if d["message_id"] and not d["message_id"].startswith("<"):
        d["message_id"] = "<%s>" % d["message_id"]
    return build_message(d), missing


def is_olm_zip(zf):
    return bool(olm_message_names(zf))


# ============================================================================ S/MIME (signed email kept as PKCS#7)

OID_SIGNED = bytes.fromhex("2a864886f70d010702")
OID_ENVELOPED = bytes.fromhex("2a864886f70d010703")


def _der(b, off):
    """Read one BER/DER item at off -> (tag, constructed, start, end, next). Indefinite lengths are supported."""
    tag = b[off]
    constructed = bool(tag & 0x20)
    off += 1
    if tag & 0x1F == 0x1F:
        while b[off] & 0x80:
            off += 1
        off += 1
    ln = b[off]
    off += 1
    if ln == 0x80:  # indefinite: children until 00 00
        start = off
        while b[off:off + 2] != b"\0\0":
            off = _der(b, off)[4]
        return tag, constructed, start, off, off + 2
    if ln & 0x80:
        k = ln & 0x7F
        ln = int.from_bytes(b[off:off + k], "big")
        off += k
    return tag, constructed, off, off + ln, off + ln


def _children(b, start, end):
    out = []
    while start < end and start < len(b):
        item = _der(b, start)
        out.append(item)
        start = item[4]
    return out


def _octets(b, item):
    tag, cons, s, e, _ = item
    if not cons:
        return b[s:e]
    return b"".join(_octets(b, c) for c in _children(b, s, e))


def smime_content(data):
    """PKCS#7 bytes (DER or base64) -> (inner MIME bytes, "signed") or (None, "encrypted"/"unknown")."""
    import base64
    raw = data
    if raw[:1] != b"\x30":
        try:
            raw = base64.b64decode(re.sub(rb"[^A-Za-z0-9+/=]", b"", data))
        except Exception:
            return None, "unknown"
    try:
        top = _der(raw, 0)
        oid, explicit = _children(raw, top[2], top[3])[:2]
        oid_b = raw[oid[2]:oid[3]]
        if oid_b == OID_ENVELOPED:
            return None, "encrypted"
        if oid_b != OID_SIGNED:
            return None, "unknown"
        signed = _children(raw, explicit[2], explicit[3])[0]
        parts = _children(raw, signed[2], signed[3])
        encap = parts[2]
        ec = _children(raw, encap[2], encap[3])
        if len(ec) < 2:
            return None, "unknown"  # detached signature: content isn't inside
        content = _children(raw, ec[1][2], ec[1][3])[0]
        return _octets(raw, content), "signed"
    except (IndexError, ValueError):
        return None, "unknown"
