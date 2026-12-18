"""Tests for the Outlook readers: .msg, winmail.dat, .olm, .pst, RTF bodies and S/MIME.

Every test file is written here by tests/outlook_writers.py, so the bytes are fully known.
Run: python3 -m pytest -q tests   (or python3 -m unittest discover -s tests)
"""
import csv
import datetime as dt
import email
import json
import os
import struct
import subprocess
import sys
import tempfile
import unittest
import zipfile
import base64
from email.policy import compat32

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(HERE, "..", "skills", "msg-file-viewer", "scripts")
sys.path.insert(0, SCRIPTS)
sys.path.insert(0, HERE)
import mailkit as mk  # noqa: E402
import outlook as ol  # noqa: E402
import outlook_writers as w  # noqa: E402
import pst  # noqa: E402

TMP = tempfile.mkdtemp(prefix="msg-file-viewer-outlook-")
SENT = dt.datetime(2024, 3, 5, 14, 30, 0, tzinfo=dt.timezone.utc)
PDF = b"%PDF-1.4\n1 0 obj<<>>endobj\ntrailer<<>>\n%%EOF\n"
PNG = bytes.fromhex("89504e470d0a1a0a0000000d4948445200000001000000010806000000")


def run(script, *args, ok=True):
    p = subprocess.run([sys.executable, os.path.join(SCRIPTS, script), *args], capture_output=True, text=True,
                       encoding="utf-8", env={**os.environ, "MSG_VIEWER_BROWSER": ""})
    if ok and p.returncode != 0:
        raise AssertionError(f"{script} {args} failed ({p.returncode}):\n{p.stdout}\n{p.stderr}")
    return p


def parse(raw):
    return email.message_from_bytes(raw, policy=compat32)


def path(name):
    return os.path.join(TMP, name)


def build_msg_files():
    # 1. plain email with HTML body, two recipients, a PDF and an inline image
    w_msg = w.write_msg(
        {0x001A: "IPM.Note", 0x0037: "Budget for the lake cabin", 0x0C1A: "Avery Quinn", 0x5D01: "avery@example.com",
         0x0039: ("time", w.filetime(SENT)), 0x1000: "Plain body here.",
         0x1013: b"<html><body><p>Hello <b>Sam</b>, totals attached.</p><img src=\"cid:logo1\"></body></html>",
         0x1035: "<budget-1@example.com>", 0x3FDE: 65001},
        recips=[{0x3001: "Sam Rivera", 0x39FE: "sam@example.org", 0x0C15: 1},
                {0x3001: "Jordan Lee", 0x3003: "jordan@example.net", 0x0C15: 2},
                {0x3001: "Exchange Person", 0x3003: "/O=EXAMPLE/OU=FIRST/CN=RECIPIENTS/CN=PERSON", 0x0C15: 1}],
        atts=[{"props": {0x3707: "cabin budget.pdf", 0x370E: "application/pdf", 0x3705: 1}, "data": PDF},
              {"props": {0x3707: "logo.png", 0x3712: "logo1", 0x370E: "image/png", 0x3705: 1, 0x7FFE: ("bool", 1)},
               "data": PNG}])
    open(path("budget.msg"), "wb").write(w_msg)
    # 2. RTF-only body (HTML wrapped in RTF, LZFu compressed) and an attached email
    rtf = (b"{\\rtf1\\ansi\\ansicpg1252\\fromhtml1 {\\*\\htmltag19 <html>}{\\*\\htmltag2 \\par }"
           b"{\\*\\htmltag50 <body>}\\htmlrtf {\\htmlrtf0 Caf\\'e9 menu for Friday\\htmlrtf }\\htmlrtf0 "
           b"{\\*\\htmltag58 </body>}{\\*\\htmltag27 </html>}}")
    inner = {"props": {0x001A: "IPM.Note", 0x0037: "Original request", 0x0C1A: "Sam Rivera",
                       0x5D01: "sam@example.org", 0x0039: ("time", w.filetime(SENT - dt.timedelta(days=1))),
                       0x1000: "Can you send the menu?"},
             "recips": [{0x3001: "Avery Quinn", 0x39FE: "avery@example.com", 0x0C15: 1}]}
    w_msg2 = w.write_msg(
        {0x001A: "IPM.Note", 0x0037: "RE: Original request", 0x0C1A: "Avery Quinn", 0x5D01: "avery@example.com",
         0x0039: ("time", w.filetime(SENT)), 0x1009: w.compress_rtf_lzfu(rtf), 0x3FDE: 1252},
        recips=[{0x3001: "Sam Rivera", 0x39FE: "sam@example.org", 0x0C15: 1}],
        atts=[{"props": {0x3707: "Original request.msg", 0x3705: 5}, "message": inner}])
    open(path("reply-with-attached-email.msg"), "wb").write(w_msg2)
    # 3. a draft (never sent: only a created time), plain-text RTF (stored, not compressed), sender with X.500 only
    w_msg3 = w.write_msg(
        {0x001A: "IPM.Note", 0x0037: "Draft notes", 0x0C1A: "Avery Quinn",
         0x0C1F: "/O=EXAMPLE/OU=FIRST/CN=RECIPIENTS/CN=AVERY", 0x3007: ("time", w.filetime(SENT)),
         0x1009: w.compress_rtf_stored(b"{\\rtf1\\ansi {\\fonttbl{\\f0 Arial;}}Line one\\par Line \\u8364?two\\par}")})
    open(path("draft.msg"), "wb").write(w_msg3)
    # 4. saved transport headers win over MAPI fields
    hdrs = ("Received: from mx.example.com\r\nFrom: \"Avery Q.\" <avery@example.com>\r\nTo: sam@example.org\r\n"
            "Subject: =?utf-8?q?Caf=C3=A9_plans?=\r\nDate: Tue, 05 Mar 2024 09:30:00 -0500\r\n"
            "Message-ID: <hdr-1@example.com>\r\nIn-Reply-To: <budget-1@example.com>\r\n\r\n")
    w_msg4 = w.write_msg({0x001A: "IPM.Note", 0x0037: "Cafe plans", 0x007D: hdrs, 0x1000: "See you there."})
    open(path("with-headers.msg"), "wb").write(w_msg4)
    # 5. a contact card
    w_msg5 = w.write_msg({0x001A: "IPM.Contact", 0x0037: "Jordan Lee", 0x3001: "Jordan Lee", 0x3A16: "Example Co",
                          0x3A1C: "555-0100"})
    open(path("contact.msg"), "wb").write(w_msg5)
    # 6. not an Outlook message: an OLE file without MAPI streams (like an old .doc)
    open(path("word.msg"), "wb").write(w.write_ole({"WordDocument": b"x" * 100}))


def build_tnef_files():
    tnef = w.write_tnef(subject="Scanned forms", body="Forms attached.", date=SENT,
                        atts=[("forms.pdf", PDF, {0x3707: "Signed forms 2024.pdf", 0x370E: "application/pdf"}),
                              ("..\\..\\escape.txt", b"hello", None)])
    open(path("winmail.dat"), "wb").write(tnef)
    # an email whose only attachment is winmail.dat
    m = ("From: Sam Rivera <sam@example.org>\r\nTo: avery@example.com\r\nSubject: Forms\r\n"
         "Date: Tue, 05 Mar 2024 10:00:00 +0000\r\nMessage-ID: <forms-1@example.org>\r\nMIME-Version: 1.0\r\n"
         "Content-Type: multipart/mixed; boundary=\"b1\"\r\n\r\n--b1\r\nContent-Type: text/plain\r\n\r\n\r\n--b1\r\n"
         "Content-Type: application/ms-tnef; name=\"winmail.dat\"\r\nContent-Disposition: attachment; filename=\"winmail.dat\"\r\n"
         "Content-Transfer-Encoding: base64\r\n\r\n")
    import base64
    m += base64.encodebytes(tnef).decode().replace("\n", "\r\n") + "\r\n--b1--\r\n"
    open(path("carried-winmail.eml"), "w", newline="").write(m)


def build_olm():
    base = "Accounts/avery@example.com/com.microsoft.__Messages/"
    msgs = {
        base + "Inbox/message_00000.xml": w.olm_message_xml(
            "Trip photos", ("Sam Rivera", "sam@example.org"), [("Avery Quinn", "avery@example.com")],
            "2024-03-05T14:30:00", html="<p>Photos from the <b>trip</b>.</p>",
            atts=[{"name": "lake.png", "type": "image/png", "url": "com.microsoft.__Attachments/lake.png"},
                  {"name": "missing.pdf", "type": "application/pdf", "url": "com.microsoft.__Attachments/nope.pdf"}],
            msg_id="trip-1@example.org"),
        base + "Sent Items/message_00001.xml": w.olm_message_xml(
            "Re: Trip photos", ("Avery Quinn", "avery@example.com"), [("Sam Rivera", "sam@example.org")],
            "2024-03-06T08:00:00", body="Thanks!"),
        base + "Deleted Items/message_00002.xml": "<emails><email><OPFMessageCopySubject>broken",
    }
    w.write_olm(path("Archive.olm"), msgs, {"com.microsoft.__Attachments/lake.png": PNG * 30})


def build_pst():
    TOP, INBOX, DELETED = 0x8022, 0x8042, 0x8062
    folders = [(TOP, 0x122, "Top of Personal Folders"), (INBOX, TOP, "Inbox"), (DELETED, TOP, "Deleted Items")]

    def s(v):
        return v.encode("utf-16-le")

    msg1 = (0x200004, INBOX, {
        0x001A: (0x001F, s("IPM.Note")), 0x0037: (0x001F, s("Quarterly numbers")),
        0x0C1A: (0x001F, s("Avery Quinn")), 0x5D01: (0x001F, s("avery@example.com")),
        0x0039: (0x0040, struct.pack("<q", w.filetime(SENT))), 0x1000: (0x001F, s("Numbers attached, call me.")),
        0x0E04: (0x001F, s("Sam Rivera")), 0x3FDE: (0x0003, 65001), 0x0E07: (0x0003, 1),
    }, [{0x67F2: 1, 0x0C15: 1, 0x3001: "Sam Rivera", 0x39FE: "sam@example.org"},
        {0x67F2: 2, 0x0C15: 2, 0x3001: "Jordan Lee", 0x39FE: "jordan@example.net"}],
        [(0x8005, {0x3707: (0x001F, s("numbers.pdf")), 0x370E: (0x001F, s("application/pdf")), 0x3705: (0x0003, 1),
                   0x3701: (0x0102, ("nid", 0x3F))}, {0x3F: (PDF * 100, None)}),
         (0x8025, {0x3707: (0x001F, s("note.txt")), 0x3705: (0x0003, 1), 0x3701: (0x0102, b"small file")}, None)])
    inner_props = {0x001A: (0x001F, s("IPM.Note")), 0x0037: (0x001F, s("Forwarded original")),
                   0x0C1A: (0x001F, s("Jordan Lee")), 0x5D01: (0x001F, s("jordan@example.net")),
                   0x1000: (0x001F, s("The original text."))}
    msg2 = (0x200024, DELETED, {
        0x001A: (0x001F, s("IPM.Note")), 0x0037: (0x001F, s("Fw: Forwarded original")),
        0x0C1A: (0x001F, s("Sam Rivera")), 0x5D01: (0x001F, s("sam@example.org")),
        0x0039: (0x0040, struct.pack("<q", w.filetime(SENT + dt.timedelta(days=1)))),
        0x1000: (0x001F, s("See below.")),
    }, None, [(0x8045, {0x3707: (0x001F, s("Forwarded original")), 0x3705: (0x0003, 5),
                        0x3701: (0x000D, struct.pack("<II", 0x60, 0))}, {0x60: ((inner_props, None), None)})])
    appt = (0x200044, INBOX, {0x001A: (0x001F, s("IPM.Appointment")), 0x0037: (0x001F, s("Dentist")),
                              0x0060: (0x0040, struct.pack("<q", w.filetime(SENT))),
                              0x0061: (0x0040, struct.pack("<q", w.filetime(SENT + dt.timedelta(hours=1))))}, None, [])
    junk = (0x200064, INBOX, {0x001A: (0x001F, s("IPM.Microsoft.ScheduleData.FreeBusy")),
                              0x0037: (0x001F, s("free busy"))}, None, [])
    w.write_pst(path("backup.pst"), folders, [msg1, msg2, appt, junk], encrypt=True)
    w.write_pst(path("plain.pst"), folders, [msg1], encrypt=False)
    w.write_pst(path("old-ansi.pst"), folders, [msg1, msg2], encrypt=True, ansi=True)
    w.write_pst(path("cyclic.pst"), folders, [msg1, msg2], encrypt="cyclic")


def setUpModule():
    build_msg_files()
    build_tnef_files()
    build_olm()
    build_pst()


def mails(*names, **kw):
    return list(mk.iter_mails([path(n) for n in names], kw.get("args"), kw.get("stats")))


class Msg(unittest.TestCase):
    def test_fields_recipients_and_attachments(self):
        m = parse(ol.msg_to_eml(open(path("budget.msg"), "rb").read()))
        self.assertEqual(m["Subject"], "Budget for the lake cabin")
        self.assertEqual(m["From"], "Avery Quinn <avery@example.com>")
        self.assertIn("Sam Rivera <sam@example.org>", m["To"])
        self.assertIn('"Exchange Person" <>', m["To"])  # X.500 address dropped, name kept
        self.assertEqual(m["Cc"], "Jordan Lee <jordan@example.net>")
        self.assertEqual(m["Message-ID"], "<budget-1@example.com>")
        mail = mails("budget.msg")[0]
        self.assertEqual(mail.date, SENT)
        self.assertEqual(mail.subject, "Budget for the lake cabin")
        self.assertIn("Plain body here.", mail.text)
        self.assertTrue(mail.had_html)
        names = {a["name"]: a for a in mail.attachments}
        self.assertEqual(names["cabin budget.pdf"]["size"], len(PDF))
        self.assertTrue(names["logo.png"]["inline"])
        self.assertEqual(mk.attachment_bytes(mail, 0), PDF)

    def test_rtf_only_body_and_attached_email(self):
        mail = mails("reply-with-attached-email.msg")[0]
        self.assertIn("Café menu for Friday", mail.text)
        self.assertNotIn("htmltag", mail.text)
        att = mail.attachments[0]
        self.assertEqual(att["name"], "Original request.eml")
        inner = parse(mk.attachment_bytes(mail, 0))
        self.assertEqual(inner["Subject"], "Original request")
        self.assertEqual(inner["From"], "Sam Rivera <sam@example.org>")
        self.assertIn("Can you send the menu?", inner.get_payload(decode=True).decode())

    def test_draft_uses_created_time_and_rtf_text(self):
        mail = mails("draft.msg")[0]
        self.assertEqual(mail.date, SENT)
        self.assertEqual(mail.text, "Line one\nLine €two")
        self.assertEqual(mail.from_, [("Avery Quinn", "")])

    def test_transport_headers_win(self):
        mail = mails("with-headers.msg")[0]
        self.assertEqual(mail.subject, "Café plans")
        self.assertEqual(mail.message_id, "hdr-1@example.com")
        self.assertEqual(mail.in_reply_to, ["budget-1@example.com"])
        self.assertEqual(mail.date.utcoffset(), dt.timedelta(hours=-5))

    def test_conversation_across_msg_files(self):
        ms = mails("budget.msg", "with-headers.msg")
        threads = mk.assign_threads(ms)
        self.assertEqual(len(threads), 1)

    def test_contact_shows_its_details(self):
        stats = {}
        mail = mails("contact.msg", stats=stats)[0]
        self.assertIn("Company: Example Co", mail.text)
        self.assertIn("Mobile phone: 555-0100", mail.text)
        self.assertEqual(stats["item_types"], {"contacts": 1})

    def test_non_outlook_ole_file_is_explained(self):
        stats = {}
        self.assertEqual(mails("word.msg", stats=stats), [])
        self.assertEqual(stats["unreadable"], 1)
        self.assertIn("not an Outlook message", stats["unreadable_items"][0]["reason"])

    def test_damaged_msg_is_skipped_not_fatal(self):
        data = open(path("budget.msg"), "rb").read()
        open(path("cut.msg"), "wb").write(data[:700])
        stats = {}
        got = mails("cut.msg", "draft.msg", stats=stats)
        self.assertEqual(len(got), 1)
        self.assertEqual(stats["unreadable"], 1)


class Rtf(unittest.TestCase):
    def test_lzfu_round_trip_with_back_references(self):
        # real compressed RTF uses back references; this one is hand-made: "{\rtf1 aaaa}" style repeat
        rtf = b"{\\rtf1\\ansi abcabcabcabc\\par}"
        self.assertEqual(ol.decompress_rtf(w.compress_rtf_lzfu(rtf)), rtf)
        # a reference into the prebuffer: offset 0 length 5 = "{\rtf"
        body = bytes([0b00000001]) + struct.pack(">H", (0 << 4) | 3) + b"1}"
        wpos = (207 + 7) & 0xFFF
        body += bytes([0b00000001]) + struct.pack(">H", wpos << 4)
        data = struct.pack("<IIII", len(body) + 12, 7, 0x75465A4C, 0) + body
        self.assertEqual(ol.decompress_rtf(data), b"{\\rtf1}")

    def test_unknown_compression_returns_nothing(self):
        self.assertEqual(ol.decompress_rtf(b"\0" * 8 + b"XXXX" + b"\0" * 8), b"")

    def test_html_unicode_and_skipped_groups(self):
        rtf = (b"{\\rtf1\\ansi\\ansicpg1252\\fromhtml1{\\fonttbl{\\f0 Arial;}}{\\*\\htmltag <p>}"
               b"\\htmlrtf{\\b}\\htmlrtf0 caf\\'e9 \\u8212?ok{\\*\\htmltag </p>}}")
        mode, s = ol.rtf_to_body(rtf)
        self.assertEqual(mode, "html")
        self.assertEqual(s, "<p>café —ok</p>")


class Tnef(unittest.TestCase):
    def test_standalone_winmail_dat(self):
        stats = {}
        mail = mails("winmail.dat", stats=stats)[0]
        self.assertEqual(mail.subject, "Scanned forms")
        self.assertEqual(mail.text, "Forms attached.")
        self.assertEqual(mail.date, SENT)
        self.assertEqual([a["name"] for a in mail.attachments], ["Signed forms 2024.pdf", "..\\..\\escape.txt"])
        self.assertEqual(mk.attachment_bytes(mail, 0), PDF)
        self.assertEqual(stats["kinds"], {"tnef": 1})

    def test_winmail_dat_inside_an_email_is_opened(self):
        stats = {}
        mail = mails("carried-winmail.eml", stats=stats)[0]
        self.assertEqual([a["name"] for a in mail.attachments], ["Signed forms 2024.pdf", "..\\..\\escape.txt"])
        self.assertEqual(mail.text, "Forms attached.")
        self.assertEqual(stats["winmail_dat_opened"], 1)

    def test_attachment_names_are_made_safe_on_disk(self):
        out = path("tnef-out")
        run("export.py", path("winmail.dat"), "-o", out, "--only", "attachments")
        files = []
        for root, _, fs in os.walk(os.path.join(out, "attachments")):
            files += [os.path.join(root, f) for f in fs]
        for f in files:
            self.assertTrue(os.path.realpath(f).startswith(os.path.realpath(out) + os.sep))
        self.assertTrue(any(f.endswith("Signed forms 2024.pdf") for f in files))

    def test_not_tnef(self):
        with self.assertRaises(ol.FormatError):
            ol.parse_tnef(b"hello world")


class Olm(unittest.TestCase):
    def test_messages_folders_and_attachments(self):
        stats = {}
        ms = mails("Archive.olm", stats=stats)
        self.assertEqual(len(ms), 2)
        self.assertEqual(stats["unreadable"], 1)  # the broken XML
        self.assertEqual(stats["missing_attachments"], 1)
        by = {m.subject: m for m in ms}
        trip = by["Trip photos"]
        self.assertEqual(trip.labels, ["Inbox"])
        self.assertEqual(trip.from_, [("Sam Rivera", "sam@example.org")])
        self.assertEqual(trip.date, dt.datetime(2024, 3, 5, 14, 30, tzinfo=dt.timezone.utc))
        self.assertIn("Photos from the trip.", trip.text)
        self.assertEqual(trip.attachments[0]["name"], "lake.png")
        self.assertEqual(trip.attachments[0]["size"], len(PNG * 30))
        self.assertEqual(by["Re: Trip photos"].labels, ["Sent Items"])

    def test_folder_filter(self):
        p = run("search.py", path("Archive.olm"), "--folder", "Sent Items", "--json")
        res = json.loads(p.stdout)
        self.assertEqual([r["subject"] for r in res["results"]], ["Re: Trip photos"])

    def test_zip_that_is_not_olm(self):
        z = path("photos.olm")
        with zipfile.ZipFile(z, "w") as f:
            f.writestr("a.jpg", b"x")
        p = run("info.py", z, ok=False)
        self.assertIn("No emails inside photos.olm", p.stderr)


class Pst(unittest.TestCase):
    def test_messages_folders_recipients_and_attachments(self):
        stats = {}
        ms = mails("backup.pst", stats=stats)
        by = {m.subject: m for m in ms}
        self.assertEqual(set(by), {"Quarterly numbers", "Fw: Forwarded original", "Dentist"})
        self.assertEqual(stats["system_items_skipped"], 1)
        q = by["Quarterly numbers"]
        self.assertEqual(q.labels, ["Inbox"])
        self.assertEqual(q.from_, [("Avery Quinn", "avery@example.com")])
        self.assertEqual(q.to, [("Sam Rivera", "sam@example.org")])
        self.assertEqual(q.cc, [("Jordan Lee", "jordan@example.net")])
        self.assertEqual(q.date, SENT)
        self.assertEqual(q.text, "Numbers attached, call me.")
        names = [a["name"] for a in q.attachments]
        self.assertEqual(names, ["numbers.pdf", "note.txt"])
        self.assertEqual(mk.attachment_bytes(q, 0), PDF * 100)  # stored in a subnode
        self.assertEqual(mk.attachment_bytes(q, 1), b"small file")
        fw = by["Fw: Forwarded original"]
        self.assertEqual(fw.labels, ["Deleted Items"])
        inner = parse(mk.attachment_bytes(fw, 0))
        self.assertEqual(inner["Subject"], "Forwarded original")
        self.assertEqual(inner["From"], "Jordan Lee <jordan@example.net>")
        self.assertIn("When: 2024-03-05 14:30 to 2024-03-05 15:30 UTC", by["Dentist"].text)

    def test_unencrypted_file_reads_the_same(self):
        ms = mails("plain.pst")
        self.assertEqual(ms[0].subject, "Quarterly numbers")
        self.assertEqual(mk.attachment_bytes(ms[0], 0), PDF * 100)

    def test_outlook_97_2002_ansi_file(self):
        store = pst.PstFile(path("old-ansi.pst"))
        self.assertIn("ANSI", store.format_name())
        ms = {m.subject: m for m in mails("old-ansi.pst")}
        q = ms["Quarterly numbers"]
        self.assertEqual(q.from_, [("Avery Quinn", "avery@example.com")])
        self.assertEqual(q.labels, ["Inbox"])
        self.assertEqual(mk.attachment_bytes(q, 0), PDF * 100)
        self.assertEqual(parse(mk.attachment_bytes(ms["Fw: Forwarded original"], 0))["Subject"], "Forwarded original")

    def test_info_reports_folders_and_deleted_items(self):
        p = run("info.py", path("backup.pst"))
        self.assertIn("**Folders:**", p.stdout)
        self.assertIn("Deleted Items (1)", p.stdout)
        self.assertIn('--exclude-folder "Deleted Items"', p.stdout)
        self.assertIn("Skipped 1 Outlook system item", p.stdout)
        self.assertIn(".pst/.ost (Outlook data file)", p.stdout)

    def test_bad_files(self):
        open(path("short.pst"), "wb").write(b"!BDN" + b"\0" * 100)
        p = run("info.py", path("short.pst"), ok=False)
        self.assertIn("too small", p.stderr)
        open(path("fake.pst"), "wb").write(b"hello" * 400)
        p = run("info.py", path("fake.pst"), ok=False)
        self.assertIn("isn't one", p.stderr)
        data = bytearray(open(path("backup.pst"), "rb").read())
        data[513] = 9  # unknown encryption method
        open(path("odd-crypt.pst"), "wb").write(bytes(data))
        p = run("info.py", path("odd-crypt.pst"), ok=False)
        self.assertIn("unknown encryption", p.stdout + p.stderr)

    def test_damaged_block_skips_one_item(self):
        data = bytearray(open(path("backup.pst"), "rb").read())
        store = pst.PstFile(path("backup.pst"))
        nid_msg = 0x200004
        bid = store.nodes[nid_msg][0]
        ib, cb, _ = store.blocks[bid & ~1]
        data[ib:ib + cb] = b"\xff" * cb
        open(path("damaged.pst"), "wb").write(bytes(data))
        stats = {}
        ms = mails("damaged.pst", stats=stats)
        self.assertEqual(stats["unreadable"], 1)
        self.assertEqual(len(ms), 2)


class Smime(unittest.TestCase):
    def test_opaque_signed_email_is_unwrapped(self):
        inner = b"Content-Type: text/plain\r\n\r\nSigned hello\r\n"
        # ContentInfo { signedData, [0] { SignedData { 1, {}, { data, [0] { OCTET STRING } } } } }

        def der(tag, body):
            n = len(body)
            ln = bytes([n]) if n < 128 else bytes([0x82]) + n.to_bytes(2, "big")
            return bytes([tag]) + ln + body
        encap = der(0x30, der(0x06, bytes.fromhex("2a864886f70d010701")) + der(0xA0, der(0x04, inner)))
        sd = der(0x30, der(0x02, b"\x01") + der(0x31, b"") + encap + der(0x31, b""))
        ci = der(0x30, der(0x06, ol.OID_SIGNED) + der(0xA0, sd))
        self.assertEqual(ol.smime_content(ci), (inner, "signed"))
        env = der(0x30, der(0x06, ol.OID_ENVELOPED) + der(0xA0, der(0x30, b"")))
        self.assertEqual(ol.smime_content(env), (None, "encrypted"))
        import base64
        raw = ("From: a@example.com\r\nSubject: signed\r\nMIME-Version: 1.0\r\n"
               "Content-Type: application/pkcs7-mime; smime-type=signed-data; name=smime.p7m\r\n"
               "Content-Transfer-Encoding: base64\r\n\r\n" + base64.b64encode(ci).decode() + "\r\n").encode()
        m = mk.parse_message(1, "x", None, raw, {})
        self.assertEqual(m.text, "Signed hello")
        self.assertEqual(m.subject, "signed")


class EndToEnd(unittest.TestCase):
    def test_export_everything_from_mixed_folder(self):
        src = path("mixed")
        os.makedirs(src, exist_ok=True)
        for n in ("budget.msg", "reply-with-attached-email.msg", "winmail.dat", "Archive.olm", "backup.pst"):
            with open(path(n), "rb") as a, open(os.path.join(src, n), "wb") as b:
                b.write(a.read())
        out = path("mixed-out")
        p = run("export.py", src, "-o", out, "--pdf", "--pdf-engine", "builtin")
        self.assertIn("Emails read", p.stdout)
        with open(os.path.join(out, "messages.csv"), encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        subjects = {r["subject"] for r in rows}
        self.assertTrue({"Budget for the lake cabin", "Scanned forms", "Trip photos", "Quarterly numbers"} <= subjects)
        self.assertEqual({r["source_file"] for r in rows}, {"budget.msg", "reply-with-attached-email.msg", "winmail.dat",
                                                             "Archive.olm", "backup.pst"})
        self.assertTrue(os.path.exists(os.path.join(out, "index.html")))
        self.assertTrue(os.listdir(os.path.join(out, "pdf")))
        html = open(os.path.join(out, "index.html"), encoding="utf-8").read()
        self.assertIn("Folders", html)

    def test_info_names_the_formats(self):
        p = run("info.py", path("budget.msg"), path("winmail.dat"), "--json")
        rep = json.loads(p.stdout)
        self.assertIn(".msg (Outlook message)", rep["archive_type"])
        self.assertIn("winmail.dat (TNEF)", rep["archive_type"])


if __name__ == "__main__":
    unittest.main()


class RealInputFindings(unittest.TestCase):
    """Regression tests for the fresh-agent real-input test (2026-12-18)."""

    def test_folder_filter_matches_any_part_of_the_path_and_subfolders(self):
        self.assertTrue(mk.folder_matches("Personal", "lokay-m/MLOKAY (Non-Privileged)/Personal"))
        self.assertTrue(mk.folder_matches("Inbox", "Inbox/Receipts"))
        self.assertTrue(mk.folder_matches("receipts", "Inbox/Receipts"))
        self.assertTrue(mk.folder_matches("Inbox/Receipts", "Top/Inbox/Receipts"))
        self.assertFalse(mk.folder_matches("Inbox", "Inbox2"))
        self.assertFalse(mk.folder_matches("Box", "Inbox"))

    def test_unknown_folder_says_so(self):
        p = run("search.py", path("backup.pst"), "--folder", "Nope", ok=False)
        self.assertNotEqual(p.returncode, 0)
        self.assertIn("No folder named 'Nope'", p.stdout + p.stderr)
        self.assertIn('"Inbox"', p.stdout + p.stderr)
        p = run("search.py", path("backup.pst"), "--exclude-folder", "Nope")
        self.assertIn("no folder named 'Nope'", p.stderr)
        p = run("info.py", path("backup.pst"), "--exclude-folder", "Nope")
        self.assertIn("No folder named 'Nope'", p.stdout)

    def test_folder_filter_is_case_insensitive(self):
        p = run("search.py", path("backup.pst"), "--exclude-folder", "deleted items", "--json")
        self.assertEqual(json.loads(p.stdout)["matching"], 2)

    def test_raw_utf8_headers_keep_their_accents(self):
        raw = ('From: "M\u00fcller Peter" <peter@example.ch>\r\nTo: "J\u00fcrg" <j@example.ch>\r\n'
               'Subject: Gr\u00fc\u00dfe\r\nDate: Tue, 05 Mar 2024 10:00:00 +0000\r\n\r\nHallo\r\n').encode("utf-8")
        with open(path("raw-utf8.eml"), "wb") as f:
            f.write(raw)
        m = mails("raw-utf8.eml")[0]
        self.assertEqual(m.from_, [("M\u00fcller Peter", "peter@example.ch")])
        self.assertEqual(m.to[0][0], "J\u00fcrg")
        self.assertEqual(m.subject, "Gr\u00fc\u00dfe")
        raw = raw.replace("M\u00fcller".encode("utf-8"), "M\u00fcller".encode("cp1252"))
        with open(path("raw-latin1.eml"), "wb") as f:
            f.write(raw)
        self.assertEqual(mails("raw-latin1.eml")[0].from_[0][0], "M\u00fcller Peter")

    def test_a_single_bad_file_gives_the_reason(self):
        cases = {"picture.msg": PNG + b"\0" * 100, "notes.msg": b"just some text\n" * 5,
                 "cut.msg": open(path("budget.msg"), "rb").read()[:3000], "zeros.msg": b"\0" * 2000}
        want = {"picture.msg": "PNG image", "notes.msg": "plain text", "cut.msg": "cut short", "zeros.msg": "all zeros"}
        for name, data in cases.items():
            with open(path(name), "wb") as f:
                f.write(data)
            p = run("info.py", path(name), ok=False)
            self.assertNotEqual(p.returncode, 0)
            self.assertIn(want[name], p.stdout + p.stderr, name)

    def test_files_inside_attached_emails_are_saved_and_searchable(self):
        inner = ("From: Inner Sender <in@example.com>\r\nSubject: Inner mail\r\nDate: Mon, 04 Mar 2024 09:00:00 +0000\r\n"
                 "MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=\"i\"\r\n\r\n--i\r\nContent-Type: text/plain\r\n\r\n"
                 "Secret inner words\r\n--i\r\nContent-Type: application/pdf; name=\"INNER 1.pdf\"\r\n"
                 "Content-Disposition: attachment; filename=\"INNER 1.pdf\"\r\nContent-Transfer-Encoding: base64\r\n\r\n"
                 + base64.b64encode(PDF).decode() + "\r\n--i--\r\n")
        outer = ("From: Outer <out@example.com>\r\nSubject: Outer mail\r\nDate: Tue, 05 Mar 2024 10:00:00 +0000\r\n"
                 "MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=\"o\"\r\n\r\n--o\r\nContent-Type: text/plain\r\n\r\n"
                 "See attached\r\n--o\r\nContent-Type: message/rfc822\r\nContent-Disposition: attachment; filename=\"Inner mail.eml\"\r\n\r\n"
                 + inner + "\r\n--o--\r\n")
        with open(path("outer.eml"), "w", newline="") as f:
            f.write(outer)
        m = mails("outer.eml")[0]
        names = [a["name"] for a in m.attachments]
        self.assertIn("INNER 1.pdf", names)
        att = m.attachments[names.index("INNER 1.pdf")]
        self.assertEqual(att["in_email"], "Inner mail.eml")
        self.assertEqual(mk.attachment_bytes(m, names.index("INNER 1.pdf")), PDF)
        self.assertIn("Secret inner words", m.text)
        p = run("search.py", path("outer.eml"), "--search", "secret inner", "--json")
        self.assertEqual(json.loads(p.stdout)["matching"], 1)

    def test_non_email_items_are_counted_apart(self):
        p = run("info.py", path("backup.pst"))
        self.assertIn("2 email(s) + 1 other Outlook item(s)", p.stdout)
        p = run("search.py", path("backup.pst"), "--emails-only", "--json")
        self.assertEqual(json.loads(p.stdout)["matching"], 2)

    def test_high_cyclic_encryption(self):
        x = os.urandom(300)
        self.assertEqual(pst._decrypt_cyclic(pst._decrypt_cyclic(x, 0x1234ABCD), 0x1234ABCD), x)
        ms = {m.subject: m for m in mails("cyclic.pst")}
        self.assertEqual(mk.attachment_bytes(ms["Quarterly numbers"], 0), PDF * 100)
        self.assertEqual(ms["Quarterly numbers"].from_, [("Avery Quinn", "avery@example.com")])


class PonytailFindings(unittest.TestCase):
    """Regression tests for the ponytail review and audit (2026-12-18)."""

    def test_attachment_with_unused_content_id_is_a_real_attachment(self):
        photo = b"\xff\xd8\xff\xe0" + b"x" * 50000
        props = {0x001A: "IPM.Note", 0x0037: "Photos", 0x0C1A: "Sam Rivera", 0x5D01: "sam@example.org",
                 0x1000: "Two photos."}
        atts = [{"props": {0x3707: "photo.jpg", 0x370E: "image/jpeg", 0x3712: "photo1@example"}, "data": photo},
                {"props": {0x3707: "logo.png", 0x370E: "image/png", 0x3712: "logo@example",
                           0x7FFE: ("bool", True)}, "data": PNG}]
        with open(path("cid-photo.msg"), "wb") as f:
            f.write(w.write_ole(w.msg_streams(props, (), atts)))
        m = mails("cid-photo.msg")[0]
        by = {a["name"]: a for a in m.attachments}
        self.assertFalse(by["photo.jpg"]["inline"])
        self.assertTrue(by["logo.png"]["inline"])

    def test_index_page_pointing_at_itself_does_not_hang(self):
        data = bytearray(open(path("backup.pst"), "rb").read())
        store = pst.PstFile(path("backup.pst"))
        root = store.nbt
        # make the NBT root an internal page whose single entry points back at itself
        struct.pack_into("<QQQ", data, root, 0, 0, root)
        data[root + 488], data[root + 490], data[root + 491] = 1, 24, 1
        open(path("loop.pst"), "wb").write(bytes(data))
        import time
        t = time.time()
        try:
            pst.PstFile(path("loop.pst"))
        except pst.PstError:
            pass
        self.assertLess(time.time() - t, 5)

    def test_builtin_pdf_wraps_huge_tokens_fast(self):
        import time
        import minipdf
        doc = minipdf.TextPDF()
        token = "a" * 200000
        t = time.time()
        lines = doc._wrap(token, 10, False, 400)
        self.assertLess(time.time() - t, 5)
        self.assertEqual("".join(lines), token)
