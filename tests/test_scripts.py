"""Tests for reading .mbox and .eml input (shared with mbox-viewer). Run: python3 -m pytest -q tests  (or python3 -m unittest discover -s tests)."""
import csv
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(HERE, "..", "skills", "msg-file-viewer", "scripts")
sys.path.insert(0, SCRIPTS)
sys.path.insert(0, HERE)
import make_fixtures  # noqa: E402
import mailkit as mk  # noqa: E402

TMP = tempfile.mkdtemp(prefix="msg-file-viewer-tests-")
FIX = make_fixtures.build(os.path.join(TMP, "fixtures"))
GMAIL = os.path.join(FIX, "gmail-takeout.mbox")


def run(script, *args, ok=True):
    p = subprocess.run([sys.executable, os.path.join(SCRIPTS, script), *args], capture_output=True, text=True,
                       encoding="utf-8", env={**os.environ, "MSG_VIEWER_BROWSER": os.environ.get("MSG_VIEWER_BROWSER", "")})
    if ok and p.returncode != 0:
        raise AssertionError(f"{script} {args} failed ({p.returncode}):\n{p.stdout}\n{p.stderr}")
    return p


def run_json(script, *args):
    return json.loads(run(script, *args, "--json").stdout)


def mails(path, **kw):
    return list(mk.iter_mails([path]))


def outdir(name):
    d = os.path.join(TMP, name)
    shutil.rmtree(d, ignore_errors=True)
    return d


class Reading(unittest.TestCase):
    def test_gmail_takeout_messages_and_separators(self):
        ms = mails(GMAIL)
        self.assertEqual(len(ms), 8)
        first = ms[0].text
        self.assertIn("From here on, let's keep the plan", first)  # unescaped From line did not split the message
        self.assertIn("\n>From the ranger", first)  # mboxrd >>From unescaped once
        self.assertEqual(ms[0].labels, ["Inbox", "Important", "Opened", "Category Personal", "Trips, 2024"])

    def test_crlf_thunderbird_apple_eml_zip_tgz_folder(self):
        self.assertEqual(len(mails(os.path.join(FIX, "crlf.mbox"))), 2)
        tb = mails(os.path.join(FIX, "Thunderbird-Inbox"))
        self.assertEqual([m.subject for m in tb], ["Invoice October", "Re: Invoice October"])
        self.assertEqual(len(mails(os.path.join(FIX, "Archive.mbox"))), 1)  # Apple Mail folder
        eml = mails(os.path.join(FIX, "single.eml"))
        self.assertEqual(eml[0].subject, "Lake cabin plans")
        self.assertEqual(len(mails(os.path.join(FIX, "takeout-sample.zip"))), 8)
        self.assertEqual(len(mails(os.path.join(FIX, "takeout-sample.tgz"))), 8)
        crlf = mails(os.path.join(FIX, "crlf.mbox"))
        self.assertNotIn("\r", crlf[1].text)

    def test_folder_finds_every_mailbox(self):
        d = os.path.join(TMP, "folder-in")
        shutil.rmtree(d, ignore_errors=True)
        os.makedirs(os.path.join(d, "Local Folders"))
        shutil.copy(GMAIL, os.path.join(d, "a.mbox"))
        shutil.copy(os.path.join(FIX, "Thunderbird-Inbox"), os.path.join(d, "Local Folders", "Inbox"))
        shutil.copytree(os.path.join(FIX, "Archive.mbox"), os.path.join(d, "Archive.mbox"))
        self.assertEqual(len(mails(d)), 8 + 2 + 1)

    def test_folder_of_takeout_parts(self):
        d = os.path.join(TMP, "parts")
        shutil.rmtree(d, ignore_errors=True)
        os.makedirs(d)
        shutil.copy(os.path.join(FIX, "takeout-sample.zip"), os.path.join(d, "takeout-001.zip"))
        import zipfile
        with zipfile.ZipFile(os.path.join(d, "takeout-002.zip"), "w") as z:
            z.writestr("Takeout/Drive/notes.txt", "not mail")
        self.assertEqual(len(mails(d)), 8)

    def test_bad_inputs_explain_themselves(self):
        p = run("info.py", os.path.join(FIX, "outlook.pst"), ok=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("Outlook data file", p.stderr)
        p = run("info.py", os.path.join(FIX, "not-mail.txt"), ok=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("doesn't look like an email file", p.stderr)
        p = run("info.py", os.path.join(FIX, "nope.mbox"), ok=False)
        self.assertIn("File not found", p.stderr)
        empty = os.path.join(TMP, "empty.mbox")
        open(empty, "w").close()
        p = run("info.py", empty, ok=False)
        self.assertIn("No messages", p.stderr)


class Parsing(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ms = {m.num: m for m in mails(GMAIL)}

    def test_headers_decoded(self):
        m4 = self.ms[4]
        self.assertEqual(m4.from_[0], ("José Peña", "jose@bad.example"))
        self.assertEqual(m4.subject, "Résumé attached")
        self.assertEqual([a for _, a in m4.cc], ["sam@example.org", "kim@example.com"])
        self.assertEqual(m4.cc[0][0], "Rivera, Sam")
        self.assertEqual(self.ms[3].subject, "Winter deals ❄️")
        self.assertEqual(self.ms[7].from_[0][0], "田中")

    def test_bodies_and_charsets(self):
        self.assertIn("Café stop on the way — the receipt", self.ms[2].text)
        self.assertEqual(self.ms[4].text, "Olá, here is my résumé.")  # plain part chosen over HTML
        self.assertIn("42 €", self.ms[5].text)  # declared us-ascii, really UTF-8
        self.assertEqual(self.ms[7].text, "湖の小屋、楽しみです！")  # Shift_JIS

    def test_html_only_becomes_safe_text(self):
        t = self.ms[3].text
        self.assertNotIn("alert", t)
        self.assertNotIn("color:red", t)
        self.assertIn("snowshoes (https://shop.example.net/snowshoes)", t)
        self.assertIn("- Boots\n- Poles", t)
        self.assertIn("<not a tag> & more", t)

    def test_attachments(self):
        self.assertEqual([(a["name"], a["inline"]) for a in self.ms[3].attachments], [("logo.png", True)])
        self.assertEqual(self.ms[4].attachments[0]["name"], "résumé final.docx")  # RFC 2231
        self.assertEqual([a["name"] for a in self.ms[6].attachments], ["attached-message.eml", "invite.ics"])
        self.assertEqual(mk.attachment_bytes(self.ms[2], 0), make_fixtures.PDF_BYTES)

    def test_dates_with_fallbacks(self):
        self.assertEqual(self.ms[1].date.isoformat(), "2024-01-15T09:30:00-07:00")
        self.assertEqual((self.ms[6].date_source, self.ms[6].date.isoformat()), ("mbox From line", "2024-05-18T07:45:30+00:00"))
        self.assertEqual(self.ms[8].date_source, "mbox From line")  # "Date: someday soon"

    def test_threads(self):
        ms = list(self.ms.values())
        threads = mk.assign_threads(ms)
        self.assertEqual(len(threads), 6)
        self.assertEqual(self.ms[1].thread, self.ms[2].thread)
        self.assertEqual(self.ms[1].thread, self.ms[7].thread)  # "RE:" reply with no References joins by subject
        self.assertNotEqual(self.ms[1].thread, self.ms[3].thread)
        tb = mails(os.path.join(FIX, "Thunderbird-Inbox"))
        self.assertEqual(len(mk.assign_threads(tb)), 1)  # In-Reply-To without Gmail ids

    def test_unreadable_message_is_skipped_not_fatal(self):
        orig = mk.parse_message

        def boom(num, *a, **k):
            if num == 2:
                raise ValueError("broken")
            return orig(num, *a, **k)
        mk.parse_message = boom
        try:
            stats = {}
            got = list(mk.iter_mails([GMAIL], None, stats))
        finally:
            mk.parse_message = orig
        self.assertEqual(len(got), 7)
        self.assertEqual(stats["unreadable_numbers"], [2])


class RealInputRegressions(unittest.TestCase):
    """Bugs found by the real-input test on public mailing-list archives."""
    LIST = os.path.join(FIX, "list-archive.mbox")

    def test_obfuscated_list_addresses(self):
        ms = mails(self.LIST)
        self.assertEqual(ms[0].from_[0], ("Alex Doe", "alex@lists.example.org"))
        self.assertEqual(ms[1].from_[0], ("Blair", "blair@other.example.net"))
        r = run_json("search.py", self.LIST, "--count-by", "domain")
        self.assertEqual({c["key"] for c in r["counts"]}, {"lists.example.org", "other.example.net"})
        self.assertEqual(run_json("search.py", self.LIST, "--from", "example.net")["matching"], 1)

    def test_inline_pdf_and_full_size_photo_are_attachments(self):
        ms = mails(self.LIST)
        self.assertEqual([(a["name"], a["inline"]) for a in ms[0].attachments], [("draft.pdf", False)])
        got = {a["name"] if a["name"] != "attachment.gif" else "logo": a["inline"] for a in ms[1].attachments}
        self.assertEqual(got, {"field.jpg": False, "logo": True})  # small cid image stays decoration
        r = run_json("export.py", self.LIST, "-o", outdir("reg-type"), "--only", "attachments", "--type", "pdf")
        self.assertEqual(r["attachments_saved"], 1)
        self.assertEqual(run_json("search.py", self.LIST, "--has-attachment")["matching"], 2)

    def test_type_matching_nothing_is_reported(self):
        r = run_json("export.py", self.LIST, "-o", outdir("reg-none"), "--only", "attachments", "--type", "xlsx")
        self.assertEqual(r["attachments_saved"], 0)
        self.assertTrue(any("No attachments matched" in w for w in r["warnings"]))

    def test_embed_attachments_engine_rules(self):
        r = run_json("export.py", self.LIST, "-o", outdir("reg-embed"), "--only", "pdf", "--embed-attachments")
        self.assertEqual(r["pdf_engine"], "built-in")
        self.assertEqual(r["attachments_embedded"], 2)
        self.assertTrue(any("built-in PDF writer" in w for w in r["warnings"]))
        p = run("export.py", self.LIST, "-o", outdir("reg-embed2"), "--only", "pdf", "--embed-attachments", "--pdf-engine", "browser", ok=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("can't embed", p.stderr)

    def test_report_names_what_was_made(self):
        md = run("export.py", self.LIST, "-o", outdir("reg-report"), "--only", "attachments").stdout
        self.assertIn("**Done:** attachments for 2 email(s)", md)
        self.assertNotIn("exported", md)


class Helpers(unittest.TestCase):
    def test_safe_filename(self):
        self.assertEqual(mk.safe_filename("../../etc/passwd/CON.png"), "_CON.png")
        self.assertEqual(mk.safe_filename('a<b>:c"d|e?f*.pdf'), "a_b__c_d_e_f_.pdf")
        self.assertEqual(mk.safe_filename(""), "file")
        self.assertEqual(mk.safe_filename("..."), "file")
        self.assertLessEqual(len(mk.safe_filename("x" * 400 + ".pdf")), 120)
        self.assertTrue(mk.safe_filename("x" * 400 + ".pdf").endswith(".pdf"))

    def test_csv_formula_guard(self):
        self.assertEqual(mk.csv_cell("=SUM(A1)"), "'=SUM(A1)")
        self.assertEqual(mk.csv_cell("@cmd"), "'@cmd")
        self.assertEqual(mk.csv_cell("=x", guard=False), "=x")
        self.assertEqual(mk.csv_cell(["a", "b"]), "a; b")

    def test_normalize_subject(self):
        self.assertEqual(mk.normalize_subject("RE: Fwd: AW: [team] Plans"), "plans")


class Info(unittest.TestCase):
    def test_report(self):
        r = run_json("info.py", GMAIL)
        self.assertEqual(r["messages_read"], 8)
        self.assertEqual(r["threads"], 6)
        self.assertEqual(r["attachments"], 7)
        self.assertEqual(r["inline_images"], 1)
        self.assertEqual(r["labels"]["Spam"], 1)
        self.assertTrue(any("Spam" in i for i in r["issues"]))
        md = run("info.py", GMAIL).stdout
        self.assertIn("Trips, 2024 (2)", md)
        self.assertIn("--exclude-label Spam", md)

    def test_duplicates_across_inputs(self):
        r = run_json("info.py", GMAIL, os.path.join(FIX, "takeout-sample.zip"))
        self.assertEqual(r["messages_read"], 16)
        self.assertEqual(r["duplicate_copies"], 8)
        r = run_json("info.py", GMAIL, os.path.join(FIX, "takeout-sample.zip"), "--dedupe")
        self.assertEqual(r["messages_matching_filters"], 8)


class Export(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.out = outdir("export-all")
        cls.report = run_json("export.py", GMAIL, "-o", cls.out)

    def test_files_written(self):
        for p in ("index.html", "messages.csv", "attachments/index.csv"):
            self.assertTrue(os.path.isfile(os.path.join(self.out, p)), p)
        self.assertEqual(len(os.listdir(os.path.join(self.out, "threads"))), 6)
        self.assertEqual(self.report["attachments_saved"], 7)
        self.assertEqual(self.report["inline_images_skipped"], 1)

    def test_attachments_saved_safely(self):
        root = os.path.join(self.out, "attachments")
        files = []
        for d, _, fs in os.walk(root):
            files += [os.path.relpath(os.path.join(d, f), root) for f in fs]
        self.assertIn(os.path.join("00008_2024-07-01_photos", "_CON.png"), files)
        self.assertIn(os.path.join("00008_2024-07-01_photos", "photo (2).png"), files)
        with open(os.path.join(root, "00002_2024-01-16_re-lake-cabin-plans", "cabin receipt.pdf"), "rb") as f:
            self.assertEqual(f.read(), make_fixtures.PDF_BYTES)
        for f in files:  # nothing escaped the output folder
            self.assertFalse(f.startswith(".."))

    def test_csv(self):
        with open(os.path.join(self.out, "messages.csv"), encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        self.assertEqual(len(rows), 8)
        by = {r["number"]: r for r in rows}
        self.assertEqual(by["5"]["subject"], "'=SUM(A1:A9) totals")
        self.assertEqual(by["4"]["from_name"], "José Peña")
        self.assertEqual(by["2"]["attachments"], "cabin receipt.pdf")
        self.assertEqual(by["1"]["folder"], "Inbox; Important; Opened; Category Personal; Trips, 2024")
        self.assertEqual(by["1"]["date"], "2024-01-15 09:30:00")
        self.assertEqual(by["1"]["utc_offset"], "UTC-07:00")
        self.assertEqual(by["1"]["source_file"], "gmail-takeout.mbox")
        self.assertEqual(by["1"]["date_utc"], "2024-01-15T16:30:00Z")
        self.assertEqual([r["number"] for r in rows], ["1", "2", "3", "4", "5", "6", "7", "8"])  # by date

    def test_viewer_is_self_contained_and_safe(self):
        with open(os.path.join(self.out, "index.html"), encoding="utf-8") as f:
            doc = f.read()
        self.assertIn("Content-Security-Policy", doc)
        self.assertNotIn("<script src", doc)
        data = doc.split('<script type="application/json" id="data">')[1].split("</script>")[0]
        rows = json.loads(data)["messages"]
        self.assertEqual(len(rows), 8)
        self.assertNotIn("<", data)  # every < in email text is escaped as \u003c

    def test_script_injection_in_email_is_inert(self):
        evil = os.path.join(TMP, "evil.mbox")
        with open(evil, "wb") as f:
            f.write(b"From x@x Mon Jan 01 00:00:00 2024\nFrom: a@b.c\nSubject: </script><script>alert(1)</script>\n"
                    b"Content-Type: text/plain\n\n<!-- </script><img src=x onerror=alert(2)>\n")
        out = outdir("export-evil")
        run("export.py", evil, "-o", out, "--title", "</title><script>alert(3)</script>")
        with open(os.path.join(out, "index.html"), encoding="utf-8") as f:
            doc = f.read()
        self.assertEqual(doc.count("<script"), 2)  # only the data block and the viewer code
        self.assertNotIn("<img", doc)
        page = os.listdir(os.path.join(out, "threads"))[0]
        with open(os.path.join(out, "threads", page), encoding="utf-8") as f:
            ph = f.read()
        self.assertNotIn("<script", ph)
        self.assertIn("&lt;/script&gt;", ph)

    def test_thread_pages(self):
        page = [p for p in os.listdir(os.path.join(self.out, "threads")) if "lake-cabin" in p][0]
        with open(os.path.join(self.out, "threads", page), encoding="utf-8") as f:
            h = f.read()
        self.assertIn("3 message(s)", h)
        self.assertIn("湖の小屋", h)
        self.assertIn('href="../attachments/00002_2024-01-16_re-lake-cabin-plans/cabin%20receipt.pdf"', h)
        self.assertIn('<span class="q">&gt; Are we still on', h)

    def test_refuses_non_empty_output(self):
        p = run("export.py", GMAIL, "-o", self.out, ok=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("already has files", p.stderr)

    def test_filters(self):
        r = run_json("export.py", GMAIL, "-o", outdir("f1"), "--only", "csv", "--exclude-label", "Spam", "--exclude-label", "Trash")
        self.assertEqual(r["messages_exported"], 6)
        r = run_json("export.py", GMAIL, "-o", outdir("f2"), "--only", "csv", "--from", "sam", "--after", "2024-02-01")
        self.assertEqual(r["messages_exported"], 1)
        r = run_json("export.py", GMAIL, "-o", outdir("f3"), "--only", "csv", "--search", '"cabin plans"', "--before", "2024-02-01")
        self.assertEqual(r["messages_exported"], 2)
        r = run_json("export.py", GMAIL, "-o", outdir("f4"), "--only", "csv", "--label", "trips, 2024")
        self.assertEqual(r["messages_exported"], 2)
        p = run("export.py", GMAIL, "-o", outdir("f5"), "--after", "last week", ok=False)
        self.assertIn("--after must be a date", p.stderr)

    def test_attachments_only_by_type(self):
        out = outdir("att-only")
        r = run_json("export.py", GMAIL, "-o", out, "--only", "attachments", "--type", "pdf,docx")
        self.assertEqual(r["attachments_saved"], 2)
        self.assertEqual(sorted(os.listdir(out)), ["attachments"])
        r = run_json("export.py", GMAIL, "-o", outdir("att-inline"), "--only", "attachments", "--include-inline")
        self.assertEqual(r["attachments_saved"], 8)

    def test_message_and_single_print_modes(self):
        out = outdir("pm-msg")
        run("export.py", GMAIL, "-o", out, "--only", "threads", "--print-mode", "message")
        self.assertEqual(len(os.listdir(os.path.join(out, "threads"))), 8)
        out = outdir("pm-single")
        run("export.py", GMAIL, "-o", out, "--only", "threads", "--print-mode", "single")
        self.assertEqual(os.listdir(os.path.join(out, "threads")), ["all-emails.html"])

    def test_time_zone(self):
        out = outdir("tz")
        run("export.py", GMAIL, "-o", out, "--only", "csv", "--tz", "America/New_York")
        with open(os.path.join(out, "messages.csv"), encoding="utf-8-sig") as f:
            first = list(csv.DictReader(f))[0]
        self.assertEqual((first["date"], first["utc_offset"]), ("2024-01-15 11:30:00", "UTC-05:00"))
        p = run("export.py", GMAIL, "-o", outdir("tz2"), "--tz", "Mars/Base", ok=False)
        self.assertIn("Unknown time zone", p.stderr)


class Pdf(unittest.TestCase):
    def test_builtin_pdf_with_embedded_attachments(self):
        out = outdir("pdf-builtin")
        r = run_json("export.py", GMAIL, "-o", out, "--only", "pdf", "--pdf-engine", "builtin", "--embed-attachments")
        self.assertEqual(r["pdf_engine"], "built-in")
        pdfs = sorted(os.listdir(os.path.join(out, "pdf")))
        self.assertEqual(len(pdfs), 6)
        with open(os.path.join(out, "pdf", pdfs[0]), "rb") as f:
            data = f.read()
        self.assertTrue(data.startswith(b"%PDF-1.7"))
        self.assertTrue(data.rstrip().endswith(b"%%EOF"))
        self.assertIn(b"/EmbeddedFiles", data)
        self.assertIn(b"(cabin receipt.pdf)", data)
        import zlib  # the embedded file's bytes survive the trip through the on-disk spool
        self.assertIn(zlib.compress(make_fixtures.PDF_BYTES), b"".join(
            open(os.path.join(out, "pdf", p), "rb").read() for p in pdfs))
        # the CJK text can't be drawn with the built-in fonts; the report says so
        self.assertTrue(any("printed as '?'" in w for w in r["warnings"]))
        # xref offsets point at the objects
        xref = int(data.rsplit(b"startxref", 1)[1].split()[0])
        self.assertTrue(data[xref:].startswith(b"xref"))
        lines = data[xref:].split(b"\n")
        off = int(lines[3][:10])
        self.assertTrue(data[off:].startswith(b"1 0 obj"))

    def test_minipdf_wraps_and_paginates(self):
        import minipdf
        p = minipdf.TextPDF()
        p.text(("word " * 3000) + "x" * 500)
        path = os.path.join(TMP, "long.pdf")
        pages = p.save(path)
        self.assertGreater(pages, 2)
        self.assertEqual(p.unprintable, 0)

    @unittest.skipUnless(shutil.which("google-chrome") or shutil.which("chromium") or os.environ.get("MSG_VIEWER_TEST_BROWSER"),
                         "no headless browser")
    def test_browser_pdf(self):
        out = outdir("pdf-browser")
        env_browser = os.environ.get("MSG_VIEWER_TEST_BROWSER") or shutil.which("google-chrome") or shutil.which("chromium")
        p = subprocess.run([sys.executable, os.path.join(SCRIPTS, "export.py"), GMAIL, "-o", out, "--only", "pdf",
                            "--pdf-engine", "browser", "--from", "tanaka", "--json"],
                           capture_output=True, text=True, env={**os.environ, "MSG_VIEWER_BROWSER": env_browser})
        r = json.loads(p.stdout)
        self.assertTrue(r["pdf_engine"].startswith("browser"), r)
        self.assertEqual(r["warnings"], [])
        self.assertEqual(os.listdir(out), ["pdf"])  # temp print pages cleaned up

    def test_browser_engine_missing_is_explained(self):
        p = subprocess.run([sys.executable, os.path.join(SCRIPTS, "export.py"), GMAIL, "-o", outdir("pdf-nobrowser"), "--pdf",
                            "--pdf-engine", "browser"], capture_output=True, text=True,
                           env={**os.environ, "MSG_VIEWER_BROWSER": "/nonexistent/chrome"})
        self.assertEqual(p.returncode, 1)
        self.assertIn("No Chrome, Edge", p.stderr)


class ReviewRegressions(unittest.TestCase):
    def test_output_inside_input_folder_is_refused(self):
        src = outdir("rev-in")
        os.makedirs(src)
        shutil.copy(GMAIL, src)
        p = run("export.py", src, "-o", os.path.join(src, "out"), ok=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("inside an input folder", p.stderr)

    def test_overwrite_replaces_attachments_instead_of_copying(self):
        out = outdir("rev-overwrite")
        files = lambda: sorted(os.path.join(r, n) for r, _, fs in os.walk(out) for n in fs)
        run("export.py", GMAIL, "-o", out, "--only", "attachments")
        first = files()
        run("export.py", GMAIL, "-o", out, "--only", "attachments", "--overwrite")
        self.assertEqual(files(), first)


class Search(unittest.TestCase):
    def test_search_list(self):
        r = run_json("search.py", GMAIL, "--search", "receipt")
        self.assertEqual(r["matching"], 1)
        self.assertEqual(r["results"][0]["number"], 2)
        self.assertIn("receipt", r["results"][0]["snippet"])
        md = run("search.py", GMAIL, "--has-attachment").stdout
        self.assertIn("**4 matching email(s)** (of 8)", md)

    def test_show_and_thread(self):
        md = run("search.py", GMAIL, "--show", "4").stdout
        self.assertIn("José Peña <jose@bad.example>", md)
        self.assertIn("résumé final.docx", md)
        r = run_json("search.py", GMAIL, "--thread", "7")
        self.assertEqual([m["number"] for m in r["messages"]], [1, 2, 7])
        p = run("search.py", GMAIL, "--show", "99", ok=False)
        self.assertIn("No email number 99", p.stderr)

    def test_count_by(self):
        r = run_json("search.py", GMAIL, "--count-by", "domain")
        counts = {c["key"]: c["emails"] for c in r["counts"]}
        self.assertEqual(counts["example.com"], 3)
        r = run_json("search.py", GMAIL, "--count-by", "month")
        self.assertEqual(r["counts"][0], {"key": "2024-01", "emails": 2})


class Scale(unittest.TestCase):
    def test_five_thousand_messages(self):
        big = os.path.join(TMP, "big.mbox")
        with open(big, "wb") as f:
            for i in range(5000):
                f.write(b"From %d@xxx Mon Jan 01 00:00:00 +0000 2024\nX-GM-THRID: %d\nMessage-ID: <m%d@x>\n"
                        b"Date: Mon, 1 Jan 2024 00:%02d:00 +0000\nFrom: Person %d <p%d@example.com>\nTo: me@example.com\n"
                        b"Subject: Message %d\n\nBody %d\nFrom the archive.\n\n" % (i, i // 3, i, i % 60, i % 40, i % 40, i, i))
        r = run_json("export.py", big, "-o", outdir("big"), "--only", "html,csv")
        self.assertEqual(r["messages_exported"], 5000)
        self.assertEqual(r["threads"], 1667)


if __name__ == "__main__":
    unittest.main()
