#!/usr/bin/env python3
"""Build the synthetic test archives in tests/fixtures/. Every person, address and message here is made up.

Run: python3 tests/make_fixtures.py   (rewrites the fixtures; tests also call build() into a temp folder)
"""
import base64

import os
import tarfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
FIX = os.path.join(HERE, "fixtures")

PDF_BYTES = b"%PDF-1.4\n1 0 obj<<>>endobj\ntrailer<<>>\n%%EOF\n"
PNG_BYTES = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")

def b64(data):
    s = base64.b64encode(data).decode()
    return "\n".join(s[i:i + 76] for i in range(0, len(s), 76))

def gmail_messages():
    """Messages as Gmail Takeout writes them: From_ line with the thread id, X-GM-THRID, X-Gmail-Labels."""
    m = []
    # 1. plain text, thread A start
    m.append(("From 1700000000000000001@xxx Mon Jan 15 09:30:00 +0000 2024", """X-GM-THRID: 1700000000000000001
X-Gmail-Labels: Inbox,Important,Opened,Category Personal,"Trips, 2024"
Message-ID: <trip-1@mail.example.com>
Date: Mon, 15 Jan 2024 09:30:00 -0700
From: Avery Quinn <avery@example.com>
To: Sam Rivera <sam@example.org>
Subject: Lake cabin plans
MIME-Version: 1.0
Content-Type: text/plain; charset="UTF-8"
Content-Transfer-Encoding: 7bit

Hi Sam,

Are we still on for the cabin in March? I booked the canoe.

From here on, let's keep the plan in this thread.
>From the ranger: no fires above the lake.

Avery
"""))
    # 2. reply in thread A, quoted-printable, with a PDF attachment and a quoted line
    m.append(("From 1700000000000000002@xxx Tue Jan 16 18:05:12 +0000 2024", f"""X-GM-THRID: 1700000000000000001
X-Gmail-Labels: Sent,Opened,"Trips, 2024"
Message-ID: <trip-2@mail.example.org>
In-Reply-To: <trip-1@mail.example.com>
References: <trip-1@mail.example.com>
Date: Tue, 16 Jan 2024 10:05:12 -0800
From: Sam Rivera <sam@example.org>
To: Avery Quinn <avery@example.com>
Subject: Re: Lake cabin plans
MIME-Version: 1.0
Content-Type: multipart/mixed; boundary="mix1"

--mix1
Content-Type: text/plain; charset="UTF-8"
Content-Transfer-Encoding: quoted-printable

Yes! Caf=C3=A9 stop on the way =E2=80=94 the receipt is attached.

> Are we still on for the cabin in March?

--mix1
Content-Type: application/pdf; name="cabin receipt.pdf"
Content-Disposition: attachment; filename="cabin receipt.pdf"
Content-Transfer-Encoding: base64

{b64(PDF_BYTES)}
--mix1--
"""))
    # 3. HTML-only newsletter with a script, a link and an inline logo (Content-ID)
    m.append(("From 1700000000000000003@xxx Wed Feb 07 12:00:00 +0000 2024", f"""X-GM-THRID: 1700000000000000003
X-Gmail-Labels: Category Promotions,Unread
Message-ID: <news-1@news.example.net>
Date: Wed, 7 Feb 2024 12:00:00 +0000
From: "Trail News" <news@news.example.net>
To: avery@example.com
Subject: =?UTF-8?B?V2ludGVyIGRlYWxzIOKdhO+4jw==?=
List-Id: Trail News <news.example.net>
MIME-Version: 1.0
Content-Type: multipart/related; boundary="rel1"

--rel1
Content-Type: text/html; charset="UTF-8"

<html><head><style>p{{color:red}}</style><script>alert('x')</script></head>
<body><img src="cid:logo1" alt="Trail News logo"><h1>Winter&nbsp;deals</h1>
<p>Save 20% on <a href="https://shop.example.net/snowshoes">snowshoes</a> this week.</p>
<ul><li>Boots</li><li>Poles</li></ul><p>&lt;not a tag&gt; &amp; more</p></body></html>
--rel1
Content-Type: image/png
Content-ID: <logo1>
Content-Disposition: inline; filename="logo.png"
Content-Transfer-Encoding: base64

{b64(PNG_BYTES)}
--rel1--
"""))
    # 4. multipart/alternative, ISO-8859-1, RFC 2231 encoded attachment name, CC, label Spam
    m.append(("From 1700000000000000004@xxx Thu Mar 14 08:00:00 +0000 2024", f"""X-GM-THRID: 1700000000000000004
X-Gmail-Labels: Spam
Message-ID: <spam-1@bad.example>
Date: Thu, 14 Mar 2024 08:00:00 +0100
From: =?ISO-8859-1?Q?Jos=E9_Pe=F1a?= <jose@bad.example>
To: avery@example.com
Cc: "Rivera, Sam" <sam@example.org>, kim@example.com
Subject: =?ISO-8859-1?Q?R=E9sum=E9_attached?=
MIME-Version: 1.0
Content-Type: multipart/mixed; boundary="m4"

--m4
Content-Type: multipart/alternative; boundary="alt4"

--alt4
Content-Type: text/plain; charset="iso-8859-1"
Content-Transfer-Encoding: quoted-printable

Ol=E1, here is my r=E9sum=E9.
--alt4
Content-Type: text/html; charset="iso-8859-1"

<p>Ol&aacute;, here is my <b>r&eacute;sum&eacute;</b>.</p>
--alt4--
--m4
Content-Type: application/octet-stream
Content-Disposition: attachment; filename*=UTF-8''r%C3%A9sum%C3%A9%20final.docx
Content-Transfer-Encoding: base64

{b64(b"PK fake docx")}
--m4--
"""))
    # 5. Trash, wrong charset (says us-ascii but is UTF-8), formula-looking subject, CRLF later
    m.append(("From 1700000000000000005@xxx Fri Apr 05 20:15:00 +0000 2024", """X-GM-THRID: 1700000000000000005
X-Gmail-Labels: Trash
Message-ID: <weird-1@example.com>
Date: Fri, 5 Apr 2024 20:15:00 +0000
From: kim@example.com
To: avery@example.com
Subject: =SUM(A1:A9) totals
Content-Type: text/plain; charset=us-ascii

Total is 42 \xe2\x82\xac. =HYPERLINK("http://evil.example")
"""))
    # 6. no Date header (falls back to the From_ line), no subject, forwarded message attached, calendar invite
    m.append(("From 1700000000000000006@xxx Sat May 18 07:45:30 +0000 2024", """X-GM-THRID: 1700000000000000006
X-Gmail-Labels: Inbox,Opened
Message-ID: <fwd-1@example.org>
From: Sam Rivera <sam@example.org>
To: avery@example.com
MIME-Version: 1.0
Content-Type: multipart/mixed; boundary="m6"

--m6
Content-Type: text/plain; charset=utf-8

See the forwarded note and the invite.
--m6
Content-Type: message/rfc822

From: Ranger Desk <desk@parks.example.gov>
To: sam@example.org
Subject: Permit approved
Date: Fri, 17 May 2024 16:00:00 -0600
Content-Type: text/plain

Your permit #4471 is approved.
--m6
Content-Type: text/calendar; method=REQUEST; charset=UTF-8

BEGIN:VCALENDAR
VERSION:2.0
BEGIN:VEVENT
UID:fixture-1@example.org
DTSTART:20240601T150000Z
SUMMARY:Cabin trip
END:VEVENT
END:VCALENDAR
--m6--
"""))
    # 7. reply WITHOUT References/X-GM-THRID: joins thread A by subject; Japanese text, Shift_JIS
    m.append(("From 1700000000000000007@xxx Sun Jun 02 11:00:00 +0000 2024", None))
    # 8. a broken date and a huge-ish body line, plus attachment with a dangerous name
    m.append(("From 1700000000000000008@xxx Mon Jul 01 10:00:00 +0000 2024", f"""X-GM-THRID: 1700000000000000008
X-Gmail-Labels: Inbox
Message-ID: <bad-date@example.com>
Date: someday soon
From: Avery Quinn <avery@example.com>
To: sam@example.org
Subject: Photos
MIME-Version: 1.0
Content-Type: multipart/mixed; boundary="m8"

--m8
Content-Type: text/plain

Photos from the trip. https://photos.example.com/album/123?x=1&y=2
--m8
Content-Type: image/png; name="../../etc/passwd/CON.png"
Content-Disposition: attachment; filename="../../etc/passwd/CON.png"
Content-Transfer-Encoding: base64

{b64(PNG_BYTES)}
--m8
Content-Type: image/png
Content-Disposition: attachment; filename="photo.png"
Content-Transfer-Encoding: base64

{b64(PNG_BYTES)}
--m8
Content-Type: image/png
Content-Disposition: attachment; filename="photo.png"
Content-Transfer-Encoding: base64

{b64(PNG_BYTES)}
--m8--
"""))
    out = []
    for from_line, body in m:
        if body is None:
            raw = ("X-Gmail-Labels: Inbox\nMessage-ID: <jp-1@example.jp>\nDate: Sun, 2 Jun 2024 20:00:00 +0900\n"
                   "From: =?ISO-2022-JP?B?GyRCRURDZhsoQg==?= <tanaka@example.jp>\nTo: avery@example.com\n"
                   "Subject: RE: Lake cabin plans\nContent-Type: text/plain; charset=Shift_JIS\n\n").encode("ascii") \
                + "湖の小屋、楽しみです！\n".encode("shift_jis")
        else:
            raw = body.encode("utf-8", "surrogateescape") if "\xe2" not in body else body.encode("latin-1")
        out.append(from_line.encode() + b"\n" + raw)
    return out

def write_mbox(path, messages, crlf=False):
    """Write messages (each starting with its From_ line) as mboxrd: body lines matching ^>*From get one more '>'."""
    out = []
    for msg in messages:
        first, rest = msg.split(b"\n", 1)
        lines = []
        for line in rest.split(b"\n"):
            if line.startswith(b"From here on"):
                lines.append(line)  # deliberately left unescaped (mboxo style) to test the separator check
            elif line.lstrip(b">").startswith(b"From "):
                lines.append(b">" + line)
            else:
                lines.append(line)
        body = b"\n".join(lines)
        out.append(first + b"\n" + (body if body.endswith(b"\n") else body + b"\n"))
    data = b"\n".join(out)
    if crlf:
        data = data.replace(b"\n", b"\r\n")
    with open(path, "wb") as f:
        f.write(data)

def thunderbird_messages():
    return [
        b"From - Tue Oct 08 14:22:00 2024\nX-Mozilla-Status: 0001\nMessage-ID: <tb-1@example.com>\nDate: Tue, 8 Oct 2024 14:22:00 -0400\n"
        b"From: Dana Lee <dana@example.com>\nTo: avery@example.com\nSubject: Invoice October\nContent-Type: text/plain; charset=utf-8\n\nInvoice for October is ready.\n",
        b"From - Wed Oct 09 09:00:00 2024\nX-Mozilla-Status: 0001\nMessage-ID: <tb-2@example.com>\nIn-Reply-To: <tb-1@example.com>\nDate: Wed, 9 Oct 2024 09:00:00 -0400\n"
        b"From: avery@example.com\nTo: Dana Lee <dana@example.com>\nSubject: Re: Invoice October\nContent-Type: text/plain; charset=utf-8\n\nPaid, thanks.\n",
    ]

def list_archive_messages():
    """Mailing-list archive style (Pipermail): obfuscated addresses, inline PDF, inline full-size photo, a cid logo."""
    big = bytes(range(256)) * 600  # 150 KB "photo"
    return [
        b"From alex at lists.example.org  Mon Mar  1 10:00:00 2021\nFrom: alex at lists.example.org (Alex Doe)\n"
        b"Date: Mon, 1 Mar 2021 10:00:00 +0000\nSubject: [pkg] Paper draft\nMessage-ID: <la-1@lists.example.org>\n"
        b"MIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=b1\n\n--b1\nContent-Type: text/plain\n\nAs shown in the attached file.\n"
        b"--b1\nContent-Type: application/pdf; name=draft.pdf\nContent-Disposition: inline; filename=draft.pdf\n"
        b"Content-Transfer-Encoding: base64\n\n" + b64(PDF_BYTES).encode() + b"\n--b1--\n",
        b"From blair at other.example.net  Tue Mar  2 11:00:00 2021\nFrom: blair at other.example.net (Blair)\n"
        b"Date: Tue, 2 Mar 2021 11:00:00 +0000\nSubject: Photo from the field\nMessage-ID: <la-2@other.example.net>\n"
        b"MIME-Version: 1.0\nContent-Type: multipart/related; boundary=b2\n\n--b2\nContent-Type: text/html\n\n"
        b"<p>Look <img src=\"cid:sig1\"></p>\n--b2\nContent-Type: image/jpeg; name=field.jpg\nContent-Disposition: inline; filename=field.jpg\n"
        b"Content-Transfer-Encoding: base64\n\n" + b64(big).encode() + b"\n--b2\nContent-Type: image/gif\nContent-ID: <sig1>\n"
        b"Content-Transfer-Encoding: base64\n\n" + b64(PNG_BYTES).encode() + b"\n--b2--\n",
    ]

def build(dest=FIX):
    os.makedirs(dest, exist_ok=True)
    gm = gmail_messages()
    write_mbox(os.path.join(dest, "gmail-takeout.mbox"), gm)
    write_mbox(os.path.join(dest, "crlf.mbox"), gm[:2], crlf=True)
    write_mbox(os.path.join(dest, "Thunderbird-Inbox"), thunderbird_messages())
    write_mbox(os.path.join(dest, "list-archive.mbox"), list_archive_messages())
    # Apple Mail export: Folder.mbox/mbox (+ Info.plist)
    apple = os.path.join(dest, "Archive.mbox")
    os.makedirs(apple, exist_ok=True)
    write_mbox(os.path.join(apple, "mbox"), thunderbird_messages()[:1])
    with open(os.path.join(apple, "Info.plist"), "w") as f:
        f.write("<plist></plist>\n")
    # a single .eml
    with open(os.path.join(dest, "single.eml"), "wb") as f:
        f.write(gm[0].split(b"\n", 1)[1])
    # Takeout zip and tgz
    with zipfile.ZipFile(os.path.join(dest, "takeout-sample.zip"), "w", zipfile.ZIP_DEFLATED) as z:
        z.write(os.path.join(dest, "gmail-takeout.mbox"), "Takeout/Mail/All mail Including Spam and Trash.mbox")
        z.writestr("Takeout/archive_browser.html", "<html></html>")
    with tarfile.open(os.path.join(dest, "takeout-sample.tgz"), "w:gz") as t:
        t.add(os.path.join(dest, "gmail-takeout.mbox"), "Takeout/Mail/All mail Including Spam and Trash.mbox")
    # not mail
    with open(os.path.join(dest, "not-mail.txt"), "w") as f:
        f.write("hello\nthis is not an mbox\n")
    with open(os.path.join(dest, "outlook.pst"), "wb") as f:
        f.write(b"!BDN" + b"\0" * 60)
    return dest

if __name__ == "__main__":
    print("wrote", build())
