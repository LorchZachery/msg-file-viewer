"""Tiny writers for Outlook formats, used only to build made-up test files.

They write just enough of each format (OLE2 .msg, TNEF winmail.dat, .olm zip, Unicode .pst) for the
readers to be tested on files whose every byte we control. Every person and address is made up.
"""
import struct
import zipfile

# ----------------------------------------------------------------------------- OLE2 (.msg)

FREESECT, ENDOFCHAIN, FATSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF


def write_ole(tree):
    """tree: {name: bytes (stream) or dict (storage)} -> OLE2 file bytes (version 3, 512-byte sectors)."""
    entries = [{"name": "Root Entry", "type": 5, "children": [], "data": b""}]

    def add(node, parent_idx):
        for name in sorted(node, key=lambda n: (len(n), n.upper())):
            val = node[name]
            idx = len(entries)
            if isinstance(val, dict):
                entries.append({"name": name, "type": 1, "children": [], "data": b""})
                entries[parent_idx]["children"].append(idx)
                add(val, idx)
            else:
                entries.append({"name": name, "type": 2, "children": [], "data": bytes(val)})
                entries[parent_idx]["children"].append(idx)

    add(tree, 0)
    # small streams go to the mini stream, big ones to normal sectors
    mini, minifat = bytearray(), []
    big = []
    for e in entries:
        if e["type"] != 2:
            continue
        if len(e["data"]) < 4096:
            start = len(mini) // 64
            n = max(1, (len(e["data"]) + 63) // 64) if e["data"] else 0
            if n == 0:
                e["start"] = ENDOFCHAIN
                continue
            mini += e["data"] + b"\0" * (n * 64 - len(e["data"]))
            minifat += [start + i + 1 for i in range(n - 1)] + [ENDOFCHAIN]
            e["start"] = start
        else:
            big.append(e)
    sectors = []  # list of 512-byte chunks
    fat = []

    def alloc(data):
        n = max(1, (len(data) + 511) // 512)
        start = len(sectors)
        for i in range(n):
            sectors.append(data[i * 512:(i + 1) * 512].ljust(512, b"\0"))
            fat.append(start + i + 1 if i < n - 1 else ENDOFCHAIN)
        return start

    for e in big:
        e["start"] = alloc(e["data"])
    root = entries[0]
    root["start"] = alloc(bytes(mini)) if mini else ENDOFCHAIN
    root["size"] = len(mini)
    minifat_bytes = b"".join(struct.pack("<I", x) for x in minifat)
    minifat_start = alloc(minifat_bytes) if minifat else ENDOFCHAIN
    # directory: siblings as a right-linked chain
    for e in entries:
        kids = e["children"]
        e["child"] = kids[0] if kids else NOSTREAM
        for a, b in zip(kids, kids[1:] + [None]):
            entries[a]["right"] = b if b is not None else NOSTREAM
    d = bytearray()
    for e in entries:
        name = e["name"].encode("utf-16-le") + b"\0\0"
        rec = bytearray(128)
        rec[:len(name)] = name
        struct.pack_into("<HBB", rec, 64, len(name), e["type"], 1)
        struct.pack_into("<III", rec, 68, NOSTREAM, e.get("right", NOSTREAM), e["child"])
        size = e.get("size", len(e["data"]))
        struct.pack_into("<IQ", rec, 116, e.get("start", ENDOFCHAIN) if e["type"] != 1 else 0, size)
        d += rec
    while len(d) % 512:
        d += bytearray(128)
        struct.pack_into("<III", d, len(d) - 128 + 68, NOSTREAM, NOSTREAM, NOSTREAM)
    dir_start = alloc(bytes(d))
    # FAT sectors (one is enough for these small files, but count properly)
    n_fat = 1
    while (len(sectors) + n_fat) > n_fat * 128:
        n_fat += 1
    fat_start = len(sectors)
    for i in range(n_fat):
        fat.append(FATSECT)
        sectors.append(b"")
    fat += [FREESECT] * (n_fat * 128 - len(fat))
    fat_bytes = b"".join(struct.pack("<I", x) for x in fat)
    for i in range(n_fat):
        sectors[fat_start + i] = fat_bytes[i * 512:(i + 1) * 512]
    hdr = bytearray(512)
    hdr[:8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    struct.pack_into("<HHHHH", hdr, 0x18, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<IIIIIIIII", hdr, 0x28, 0, n_fat, dir_start, 0, 4096, minifat_start, len(minifat) * 4 // 512 + 1 if minifat else 0,
                     ENDOFCHAIN, 0)
    difat = [fat_start + i for i in range(n_fat)] + [FREESECT] * (109 - n_fat)
    struct.pack_into("<109I", hdr, 0x4C, *difat)
    return bytes(hdr) + b"".join(sectors)


def _u(s):
    return s.encode("utf-16-le") + b"\0\0"


def msg_streams(props, recips=(), atts=(), header=32):
    """props: {pid: value}; strings -> unicode, bytes -> binary, int -> PT_LONG, ("time", filetime) -> SYSTIME,
    ("bool", b) -> boolean. atts: dicts {props, data | message}."""
    tree = {}
    fixed = bytearray(header)
    for pid, v in props.items():
        if isinstance(v, str):
            tree["__substg1.0_%04X001F" % pid] = _u(v)
            fixed += struct.pack("<HHI", 0x001F, pid, 6) + struct.pack("<II", len(_u(v)), 0)
        elif isinstance(v, bytes):
            tree["__substg1.0_%04X0102" % pid] = v
            fixed += struct.pack("<HHI", 0x0102, pid, 6) + struct.pack("<II", len(v), 0)
        elif isinstance(v, tuple) and v[0] == "time":
            fixed += struct.pack("<HHIq", 0x0040, pid, 6, v[1])
        elif isinstance(v, tuple) and v[0] == "bool":
            fixed += struct.pack("<HHIHHI", 0x000B, pid, 6, 1 if v[1] else 0, 0, 0)
        elif isinstance(v, int):
            fixed += struct.pack("<HHIiI", 0x0003, pid, 6, v, 0)
    tree["__properties_version1.0"] = bytes(fixed)
    for i, r in enumerate(recips):
        sub = msg_streams(r, header=8)
        tree["__recip_version1.0_#%08X" % i] = sub
    for i, a in enumerate(atts):
        p = dict(a["props"])
        if "message" in a:
            sub = msg_streams(a["props"], header=8)
            m = a["message"]
            sub["__substg1.0_3701000D"] = msg_streams(m["props"], m.get("recips", ()), m.get("atts", ()), header=24)
            p_fixed = sub["__properties_version1.0"]
            sub["__properties_version1.0"] = p_fixed + struct.pack("<HHIiI", 0x0003, 0x3705, 6, 5, 0)
            tree["__attach_version1.0_#%08X" % i] = sub
            continue
        p[0x3701] = a["data"]
        sub = msg_streams(p, header=8)
        tree["__attach_version1.0_#%08X" % i] = sub
    return tree


def write_msg(props, recips=(), atts=()):
    return write_ole(msg_streams(props, recips, atts))


def filetime(dt):
    import datetime as _dt
    return int((dt - _dt.datetime(1601, 1, 1, tzinfo=_dt.timezone.utc)).total_seconds() * 10_000_000)


# ----------------------------------------------------------------------------- compressed RTF


def compress_rtf_stored(rtf):
    """PR_RTF_COMPRESSED in its uncompressed ("MELA") form."""
    return struct.pack("<IIII", len(rtf) + 12, len(rtf), 0x414C454D, 0) + rtf


def compress_rtf_lzfu(rtf):
    """PR_RTF_COMPRESSED with LZFu: literals only, which every reader must accept."""
    out = bytearray()
    i = 0
    data = rtf
    while i < len(data):
        chunk = data[i:i + 8]
        out.append(0)
        out += chunk
        i += 8
    # end marker: a reference whose offset is the write position
    import outlook as ol  # noqa: F401 - only for the prebuffer length
    wpos = (207 + len(data)) & 0xFFF
    if len(data) % 8 == 0:
        out.append(0x01)
    else:
        out[-1 - len(data) % 8] |= 1 << (len(data) % 8)
    out += struct.pack(">H", wpos << 4)
    body = bytes(out)
    return struct.pack("<IIII", len(body) + 12, len(rtf), 0x75465A4C, 0) + body


# ----------------------------------------------------------------------------- TNEF


def _tnef_attr(level, attr, data):
    return struct.pack("<BII", level, attr, len(data)) + data + struct.pack("<H", sum(data) & 0xFFFF)


def _mapi_props(props):
    out = struct.pack("<I", len(props))
    for pid, v in props.items():
        if isinstance(v, str):
            b = _u(v)
            out += struct.pack("<HHII", 0x001F, pid, 1, len(b)) + b + b"\0" * (-len(b) % 4)
        elif isinstance(v, bytes):
            out += struct.pack("<HHII", 0x0102, pid, 1, len(v)) + v + b"\0" * (-len(v) % 4)
        elif isinstance(v, int):
            out += struct.pack("<HHi", 0x0003, pid, v)
    return out


def write_tnef(subject="", body="", atts=(), msg_props=None, date=None):
    """atts: list of (title, data, mapi_props or None)."""
    out = b"\x78\x9f\x3e\x22" + struct.pack("<H", 0x1234)
    out += _tnef_attr(1, 0x00089006, struct.pack("<I", 0x00010000))
    out += _tnef_attr(1, 0x00069007, struct.pack("<II", 1252, 0))
    out += _tnef_attr(1, 0x00078008, b"IPM.Microsoft Mail.Note\0")
    if subject:
        out += _tnef_attr(1, 0x00018004, subject.encode("cp1252") + b"\0")
    if date:
        out += _tnef_attr(1, 0x00038005, struct.pack("<7H", date.year, date.month, date.day, date.hour, date.minute,
                                                    date.second, 0))
    if body:
        out += _tnef_attr(1, 0x0002800C, body.encode("cp1252"))
    if msg_props:
        out += _tnef_attr(1, 0x00069003, _mapi_props(msg_props))
    for title, data, props in atts:
        out += _tnef_attr(2, 0x00069002, b"\x01\x00" + b"\xff" * 12)
        out += _tnef_attr(2, 0x00018010, title.encode("cp1252") + b"\0")
        out += _tnef_attr(2, 0x0006800F, data)
        if props:
            out += _tnef_attr(2, 0x00069005, _mapi_props(props))
    return out


# ----------------------------------------------------------------------------- OLM


def olm_message_xml(subject, frm, to, sent, body="", html="", atts=(), cc=(), msg_id=""):
    from xml.sax.saxutils import escape, quoteattr

    def addrs(tag, lst):
        if not lst:
            return ""
        return "<%s>%s</%s>" % (tag, "".join('<emailAddress OPFContactEmailAddressAddress=%s OPFContactEmailAddressName=%s/>'
                                           % (quoteattr(a), quoteattr(n)) for n, a in lst), tag)

    att = ""
    if atts:
        att = "<OPFMessageCopyAttachmentList>%s</OPFMessageCopyAttachmentList>" % "".join(
            '<messageAttachment OPFAttachmentContentID=%s OPFAttachmentContentType=%s OPFAttachmentName=%s OPFAttachmentURL=%s/>'
            % (quoteattr(a.get("cid", "")), quoteattr(a["type"]), quoteattr(a["name"]), quoteattr(a["url"])) for a in atts)
    return ('<?xml version="1.0" encoding="UTF-8"?><emails><email>'
            "<OPFMessageCopySubject>%s</OPFMessageCopySubject>%s%s%s"
            "<OPFMessageCopySentTime>%s</OPFMessageCopySentTime>"
            "<OPFMessageCopyMessageID>%s</OPFMessageCopyMessageID>"
            "<OPFMessageCopyBody>%s</OPFMessageCopyBody><OPFMessageCopyHTMLBody>%s</OPFMessageCopyHTMLBody>%s"
            "</email></emails>") % (escape(subject), addrs("OPFMessageCopySenderAddress", [frm]),
                                    addrs("OPFMessageCopyToAddresses", to), addrs("OPFMessageCopyCCAddresses", cc), sent,
                                    escape(msg_id), escape(body), escape(html), att)


def write_olm(path, messages, files):
    """messages: {zip path: xml}; files: {zip path: bytes}."""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, x in messages.items():
            z.writestr(n, x)
        for n, b in files.items():
            z.writestr(n, b)


# ----------------------------------------------------------------------------- PST (Unicode)

_DECODE = None


def _encode_table():
    import pst
    enc = bytearray(256)
    for i, v in enumerate(pst._DECODE):
        enc[v] = i
    return bytes(enc)


def heap(client_sig, allocs, root_index):
    """One heap-on-node block. allocs: list of bytes; HIDs are ((i+1) << 5)."""
    body = bytearray(12)
    offs = []
    for a in allocs:
        offs.append(len(body))
        body += a
    offs.append(len(body))
    if len(body) % 2:
        body += b"\0"
    ib = len(body)
    body += struct.pack("<HH", len(allocs), 0) + b"".join(struct.pack("<H", o) for o in offs)
    struct.pack_into("<HBBI", body, 0, ib, 0xEC, client_sig, (root_index + 1) << 5)
    return bytes(body)


def hid(i):
    return (i + 1) << 5


def pc_block(props, subnode_values=None):
    """props: {pid: (type, value)}; value: int for inline types, bytes for heap; ("nid", n) for subnode refs."""
    allocs = [b"", b""]  # 0: BTH header, 1: records
    recs = []
    for pid in sorted(props):
        t, v = props[pid]
        if isinstance(v, tuple) and v[0] == "nid":
            recs.append(struct.pack("<HHI", pid, t, v[1]))
        elif isinstance(v, (bytes, bytearray)):
            allocs.append(bytes(v))
            recs.append(struct.pack("<HHI", pid, t, hid(len(allocs) - 1)))
        elif t == 0x000B:
            recs.append(struct.pack("<HHBBH", pid, t, 1 if v else 0, 0, 0))
        else:
            recs.append(struct.pack("<HHi", pid, t, v))
    allocs[1] = b"".join(recs)
    allocs[0] = struct.pack("<BBBBI", 0xB5, 2, 6, 0, hid(1))
    return heap(0xBC, allocs, 0)


def tc_block(cols, rows):
    """cols: [(pid, type)] all 4-byte cells; rows: [ {pid: value} ] strings -> unicode heap values."""
    allocs = [b"", b""]  # 0: TCINFO, 1: row matrix
    ncols = len(cols)
    ceb = (ncols + 7) // 8
    row_size = 4 * ncols + ceb
    matrix = bytearray()
    for r in rows:
        row = bytearray(row_size)
        for i, (pid, t) in enumerate(cols):
            if pid not in r:
                continue
            v = r[pid]
            if isinstance(v, str):
                allocs.append(_u(v)[:-2])
                struct.pack_into("<I", row, 4 * i, hid(len(allocs) - 1))
            else:
                struct.pack_into("<i", row, 4 * i, v)
            row[4 * ncols + i // 8] |= 0x80 >> (i % 8)
        matrix += row
    allocs[1] = bytes(matrix)
    info = struct.pack("<BBHHHHIII", 0x7C, ncols, 4 * ncols, 4 * ncols, 4 * ncols, row_size, 0, hid(1), 0)
    for i, (pid, t) in enumerate(cols):
        info += struct.pack("<IHBB", (pid << 16) | t, 4 * i, 4, i)
    allocs[0] = info
    return heap(0x7C, allocs, 0)


def write_pst(path, folders, messages, encrypt=True, ansi=False):
    """folders: [(nid, parent_nid, name)]; messages: [(nid, parent_nid, pc_props, recip_rows, attachments)]
    attachments: [(att_nid, pc_props, extra_subnodes {nid: (bytes, None)})].
    encrypt: True (compressible), False, or "cyclic" (Outlook's "high" encryption).
    ansi=True writes an Outlook 97-2002 file (32-bit ids, 8-bit strings)."""
    enc = _encode_table() if encrypt is True else None
    blocks = []  # (bid, data, internal)
    nodes = []  # (nid, bid_data, bid_sub, parent)
    counter = [1]

    def new_block(data, internal=False):
        bid = (counter[0] << 2) | (2 if internal else 0)
        counter[0] += 1
        if not internal and enc:
            data = data.translate(enc)
        elif not internal and encrypt == "cyclic":
            import pst  # NDB_CRYPT_CYCLIC is its own inverse
            data = pst._decrypt_cyclic(data, bid & 0xFFFFFFFF)
        blocks.append((bid, data))
        return bid

    def sl_block(entries):
        body = struct.pack("<BBH", 2, 0, len(entries)) if ansi else struct.pack("<BBHI", 2, 0, len(entries), 0)
        for nid, bd, bs in entries:
            body += struct.pack("<III" if ansi else "<QQQ", nid, bd, bs)
        return new_block(body, internal=True)

    if ansi:  # 8-bit strings, like old Outlook
        def conv(props):
            return {k: ((0x001E, v[1].decode("utf-16-le").encode("cp1252")) if v[0] == 0x001F and isinstance(v[1], bytes)
                        else v) for k, v in props.items()}
        folders = [(n, p, nm) for n, p, nm in folders]
        messages = [(n, p, conv(pr), r, [(an, conv(ap), ex) for an, ap, ex in (a or [])]) for n, p, pr, r, a in messages]
    root = pc_block({0x3001: (0x001F, _u("")[:-2])})
    nodes.append((0x122, new_block(root), 0, 0x122))
    for nid, parent, name in folders:
        nodes.append((nid, new_block(pc_block({0x3001: (0x001F, _u(name)[:-2])})), 0, parent))
    for nid, parent, props, recips, atts in messages:
        subs = []
        if recips is not None:
            cols = [(0x67F2, 0x0003), (0x0C15, 0x0003), (0x3001, 0x001F), (0x39FE, 0x001F)]
            subs.append((0x692, new_block(tc_block(cols, recips)), 0))
        for anid, aprops, extra in atts:
            asubs = []
            for snid, (data, sub_sub) in (extra or {}).items():
                if isinstance(data, tuple):  # embedded message: (props, recips)
                    m_props, m_recips = data
                    msubs = []
                    if m_recips is not None:
                        cols = [(0x67F2, 0x0003), (0x0C15, 0x0003), (0x3001, 0x001F), (0x39FE, 0x001F)]
                        msubs.append((0x692, new_block(tc_block(cols, m_recips)), 0))
                    asubs.append((snid, new_block(pc_block(m_props)), sl_block(msubs) if msubs else 0))
                else:
                    asubs.append((snid, new_block(data), 0))
            subs.append((anid, new_block(pc_block(aprops)), sl_block(asubs) if asubs else 0))
        nodes.append((nid, new_block(pc_block(props)), sl_block(subs) if subs else 0, parent))
    # layout: header 0..0x4400, then blocks (64-aligned with 16-byte trailers), then the two pages
    out = bytearray(0x4400)
    bbt_entries = []
    trailer = 12 if ansi else 16
    for bid, data in blocks:
        ib = len(out)
        total = (len(data) + trailer + 63) // 64 * 64
        chunk = bytearray(total)
        chunk[:len(data)] = data
        if ansi:
            struct.pack_into("<HHII", chunk, total - 12, len(data), 0, bid, 0)
        else:
            struct.pack_into("<HHIQ", chunk, total - 16, len(data), 0, 0, bid)
        out += chunk
        bbt_entries.append((bid, ib, len(data)))
    area = 496 if ansi else 488

    def page(entries, cb_ent, ptype):
        assert len(entries) * cb_ent <= area, "too many entries for one test page"
        p = bytearray(512)
        p[:len(b"".join(entries))] = b"".join(entries)
        p[area], p[area + 1], p[area + 2], p[area + 3] = len(entries), area // cb_ent, cb_ent, 0
        p[area + 4 if ansi else 496], p[area + 5 if ansi else 497] = ptype, ptype
        return p

    nbt_ib = len(out)
    if ansi:
        out += page([struct.pack("<IIII", n, bd, bs, par) for n, bd, bs, par in sorted(nodes)], 16, 0x81)
    else:
        out += page([struct.pack("<QQQII", n, bd, bs, par, 0) for n, bd, bs, par in sorted(nodes)], 32, 0x81)
    bbt_ib = len(out)
    if ansi:
        out += page([struct.pack("<IIHH", b, ib, cb, 1) for b, ib, cb in sorted(bbt_entries)], 12, 0x80)
    else:
        out += page([struct.pack("<QQHHI", b, ib, cb, 1, 0) for b, ib, cb in sorted(bbt_entries)], 24, 0x80)
    out[0:4] = b"!BDN"
    out[8:10] = b"SM"
    if ansi:
        struct.pack_into("<HHBB", out, 10, 14, 19, 1, 1)
        struct.pack_into("<I", out, 168, len(out))
        struct.pack_into("<II", out, 184, 0x1000, nbt_ib)
        struct.pack_into("<II", out, 192, 0x1002, bbt_ib)
        out[461] = 2 if encrypt == "cyclic" else (1 if encrypt else 0)
    else:
        struct.pack_into("<HHBB", out, 10, 23, 19, 1, 1)
        struct.pack_into("<Q", out, 184, len(out))
        struct.pack_into("<QQ", out, 216, 0x1000, nbt_ib)
        struct.pack_into("<QQ", out, 232, 0x1002, bbt_ib)
        out[513] = 2 if encrypt == "cyclic" else (1 if encrypt else 0)
    with open(path, "wb") as f:
        f.write(out)
