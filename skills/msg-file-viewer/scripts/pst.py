"""Reader for Outlook .pst and .ost data files (MS-PST), Python 3.9+ standard library only.

Reads ANSI (Outlook 97-2002), Unicode (Outlook 2003 and later) and 4K-page (Outlook 2013+ .ost) files,
with no, "compressible" or "high" (cyclic) encryption. Every email, calendar item, contact and task becomes ordinary
email bytes (see outlook.build_message), tagged with its folder path.

Read-only: the file is opened read-only and never changed.
"""
try:
    import mmap
except ImportError:  # some sandboxed Pythons (Pyodide) have no mmap
    mmap = None
import os
import struct
import zlib

import outlook as ol

# Decode table for NDB_CRYPT_PERMUTE ("compressible encryption"), the mpbbI part of mpbbCrypt in MS-PST.
_DECODE = bytes([71,241,180,230,11,106,114,72,133,78,158,235,226,248,148,83,224,187,160,2,232,90,9,171,219,227,186,198,124,195,16,221,57,5,150,48,245,55,96,130,140,201,19,74,107,29,243,251,143,38,151,202,145,23,1,196,50,45,110,49,149,255,217,35,209,0,94,121,220,68,59,26,40,197,97,87,32,144,61,131,185,67,190,103,210,70,66,118,192,109,91,126,178,15,22,41,60,169,3,84,13,218,93,223,246,183,199,98,205,141,6,211,105,92,134,214,20,247,165,102,117,172,177,233,69,33,112,12,135,159,116,164,34,76,111,191,31,86,170,46,179,120,51,80,176,163,146,188,207,25,28,167,99,203,30,77,62,75,27,155,79,231,240,238,173,58,181,89,4,234,64,85,37,81,229,122,137,56,104,82,123,252,39,174,215,189,250,7,244,204,142,95,239,53,156,132,43,21,213,119,52,73,182,18,10,127,113,136,253,157,24,65,125,147,216,88,44,206,254,36,175,222,184,54,200,161,128,166,153,152,168,47,14,129,101,115,228,194,162,138,212,225,17,208,8,139,42,242,237,154,100,63,193,108,249,236])
# mpbbR and mpbbS parts of mpbbCrypt (MS-PST 5.1), used with mpbbI by NDB_CRYPT_CYCLIC ("high" encryption).
_CYC_R = bytes([65, 54, 19, 98, 168, 33, 110, 187, 244, 22, 204, 4, 127, 100, 232, 93, 30, 242, 203, 42, 116, 197, 94, 53, 210, 149, 71, 158, 150, 45, 154, 136, 76, 125, 132, 63, 219, 172, 49, 182, 72, 95, 246, 196, 216, 57, 139, 231, 35, 59, 56, 142, 200, 193, 223, 37, 177, 32, 165, 70, 96, 78, 156, 251, 170, 211, 86, 81, 69, 124, 85, 0, 7, 201, 43, 157, 133, 155, 9, 160, 143, 173, 179, 15, 99, 171, 137, 75, 215, 167, 21, 90, 113, 102, 66, 191, 38, 74, 107, 152, 250, 234, 119, 83, 178, 112, 5, 44, 253, 89, 58, 134, 126, 206, 6, 235, 130, 120, 87, 199, 141, 67, 175, 180, 28, 212, 91, 205, 226, 233, 39, 79, 195, 8, 114, 128, 207, 176, 239, 245, 40, 109, 190, 48, 77, 52, 146, 213, 14, 60, 34, 50, 229, 228, 249, 159, 194, 209, 10, 129, 18, 225, 238, 145, 131, 118, 227, 151, 230, 97, 138, 23, 121, 164, 183, 220, 144, 122, 92, 140, 2, 166, 202, 105, 222, 80, 26, 17, 147, 185, 82, 135, 88, 252, 237, 29, 55, 73, 27, 106, 224, 41, 51, 153, 189, 108, 217, 148, 243, 64, 84, 111, 240, 198, 115, 184, 214, 62, 101, 24, 68, 31, 221, 103, 16, 241, 12, 25, 236, 174, 3, 161, 20, 123, 169, 11, 255, 248, 163, 192, 162, 1, 247, 46, 188, 36, 104, 117, 13, 254, 186, 47, 181, 208, 218, 61])
_CYC_S = bytes([20, 83, 15, 86, 179, 200, 122, 156, 235, 101, 72, 23, 22, 21, 159, 2, 204, 84, 124, 131, 0, 13, 12, 11, 162, 98, 168, 118, 219, 217, 237, 199, 197, 164, 220, 172, 133, 116, 214, 208, 167, 155, 174, 154, 150, 113, 102, 195, 99, 153, 184, 221, 115, 146, 142, 132, 125, 165, 94, 209, 93, 147, 177, 87, 81, 80, 128, 137, 82, 148, 79, 78, 10, 107, 188, 141, 127, 110, 71, 70, 65, 64, 68, 1, 17, 203, 3, 63, 247, 244, 225, 169, 143, 60, 58, 249, 251, 240, 25, 48, 130, 9, 46, 201, 157, 160, 134, 73, 238, 111, 77, 109, 196, 45, 129, 52, 37, 135, 27, 136, 170, 252, 6, 161, 18, 56, 253, 76, 66, 114, 100, 19, 55, 36, 106, 117, 119, 67, 255, 230, 180, 75, 54, 92, 228, 216, 53, 61, 69, 185, 44, 236, 183, 49, 43, 41, 7, 104, 163, 14, 105, 123, 24, 158, 33, 57, 190, 40, 26, 91, 120, 245, 35, 202, 42, 176, 175, 62, 254, 4, 140, 231, 229, 152, 50, 149, 211, 246, 74, 232, 166, 234, 233, 243, 213, 47, 112, 32, 242, 31, 5, 103, 173, 85, 16, 206, 205, 227, 39, 59, 218, 186, 215, 194, 38, 212, 145, 29, 210, 28, 34, 51, 248, 250, 241, 90, 239, 207, 144, 182, 139, 181, 189, 192, 191, 8, 151, 30, 108, 226, 97, 224, 198, 193, 89, 171, 187, 88, 222, 95, 223, 96, 121, 126, 178, 138])


def _decrypt_cyclic(data, key):
    """NDB_CRYPT_CYCLIC from MS-PST 5.1. key is the low 32 bits of the block id."""
    w = ((key ^ (key >> 16)) & 0xFFFF)
    out = bytearray(data)
    r, s, i = _CYC_R, _CYC_S, _DECODE
    for n, b in enumerate(out):
        lo, hi = w & 0xFF, (w >> 8) & 0xFF
        b = r[(b + lo) & 0xFF]
        b = s[(b + hi) & 0xFF]
        b = i[(b - hi) & 0xFF]
        out[n] = (b - lo) & 0xFF
        w = (w + 1) & 0xFFFF
    return bytes(out)

NID_TYPE_NORMAL_FOLDER = 0x02
NID_TYPE_SEARCH_FOLDER = 0x03
NID_TYPE_NORMAL_MESSAGE = 0x04
NID_TYPE_ATTACHMENT = 0x05
NID_MESSAGE_STORE = 0x21
NID_ROOT_FOLDER = 0x122
NID_RECIPIENT_TABLE = 0x692
NID_ATTACHMENT_TABLE = 0x671

PR_ATTACH_DATA_OBJ = 0x3701


# Folders and item types Outlook keeps for itself; they hold no mail a person wrote or received.
SYSTEM_FOLDERS = {"personmetadata", "recipient cache", "freebusy data", "conversation action settings",
                  "quick step settings", "externalcontacts", "yammer root", "files", "gal contacts", "organizational contacts",
                  "companycontacts", "spooler queue", "shortcuts", "views", "common views", "finder", "search root",
                  "ipm_common_views", "ipm_views", "schedule", "tracked mail processing", "reminders", "to-do search",
                  "deferred action"}
SYSTEM_CLASSES = ("IPM.ABCHPERSON", "IPM.MICROSOFT.SCHEDULEDATA.FREEBUSY", "IPM.CONFIGURATION", "IPM.EXTENDEDRULE",
                  "IPM.MICROSOFT.FOLDERDESIGN", "IPM.NETWORK", "IPM.MICROSOFT.CONVERSATIONACTION")


class PstError(Exception):
    """The file can't be read as a .pst/.ost; the message says why."""


class PstFile:
    def __init__(self, path):
        self.path = path
        self.f = open(path, "rb")
        size = os.fstat(self.f.fileno()).st_size
        if size < 1024:
            raise PstError("the file is too small to be an Outlook data file (it may be cut short)")
        try:
            self.m = mmap.mmap(self.f.fileno(), 0, access=mmap.ACCESS_READ)
        except (AttributeError, OSError, ValueError):  # no mmap here: read the file instead
            self.m = self.f.read()
        m = self.m
        if m[:4] != b"!BDN":
            raise PstError("not an Outlook data file")
        self.client = m[8:10]
        ver = struct.unpack_from("<H", m, 10)[0]
        self.ver = ver
        self.warnings = []
        if ver in (14, 15):
            self.unicode, self.page = False, 512
            self.nbt = struct.unpack_from("<I", m, 188)[0]
            self.bbt = struct.unpack_from("<I", m, 196)[0]
            self.crypt = m[461]
        elif ver in (21, 23, 36, 37):
            self.unicode = True
            self.page = 4096 if ver in (36, 37) else 512
            self.nbt = struct.unpack_from("<Q", m, 224)[0]
            self.bbt = struct.unpack_from("<Q", m, 240)[0]
            self.crypt = m[513]
        else:
            raise PstError(f"unknown Outlook data file version ({ver})")
        if self.crypt not in (0, 1, 2, 0x10):
            raise PstError(f"unknown encryption method ({self.crypt})")
        self.size = size
        self.blocks = {}
        self.nodes = {}
        self._seen_pages = set()
        self._load_bt(self.bbt, is_nbt=False, depth=0)
        self._load_bt(self.nbt, is_nbt=True, depth=0)
        if not self.nodes:
            raise PstError("the file's index is empty or damaged")
        self._names = {}

    # ------------------------------------------------------------------ NDB layer
    def _load_bt(self, ib, is_nbt, depth):
        if depth > 32 or ib <= 0 or ib + self.page > self.size or ib in self._seen_pages:
            # a damaged index page can point back at itself or a parent: visit each page once
            self.warnings.append("Part of the file's index is damaged; some items may be missing.")
            return
        self._seen_pages.add(ib)
        m, page = self.m, self.page
        if page == 4096:
            c_ent, _max = struct.unpack_from("<HH", m, ib + 4056)
            cb_ent, c_level = m[ib + 4060], m[ib + 4061]
            area = 4056
        elif self.unicode:
            c_ent, _max, cb_ent, c_level = m[ib + 488], m[ib + 489], m[ib + 490], m[ib + 491]
            area = 488
        else:
            c_ent, _max, cb_ent, c_level = m[ib + 496], m[ib + 497], m[ib + 498], m[ib + 499]
            area = 496
        if cb_ent == 0 or c_ent * cb_ent > area:
            self.warnings.append("Part of the file's index is damaged; some items may be missing.")
            return
        for i in range(c_ent):
            o = ib + i * cb_ent
            if c_level > 0:
                child = struct.unpack_from("<Q", m, o + 16)[0] if self.unicode else struct.unpack_from("<I", m, o + 8)[0]
                self._load_bt(child, is_nbt, depth + 1)
            elif is_nbt:
                if self.unicode:
                    nid, bid_data, bid_sub, parent = struct.unpack_from("<QQQI", m, o)
                    nid &= 0xFFFFFFFF
                else:
                    nid, bid_data, bid_sub, parent = struct.unpack_from("<IIII", m, o)
                self.nodes[nid] = (bid_data, bid_sub, parent)
            else:
                if self.unicode:
                    bid, bib, cb = struct.unpack_from("<QQH", m, o)
                    inflated = struct.unpack_from("<H", m, o + 18)[0] if page == 4096 else cb
                else:
                    bid, bib, cb = struct.unpack_from("<IIH", m, o)
                    inflated = cb
                self.blocks[bid & ~1] = (bib, cb, inflated)

    def _block(self, bid):
        ent = self.blocks.get(bid & ~1)
        if ent is None:
            raise PstError("a data block is missing")
        ib, cb, inflated = ent
        if ib + cb > self.size:
            raise PstError("a data block is outside the file (file cut short?)")
        data = self.m[ib:ib + cb]
        if self.page == 4096 and ((inflated and inflated != cb) or data[:2] == b"\x78\x9c"):
            try:
                data = zlib.decompress(data)
            except zlib.error:
                if inflated and inflated != cb:
                    raise PstError("a compressed data block is damaged")
        if not (bid & 2) and self.crypt == 1:
            data = data.translate(_DECODE)
        elif not (bid & 2) and self.crypt == 2:
            data = _decrypt_cyclic(data, bid & 0xFFFFFFFF)
        return data

    def _data_blocks(self, bid, depth=0):
        """All data blocks of a node, in order (a heap needs them separate)."""
        if bid == 0:
            return []
        if not (bid & 2):
            return [self._block(bid)]
        if depth > 4:
            raise PstError("a data tree is too deep (damaged file?)")
        b = self._block(bid)
        btype, level, c_ent = b[0], b[1], struct.unpack_from("<H", b, 2)[0]
        if btype != 1:
            raise PstError("unexpected block type in a data tree")
        size = 8 if self.unicode else 4
        ids = [struct.unpack_from("<Q" if self.unicode else "<I", b, 8 + i * size)[0] for i in range(c_ent)]
        out = []
        for i in ids:
            if level == 1:
                out.append(self._block(i))
            else:
                out.extend(self._data_blocks(i, depth + 1))
        return out

    def _subnodes(self, bid, depth=0):
        """Subnode tree -> {nid: (bid_data, bid_sub)}."""
        out = {}
        if bid == 0 or depth > 4:
            return out
        b = self._block(bid)
        btype, level, c_ent = b[0], b[1], struct.unpack_from("<H", b, 2)[0]
        if btype != 2:
            raise PstError("unexpected block type in a subnode tree")
        if self.unicode:
            hdr, esz = 8, (24 if level == 0 else 16)
        else:
            hdr, esz = 4, (12 if level == 0 else 8)
        for i in range(c_ent):
            o = hdr + i * esz
            if self.unicode:
                nid = struct.unpack_from("<Q", b, o)[0] & 0xFFFFFFFF
                if level == 0:
                    out[nid] = struct.unpack_from("<QQ", b, o + 8)
                else:
                    out.update(self._subnodes(struct.unpack_from("<Q", b, o + 8)[0], depth + 1))
            else:
                nid = struct.unpack_from("<I", b, o)[0]
                if level == 0:
                    out[nid] = struct.unpack_from("<II", b, o + 4)
                else:
                    out.update(self._subnodes(struct.unpack_from("<I", b, o + 4)[0], depth + 1))
        return out

    # ------------------------------------------------------------------ LTP layer
    def node(self, bid_data, bid_sub):
        return Node(self, self._data_blocks(bid_data), bid_sub)

    def node_by_nid(self, nid):
        ent = self.nodes.get(nid)
        if not ent:
            return None
        return self.node(ent[0], ent[1])

    # ------------------------------------------------------------------ messaging layer
    def folder_name(self, nid):
        if nid in self._names:
            return self._names[nid]
        name = ""
        try:
            n = self.node_by_nid(nid)
            if n is not None:
                name = n.pc().str(ol.PR_DISPLAY_NAME)
        except (PstError, struct.error, IndexError, KeyError):
            name = ""
        self._names[nid] = name
        return name

    def folder_path(self, nid):
        parts, seen = [], set()
        while nid and nid not in seen and nid != NID_ROOT_FOLDER:
            seen.add(nid)
            ent = self.nodes.get(nid)
            if not ent:
                break
            parts.append(self.folder_name(nid))
            nid = ent[2]
        parts = [p.replace("/", "-") for p in reversed(parts) if p]
        # Outlook's own top folders: "Top of Personal Folders" / "Top of Information Store" / "Root - Mailbox" / IPM_SUBTREE
        while parts and (parts[0].lower().startswith(("top of ", "root - ")) or parts[0] == "IPM_SUBTREE"):
            parts = parts[1:]
        return "/".join(parts)

    def summary(self):
        w = list(self.warnings)
        return {"file": os.path.basename(self.path), "format": self.format_name(), "warnings": w}

    def format_name(self):
        kind = ".ost" if self.client == b"SO" else ".pst"
        return f"{kind} ({'Unicode' if self.unicode else 'ANSI, Outlook 97-2002'}{', 4K pages' if self.page == 4096 else ''})"

    def iter_messages(self):
        """Yield (folder_path, eml_bytes or None, error or None) for every item, folder by folder."""
        items = [(nid, ent) for nid, ent in self.nodes.items() if nid & 0x1F == NID_TYPE_NORMAL_MESSAGE]
        items.sort(key=lambda x: (self.folder_path(x[1][2]), x[0]))
        self.skipped_system = 0
        for nid, (bid_data, bid_sub, parent) in items:
            folder = self.folder_path(parent)
            if folder.rsplit("/", 1)[-1].lower() in SYSTEM_FOLDERS:
                self.skipped_system += 1
                continue
            try:
                d = self.message_dict(bid_data, bid_sub, folder)
                if (d.get("msg_class") or "").upper().startswith(SYSTEM_CLASSES):
                    self.skipped_system += 1
                    continue
                yield folder, ol.build_message(d), None
            except Exception as e:  # noqa: BLE001 - one damaged item must not stop the file
                yield folder, None, f"damaged item ({e.__class__.__name__}: {str(e)[:120]})"

    def message_dict(self, bid_data, bid_sub, folder="", depth=0):
        n = self.node(bid_data, bid_sub)
        props = n.pc()
        recips = []
        if NID_RECIPIENT_TABLE in n.subs:
            try:
                recips = n.sub_node(NID_RECIPIENT_TABLE).tc_rows(props.codec)
            except (PstError, struct.error, IndexError, KeyError):
                recips = []
        atts = []
        for snid in sorted(k for k in n.subs if k & 0x1F == NID_TYPE_ATTACHMENT):
            try:
                an = n.sub_node(snid)
                ap = an.pc(props.codec)
                obj = ap.raw(PR_ATTACH_DATA_OBJ)
                if ap.p.get(PR_ATTACH_DATA_OBJ, (0,))[0] == ol.PT_OBJECT and isinstance(obj, (bytes, bytearray)) \
                        and len(obj) >= 4:
                    inner_nid = struct.unpack_from("<I", obj)[0]
                    method = ap.int(ol.PR_ATTACH_METHOD, 1)
                    if method == ol.ATTACH_EMBEDDED_MSG and inner_nid in an.subs and depth < 6:
                        b1, b2 = an.subs[inner_nid]
                        sub = self.message_dict(b1, b2, "", depth + 1)
                        atts.append(ol.attachment_from_props(ap, message=sub))
                        continue
                    atts.append(ol.attachment_from_props(ap, data=b""))
                    continue
                atts.append(ol.attachment_from_props(ap, data=ap.bin(ol.PR_ATTACH_DATA)))
            except (PstError, struct.error, IndexError, KeyError):
                atts.append({"name": "unreadable-attachment.bin", "type": "", "data": b""})
        d = ol.message_dict(props, recips, atts, props.codec, folder)
        ol.unwrap_smime(d)
        return d


class Node:
    """A node's data blocks plus its subnodes; reads heap allocations, property contexts and tables."""

    def __init__(self, pst, blocks, bid_sub):
        self.pst = pst
        self.blocks = blocks
        self.subs = pst._subnodes(bid_sub) if bid_sub else {}

    def sub_node(self, nid):
        b1, b2 = self.subs[nid]
        return self.pst.node(b1, b2)

    # heap-on-node
    def heap(self, hid):
        if hid == 0:
            return b""
        idx = (hid >> 5) & 0x7FF
        blk = (hid >> 16) & 0xFFFF
        if blk >= len(self.blocks) or idx == 0:
            raise PstError("bad heap reference")
        b = self.blocks[blk]
        ib_map = struct.unpack_from("<H", b, 0)[0]
        c_alloc = struct.unpack_from("<H", b, ib_map)[0]
        if idx > c_alloc:
            raise PstError("bad heap reference")
        start, end = struct.unpack_from("<HH", b, ib_map + 4 + (idx - 1) * 2)
        return b[start:end]

    def hnid(self, value):
        """Heap allocation or subnode data for an HNID."""
        if value == 0:
            return b""
        if value & 0x1F == 0:
            return self.heap(value)
        if value in self.subs:
            b1, b2 = self.subs[value]
            return b"".join(self.pst._data_blocks(b1))
        return b""

    def _bth(self, hid):
        h = self.heap(hid)
        if len(h) < 8 or h[0] != 0xB5:
            raise PstError("bad B-tree on heap")
        cb_key, cb_ent, levels = h[1], h[2], h[3]
        root = struct.unpack_from("<I", h, 4)[0]
        out = []
        self._bth_walk(root, levels, cb_key, cb_ent, out, 0)
        return out

    def _bth_walk(self, hid, level, cb_key, cb_ent, out, depth):
        if hid == 0 or depth > 8:
            return
        d = self.heap(hid)
        if level > 0:
            step = cb_key + 4
            for o in range(0, len(d) - step + 1, step):
                self._bth_walk(struct.unpack_from("<I", d, o + cb_key)[0], level - 1, cb_key, cb_ent, out, depth + 1)
        else:
            step = cb_key + cb_ent
            for o in range(0, len(d) - step + 1, step):
                out.append((d[o:o + cb_key], d[o + cb_key:o + step]))

    def pc(self, codec_hint=None):
        """Property context -> outlook.Props."""
        b0 = self.blocks[0] if self.blocks else b""
        if len(b0) < 12 or b0[2] != 0xEC or b0[3] != 0xBC:
            raise PstError("not a property context")
        root = struct.unpack_from("<I", b0, 4)[0]
        props = {}
        for key, ent in self._bth(root):
            pid = struct.unpack_from("<H", key)[0]
            t, val = struct.unpack_from("<HI", ent)
            if pid >= 0x8000 or t & 0x1000:
                continue
            try:
                props[pid] = (t, self._value(t, val, ent))
            except (PstError, struct.error, IndexError):
                continue
        p = ol.Props(props)
        cp = p.int(ol.PR_INTERNET_CPID) or p.int(ol.PR_MESSAGE_CODEPAGE)
        p.codec = ol.codec_for_cpid(cp) if cp else (codec_hint or "cp1252")
        return p

    def _value(self, t, val, ent):
        if t in (ol.PT_SHORT,):
            return struct.unpack_from("<h", ent, 2)[0]
        if t in (ol.PT_LONG, ol.PT_ERROR):
            return struct.unpack_from("<i", ent, 2)[0]
        if t == ol.PT_BOOLEAN:
            return 1 if ent[2] else 0
        if t == ol.PT_FLOAT:
            return struct.unpack_from("<f", ent, 2)[0]
        data = self.hnid(val)
        if t in (ol.PT_I8, ol.PT_SYSTIME, ol.PT_CURRENCY):
            return struct.unpack_from("<q", data)[0] if len(data) >= 8 else None
        if t in (ol.PT_DOUBLE, ol.PT_APPTIME):
            return struct.unpack_from("<d", data)[0] if len(data) >= 8 else None
        return data  # strings, binary, object (nid + size), clsid

    def tc_rows(self, codec="cp1252"):
        """Table context -> list of outlook.Props, one per row."""
        b0 = self.blocks[0] if self.blocks else b""
        if len(b0) < 12 or b0[2] != 0xEC or b0[3] != 0x7C:
            raise PstError("not a table")
        info = self.heap(struct.unpack_from("<I", b0, 4)[0])
        if info[0] != 0x7C:
            raise PstError("bad table header")
        c_cols = info[1]
        _i4, _i2, i1, ibm = struct.unpack_from("<HHHH", info, 2)
        hnid_rows = struct.unpack_from("<I", info, 14)[0]
        cols = []
        for c in range(c_cols):
            o = 22 + c * 8
            tag, ib, cb, ibit = struct.unpack_from("<IHBB", info, o)
            cols.append((tag & 0xFFFF, tag >> 16, ib, cb, ibit))
        row_size = ibm
        if hnid_rows == 0 or row_size == 0:
            return []
        if hnid_rows & 0x1F == 0:
            chunks = [self.heap(hnid_rows)]
        else:
            if hnid_rows not in self.subs:
                return []
            chunks = self.pst._data_blocks(self.subs[hnid_rows][0])
        rows = []
        for chunk in chunks:
            for r in range(len(chunk) // row_size):
                row = chunk[r * row_size:(r + 1) * row_size]
                props = {}
                for t, pid, ib, cb, ibit in cols:
                    if pid >= 0x8000 or t & 0x1000:
                        continue
                    if i1 + ibit // 8 >= len(row) or not (row[i1 + ibit // 8] & (0x80 >> (ibit % 8))):
                        continue
                    cell = row[ib:ib + cb]
                    try:
                        if t in (ol.PT_LONG, ol.PT_ERROR):
                            v = struct.unpack_from("<i", cell)[0]
                        elif t == ol.PT_SHORT:
                            v = struct.unpack_from("<h", cell)[0]
                        elif t == ol.PT_BOOLEAN:
                            v = 1 if cell[0] else 0
                        elif t in (ol.PT_I8, ol.PT_SYSTIME, ol.PT_CURRENCY):
                            v = struct.unpack_from("<q", cell)[0]
                        elif t in (ol.PT_DOUBLE, ol.PT_APPTIME):
                            v = struct.unpack_from("<d", cell)[0]
                        elif t == ol.PT_FLOAT:
                            v = struct.unpack_from("<f", cell)[0]
                        else:
                            v = self.hnid(struct.unpack_from("<I", cell)[0])
                    except (PstError, struct.error, IndexError):
                        continue
                    props[pid] = (t, v)
                rows.append(ol.Props(props, codec))
        return rows
