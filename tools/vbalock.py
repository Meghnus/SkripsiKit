"""Make the distributed SkripsiKit.dotm: scrub the Windows user name out of the VBA project and lock the
project for viewing with a password. Pure Python (olefile only reads; the compound file is rewritten here
because the PROJECT stream grows).

Only the packaging path uses this (tools/package.py). dist/SkripsiKit.dotm used by the tests stays unlocked.

References: MS-OVBA 2.4.1 (compression), 2.3.1.15-17 (CMG/DPB/GC), 2.4.3 (data encryption),
2.4.4 (password hash), MS-CFB (compound file).
"""
import hashlib
import io
import os
import re
import secrets
import struct
import sys
import zipfile
from pathlib import Path

import olefile

ROOT = Path(__file__).resolve().parents[1]
PASSWORD_FILE = ROOT / ".superpowers" / "vba-password.txt"
BIN_NAME = "word/vbaProject.bin"
# The Windows user name of the build machine (it sits in VBA paths such as C:\Users\<name>\...); read at
# build time so the source never names it.
SCRUB_NAME = (os.environ.get("SK_SCRUB_USER") or os.environ.get("USERNAME") or "user").encode("ascii")
SCRUB_TO = b"Meghnus"
# The compiled cache stream VBA/_VBA_PROJECT also carries the path (UTF-16LE, inside length-prefixed
# structures with absolute offsets), so there only a same-length substitution is safe.
CACHE_TO = (b"Owner" + b"_" * len(SCRUB_NAME))[:len(SCRUB_NAME)]
ZERO_ID = "{00000000-0000-0000-0000-000000000000}"   # MS-OVBA 2.3.1.16: required with a password hash


# ---------------------------------------------------------------- MS-OVBA 2.4.1 decompression
def ovba_decompress(data: bytes) -> bytes:
    if not data or data[0] != 1:
        raise ValueError("bad compressed container signature")
    out = bytearray()
    pos = 1
    while pos < len(data):
        hdr = struct.unpack_from("<H", data, pos)[0]
        size = (hdr & 0x0FFF) + 3
        compressed = bool(hdr & 0x8000)
        end = min(pos + size, len(data))
        pos += 2
        chunk_start = len(out)
        if not compressed:
            out += data[pos:pos + 4096]
            pos = end
            continue
        while pos < end:
            flags = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= end:
                    break
                if not (flags >> bit) & 1:
                    out.append(data[pos])
                    pos += 1
                else:
                    tok = struct.unpack_from("<H", data, pos)[0]
                    pos += 2
                    diff = len(out) - chunk_start
                    bits = max((diff - 1).bit_length(), 4)
                    length = (tok & (0xFFFF >> bits)) + 3
                    offset = (tok >> (16 - bits)) + 1
                    for _ in range(length):
                        out.append(out[-offset])
        pos = end
    return bytes(out)


# ---------------------------------------------------------------- MS-OVBA 2.4.3 data encryption
def _id_key(project_id: str) -> int:
    return sum(project_id.encode("ascii")) & 0xFF


def ovba_encrypt(data: bytes, project_id: str, seed: int, ignored: bytes | None = None) -> bytes:
    version = 2
    proj_key = _id_key(project_id)
    enc = bytearray([seed, seed ^ version, seed ^ proj_key])
    u1, e1, e2 = proj_key, enc[2], enc[1]
    ign_len = (seed & 6) // 2
    if ignored is None:
        ignored = secrets.token_bytes(ign_len)
    assert len(ignored) == ign_len
    for b in list(ignored) + list(struct.pack("<I", len(data))) + list(data):
        c = (b ^ ((e2 + u1) & 0xFF)) & 0xFF
        enc.append(c)
        e2, e1, u1 = e1, c, b
    return bytes(enc)


def ovba_decrypt(enc: bytes) -> tuple[int, int, bytes, bytes]:
    """-> (seed, proj_key, ignored, data)"""
    seed = enc[0]
    proj_key = enc[2] ^ seed
    u1, e1, e2 = proj_key, enc[2], enc[1]
    plain = bytearray()
    for c in enc[3:]:
        b = (c ^ ((e2 + u1) & 0xFF)) & 0xFF
        plain.append(b)
        e2, e1, u1 = e1, c, b
    ign_len = (seed & 6) // 2
    n = struct.unpack_from("<I", plain, ign_len)[0]
    return seed, proj_key, bytes(plain[:ign_len]), bytes(plain[ign_len + 4:ign_len + 4 + n])


def _encode_nulls(raw: bytes) -> tuple[int, bytes]:
    """MS-OVBA 2.4.4.2 -> (grbit as int, bytes with 0x00 replaced by 0x01). Bit set = byte was not null."""
    grbit, enc = 0, bytearray()
    for i, b in enumerate(raw):
        if b == 0:
            enc.append(1)
        else:
            enc.append(b)
            grbit |= 1 << i
    return grbit, bytes(enc)


def password_hash_data(password: str, key: bytes | None = None) -> bytes:
    """Password Hash Data Structure (MS-OVBA 2.4.4.1), 29 bytes."""
    key = key or secrets.token_bytes(4)
    h = hashlib.sha1(password.encode("ascii") + key).digest()
    gk, key_nn = _encode_nulls(key)
    gh, hash_nn = _encode_nulls(h)
    grbit = gk | (gh << 4)                       # 4 bits key + 20 bits hash = 24 bits
    return b"\xff" + struct.pack("<I", grbit)[:3] + key_nn + hash_nn + b"\x00"


def check_password_hash(data: bytes, password: str) -> bool:
    key_nn = data[4:8]
    grbit = int.from_bytes(data[1:4], "little")
    key = bytes(key_nn[i] if (grbit >> i) & 1 else 0 for i in range(4))
    h = hashlib.sha1(password.encode("ascii") + key).digest()
    hash_nn = data[8:28]
    got = bytes(hash_nn[i] if (grbit >> (4 + i)) & 1 else 0 for i in range(20))
    return got == h


# ---------------------------------------------------------------- MS-OVBA 2.4.1 compression
def ovba_compress(data: bytes) -> bytes:
    out = bytearray([1])
    for cs in range(0, max(len(data), 1), 4096):
        chunk = data[cs:cs + 4096]
        body = bytearray()
        pos = 0
        while pos < len(chunk):
            flag_at = len(body)
            body.append(0)
            flags = 0
            for bit in range(8):
                if pos >= len(chunk):
                    break
                bits = max((pos - 1).bit_length(), 4) if pos else 4
                max_len = (0xFFFF >> bits) + 3
                best_len = best_off = 0
                if pos >= 1:
                    lo = max(0, pos - (1 << bits))
                    for cand in range(pos - 1, lo - 1, -1):
                        n = 0
                        while n < max_len and pos + n < len(chunk) and chunk[cand + n] == chunk[pos + n]:
                            n += 1
                        if n > best_len:
                            best_len, best_off = n, pos - cand
                            if n == max_len:
                                break
                if best_len >= 3:
                    tok = ((best_off - 1) << (16 - bits)) | (best_len - 3)
                    body += struct.pack("<H", tok)
                    flags |= 1 << bit
                    pos += best_len
                else:
                    body.append(chunk[pos])
                    pos += 1
            body[flag_at] = flags
        if len(body) < 4096:
            out += struct.pack("<H", 0xB000 | (len(body) + 2 - 3)) + body
        else:                                               # incompressible: raw chunk, padded
            out += struct.pack("<H", 0x3000 | 4095) + chunk.ljust(4096, bytes([0]))
    return bytes(out)


# ---------------------------------------------------------------- dir stream records (MS-OVBA 2.3.4)
def _walk_dir(dec: bytes):
    """Yield (id, start, end) of the top-level records of the decompressed dir stream up to PROJECTMODULES;
    a REFERENCECONTROL record spans its whole nested structure."""
    pos = 0
    while pos + 6 <= len(dec):
        rid = struct.unpack_from("<H", dec, pos)[0]
        if rid == 0x0009:                      # PROJECTVERSION: Id, Reserved(4), Major(4), Minor(2)
            end = pos + 12
        elif rid == 0x002F:                    # REFERENCECONTROL
            end = _control_end(dec, pos)
        else:
            end = pos + 6 + struct.unpack_from("<I", dec, pos + 2)[0]
        yield rid, pos, end
        if rid == 0x000F:                      # PROJECTMODULES: module records follow
            return
        pos = end


def _control_end(dec: bytes, pos: int) -> int:
    p = pos + 2
    size_tw = struct.unpack_from("<I", dec, p)[0]
    p += 4 + size_tw
    if struct.unpack_from("<H", dec, p)[0] == 0x0016:              # optional NameRecordExtended
        p += 6 + struct.unpack_from("<I", dec, p + 2)[0]
        p += 2 + 4 + struct.unpack_from("<I", dec, p + 2)[0]       # Reserved(0x003E), SizeOfNameUnicode, name
    p += 2                                                          # Reserved3 (0x0030)
    size_ext = struct.unpack_from("<I", dec, p)[0]
    return p + 4 + size_ext


def _rewrite_control(rec: bytes, old: bytes, new: bytes) -> bytes:
    """Replace old by new inside both libid strings of a REFERENCECONTROL record and fix their size fields."""
    p = 2
    size_tw = struct.unpack_from("<I", rec, p)[0]
    tw = rec[p + 4:p + 4 + size_tw]
    n = struct.unpack_from("<I", tw, 0)[0]
    tw = struct.pack("<I", len(tw[4:4 + n].replace(old, new))) + tw[4:4 + n].replace(old, new) + tw[4 + n:]
    p += 4 + size_tw
    mid_start = p                           # optional NameRecordExtended + Reserved3, copied
    if struct.unpack_from("<H", rec, p)[0] == 0x0016:
        p += 6 + struct.unpack_from("<I", rec, p + 2)[0]
        p += 2 + 4 + struct.unpack_from("<I", rec, p + 2)[0]
    p += 2
    mid = rec[mid_start:p]
    size_ext = struct.unpack_from("<I", rec, p)[0]
    ex = rec[p + 4:p + 4 + size_ext]
    n = struct.unpack_from("<I", ex, 0)[0]
    lib = ex[4:4 + n].replace(old, new)
    ex = struct.pack("<I", len(lib)) + lib + ex[4 + n:]
    return (rec[:2] + struct.pack("<I", len(tw)) + tw + mid + struct.pack("<I", len(ex)) + ex
            + rec[p + 4 + size_ext:])


def scrub_dir_stream(dir_comp: bytes) -> bytes:
    """Replace the user name in the REFERENCECONTROL libids of the dir stream (any length: sizes are fixed
    up) and recompress. The result must decompress to the original text with only the name replaced."""
    before = ovba_decompress(dir_comp)
    if SCRUB_NAME not in before:
        return dir_comp
    out = bytearray()
    last = 0
    for rid, start, end in _walk_dir(before):
        if rid == 0x002F and SCRUB_NAME in before[start:end]:
            out += before[last:start] + _rewrite_control(before[start:end], SCRUB_NAME, SCRUB_TO)
            last = end
    out += before[last:]
    after = bytes(out)
    if SCRUB_NAME in after or after.count(SCRUB_TO) != before.count(SCRUB_NAME) + before.count(SCRUB_TO):
        raise RuntimeError("user name found outside REFERENCECONTROL libids")
    comp = ovba_compress(after)
    if ovba_decompress(comp) != after:
        raise RuntimeError("dir stream recompression round trip failed")
    return comp


# ---------------------------------------------------------------- PROJECT stream lock
def lock_project_stream(project: bytes, password: str, visibility: int = 0xFF, state: int = 1) -> bytes:
    text = project.decode("latin-1")
    m = re.search(r'^ID="(\{[0-9A-Fa-f-]+\})"', text, re.M)
    if not m:
        raise RuntimeError("PROJECT has no ID line")
    text = text.replace(m.group(0), f'ID="{ZERO_ID}"', 1)
    proj_id = ZERO_ID

    def enc(data: bytes) -> str:
        return ovba_encrypt(data, proj_id, secrets.randbelow(256)).hex().upper()

    for tag, data in (("CMG", struct.pack("<I", state)),
                      ("DPB", password_hash_data(password)),
                      ("GC", bytes([visibility]))):
        text, n = re.subn(rf'^{tag}="[0-9A-Fa-f]*"', f'{tag}="{enc(data)}"', text, flags=re.M)
        if n != 1:
            raise RuntimeError(f"PROJECT has no {tag} line")
    return text.encode("latin-1")


def project_state(project: bytes) -> dict:
    """Decode CMG/DPB/GC of a PROJECT stream: {'state': int, 'has_password': bool, 'visibility': int}."""
    text = project.decode("latin-1")
    out = {}
    for tag in ("CMG", "DPB", "GC"):
        m = re.search(rf'^{tag}="([0-9A-Fa-f]*)"', text, re.M)
        out[tag] = ovba_decrypt(bytes.fromhex(m.group(1)))[3] if m else None
    return {"state": struct.unpack("<I", out["CMG"])[0],
            "has_password": out["DPB"] is not None and len(out["DPB"]) == 29,
            "visibility": out["GC"][0],
            "dpb": out["DPB"]}


# ---------------------------------------------------------------- compound file writer (MS-CFB v3)
_FREE, _EOC, _FATSECT, _NOSTREAM = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF


class _Node:
    def __init__(self, name, kind, clsid=b"\0" * 16, state=0, ctime=0, mtime=0, data=b""):
        self.name, self.kind, self.clsid, self.state = name, kind, clsid, state
        self.ctime, self.mtime, self.data = ctime, mtime, data
        self.children = []
        self.left = self.right = self.child = _NOSTREAM
        self.color = 1
        self.start, self.size = _EOC, 0


def _sort_key(n):
    return (len(n.name), n.name.upper())


def _link_tree(parent):
    kids = sorted(parent.children, key=_sort_key)
    if not kids:
        return
    depth_max = len(kids).bit_length()           # levels of a median-split tree
    perfect = (len(kids) + 1) & len(kids) == 0

    def build(lo, hi, depth):
        if lo > hi:
            return None
        mid = (lo + hi + 1) // 2
        n = kids[mid]
        n.color = 0 if (not perfect and depth == depth_max) else 1     # red leaves on the incomplete level
        l, r = build(lo, mid - 1, depth + 1), build(mid + 1, hi, depth + 1)
        n.left = l.sid if l else _NOSTREAM
        n.right = r.sid if r else _NOSTREAM
        return n

    # sids must exist before linking: assigned by caller in a first pass
    top = build(0, len(kids) - 1, 1)
    parent.child = top.sid


def write_cfb(ole: olefile.OleFileIO, replace: dict) -> bytes:
    """Rewrite the compound file read by ole, with streams in `replace` ({'A/B': bytes}) swapped."""
    sec, msec, cutoff = 512, 64, 4096
    root = _Node("Root Entry", 5, clsid=_clsid_bytes(ole.root.clsid))
    stores = {"": root}
    for path in sorted(ole.listdir(streams=False, storages=True), key=len):
        e = ole.direntries[_sid(ole, path)]
        n = _Node(path[-1], 1, _clsid_bytes(e.clsid), e.dwUserFlags, e.createTime, e.modifyTime)
        stores["/".join(path)] = n
        stores["/".join(path[:-1])].children.append(n)
    for path in ole.listdir(streams=True, storages=False):
        key = "/".join(path)
        e = ole.direntries[_sid(ole, path)]
        data = replace.get(key, None)
        if data is None:
            data = ole.openstream(path).read()
        n = _Node(path[-1], 2, _clsid_bytes(e.clsid), e.dwUserFlags, e.createTime, e.modifyTime, data)
        stores["/".join(path[:-1])].children.append(n)

    # directory order: breadth-first so sids are fixed, then link trees
    order = [root]
    queue = [root]
    while queue:
        p = queue.pop(0)
        for c in sorted(p.children, key=_sort_key):
            order.append(c)
            if c.kind == 1:
                queue.append(c)
    for i, n in enumerate(order):
        n.sid = i
    for n in order:
        if n.kind in (1, 5):
            _link_tree(n)
    root.color = 1

    # ministream + big streams
    mini, minifat = bytearray(), []
    big = []
    for n in order:
        if n.kind != 2:
            continue
        n.size = len(n.data)
        if n.size == 0:
            n.start = _EOC
        elif n.size < cutoff:
            n.start = len(mini) // msec
            cnt = -(-n.size // msec)
            minifat += [n.start + i + 1 for i in range(cnt - 1)] + [_EOC]
            mini += n.data + b"\0" * (cnt * msec - n.size)
        else:
            big.append(n)
    root.size = len(mini)

    def nsec(nbytes):
        return -(-nbytes // sec)

    n_dir = nsec(len(order) * 128 if len(order) % 4 == 0 else (len(order) + 4 - len(order) % 4) * 128)
    n_minifat = nsec(len(minifat) * 4)
    n_mini = nsec(len(mini))
    n_big = sum(nsec(n.size) for n in big)
    n_other = n_dir + n_minifat + n_mini + n_big
    n_fat = 1
    while n_fat * 128 < n_other + n_fat:
        n_fat += 1
    if n_fat > 109:
        raise RuntimeError("compound file too large for header DIFAT")

    fat = [_FREE] * (n_fat * 128)
    nxt = 0

    def alloc(count):
        nonlocal nxt
        s = nxt
        for i in range(count):
            fat[s + i] = s + i + 1 if i < count - 1 else _EOC
        nxt += count
        return s

    dir_start = alloc(n_dir)
    minifat_start = alloc(n_minifat) if n_minifat else _EOC
    mini_start = alloc(n_mini) if n_mini else _EOC
    root.start = mini_start
    for n in big:
        n.start = alloc(nsec(n.size))
    fat_start = nxt
    for i in range(n_fat):
        fat[fat_start + i] = _FATSECT
    nxt += n_fat

    # serialise
    entries = bytearray()
    for n in order:
        name = n.name.encode("utf-16-le") + b"\0\0"
        entries += name.ljust(64, b"\0")
        entries += struct.pack("<HBB", len(name), n.kind, n.color)
        entries += struct.pack("<III", n.left, n.right, n.child)
        entries += n.clsid + struct.pack("<I", n.state) + struct.pack("<QQ", n.ctime, n.mtime)
        entries += struct.pack("<IQ", n.start, n.size)
    free = b"\x00" * 68 + struct.pack("<III", _NOSTREAM, _NOSTREAM, _NOSTREAM) + b"\x00" * 48
    while len(entries) % (4 * 128):
        entries += free

    body = bytearray()
    body += entries.ljust(n_dir * sec, b"\0")
    mf = struct.pack(f"<{len(minifat)}I", *minifat) if minifat else b""
    body += mf.ljust(n_minifat * sec, b"\xff")
    body += bytes(mini).ljust(n_mini * sec, b"\0")
    for n in big:
        body += n.data.ljust(nsec(n.size) * sec, b"\0")
    body += struct.pack(f"<{len(fat)}I", *fat)

    difat = [fat_start + i for i in range(n_fat)] + [_FREE] * (109 - n_fat)
    hdr = bytearray(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 16)
    hdr += struct.pack("<HHHHH6x", 0x3E, 3, 0xFFFE, 9, 6)
    hdr += struct.pack("<IIIIIIIII", 0, n_fat, dir_start, 0, cutoff, minifat_start, n_minifat, _EOC, 0)
    hdr += struct.pack("<109I", *difat)
    assert len(hdr) == 512
    return bytes(hdr) + bytes(body)


def _sid(ole, path):
    return ole._find(path) if hasattr(ole, "_find") else ole._find("/".join(path))


def _clsid_bytes(s):
    import uuid
    return uuid.UUID(s).bytes_le if s else b"\0" * 16


# ---------------------------------------------------------------- driver
def get_password() -> str:
    env = os.environ.get("SK_VBA_PASSWORD")
    if env:
        return env
    if PASSWORD_FILE.exists():
        return PASSWORD_FILE.read_text(encoding="ascii").strip()
    PASSWORD_FILE.parent.mkdir(exist_ok=True)
    alphabet = "abcdefghjkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    pw = "".join(secrets.choice(alphabet) for _ in range(24))
    PASSWORD_FILE.write_text(pw + "\n", encoding="ascii")
    return pw


def protect_bin(vba_bin: bytes, password: str) -> bytes:
    ole = olefile.OleFileIO(io.BytesIO(vba_bin))
    dir_new = scrub_dir_stream(ole.openstream("VBA/dir").read())
    project_new = lock_project_stream(ole.openstream("PROJECT").read(), password)
    cache = ole.openstream("VBA/_VBA_PROJECT").read()
    pat, rep = SCRUB_NAME.decode().encode("utf-16-le"), CACHE_TO.decode().encode("utf-16-le")
    assert len(SCRUB_NAME) == len(CACHE_TO)
    out = write_cfb(ole, {"VBA/dir": dir_new, "PROJECT": project_new,
                          "VBA/_VBA_PROJECT": cache.replace(pat, rep).replace(SCRUB_NAME, CACHE_TO)})
    ole.close()
    return out


def make_locked_dotm(src: Path, dst: Path, password: str | None = None) -> Path:
    password = password or get_password()
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == BIN_NAME:
                data = protect_bin(data, password)
            zout.writestr(info, data, compress_type=info.compress_type)
    return dst


def find_user_name(path: Path, needle: str = SCRUB_NAME.decode()) -> list[str]:
    """Hits of needle (ASCII and UTF-16LE, case-insensitive) in every member of a zip and, for the dotm's
    vbaProject.bin, in its decompressed dir stream."""
    hits = []
    pats = [needle.encode("ascii").lower(), needle.encode("utf-16-le").lower()]

    def scan(label, blob):
        low = blob.lower()
        for p in pats:
            if p in low:
                hits.append(label)
                return

    with zipfile.ZipFile(path) as z:
        for info in z.infolist():
            blob = z.read(info.filename)
            scan(info.filename, blob)
            if info.filename.endswith("vbaProject.bin"):
                ole = olefile.OleFileIO(io.BytesIO(blob))
                for p in ole.listdir():
                    s = ole.openstream(p).read()
                    scan(info.filename + "!" + "/".join(p), s)
                    if p == ["VBA", "dir"]:
                        scan(info.filename + "!VBA/dir(decompressed)", ovba_decompress(s))
                ole.close()
    return hits


if __name__ == "__main__":
    src = Path(sys.argv[1])
    dst = Path(sys.argv[2])
    make_locked_dotm(src, dst)
    print(dst)
