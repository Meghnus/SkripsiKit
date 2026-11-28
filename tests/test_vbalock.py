"""The distributed add-in: VBA project locked for viewing and no Windows user name inside (tools/vbalock.py).
Pure Python (no Word); Word-side checks (Protection = 1, ribbon callbacks) were run by hand per build."""
import io
import sys
import zipfile

import olefile
import pytest

from conftest import DOTM, ROOT

sys.path.insert(0, str(ROOT / "tools"))
import vbalock  # noqa: E402

PW = "Test-Password-123"


@pytest.fixture(scope="module")
def locked(tmp_path_factory):
    out = tmp_path_factory.mktemp("locked") / "SkripsiKit.dotm"
    vbalock.make_locked_dotm(DOTM, out, PW)
    return out


def _ole(path):
    with zipfile.ZipFile(path) as z:
        return olefile.OleFileIO(io.BytesIO(z.read("word/vbaProject.bin")))


def test_no_user_name_in_locked_dotm(locked):
    assert vbalock.find_user_name(locked) == []


def test_packaged_zip_has_no_user_name():
    zp = ROOT / "dist" / "SkripsiKit-portable.zip"
    if not zp.exists():
        pytest.skip("run python tools/package.py first")
    with zipfile.ZipFile(zp) as z:
        dotm = io.BytesIO(z.read("SkripsiKit/SkripsiKit.dotm"))
    tmp = zp.parent / "locked" / "_zipcheck.dotm"
    tmp.parent.mkdir(exist_ok=True)
    tmp.write_bytes(dotm.getvalue())
    try:
        assert vbalock.find_user_name(tmp) == []
        st = vbalock.project_state(_ole(tmp).openstream("PROJECT").read())
        assert st["state"] & 1 and st["has_password"]
    finally:
        tmp.unlink()


def test_project_stream_is_protected(locked):
    st = vbalock.project_state(_ole(locked).openstream("PROJECT").read())
    assert st["state"] & 1                       # fUserProtected: locked for viewing
    assert st["has_password"]
    assert vbalock.check_password_hash(st["dpb"], PW)
    assert not vbalock.check_password_hash(st["dpb"], PW + "x")
    assert PW.encode() not in _ole(locked).openstream("PROJECT").read()


def test_unlocked_build_stays_unlocked():
    st = vbalock.project_state(_ole(DOTM).openstream("PROJECT").read())
    assert st["state"] == 0 and not st["has_password"]


def test_rewrite_keeps_every_other_stream(locked):
    a, b = _ole(DOTM), _ole(locked)
    assert sorted(a.listdir(True, True)) == sorted(b.listdir(True, True))
    changed = [p for p in a.listdir(True, False) if a.openstream(p).read() != b.openstream(p).read()]
    assert set(map(tuple, changed)) <= {("PROJECT",), ("VBA", "dir"), ("VBA", "_VBA_PROJECT")}
    assert ("PROJECT",) in set(map(tuple, changed))


def test_dir_stream_path_rewritten_with_consistent_sizes(locked):
    a = vbalock.ovba_decompress(_ole(DOTM).openstream("VBA/dir").read())
    b = vbalock.ovba_decompress(_ole(locked).openstream("VBA/dir").read())
    assert vbalock.SCRUB_NAME not in b
    assert b"C:\Users\Meghnus\AppData\Local\Temp\VBE\MSForms.exd" in b
    assert len(b) == len(a) + a.count(vbalock.SCRUB_NAME) * (len(vbalock.SCRUB_TO) - len(vbalock.SCRUB_NAME))
    ids_a = [r for r, _, _ in vbalock._walk_dir(a)]
    ids_b = [r for r, _, _ in vbalock._walk_dir(b)]
    assert ids_a == ids_b and ids_b[-1] == 0x000F          # whole reference table parses, ends at PROJECTMODULES
    # every REFERENCECONTROL's nested sizes match its content
    for rid, s0, e0 in vbalock._walk_dir(b):
        if rid == 0x002F:
            assert e0 == vbalock._control_end(b, s0)
    tail_a = a[[s for r, s, _ in vbalock._walk_dir(a) if r == 0x000F][0]:]
    tail_b = b[[s for r, s, _ in vbalock._walk_dir(b) if r == 0x000F][0]:]
    assert tail_a == tail_b                                  # module records untouched


def test_compression_round_trip():
    raw = vbalock.ovba_decompress(_ole(DOTM).openstream("VBA/dir").read())
    assert vbalock.ovba_decompress(vbalock.ovba_compress(raw)) == raw
    noise = bytes((i * 7919 + i // 3) % 251 for i in range(9000))
    assert vbalock.ovba_decompress(vbalock.ovba_compress(noise)) == noise


def test_other_zip_members_unchanged(locked):
    with zipfile.ZipFile(DOTM) as a, zipfile.ZipFile(locked) as b:
        assert a.namelist() == b.namelist()
        for n in a.namelist():
            if n != "word/vbaProject.bin":
                assert a.read(n) == b.read(n), n


def test_encryption_round_trip():
    for seed in (0, 7, 0x15, 0xFF):
        enc = vbalock.ovba_encrypt(b"\x01\x00\x00\x00", vbalock.ZERO_ID, seed)
        s, key, _, data = vbalock.ovba_decrypt(enc)
        assert (s, key, data) == (seed, vbalock._id_key(vbalock.ZERO_ID), b"\x01\x00\x00\x00")
    # MS-OVBA 2.4.3.2 example: ProjectProtectionState "no protection" for the zero GUID is not given with
    # that GUID, so check the spec's own sample bytes decode to length 4 / data 0
    spec = bytes.fromhex("0705D8E3D8EDDBF1DBF1DBF1DBF1")
    assert vbalock.ovba_decrypt(spec)[3] == b"\x00\x00\x00\x00"


def test_password_hash_data_is_29_bytes_and_null_free():
    for _ in range(50):
        d = vbalock.password_hash_data("abc")
        assert len(d) == 29 and d[0] == 0xFF and d[-1] == 0
        assert vbalock.check_password_hash(d, "abc")
