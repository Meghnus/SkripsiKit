"""Real-Word scenarios of the EYD checker (plan Tasks 39 and 40): bubble, live check, focus (A, B),
Word underline from the exclude .lex (C) and right-click menus (D), plus the BLOCKING customUI14 gate row of
tests/manual-checklist.md.

    python tools/videoqa/eyd_realword.py OUT_DIR [--build] [--install | --dotm PATH] [--only A,B,C,D]
                                         [--idle-max-wait S] [--ui-errors-reg "KEY|VALUE"] [--no-dummy]
    python tools/videoqa/eyd_realword.py OUT_DIR --dry-run

Exit codes: 0 every check passed; 1 a check failed; 2 aborted (input we did not send, a foreign Word, Word
did not start as expected); 3 pre-flight refused (nothing was changed); 4 void (foreign input found after
the final wait of scenario B); 5 nothing failed, but some checks could not be measured (see verdict.json).

Safety (house rules, brief of Tasks 39/40):
* Pre-flight refuses to start (exit 3) when any WINWORD.EXE runs, the PC was not idle >= 60 s within
  --idle-max-wait, free RAM < 2 GB, AccessVBOM is present, or the crash backup of an earlier run cannot be
  restored (a Word is alive). A restorable crash backup is restored first.
* .superpowers/word.lock is held for the whole Word part.
* Snapshot before, restore after: the registry keys Proofing Tools\\1.0\\Office, Word\\Options, Keyboard
  Layout\\Preload and \\Substitutes (and --ui-errors-reg), byte for byte; settings.json, the exclude .lex and
  the user's own EYD files (kamus-saya.tsv, kandidat.tsv), byte for byte (sha256 checked). Normal.dotm is
  hashed (and its mtime kept) before and after; it is never written. A crash backup of all of it is written
  to %TEMP% before the first change and restored by the next run, only when no WINWORD.EXE is alive.
  The registry is restored only when no WINWORD.EXE is alive; otherwise the backup stays and the run fails.
* AutoCorrect.ReplaceText is off for the run (Spike 1 finding 4) and "Check spelling as you type" is on only
  in scenarios C and D; both are put back over COM before Quit (and by the registry restore after it).
* Word is started from the shell with /x /w; 15 s after its window appears it must have exactly one blank
  document and no modal window, else the launch aborts. Only that Word (its pid) is ever touched.
* That Word gets the hidden harness's crash guard (tools/crashguard.py, attach_guard) and its WER restart is
  removed: the intermittent VBE7 DEP fault of this machine is repaired and recorded per launch
  (crashguard.dep_repairs, with the thunk's caller) instead of a BEX64 crash, an abort and a "Recovered"
  Word (bex report 2026-11-23). SK_NO_CRASHGUARD=1 runs unguarded. checks.<launch>.crashguard: "fail" on a
  repair (printed as REPAIRED lines; it would have been a user-visible crash) or a guard-terminated Word,
  "unmeasured" when the guard was not attached / not running before Quit or the WER restart was not removed.
  Timings of A and B carry measured_under_debugger (compare with SK_NO_CRASHGUARD=1).
* Keys and mouse go only through vq.Input (foreground must be our Word), via spike1.Keys / spike2.Acts,
  which stop on input we did not send; the first send of a launch waits for idle >= 60 s unless the last
  input of the session was our own send.
* Product macros run over COM from a worker thread; the main thread watches for modal windows of our Word,
  records their text and closes them (vbadialog.close_message, no real input).
* --install runs installer/install.ps1 (it refuses while any Word runs). --dotm tests a build without
  installing it: the STARTUP SkripsiKit.dotm is unloaded in our Word process only, after checking that the
  loaded template's folder is Word's STARTUP folder; it is never deleted, and every launch records that the
  STARTUP copy is loaded again at Word start.
* Every Word is quit with Saved = True on all documents and templates; only our own pid is killed when it
  does not exit within 30 s. Afterwards: no WINWORD of ours, AccessVBOM absent, no new .asd / ~WRA newer
  than the run start, keyboard layout list unchanged.

The pure parts (pre-flight decision, snapshot/restore, crash backup, judges) have offline tests in
tests/test_eyd_realword.py. --dry-run runs every pre-flight check and the snapshot/restore round trips on
temp copies (files in a temp folder, registry under HKCU\\Software\\SkripsiKitTest) without starting Word,
and prints the plan.
"""
from __future__ import annotations

import argparse
import base64
import ctypes
import datetime as dt
import gc
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import winreg
from ctypes import wintypes
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
SPIKES = ROOT / "docs" / "research" / "eyd" / "spikes" / "probes"
for _p in (ROOT / "tools", HERE):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import vq  # noqa: E402

HKCU = winreg.HKEY_CURRENT_USER
APPDATA = Path(os.environ.get("APPDATA", ""))
NORMAL = APPDATA / "Microsoft" / "Templates" / "Normal.dotm"
SETTINGS = APPDATA / "SkripsiKit" / "settings.json"
LEX = APPDATA / "Microsoft" / "UProof" / "ExcludeDictionaryID0421.lex"
USER_EYD = [APPDATA / "SkripsiKit" / "eyd" / "kamus-saya.tsv", APPDATA / "SkripsiKit" / "eyd" / "kandidat.tsv"]
REG_KEYS = [r"Software\Microsoft\Shared Tools\Proofing Tools\1.0\Office",
            r"Software\Microsoft\Office\16.0\Word\Options",
            r"Keyboard Layout\Preload",
            r"Keyboard Layout\Substitutes"]
SEC_KEY = r"Software\Microsoft\Office\16.0\Word\Security"
TEST_ROOT = r"Software\SkripsiKitTest"
CRASH_BACKUP = Path(tempfile.gettempdir()) / "skripsikit-eyd-rw-backup.json"
DUMMY_BAS = HERE / "eyd_rw_dummy.bas"
GIB = 1024 ** 3
IDLE_NEEDED_S = 60.0
RAM_NEEDED = 2 * GIB
PROFILE = '{"base":"umum"}'

EXIT_OK, EXIT_FAIL, EXIT_ABORT, EXIT_REFUSED, EXIT_VOID, EXIT_UNMEASURED = 0, 1, 2, 3, 4, 5

TEXT_A = "Hasil resiko tinggi dan data di analisis ."
TYPED_B = "abcdefghij" * 20                     # 200 characters, no space: no AutoCorrect, no word end
SPELL_PAIRS = [("Ignore All", "Add to Dictionary"), ("Abaikan Semua", "Tambahkan ke Kamus")]
CUT_NAMES = ("Cut", "Potong")
BUBBLE_MS = 300
X_AFTER_LEFT_MS = 100
HIDE_MS = 1500
TICK_MAX_MS = 50.0
SETTLE_MAX_S = 8.0      # after an edit: wait at most this long for a fresh model entry (a re-check needs idle
                        # 700 ms, 1 s OnTime ticks with whole-second resolution, 1.5 s scan gap; polled, not slept)
CONTROL_WORD = "qxzvwk"  # scenario C: a word the id-ID speller always flags (positive control, inserted over COM)
PROOF_S = 15.0          # Word's background speller: SpellingErrors is polled this long for the expected words
TEXT_C = "Hasil dimana ini. Dimana lagi."
TEXT_C4 = "Hasil analisa ini. Analisa lagi."   # launch 4 (LEX_WORDS): words Word accepts without the .lex
ADD_WAIT_S = 25.0       # launch 4: the consent's refresh tick comes 6 s after the click (modEydLive REFRESH_S)
REMOVE_WAIT_S = 15.0    # launch 4: the withdrawal is only recorded (info)
LANG_ID = 1057          # wdIndonesian


# ====================================================================== registry snapshot / restore
adv = ctypes.WinDLL("advapi32")
adv.RegQueryValueExW.argtypes = [wintypes.HKEY, wintypes.LPCWSTR, ctypes.c_void_p, ctypes.POINTER(wintypes.DWORD),
                                 ctypes.c_void_p, ctypes.POINTER(wintypes.DWORD)]
adv.RegSetValueExW.argtypes = [wintypes.HKEY, wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p,
                               wintypes.DWORD]


def _raw_value(key, name: str) -> tuple[int, bytes]:
    """(type, raw bytes) of one value, exactly as stored (no str/int conversion)."""
    typ, size = wintypes.DWORD(), wintypes.DWORD(0)
    h = wintypes.HKEY(key.handle)
    rc = adv.RegQueryValueExW(h, name, None, ctypes.byref(typ), None, ctypes.byref(size))
    if rc != 0:
        raise OSError(rc, f"RegQueryValueExW {name!r}")
    buf = ctypes.create_string_buffer(max(size.value, 1))
    rc = adv.RegQueryValueExW(h, name, None, ctypes.byref(typ), buf, ctypes.byref(size))
    if rc != 0:
        raise OSError(rc, f"RegQueryValueExW {name!r}")
    return typ.value, buf.raw[:size.value]


def _set_raw(key, name: str, typ: int, data: bytes) -> None:
    buf = ctypes.create_string_buffer(data, max(len(data), 1))
    rc = adv.RegSetValueExW(wintypes.HKEY(key.handle), name, 0, typ, buf, len(data))
    if rc != 0:
        raise OSError(rc, f"RegSetValueExW {name!r}")


def reg_snapshot(path: str, hive=HKCU) -> dict:
    """{exists, values: {name: [type, hex]}, subkeys: {name: snapshot}} of a key and everything below it."""
    try:
        key = winreg.OpenKey(hive, path, 0, winreg.KEY_READ)
    except FileNotFoundError:
        return {"exists": False}
    with key:
        nsub, nval, _ = winreg.QueryInfoKey(key)
        values = {}
        for i in range(nval):
            name = winreg.EnumValue(key, i)[0]
            typ, data = _raw_value(key, name)
            values[name] = [typ, data.hex()]
        subs = [winreg.EnumKey(key, i) for i in range(nsub)]
    return {"exists": True, "values": values, "subkeys": {s: reg_snapshot(path + "\\" + s, hive) for s in subs}}


def reg_delete_tree(path: str, hive=HKCU) -> bool:
    try:
        with winreg.OpenKey(hive, path, 0, winreg.KEY_READ) as key:
            subs = [winreg.EnumKey(key, i) for i in range(winreg.QueryInfoKey(key)[0])]
    except FileNotFoundError:
        return False
    for s in subs:
        reg_delete_tree(path + "\\" + s, hive)
    winreg.DeleteKey(hive, path)
    return True


def reg_restore(path: str, snap: dict, hive=HKCU) -> list[str]:
    """Make the key equal to its snapshot (values byte for byte, extra values and subkeys removed, a key
    that did not exist removed). Returns what was changed."""
    changed: list[str] = []
    if not snap.get("exists"):
        if reg_delete_tree(path, hive):
            changed.append(f"deleted {path}")
        return changed
    with winreg.CreateKeyEx(hive, path, 0, winreg.KEY_ALL_ACCESS) as key:
        nsub, nval, _ = winreg.QueryInfoKey(key)
        now = [winreg.EnumValue(key, i)[0] for i in range(nval)]
        subs_now = [winreg.EnumKey(key, i) for i in range(nsub)]
        for name in now:
            if name not in snap["values"]:
                winreg.DeleteValue(key, name)
                changed.append(f"{path}: deleted {name!r}")
        for name, (typ, hexdata) in snap["values"].items():
            want = (typ, bytes.fromhex(hexdata))
            try:
                have = _raw_value(key, name)
            except OSError:
                have = None
            if have != want:
                _set_raw(key, name, *want)
                changed.append(f"{path}: set {name!r}")
    for s in subs_now:
        if s not in snap["subkeys"]:
            reg_delete_tree(path + "\\" + s, hive)
            changed.append(f"deleted {path}\\{s}")
    for s, sub in snap["subkeys"].items():
        changed += reg_restore(path + "\\" + s, sub, hive)
    return changed


# ====================================================================== files
def sha(p: Path) -> str | None:
    return hashlib.sha256(p.read_bytes()).hexdigest() if p.exists() else None


def file_snapshot(paths) -> dict[str, str | None]:
    """{path: base64 bytes, or None when the file is absent}"""
    return {str(p): (base64.b64encode(Path(p).read_bytes()).decode("ascii") if Path(p).exists() else None)
            for p in paths}


def files_match(snap: dict[str, str | None]) -> bool:
    """Every file is byte for byte as in its snapshot (None = absent). Review M4: an empty file (base64 "")
    is present, not absent."""
    return all(sha(Path(p)) == (hashlib.sha256(base64.b64decode(b)).hexdigest() if b is not None else None)
               for p, b in snap.items())


def file_restore(snap: dict[str, str | None]) -> list[str]:
    """Write every file back byte for byte (delete one that was absent); returns what was changed. Raises
    when a file does not read back identical."""
    changed = []
    for path, b64 in snap.items():
        p = Path(path)
        if b64 is None:
            if p.exists():
                p.unlink()
                changed.append(f"deleted {p}")
            continue
        data = base64.b64decode(b64)
        if not p.exists() or p.read_bytes() != data:
            p.parent.mkdir(parents=True, exist_ok=True)
            tmp = p.with_name(p.name + ".skrw-tmp")
            tmp.write_bytes(data)
            os.replace(tmp, p)
            changed.append(f"restored {p}")
        if hashlib.sha256(p.read_bytes()).digest() != hashlib.sha256(data).digest():
            raise OSError(f"{p} does not read back identical after restore")
    return changed


# ====================================================================== crash backup
def write_crash_backup(path: Path, reg: dict[str, dict], files: dict[str, str | None], hive_root: str = "HKCU") -> None:
    data = {"version": 1, "created": dt.datetime.now().isoformat(timespec="seconds"), "pid": os.getpid(),
            "hive": hive_root, "reg": reg, "files": files}
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(data), encoding="utf-8")
    os.replace(tmp, path)


def read_crash_backup(path: Path) -> dict | None:
    """The backup, None when there is none; ValueError when it is unreadable."""
    if not path.exists():
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        raise ValueError(f"crash backup {path} unreadable: {exc}") from exc
    if data.get("version") != 1 or not isinstance(data.get("reg"), dict) or not isinstance(data.get("files"), dict):
        raise ValueError(f"crash backup {path} has an unknown format")
    return data


def crash_backup_state(path: Path, word_alive: bool) -> str:
    """none | restorable | blocked (a Word is alive) | corrupt"""
    try:
        data = read_crash_backup(path)
    except ValueError:
        return "corrupt"
    if data is None:
        return "none"
    return "blocked" if word_alive else "restorable"


def restore_crash_backup(path: Path, word_alive, hive=HKCU) -> list[str]:
    """Restore registry and files of a crash backup, verify, delete it. Never while a Word is alive."""
    data = read_crash_backup(path)
    if data is None:
        return []
    if word_alive():
        raise RuntimeError("crash backup not restored: a WINWORD.EXE is alive")
    changed = []
    for key, snap in data["reg"].items():
        changed += reg_restore(key, snap, hive)
        if reg_snapshot(key, hive) != snap:
            raise RuntimeError(f"crash backup: registry key {key} differs after restore")
    changed += file_restore(data["files"])
    path.unlink()
    return changed


# ====================================================================== pre-flight
class MEMORYSTATUSEX(ctypes.Structure):
    _fields_ = [("dwLength", wintypes.DWORD), ("dwMemoryLoad", wintypes.DWORD), ("ullTotalPhys", ctypes.c_ulonglong),
                ("ullAvailPhys", ctypes.c_ulonglong), ("ullTotalPageFile", ctypes.c_ulonglong),
                ("ullAvailPageFile", ctypes.c_ulonglong), ("ullTotalVirtual", ctypes.c_ulonglong),
                ("ullAvailVirtual", ctypes.c_ulonglong), ("ullAvailExtendedVirtual", ctypes.c_ulonglong)]


def free_ram() -> int:
    m = MEMORYSTATUSEX(dwLength=ctypes.sizeof(MEMORYSTATUSEX))
    ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(m))
    return int(m.ullAvailPhys)


def word_pids() -> set[int]:
    from vbom import word_pids as _wp
    return _wp()


def vbom_present() -> bool:
    try:
        with winreg.OpenKey(HKCU, SEC_KEY) as k:
            winreg.QueryValueEx(k, "AccessVBOM")
            return True
    except OSError:
        return False


def preflight_decision(words, idle_s: float, ram: int, backup: str, vbom: bool,
                       idle_needed: float = IDLE_NEEDED_S, ram_needed: int = RAM_NEEDED) -> list[str]:
    """Reasons to refuse the run (empty list = go). Pure: every input is a measured fact."""
    why = []
    if words:
        why.append(f"WINWORD.EXE is running (pid {', '.join(str(p) for p in sorted(words))}): close every Word first")
    if idle_s < idle_needed:
        why.append(f"PC not idle for {idle_needed:g} s (last input {idle_s:.0f} s ago): leave keyboard and mouse alone")
    if ram < ram_needed:
        why.append(f"free RAM {ram / GIB:.1f} GB < {ram_needed / GIB:.0f} GB")
    if backup == "blocked":
        why.append(f"a crash backup of an earlier run ({CRASH_BACKUP}) cannot be restored while a Word is alive")
    elif backup == "corrupt":
        why.append(f"the crash backup {CRASH_BACKUP} is unreadable: inspect it by hand")
    if vbom:
        why.append(r"AccessVBOM is set (HKCU\...\Word\Security): a build or test run left it; remove it first")
    return why


def gather_preflight(idle_max_wait: float) -> dict:
    words = word_pids()
    try:
        idle = vq.wait_user_idle(IDLE_NEEDED_S, 0 if words else idle_max_wait)
    except vq.UserActive:
        idle = vq.idle_ms() / 1000.0
    return {"words": sorted(words), "idle_s": idle, "ram": free_ram(),
            "backup": crash_backup_state(CRASH_BACKUP, bool(words)), "vbom": vbom_present()}


# ====================================================================== judges (pure)
def judge_bubble_geometry(bubble: tuple | None, caret: tuple | None, tol: int = 2) -> dict:
    """The bubble's top lies within one line height (the caret height) below the caret bottom.
    Rectangles are screen pixels (left, top, right, bottom)."""
    if not bubble:
        return {"status": "fail", "why": "no bubble window"}
    if not caret or caret[3] - caret[1] <= 0:
        return {"status": "unmeasured", "why": "no caret rectangle from GetGUIThreadInfo"}
    line = caret[3] - caret[1]
    gap = bubble[1] - caret[3]
    ok = -tol <= gap <= line + tol
    return {"status": "pass" if ok else "fail", "gap_px": gap, "line_px": line,
            "left_offset_px": bubble[0] - caret[0]}


def apply_button_point(client: tuple, dpi: int, links_visible: bool = True) -> tuple[int, int]:
    """Centre of btnApply in screen pixels from the bubble's client rectangle, following frmEydBubble.Arrange:
    margin 12 pt, gap 6 pt, buttons 80 x 21 pt in a row from the left, the link row (15 pt) under them."""
    s = dpi / 72.0
    links = 15.0 if links_visible else 0.0
    x = client[0] + round((12 + 40) * s)
    y = client[3] - round((12 + links + 6 + 10.5) * s)
    return int(x), int(y)


def _sub_index(names: list[str], part: list[str]) -> int:
    n = len(part)
    for i in range(len(names) - n + 1):
        if names[i:i + n] == part:
            return i
    return -1


def judge_menu(names: list[str], ours: list[str], mode: str, spell_pairs=SPELL_PAIRS, cut_names=CUT_NAMES) -> dict:
    """Order of a context menu (UIA item names top to bottom). mode "text": our items are the first items;
    "spell": Word's spelling items (Ignore All + Add to Dictionary) are listed, ours follow that block
    directly and come before Cut, else "wrong menu"; "auto": "spell" when Word's spelling items are in the
    menu, else "text"; "probe": record only."""
    res: dict = {"names": names, "ours": ours, "mode": mode}
    spell_any = any(a in names and b in names for a, b in spell_pairs)
    menu = "spell" if (mode == "spell" or (mode == "auto" and spell_any)) else "text"
    res["menu"] = menu
    i = _sub_index(names, ours) if ours else -1
    res["ours_at"] = i
    cut = next((k for k, n in enumerate(names) if n in cut_names), None)
    res["cut_at"] = cut
    if mode == "probe":
        res["status"] = "info"
        res["ours_shown"] = i >= 0
        return res
    if not ours:
        res.update(status="fail", why="no expected items (no finding cached at the right-click)")
        return res
    if menu == "spell":
        if not spell_any:
            res.update(status="fail", why="wrong menu: Word's spelling items are not listed (plain text menu opened)")
            return res
        if i < 0:
            res.update(status="fail", why="our items are missing or not in order")
            return res
        block = names[:i]
        if not any(a in block and b in block for a, b in spell_pairs):
            res.update(status="fail", why="our items are not below Word's spelling block")
            return res
        if any(n in cut_names for n in block):
            res.update(status="fail", why="Cut comes before our items")
            return res
    else:
        if i != 0:
            res.update(status="fail", why="our items are not the first items" if i > 0 else "our items missing")
            return res
    if cut is not None and cut < i + len(ours):
        res.update(status="fail", why="Cut is above our items")
        return res
    res["directly_before_cut"] = cut == i + len(ours)
    res["status"] = "pass"
    return res


def judge_spelling(errors: list[str] | None, present=(), absent=()) -> dict:
    """SpellingErrors expectations, case sensitive (the .lex holds both case forms). None: the speller was not
    called (the text is not id-ID), so nothing was measured (an empty list would pass any "absent")."""
    if errors is None:
        return {"status": "unmeasured", "why": "SpellingErrors not called: the range is not id-ID (speller guard)",
                "errors": None}
    missing = [w for w in present if w not in errors]
    unexpected = [w for w in absent if w in errors]
    return {"status": "pass" if not missing and not unexpected else "fail", "errors": errors,
            "missing": missing, "unexpected": unexpected}


def judge_bubble_ms(at_b1: int, earlier_gone: bool, pos: int, teks: str | None, ms: int | None, b: int,
                    limit: int = BUBBLE_MS) -> dict:
    """Scenario A: the walk stood just right of the word (b + 1) with no bubble left from an earlier finding,
    the next Left put the caret on the word's end (b) where the product sees "resiko", and the bubble showed
    within limit ms of that key's tick."""
    base = {"at_b1": at_b1, "sel": pos, "teks": teks, "ms_after_entering_key": ms, "limit": limit}
    if at_b1 != b + 1 or pos != b:
        return {"status": "fail", "why": "the walk did not stop just before and on the word's end", **base}
    if not earlier_gone:
        return {"status": "fail", "why": "earlier bubble still shown at b+1", **base}
    if teks != "resiko":
        return {"status": "fail", "why": "no 'resiko' finding at the caret", **base}
    if ms is None:
        return {"status": "fail", "why": "bubble not shown after the key that entered the word", **base}
    return {"status": "pass" if ms <= limit else "fail", **base}


LEX_WORDS = ("analisa", "Analisa")   # launch 4: Word flags "dimana" even without the .lex (run 4), not these (Spike 3)


def consent_path(facts: dict | None) -> str:
    """Who listed the words after the consent (pure, ruling RW1-4): "refresh" when the add-in's refresh was
    armed by the click and had run when they were first seen listed; "word" when Word listed them before or
    without that refresh."""
    f = facts or {}
    rms, lms = f.get("refresh_ms"), f.get("listed_ms")
    if f.get("refresh_armed") and rms is not None and lms is not None and rms <= lms:
        return "refresh"
    return "word"


def judge_no_restart(before: list[str] | None, after: list[str] | None, control: str,
                     forced: list[str] | None = None, facts: dict | None = None,
                     at_launch: dict | None = None) -> dict:
    """Scenario C, launch 4 (rulings RW1-2, RW1-4): the underline appears without a Word restart and without
    harness help. Word started with a .lex holding none of the add-in's entries (at_launch, read from the file
    before the launch, must agree): before the consent the LEX_WORDS forms are not flagged while the control
    word is. After the consent from the add-in (eyd.lexToggle) both forms and the control are listed within
    the wait with no harness SpellingChecked: pass, by Word itself or by the add-in's refresh (path, from
    facts: refresh_armed, refresh_ran, refresh_ms, listed_ms). The refresh is recorded, not required. forced:
    SpellingErrors after the harness's own SpellingChecked = False, taken only when nothing listed them:
    listed then is a fail. No pass without the control and the "not flagged before" observation."""
    f = facts or {}
    out = {"before": before, "errors": after, "forced": forced, "refresh_armed": f.get("refresh_armed"),
           "refresh_ran": f.get("refresh_ran"), "refresh_ms": f.get("refresh_ms"), "listed_ms": f.get("listed_ms")}
    if at_launch is not None and not at_launch.get("exists"):
        out["lex_new_in_session"] = True
    if before is None or after is None:
        return {"status": "unmeasured", "why": "SpellingErrors not called: the range is not id-ID (speller guard)",
                **out}
    held = [w for w in LEX_WORDS if (at_launch or {}).get(w)]
    if held:
        return {"status": "unmeasured", "why": f"the .lex held {held} at launch: no start state without the "
                                               "add-in's entries", **out}
    if control not in before:
        return {"status": "unmeasured", "why": "control word not listed before the consent (not proofed)", **out}
    early = [w for w in LEX_WORDS if w in before]
    if early:
        return {"status": "unmeasured", "why": f"{early} already flagged before the consent: the launch did not "
                                               "start without the add-in's entries", **out}
    if control in after and all(w in after for w in LEX_WORDS):
        path = consent_path(f)
        how = ("the add-in's refresh (EydLexRecheckDue) had run" if path == "refresh"
               else "Word listed them before or without the add-in's refresh")
        return {"status": "pass", "path": path, "path_used": f"eyd.lexToggle, no harness SpellingChecked; {how}",
                **out}
    if forced is not None and control in forced and all(w in forced for w in LEX_WORDS):
        return {"status": "fail", "path": "forced", "path_used": "eyd.lexToggle, then harness SpellingChecked = False",
                "why": "listed only after the harness's own re-proof (SpellingChecked = False): neither Word nor "
                       "the add-in's refresh listed them", **out}
    if control not in after and (forced is None or control not in forced):
        return {"status": "unmeasured", "why": "control word not listed after the consent (not proofed)", **out}
    missing = [w for w in LEX_WORDS if w not in after]
    return {"status": "fail", "why": f"{missing} not listed after the consent from the add-in (no Word restart)",
            "missing": missing, **out}


def judge_remove_in_session(after: list[str] | None, control: str, lex_has: list[str]) -> dict:
    """Scenario C, launch 4: consent withdrawn in the session (eyd.lexToggle off). Word does not re-read
    removals from the exclude .lex during a session (ruling RW1-2, accepted; a Word restart is needed), so
    this only records what Word did: status "info"."""
    out = {"status": "info", "errors": after, "lex_still_has": lex_has,
           "note": "removals take effect after a Word restart (RW1-2); recorded only"}
    if after is None:
        return {**out, "observed": "not measured (speller not called)"}
    if control not in after:
        return {**out, "observed": "not measured (control word not listed)"}
    still = [w for w in LEX_WORDS if w in after]
    return {**out, "observed": "still flagged" if still else "dropped in session", "still_listed": still}


def judge_abaikan(before: list[str] | None, after: list[str] | None) -> dict:
    """Scenario C: Abaikan on the lowercase "dimana" removes it from SpellingErrors while "Dimana" stays
    listed. Unmeasured when the step before did not list "dimana" (no starting state) or "Dimana" is missing
    (not proofed yet)."""
    if before is None or "dimana" not in before:
        return {"status": "unmeasured", "why": "'dimana' was not listed before Abaikan (no starting state)",
                "errors": after}
    if after is None or "Dimana" not in after:
        return {"status": "unmeasured", "why": "control 'Dimana' not listed after Abaikan (not proofed)",
                "errors": after}
    return judge_spelling(after, absent=["dimana"])


def judge_typing_ticks(counters: dict, starts: int = 1, max_ms: float = TICK_MAX_MS) -> dict:
    """Scenario B: ticks ran while typing, every one skipped (no engine scan), none over max_ms, armCalls at
    most one per tick plus one per start. skippedTyping / scanned / per-tick ms need the counters
    ticksSkippedTyping, ticksScanned and tickMaxMs; without them those parts are "unmeasured"."""
    out = {}
    run = int(counters.get("ticksRun", 0))
    out["ticks_ran"] = {"status": "pass" if run > 0 else "fail", "ticksRun": run}
    if "ticksSkippedTyping" in counters:
        sk = int(counters["ticksSkippedTyping"])
        out["all_skipped"] = {"status": "pass" if sk == run else "fail", "skipped": sk, "ticksRun": run}
    else:
        out["all_skipped"] = {"status": "unmeasured", "why": "SK_EYD_Counters has no ticksSkippedTyping"}
    if "ticksScanned" in counters:
        sc = int(counters["ticksScanned"])
        out["no_scan"] = {"status": "pass" if sc == 0 else "fail", "scanned": sc}
    else:
        out["no_scan"] = {"status": "unmeasured", "why": "SK_EYD_Counters has no ticksScanned"}
    if "tickMaxMs" in counters:
        mx = float(counters["tickMaxMs"])
        out["tick_ms"] = {"status": "pass" if mx <= max_ms else "fail", "max_ms": mx}
    else:
        out["tick_ms"] = {"status": "unmeasured", "why": "SK_EYD_Counters has no tickMaxMs"}
    arm = int(counters.get("armCalls", 0))
    out["arm_calls"] = {"status": "pass" if arm <= run + starts else "fail", "armCalls": arm, "limit": run + starts}
    return out


def parse_point(r) -> tuple[int, int, int, int] | None:
    """The four ByRef outputs of Window.GetPoint from IDispatch.InvokeTypes (with or without a leading
    return value)."""
    if not isinstance(r, (tuple, list)):
        return None
    vals = [v for v in r if v is not None]
    if len(vals) < 4:
        return None
    try:
        left, top, w, h = (int(v) for v in vals[-4:])
    except (TypeError, ValueError):
        return None
    return left, top, w, h


def lex_entries(data: bytes) -> list[str]:
    """Entries of an exclude .lex (UTF-16 LE with BOM, one per line)."""
    if not data:
        return []
    text = data.decode("utf-16-le", errors="replace").lstrip("\ufeff")
    return [ln.strip() for ln in text.replace("\r\n", "\n").split("\n") if ln.strip()]


def consent_settings(raw: bytes, value: str = "ya") -> bytes:
    """settings.json with eyd.lexConsent = value (BOM kept when there was one; every other key kept)."""
    bom = raw.startswith(b"\xef\xbb\xbf")
    data = json.loads(raw.decode("utf-8-sig")) if raw.strip() else {}
    eyd = data.get("eyd") if isinstance(data.get("eyd"), dict) else {}
    eyd["lexConsent"] = value
    data["eyd"] = eyd
    out = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
    return (b"\xef\xbb\xbf" + out) if bom else out


def flatten(verdict: dict) -> list[tuple[str, str]]:
    """(path, status) of every check in a nested verdict."""
    out = []

    def walk(prefix, node):
        if isinstance(node, dict):
            if "status" in node and isinstance(node["status"], str):
                out.append((prefix, node["status"]))
            for k, v in node.items():
                if isinstance(v, dict):
                    walk(f"{prefix}.{k}" if prefix else k, v)
    walk("", verdict)
    return out


def exit_code(verdict: dict) -> int:
    if verdict.get("refused"):
        return EXIT_REFUSED
    if verdict.get("aborted"):
        return EXIT_ABORT
    st = [s for _, s in flatten(verdict)]
    if "fail" in st:
        return EXIT_FAIL
    if verdict.get("void"):
        return EXIT_VOID
    if "unmeasured" in st:
        return EXIT_UNMEASURED
    return EXIT_OK


def lang_labels(ui_language: str = "id") -> dict:
    p = ROOT / "profiles" / "lang" / f"{ui_language if ui_language in ('id', 'en') else 'id'}.json"
    d = json.loads(p.read_text(encoding="utf-8"))
    kbbi = d["form.frmEydBubble.lblKbbi"].replace("\u2197", "").strip()
    return {"bubble": d.get("form.frmEydBubble.caption", "SkripsiKit EYD"),
            "panel": d.get("form.frmEydPanel.caption", ""),
            "apply": d["form.frmEydBubble.btnApply"], "ignore": d["form.frmEydBubble.btnIgnore"],
            "kbbi": kbbi, "why": d["ctx.eyd.why"], "fix": d["ctx.eyd.fix"],
            "tab": d["ribbon.skTab.label"],
            "groups": [d[f"ribbon.{g}.label"].replace("&&", "&") for g in
                       ("grpDok", "grpStruktur", "grpIsi", "grpCaption", "grpPage", "grpPeriksa", "grpSk")]}


# ====================================================================== plan
PLAN = """\
Plan (each launch: no foreign WINWORD; /x /w; 15 s; exactly one blank Document; options set and put back):
  0  pre-flight (exit 3 on refusal); word.lock; snapshot registry/files; crash backup to %TEMP%
     [--build: python tools/build.py] [--install: installer/install.ps1] [dummy OnTime template built]
  1  launch 1  gate: STARTUP SkripsiKit.dotm loaded; ribbon tab + groups (UIA); no add-in UI error window
     A  DocVar SkripsiKit.Profile; type "{a}"; Left until the bubble shows in "resiko" (<= {bms} ms);
        bubble below caret (GetGUIThreadInfo rcCaret, <= one line); focus _WwG; title resiko -> risiko;
        Left + "x" within {xms} ms: x lands, first key hides the bubble; Backspace; wait (<= {sms:g} s) until
        the model is fresh for the restored text ("resiko" in a fresh entry and at the resting caret; no new
        scan needed: identical text); F8 ExtendMode (record);
        Esc hides (and reaches Word); Home (out of the word) hides; Terapkan by real mouse; one Ctrl+Z
     B  dummy OnTime armed; 200 characters; ticksRun > 0, all skipped, scanned 0, <= {tms} ms, armCalls;
        dummy cancelled (record); foreign-input re-check after the final wait (void)
  2  launch 2  C1 settings.json eyd.lexConsent = "ya"; eyd.check (worker thread); .lex has dimana/Dimana
  3  launch 3  C2 spell-as-you-type on; type "{c}"; tag it id-ID (the input
        language tags typed text) plus a control word; SpellingErrors polled (speller guard): underline
        from the .lex at launch; Abaikan (SK_EYD_Ignore) removes "dimana", "Dimana" stays
     D  right-click (real mouse at Window.GetPoint): plain, underlined Dimana (spelling block first, ours
        directly after, before Cut), table, heading, list, footnote; probes heading/list in a table;
        Esc closes; clicking the first item changes the word
     C  last: SK_EYD_LexRemoveOwned, so launch 4 starts without the add-in's entries
  4  launch 4  C (no restart, the ADD direction; RW1-2) settings.json eyd.lexConsent = "tidak" (the launch
        writes nothing); no real input: text + control word over COM, id-ID; before: dimana / Dimana not
        flagged, control flagged (and not in the .lex at launch); eyd.lexToggle (the consent from the
        add-in) -> dimana, Dimana and the control listed (<= {aw:g} s, no harness SpellingChecked; path
        "refresh" or "word" recorded with refresh_armed / refresh_ran / ms; a forced re-proof is a fail);
        stopped (unmeasured) when the L3 removal failed; eyd.lexToggle off -> what Word does with the
        removal in the session is recorded (info: needs a Word restart)
  5  restore files byte for byte (settings.json, .lex); registry when no Word is alive; house checks;
     verdict.json
"""


def print_plan(args) -> None:
    print(PLAN.format(a=TEXT_A, bms=BUBBLE_MS, xms=X_AFTER_LEFT_MS, tms=TICK_MAX_MS, sms=SETTLE_MAX_S, c=TEXT_C,
                      aw=ADD_WAIT_S))
    print(f"  scenarios: {args.only}; build={args.build} install={args.install} dotm={args.dotm} "
          f"dummy={not args.no_dummy} ui-errors-reg={args.ui_errors_reg or '(not set: option state not forced)'}")


# ====================================================================== dry run
def dry_run(args, out: Path) -> int:
    report: dict = {"mode": "dry-run"}
    facts = gather_preflight(0)
    reasons = preflight_decision(facts["words"], facts["idle_s"], facts["ram"], facts["backup"], facts["vbom"])
    report["preflight"] = {"facts": facts, "refuse": reasons}
    print(f"pre-flight facts: words={facts['words']} idle={facts['idle_s']:.0f}s ram={facts['ram'] / GIB:.1f}GB "
          f"backup={facts['backup']} vbom={facts['vbom']}")
    print("pre-flight:", "GO" if not reasons else "REFUSE\n  - " + "\n  - ".join(reasons))
    ok = True
    # registry: each real key copied to a temp key, mutated, restored, compared byte for byte
    temp_root = f"{TEST_ROOT}\\dryrun-{os.getpid()}"
    rr = {}
    try:
        for n, key in enumerate(REG_KEYS + ([args.ui_errors_reg.split("|")[0]] if args.ui_errors_reg else [])):
            snap = reg_snapshot(key)
            tmp = f"{temp_root}\\k{n}"
            reg_restore(tmp, snap)
            same1 = reg_snapshot(tmp) == snap
            if snap.get("exists"):
                with winreg.CreateKeyEx(HKCU, tmp, 0, winreg.KEY_ALL_ACCESS) as k:
                    winreg.SetValueEx(k, "skrw-dry", 0, winreg.REG_DWORD, 7)
                    for name in list(snap["values"])[:1]:
                        winreg.DeleteValue(k, name)
                winreg.CreateKeyEx(HKCU, tmp + "\\skrw-sub", 0, winreg.KEY_ALL_ACCESS).Close()
            reg_restore(tmp, snap)
            same2 = reg_snapshot(tmp) == snap
            rr[key] = {"exists": snap.get("exists"), "values": len(snap.get("values", {})), "copy": same1,
                       "roundtrip": same2}
            ok &= same1 and same2
    finally:
        reg_delete_tree(temp_root)
        try:
            with winreg.OpenKey(HKCU, TEST_ROOT) as k:
                empty = winreg.QueryInfoKey(k)[0] == 0 and winreg.QueryInfoKey(k)[1] == 0
            if empty:
                winreg.DeleteKey(HKCU, TEST_ROOT)
        except OSError:
            pass
    report["registry"] = rr
    # files: temp copies, mutated, restored, compared
    fr = {}
    with tempfile.TemporaryDirectory(prefix="skrw-dry-") as td:
        copies = {}
        for i, p in enumerate([SETTINGS, LEX, NORMAL] + USER_EYD):
            c = Path(td) / f"{i}-{p.name}"
            try:
                if p.exists():
                    shutil.copyfile(p, c)
            except OSError as exc:
                fr[str(p)] = {"exists": True, "roundtrip": False, "error": repr(exc)}
                ok = False
                continue
            copies[p] = c
        snap = file_snapshot(copies.values())
        for c in copies.values():
            if c.exists():
                c.write_bytes(c.read_bytes() + b"skrw")
            else:
                c.write_bytes(b"created")
        file_restore(snap)
        for p, c in copies.items():
            same = (sha(c) == sha(p))
            fr[str(p)] = {"exists": p.exists(), "roundtrip": same}
            ok &= same
        # crash backup: written, read back, restored onto temp files and a temp registry key
        cb = Path(td) / "crash.json"
        tkey = f"{TEST_ROOT}\\dryrun-cb-{os.getpid()}"
        try:
            with winreg.CreateKeyEx(HKCU, tkey, 0, winreg.KEY_ALL_ACCESS) as k:
                winreg.SetValueEx(k, "v", 0, winreg.REG_SZ, "before")
            rsnap = {tkey: reg_snapshot(tkey)}
            write_crash_backup(cb, rsnap, snap)
            with winreg.CreateKeyEx(HKCU, tkey, 0, winreg.KEY_ALL_ACCESS) as k:
                winreg.SetValueEx(k, "v", 0, winreg.REG_SZ, "after")
            for c in copies.values():
                c.write_bytes(b"crashed")
            restore_crash_backup(cb, lambda: False)
            cb_ok = reg_snapshot(tkey) == rsnap[tkey] and all(sha(c) == sha(p) for p, c in copies.items()) \
                and not cb.exists()
        finally:
            reg_delete_tree(tkey)
            try:
                with winreg.OpenKey(HKCU, TEST_ROOT) as k:
                    empty = winreg.QueryInfoKey(k)[0] == 0 and winreg.QueryInfoKey(k)[1] == 0
                if empty:
                    winreg.DeleteKey(HKCU, TEST_ROOT)
            except OSError:
                pass
        report["crash_backup_roundtrip"] = cb_ok
        ok &= cb_ok
    report["files"] = fr
    report["self_check_ok"] = ok
    for k, v in rr.items():
        print(f"registry {k}: {v}")
    for k, v in fr.items():
        print(f"file {k}: {v}")
    print("crash backup round trip:", report["crash_backup_roundtrip"])
    print("lang labels:", json.dumps(lang_labels(_ui_language()), ensure_ascii=True))
    print_plan(args)
    out.mkdir(parents=True, exist_ok=True)
    (out / "dry-run.json").write_text(json.dumps(report, indent=1, default=str), encoding="utf-8")
    if not ok:
        print("DRY RUN: self-check FAILED")
        return EXIT_FAIL
    if reasons:
        print("DRY RUN: self-check ok; a real run would be REFUSED now (exit 3)")
        return EXIT_REFUSED
    print("DRY RUN: self-check ok; pre-flight GO")
    return EXIT_OK


def _ui_language() -> str:
    try:
        return json.loads(SETTINGS.read_bytes().decode("utf-8-sig")).get("uiLanguage", "id")
    except Exception:  # noqa: BLE001
        return "id"


# ====================================================================== Win32 helpers (runtime)
u32 = vq.u32
u32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
u32.GetAncestor.restype = wintypes.HWND
u32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
u32.GetClientRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
u32.ClientToScreen.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.POINT)]
u32.GetKeyboardLayoutList.argtypes = [ctypes.c_int, ctypes.c_void_p]
u32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
try:
    u32.GetDpiForWindow.argtypes = [wintypes.HWND]
    u32.GetDpiForWindow.restype = wintypes.UINT
except AttributeError:                                  # Windows 7
    pass


class GUITHREADINFO(ctypes.Structure):
    _fields_ = [("cbSize", wintypes.DWORD), ("flags", wintypes.DWORD), ("hwndActive", wintypes.HWND),
                ("hwndFocus", wintypes.HWND), ("hwndCapture", wintypes.HWND), ("hwndMenuOwner", wintypes.HWND),
                ("hwndMoveSize", wintypes.HWND), ("hwndCaret", wintypes.HWND), ("rcCaret", wintypes.RECT)]


def caret_rect(main: int):
    """Caret rectangle in screen pixels (GetGUIThreadInfo rcCaret of Word's GUI thread), or None."""
    gi = GUITHREADINFO(cbSize=ctypes.sizeof(GUITHREADINFO))
    if not u32.GetGUIThreadInfo(vq.tid_of(main), ctypes.byref(gi)) or not gi.hwndCaret:
        return None
    a = wintypes.POINT(gi.rcCaret.left, gi.rcCaret.top)
    b = wintypes.POINT(gi.rcCaret.right, gi.rcCaret.bottom)
    u32.ClientToScreen(gi.hwndCaret, ctypes.byref(a))
    u32.ClientToScreen(gi.hwndCaret, ctypes.byref(b))
    return a.x, a.y, b.x, b.y


def client_rect_screen(hwnd: int):
    r = wintypes.RECT()
    u32.GetClientRect(hwnd, ctypes.byref(r))
    a, b = wintypes.POINT(r.left, r.top), wintypes.POINT(r.right, r.bottom)
    u32.ClientToScreen(hwnd, ctypes.byref(a))
    u32.ClientToScreen(hwnd, ctypes.byref(b))
    return a.x, a.y, b.x, b.y


def dpi_of(hwnd: int) -> int:
    try:
        return int(u32.GetDpiForWindow(hwnd)) or 96
    except Exception:  # noqa: BLE001
        return 96


def root_of(hwnd: int) -> int:
    return u32.GetAncestor(hwnd, 2) or 0                # GA_ROOT


def keyboard_layouts() -> list[str]:
    n = u32.GetKeyboardLayoutList(0, None)
    arr = (ctypes.c_void_p * max(n, 1))()
    n = u32.GetKeyboardLayoutList(n, ctypes.cast(arr, ctypes.c_void_p))
    return sorted(f"{(arr[i] or 0) & 0xFFFFFFFF:08x}" for i in range(n))


def wait_for(pred, timeout: float, step: float = 0.01):
    """(value, ms) of the first truthy pred() within timeout seconds, else (None, None)."""
    t0 = time.perf_counter()
    while True:
        v = pred()
        if v:
            return v, round((time.perf_counter() - t0) * 1000)
        if time.perf_counter() - t0 > timeout:
            return None, None
        time.sleep(step)


def dialog_text(hwnd: int) -> str:
    import win32gui
    parts = [win32gui.GetWindowText(hwnd)]

    def cb(h, _):
        t = win32gui.GetWindowText(h)
        if t:
            parts.append(t)
        return True
    try:
        win32gui.EnumChildWindows(hwnd, cb, None)
    except Exception:  # noqa: BLE001
        pass
    return " | ".join(parts)


UIA_WIN_PS = r"""
param([long]$Hwnd,[string]$Out)
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
$res=@()
try{
  $e=[Windows.Automation.AutomationElement]::FromHandle([IntPtr]$Hwnd)
  foreach($x in $e.FindAll('Descendants',[Windows.Automation.Condition]::TrueCondition)){
    try{$c=$x.Current;$r=$c.BoundingRectangle
      $res+=[pscustomobject]@{n=$c.Name;t=$c.ControlType.ProgrammaticName;x=[int]$r.X;y=[int]$r.Y;w=[int]$r.Width;h=[int]$r.Height}}catch{}
  }
}catch{}
$res | ConvertTo-Json -Compress | Out-File -Encoding utf8 $Out
"""

UIA_RIBBON_PS = r"""
param([int]$ProcId,[string]$TabName,[string]$Out)
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
$root=[Windows.Automation.AutomationElement]::RootElement
$pc=New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ProcessIdProperty,$ProcId)
$ct=[Windows.Automation.AutomationElement]::ControlTypeProperty
$nm=[Windows.Automation.AutomationElement]::NameProperty
$isTab=New-Object Windows.Automation.AndCondition((New-Object Windows.Automation.PropertyCondition($ct,[Windows.Automation.ControlType]::TabItem)),(New-Object Windows.Automation.PropertyCondition($nm,$TabName)))
$isGroup=New-Object Windows.Automation.PropertyCondition($ct,[Windows.Automation.ControlType]::Group)
$tops=$root.FindAll('Children',$pc)
$tab=$null
foreach($t in $tops){ $tab=$t.FindFirst('Descendants',$isTab); if($tab){break} }
$sel='none'
if($tab){
  try{ $p=$tab.GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern); $p.Select(); $sel='select' }
  catch{ try{ $p=$tab.GetCurrentPattern([Windows.Automation.LegacyIAccessiblePattern]::Pattern); $p.DoDefaultAction(); $sel='default' }catch{ $sel="error" } }
  Start-Sleep -Milliseconds 1500
}
$groups=@()
foreach($t in $tops){ foreach($g in $t.FindAll('Descendants',$isGroup)){ try{ $c=$g.Current; if(-not $c.IsOffscreen -and $c.Name){ $groups+=$c.Name } }catch{} } }
[pscustomobject]@{found=[bool]$tab;select=$sel;groups=$groups} | ConvertTo-Json -Compress | Out-File -Encoding utf8 $Out
"""


def run_ps(script: str, out: Path, tmp: Path, *args) -> object:
    """Run a read-only UIA PowerShell script and return its JSON output (None on failure). Sends no input."""
    tmp.mkdir(parents=True, exist_ok=True)
    ps1 = tmp / f"skrw-{abs(hash(script)) % 10**8}.ps1"
    ps1.write_text(script, encoding="utf-8")
    try:
        subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps1), *map(str, args),
                        "-Out", str(out)], capture_output=True, timeout=240)
        return json.loads(out.read_text(encoding="utf-8-sig"))
    except Exception:  # noqa: BLE001
        return None


def get_point(win, rng):
    """Window.GetPoint(rng) through IDispatch.InvokeTypes with ByRef Longs (late binding drops ByRef)."""
    import pythoncom
    disp = win._oleobj_
    dispid = disp.GetIDsOfNames("GetPoint")
    br = pythoncom.VT_I4 | pythoncom.VT_BYREF
    try:
        r = disp.InvokeTypes(dispid, 0, pythoncom.DISPATCH_METHOD, (pythoncom.VT_EMPTY, 0),
                             ((br, 3), (br, 3), (br, 3), (br, 3), (pythoncom.VT_DISPATCH, 1)),
                             0, 0, 0, 0, rng._oleobj_)
    except Exception:  # noqa: BLE001
        return None
    return parse_point(r)


def find_in(rng, word: str):
    """The first whole-word, case-sensitive occurrence of word inside rng (a Range), or None."""
    r = rng.Duplicate
    f = r.Find
    f.ClearFormatting()
    if f.Execute(word, True, True) and r.Start >= rng.Start and r.End <= rng.End and r.Text == word:
        return r
    return None


def spelling_errors(app, rng) -> list[str] | None:
    """rng.SpellingErrors after the speller guard (Spike 3): the range is id-ID and Word has Indonesian
    proofing tools and the add-in's guard agrees; None (not called) otherwise. A range of mixed languages
    reads LanguageID 9999999 (wdUndefined): not called either."""
    if int(rng.LanguageID) != LANG_ID:
        return None
    if app.Languages(LANG_ID).ActiveSpellingDictionary is None:
        return None
    errs = rng.SpellingErrors
    return [errs(i).Text for i in range(1, errs.Count + 1)]


def spelling_settled(errors: list[str] | None, present=(), absent=()) -> bool:
    """The speller result shows what is waited for (pure: offline test)."""
    if errors is None:
        return False
    return all(w in errors for w in present) and not any(w in errors for w in absent)


def wait_spelling(app, rng, present=(), absent=(), timeout: float = PROOF_S):
    """(errors, ms): SpellingErrors polled until it lists every word of present and none of absent, or the
    timeout (Word proofs in the background); the last result either way (None: the speller was not called)."""
    t0 = time.perf_counter()
    while True:
        errs = spelling_errors(app, rng)
        ms = round((time.perf_counter() - t0) * 1000)
        if spelling_settled(errs, present, absent) or errs is None or time.perf_counter() - t0 > timeout:
            return errs, ms
        time.sleep(0.5)


def recheck_state(audit: dict | None, at_caret: list[str] | None, word: str) -> dict:
    """The model is usable after an edit (pure, ruling RW1-3): a finding on word sits in an entry that is fresh
    for the paragraph's current text (SK_EYD_ModelAudit: EydEntryFresh, and its span reads word), and the
    findings at the resting caret (SK_EYD_FindingsAtJson, the bubble's own lookup; None when the caret is not
    inside word) hold it too. An edit that restores identical text needs no re-scan: the entry is fresh as it
    is, so a new scan (ticksScanned) is no condition."""
    rows = [f for f in ((audit or {}).get("findings") or []) if isinstance(f, dict) and f.get("teks") == word]
    fresh = any(f.get("fresh") is True and f.get("here") == word for f in rows)
    caret_ok = at_caret is None or word in at_caret
    return {"fresh": fresh, "rows": len(rows), "at_caret": at_caret, "ok": fresh and caret_ok}


def wait_recheck(rw, scanned0: int, word: str, timeout: float, caret_inside=lambda: False) -> dict:
    """After an edit: polled (read-only probes, the caret is not moved) until recheck_state is ok. ticksScanned
    is recorded (rescanned: a tick re-checked the paragraph meanwhile), not required. "unmeasured" on timeout
    (the dependent checks then are too)."""
    t0 = time.perf_counter()
    last: dict = {}
    while True:
        audit = json.loads(rw.run("SK_EYD_ModelAudit") or "null") or {}
        at = None
        if caret_inside():
            at = [e.get("teks") for e in (json.loads(rw.run("SK_EYD_FindingsAtJson") or "null") or [])]
        st = recheck_state(audit, at, word)
        scanned = int(rw.counters().get("ticksScanned") or 0)
        last = {"fresh": st["fresh"], "at_caret": at, "ticksScanned": scanned, "rescanned": scanned > scanned0,
                "teks": [f.get("teks") for f in (audit.get("findings") or []) if isinstance(f, dict)]}
        if st["ok"]:
            return {"status": "pass", "ms": round((time.perf_counter() - t0) * 1000), **last}
        if time.perf_counter() - t0 > timeout:
            break
        time.sleep(0.25)
    return {"status": "unmeasured", "why": f"no fresh model entry with a '{word}' finding for the current text "
                                           f"within {timeout:.0f} s", "scanned_before": scanned0, **last}


def wait_consent_add(rw, app, rng, want, timeout: float):
    """(errors, facts) after the consent from the add-in, with no harness re-proof: SpellingErrors polled until
    it lists every word of want and the add-in's own underline refresh ran (SK_EYD_LexRecheckInfo due False;
    EydLexRecheckDue, armed by the click), or the timeout. Each poll reads the refresh state BEFORE
    SpellingErrors, so refresh_ms <= listed_ms means the refresh had run when the words were first seen listed.
    facts: listed_ms (first poll that listed them), refresh_ran, refresh_ms (first poll with due False), ms."""
    t0 = time.perf_counter()
    listed_ms = refresh_ms = None
    while True:
        info = json.loads(rw.run("SK_EYD_LexRecheckInfo") or "null") or {}
        errs = spelling_errors(app, rng)
        ms = round((time.perf_counter() - t0) * 1000)
        ran = info.get("due") is False
        if ran and refresh_ms is None:
            refresh_ms = ms
        listed = spelling_settled(errs, present=want)
        if listed and listed_ms is None:
            listed_ms = ms
        if (listed and ran) or errs is None or time.perf_counter() - t0 > timeout:
            return errs, {"listed_ms": listed_ms, "refresh_ran": ran, "refresh_ms": refresh_ms, "ms": ms}
        time.sleep(0.5)


def keyboard_facts(main_hwnd: int) -> dict:
    """Caps Lock (toggle bit of GetKeyState) and the input layout of Word's UI thread, read only."""
    u32.GetKeyboardLayout.argtypes = [wintypes.DWORD]
    u32.GetKeyboardLayout.restype = ctypes.c_void_p                       # an HKL: pointer-sized
    caps = bool(u32.GetKeyState(0x14) & 1)
    tid = u32.GetWindowThreadProcessId(main_hwnd, None) if main_hwnd else 0
    hkl = u32.GetKeyboardLayout(tid) if tid else 0
    return {"caps_lock": caps, "layout": "0x%08X" % (int(hkl or 0) & 0xFFFFFFFF)}


def typed_language(doc) -> dict:
    """The language Word gave the typed text (first paragraph; 9999999 = mixed) and what the first word and
    the paragraph mark carry: the evidence for an input-language tag."""
    p = doc.Paragraphs(1).Range
    out = {"paragraph": int(p.LanguageID)}
    try:
        out["first_word"] = int(doc.Range(p.Start, p.Start + 1).LanguageID)
        out["paragraph_mark"] = int(doc.Range(p.End - 1, p.End).LanguageID)
    except Exception as exc:  # noqa: BLE001
        out["error"] = repr(exc)
    return out


# ====================================================================== real Word session
class Ledger:
    """The tick of our last send across launches (spike1.Keys checks newer input against it)."""

    def __init__(self):
        self.last: int | None = None


def foreign_input_since(last: int) -> bool:
    li = vq._LASTINPUTINFO(ctypes.sizeof(vq._LASTINPUTINFO), 0)
    u32.GetLastInputInfo(ctypes.byref(li))
    newer = (li.dwTime - last) & 0xFFFFFFFF
    return 250 < newer < 0x80000000


def attach_guard(pid: int, log=print, guard_cls=None):
    """The hidden harness's crash guard (tools/crashguard.py) on OUR shell-started Word (bex report 2026-11-23).
    64-bit VBA on this machine intermittently loses PAGE_EXECUTE on a live VBE7 thunk page (an Office/Windows
    heap race, not SkripsiKit code); unguarded, that is a BEX64 crash, a run abort and a WER-restarted
    "Document1 - Recovered" Word. The guard repairs that one fault (recorded, so it stays visible) and
    terminates a Word that really crashes before WER restarts it; kill-on-exit ends our Word if this script
    dies. SK_NO_CRASHGUARD=1 runs unguarded. Returns (guard or None, facts)."""
    if os.environ.get("SK_NO_CRASHGUARD"):
        return None, {"attached": False, "why": "SK_NO_CRASHGUARD"}
    if guard_cls is None:
        from crashguard import CrashGuard as guard_cls
    try:
        guard = guard_cls(pid, log=lambda m: log(m))
        guard.start()
        return guard, {"attached": True}
    except Exception as exc:  # noqa: BLE001 - the run goes on unguarded, and says so
        return None, {"attached": False, "why": repr(exc)}


def guard_facts(guard, facts: dict) -> dict:
    """What the guard saw in one launch: DEP faults repaired (each one would have been a Word crash), an
    unrepaired crash it terminated Word for, and its debug event counts."""
    out = dict(facts)
    if guard is not None:
        out["dep_repairs"] = list(guard.repairs)
        out["crash"] = guard.crash
        out["events"] = dict(getattr(guard, "events", {}))
    return out


def pre_quit_guard_facts(guard, pid: int, restart_command=None) -> dict:
    """Just before Quit (bex review I3, M5): the guard still running (a guard that died silently would leave
    the rest of the launch unguarded) with its event counts, and Word's WER restart still unregistered."""
    if restart_command is None:
        from wordsession import restart_command
    out: dict = {"wer_restart_still_removed": restart_command(pid) is None}
    if guard is not None:
        out["alive_before_quit"] = guard.alive()
        out["events_before_quit"] = dict(guard.events)
    return out


def judge_crashguard(facts: dict | None) -> dict:
    """Per-launch status of the crash guard (bex review I1; pure). fail: the guard terminated Word for an
    unrepaired crash, or repaired a DEP fault (each repair is a crash a user would have seen; a repair never
    leaves the run "all pass"). unmeasured: not attached, the WER restart not removed (or registered again
    before Quit), or the guard no longer running before Quit; a pre-Quit fact that is missing (the facts
    raised, or Quit was never reached) counts as not shown. pass otherwise."""
    f = facts or {}
    repairs = list(f.get("dep_repairs") or [])
    base = {"debugger_attached": bool(f.get("attached")), "dep_repairs": repairs}
    if f.get("crash"):
        return {"status": "fail", "why": f"guard terminated Word: {f['crash']}", **base}
    if repairs:
        return {"status": "fail", "why": f"{len(repairs)} DEP fault(s) repaired (each would have crashed Word)",
                **base}
    if not f.get("attached"):
        return {"status": "unmeasured", "why": f"crash guard not attached: {f.get('why', '?')}", **base}
    if f.get("pre_quit_error"):                         # re-review N3: the pre-Quit facts are missing
        return {"status": "unmeasured", "why": f"pre-Quit guard facts failed: {f['pre_quit_error']}", **base}
    if f.get("wer_restart_removed") is not True or f.get("wer_restart_still_removed") is not True:
        return {"status": "unmeasured", "why": "Word's WER restart registration not removed (or not "
                                                "checked again before Quit)", **base}
    if f.get("alive_before_quit") is not True:
        return {"status": "unmeasured", "why": "crash guard not running (or not checked) before Quit", **base}
    return {"status": "pass", **base}


def crashguard_lines(checks: dict) -> list[str]:
    """Console lines for every repaired DEP fault, with its caller (bex review I1)."""
    out = []
    for tag, v in checks.items():
        cg = v.get("crashguard") if isinstance(v, dict) else None
        for r in (cg or {}).get("dep_repairs") or []:
            out.append(f"  REPAIRED   {tag}.crashguard: {r}")
    return out


class RealWord:
    """One shell-started Word (/x /w) and everything the script changed in it."""

    def __init__(self, tag: str, out: Path, labels: dict, ledger: Ledger, idle_max_wait: float, log=print):
        self.tag, self.out, self.labels, self.ledger, self.log = tag, out, labels, ledger, log
        self.idle_max_wait = idle_max_wait
        self.proc = None
        self.pid = 0
        self.main = 0
        self.app = None
        self.undo: list = []
        self.addins: list[Path] = []
        self.res: dict = {"tag": tag}
        self.rec: list = []
        self.acts = None
        self.dummy_due: float | None = None
        self.guard = None
        self.guard_facts: dict = {"attached": False}

    # ---------------------------------------------------------------- start / stop
    def start(self) -> dict:
        import realword
        foreign = word_pids()
        if foreign:
            raise vq.AbortRun(f"WINWORD running before launch {self.tag}: {sorted(foreign)}")
        self.proc = subprocess.Popen([realword.EXE, "/x", "/w"])
        self.pid = self.proc.pid
        self.guard, self.guard_facts = attach_guard(self.pid, log=self.log)
        ws, _ = wait_for(lambda: [x for x in vq.word_windows(self.pid) if x[1] == "OpusApp"], 90, 0.5)
        if not ws:
            raise vq.AbortRun("no Word window within 90 s")
        self.main = ws[0][0]
        if self.guard is None and self.guard_facts.get("why") != "SK_NO_CRASHGUARD":
            first = self.guard_facts                    # review M4: Word may still have been initialising
            self.guard, self.guard_facts = attach_guard(self.pid, log=self.log)
            self.guard_facts["first_attempt"] = first
        time.sleep(15)
        from wordsession import unregister_restart        # registered during startup: a crash of ours never
        self.guard_facts["wer_restart_removed"] = unregister_restart(self.pid)   # comes back as "Recovered"
        self.app = realword.app_of(self.main)
        docs = [(d.Name, d.Content.Text) for d in self.app.Documents]
        modal = vq.modal_windows(self.pid, self.main)
        self.res["start_docs"], self.res["start_modal"] = docs, [(c, t, dialog_text(h)) for h, c, t in modal]
        if len(docs) != 1 or not docs[0][0].startswith("Document") or docs[0][1] not in ("", "\r") or modal:
            raise vq.AbortRun(f"not exactly one blank Document: {docs} modal={self.res['start_modal']}")
        a = self.app
        self.res["word"] = f"{a.Version}.{a.Build}"
        startup = os.path.normcase(os.path.normpath(str(a.Options.DefaultFilePath(8))))   # wdStartupPath
        loaded = [(ad.Name, str(ad.Path)) for ad in a.AddIns if ad.Installed]
        self.res["startup_path"] = startup
        self.res["addins_loaded"] = loaded
        self.res["startup_copy_loaded"] = any(n.lower() == "skripsikit.dotm" and
                                              os.path.normcase(os.path.normpath(p)) == startup for n, p in loaded)
        return self.res

    def set_option(self, label: str, getter, setter, value) -> None:
        old = getter()
        setter(value)
        self.res.setdefault("options", {})[label] = {"before": old, "set": value}

        def back():
            setter(old)
            self.res["options"][label]["restored"] = getter() == old
        self.undo.append(back)

    def load_addin(self, path: Path) -> None:
        self.app.AddIns.Add(str(path), True)
        self.addins.append(path)
        time.sleep(2)

    def unload_startup_copy(self) -> None:
        """--dotm: unload SkripsiKit.dotm in THIS Word only, and only the copy in Word's STARTUP folder."""
        startup = self.res["startup_path"]
        for ad in list(self.app.AddIns):
            if ad.Installed and ad.Name.lower() == "skripsikit.dotm":
                where = os.path.normcase(os.path.normpath(str(ad.Path)))
                if where != startup:
                    raise vq.AbortRun(f"SkripsiKit.dotm loaded from {where}, not STARTUP: not unloaded")
                ad.Installed = False
                self.res["startup_unloaded"] = where
        time.sleep(1)

    def close(self) -> None:
        a = self.app
        if a is not None:
            if self.dummy_due is not None:                  # never unload a template with its OnTime pending
                wait = self.dummy_due + 3 - time.time()
                if 0 < wait < 40:
                    time.sleep(wait)
            for back in reversed(self.undo):
                try:
                    back()
                except Exception as exc:  # noqa: BLE001
                    self.res.setdefault("restore_errors", []).append(repr(exc))
            for p in self.addins:
                try:
                    for i in range(a.AddIns.Count, 0, -1):
                        ad = a.AddIns(i)
                        if os.path.normcase(str(Path(str(ad.Path)) / ad.Name)) == os.path.normcase(str(p)):
                            ad.Installed = False
                            ad.Delete()                         # drop the registration AddIns.Add made
                except Exception as exc:  # noqa: BLE001
                    self.res.setdefault("restore_errors", []).append(f"unload {p.name}: {exc!r}")
            try:
                for d in list(a.Documents):
                    d.Saved = True
                for t in list(a.Templates):
                    try:
                        t.Saved = True
                    except Exception:  # noqa: BLE001
                        pass
                a.NormalTemplate.Saved = True
                try:
                    self.guard_facts.update(pre_quit_guard_facts(self.guard, self.pid))
                except Exception as exc:  # noqa: BLE001
                    self.guard_facts["pre_quit_error"] = repr(exc)
                a.Quit(0)
                self.res["quit"] = "ok"
            except Exception as exc:  # noqa: BLE001
                self.res["quit"] = repr(exc)
            self.app = a = None
            gc.collect()
        if self.proc is not None:
            try:
                self.proc.wait(timeout=30)
                self.res["exited"] = True
            except subprocess.TimeoutExpired:
                self.proc.kill()                                # our own Word only
                self.res["exited"] = False
                self.res["killed"] = True
        if self.guard is not None:
            self.guard.stop()
        self.res["crashguard"] = guard_facts(self.guard, self.guard_facts)
        if self.acts is not None:
            self.ledger.last = self.acts.last
        self.res["input_sent"] = self.rec

    # ---------------------------------------------------------------- input
    def make_acts(self):
        import spike1
        import spike2

        class Acts(spike2.Acts):
            def click(self, x: int, y: int):
                self._check()
                t = spike1.tick()
                self.inp.click(x, y)
                self.last = spike1.tick()
                self.rec.append(("click", x, y, t))
                return t

        last = self.ledger.last
        if last is None or foreign_input_since(last):
            self.res["idle_before_input_s"] = vq.wait_user_idle(IDLE_NEEDED_S, self.idle_max_wait)
            last = None
        inp = spike2.RInput(self.main, self.pid, log=lambda *_: None)
        inp.guard()
        acts = Acts(inp, self.rec)
        if last is not None:
            acts.last = last
        self.acts = acts
        return acts

    # ---------------------------------------------------------------- COM in a worker thread
    def run(self, macro: str, *args, timeout: float = 180):
        """app.Run(macro, *args) from a worker thread; the main thread records and closes any modal window
        of our Word, so a MsgBox or form can never block us. Returns the result or raises."""
        import pythoncom
        import realword
        from vbadialog import close_message
        box: dict = {}
        main = self.main

        def work():
            pythoncom.CoInitialize()
            try:
                app = realword.app_of(main)
                box["result"] = app.Run(macro, *args)
            except Exception as exc:  # noqa: BLE001
                box["error"] = repr(exc)
            finally:
                app = None
                pythoncom.CoUninitialize()
        th = threading.Thread(target=work, daemon=True)
        th.start()
        seen, dialogs = set(), []
        keep = {self.labels["bubble"], self.labels["panel"]}
        t0 = time.time()
        while th.is_alive() and time.time() - t0 < timeout:
            for h, c, t in vq.modal_windows(self.pid, self.main):
                if c == "ThunderDFrame" and t in keep:
                    continue
                if h not in seen:
                    seen.add(h)
                    dialogs.append({"class": c, "title": t, "text": dialog_text(h)})
                    u32.PostMessageW(h, *close_message(c), 0)
            th.join(0.3)
        if dialogs:
            self.res.setdefault("dialogs", []).append({"macro": macro, "dialogs": dialogs})
        if th.is_alive():
            raise vq.AbortRun(f"{macro} did not return within {timeout} s")
        if "error" in box:
            raise RuntimeError(f"{macro}: {box['error']}")
        return box.get("result")

    def check_modal(self) -> None:
        keep = {self.labels["bubble"], self.labels["panel"]}
        m = [(c, t) for h, c, t in vq.modal_windows(self.pid, self.main) if not (c == "ThunderDFrame" and t in keep)]
        if m:
            raise vq.AbortRun(f"modal window in Word: {m}")

    # ---------------------------------------------------------------- helpers
    def bubble(self):
        for h, c, t in vq.word_windows(self.pid):
            if c == "ThunderDFrame" and t == self.labels["bubble"]:
                return h
        return None

    def text(self) -> str:
        return self.app.ActiveDocument.Content.Text

    def shot(self, name: str) -> None:
        try:
            vq.shot(self.out / f"{self.tag}-{name}.png")
        except Exception as exc:  # noqa: BLE001
            self.res.setdefault("shot_errors", []).append(f"{name}: {exc!r}")

    def counters(self) -> dict:
        return json.loads(self.run("SK_EYD_Counters"))

    def focus_body(self, acts) -> None:
        """Keyboard focus back to the document body: the gate's UIA Select leaves it on the ribbon tab, where
        typed letters act as KeyTips (2026-11-23 run: "H", "SO" opened Sort Text). Esc twice, then a real
        click at the caret (Window.GetPoint)."""
        acts.key("esc")
        acts.key("esc")
        time.sleep(0.3)
        pt = get_point(self.app.ActiveWindow, self.app.Selection.Range)
        if pt is not None:
            left, top, _w, h = pt
            acts.click(left + 1, top + max(1, h // 2))
            time.sleep(0.4)
        self.check_modal()

    def assert_typed(self, s: str) -> None:
        """A harness check, not a product one: typed text that never reached the body makes every later
        check meaningless, so the run stops instead of reporting product failures."""
        if s not in self.text():
            raise vq.AbortRun("harness: typed text did not reach the document body (keyboard focus elsewhere)")

    def prepare_doc(self, live: bool = True) -> None:
        doc = self.app.ActiveDocument
        doc.Content.LanguageID = 1057
        self.app.Selection.LanguageID = 1057
        if live:
            doc.Variables.Add("SkripsiKit.Profile", PROFILE)
            self.run("SK_EYD_FireDocumentChange")            # the live chain starts on this document
            ready, ms = wait_for(lambda: bool(self.run("SK_EYD_LiveReady")), 90, 1.0)
            self.res["live_ready_ms"] = ms
            self.res["live_for"] = bool(self.run("SK_EYD_LiveFor"))


# ====================================================================== gate (customUI14, checklist row)
def gate_ribbon(rw: RealWord, ui_errors: dict) -> dict:
    data = run_ps(UIA_RIBBON_PS, rw.out / f"{rw.tag}-uia-ribbon.json", rw.out / "tmp", "-ProcId", rw.pid,
                  "-TabName", rw.labels["tab"]) or {}
    groups = data.get("groups") or []
    if isinstance(groups, str):
        groups = [groups]
    want = rw.labels["groups"]
    missing = [g for g in want if g not in groups]
    rw.shot("gate-ribbon")
    res = {"tab_found": bool(data.get("found")), "select": data.get("select"), "groups": groups, "missing": missing,
           "startup_copy_loaded": rw.res.get("startup_copy_loaded"), "start_modal": rw.res.get("start_modal"),
           "ui_errors_option": ui_errors}
    if not data.get("found") or rw.res.get("start_modal"):
        res["status"] = "fail"
    elif missing:
        res["status"] = "unmeasured" if not groups else "fail"
    elif not ui_errors.get("forced_on"):
        res["status"] = "unmeasured"
        res["why"] = "ribbon complete, but 'Show add-in user interface errors' was not forced on (--ui-errors-reg)"
    else:
        res["status"] = "pass"
    res["covers"] = "manual-checklist: BLOCKING customUI14 (Word 2021 on this PC only)"
    return res


# ====================================================================== scenario A and B (launch 1)
def scenario_ab(rw: RealWord, args, dummy: Path | None) -> dict:
    import spike1
    app = rw.app
    V: dict = {}
    rw.set_option("AutoCorrect.ReplaceText", lambda: bool(app.AutoCorrect.ReplaceText),
                  lambda v: setattr(app.AutoCorrect, "ReplaceText", v), False)
    rw.prepare_doc(live=True)
    if dummy is not None:
        rw.load_addin(dummy)
    rw.check_modal()
    acts = rw.make_acts()
    rw.focus_body(acts)
    tick = spike1.tick

    s = TEXT_A
    a = s.index("resiko")
    b = a + len("resiko")

    def sel() -> int:
        return int(app.Selection.Start)

    def enter_word() -> tuple[int | None, int | None]:
        """Home, then Right until the caret is strictly inside the word; (bubble hwnd, ms after that key)."""
        acts.key("home")
        time.sleep(0.3)
        for _ in range(b + 2):
            acts.key("right")
            if a < sel() < b:
                break
        h, ms = wait_for(rw.bubble, 1.5)
        return h, ms

    fresh = True
    kb = keyboard_facts(rw.main)
    V["keyboard"] = kb
    if "A" in args.only and kb["caps_lock"]:
        # the real "x" key would type "X": the run never toggles Caps Lock, so A is not measured
        V["A"] = {"caps_lock": {"status": "unmeasured", "why": "Caps Lock is on (the run does not toggle it)",
                                **kb}}
    elif "A" in args.only:
        A: dict = {"keyboard": kb}
        acts.text(s, delay=0.06)
        time.sleep(3)
        rw.shot("A1-typed")
        rw.assert_typed(s)
        A["typed_lang"] = typed_language(app.ActiveDocument)
        # Left until the caret is inside "resiko". TEXT_A has findings nearer the end (" .", "di analisis"):
        # their bubbles may show on the way (2026-11-23 run: the walk stopped on " ."). One Left moves one
        # character, so the walk goes to b + 1 (just right of "resiko") without timing; there any earlier
        # bubble must have gone. The next Left reaches "resiko" (a caret at its end b is on it): the bubble is
        # awaited right after that key, before any COM call (a COM call waits for Word's selection handler,
        # which shows the bubble), and timed from the key's tick.
        start = sel()
        for _ in range(max(0, start - (b + 1))):
            acts.key("left")
        at_b1 = sel()
        gone, _ = wait_for(lambda: not rw.bubble(), 1.5)
        t = acts.key("left")
        h_seen, _ = wait_for(rw.bubble, 0.45)
        ms = ((tick() - t) & 0xFFFFFFFF) if h_seen else None
        pos = sel()
        probe = json.loads(rw.run("SK_EYD_BubbleProbe") or "null") or {}     # the product's finding at the caret
        A["presses"] = {"start": start, "at_b1": at_b1, "earlier_gone": bool(gone), "sel": pos,
                        "visible_ms": ms, "teks": probe.get("teks")}
        A["bubble_ms"] = judge_bubble_ms(at_b1, bool(gone), pos, probe.get("teks"), ms, b)
        acts.key("left")                                 # strictly inside the word for the next steps
        time.sleep(0.2)
        h = rw.bubble()
        if h:
            brect, crect = vq.win_rect(h), caret_rect(rw.main)
            A["geometry"] = judge_bubble_geometry(brect, crect)
            A["geometry"].update(bubble_rect=brect, caret_rect=crect)
            f = spike1.focus_of(rw.main)
            A["focus"] = {"status": "pass" if f["fg_is_main"] and f["focus"] == "_WwG" else "fail", **f}
            names = [e.get("n", "") for e in (run_ps(UIA_WIN_PS, rw.out / "A-uia-bubble.json", rw.out / "tmp",
                                                     "-Hwnd", h) or []) if isinstance(e, dict)]
            uia_title = any("resiko" in n and "risiko" in n for n in names)
            probe = json.loads(rw.run("SK_EYD_BubbleProbe") or "null") or {}
            sar = probe.get("saran")
            sar_list = sar if isinstance(sar, list) else [sar]
            probe_ok = probe.get("teks") == "resiko" and "risiko" in sar_list
            A["title"] = {"status": "pass" if (uia_title or probe_ok) else "fail", "uia": uia_title,
                          "probe": {"teks": probe.get("teks"), "saran": sar}, "uia_names": names[:20]}
            rw.shot("A2-bubble")
            # "x" straight after a Left inside the word: no lost character, the first key hides the bubble.
            # The x is a real key (VK "X", as a keyboard sends it), not a Unicode character (VK_PACKET).
            pos = sel()
            key = "left" if pos - 1 > a else "right"
            t_key = acts.key(key)
            t_x = acts.key("x")
            gap = (t_x - t_key) & 0xFFFFFFFF
            newpos = pos - 1 if key == "left" else pos + 1
            hidden, hide_ms = wait_for(lambda: not rw.bubble(), HIDE_MS / 1000)
            time.sleep(0.3)
            want = s[:newpos] + "x" + s[newpos:]
            got = rw.text().rstrip("\r")
            A["x_after_key"] = {"status": "pass" if gap <= X_AFTER_LEFT_MS and got == want else "fail",
                                "gap_ms": gap, "text": got, "want": want}
            A["first_key_hides"] = {"status": "pass" if hidden else "fail", "ms": hide_ms}
            rw.shot("A3-x")
            scanned0 = int(rw.counters().get("ticksScanned") or 0)
            acts.key("backspace")
            time.sleep(0.5)
            A["x_removed"] = {"status": "pass" if rw.text().rstrip("\r") == s else "fail"}
            # the paragraph changed twice. When a tick re-checked the "x" text, the entry is stale for the
            # restored text until the next re-check (F52: entering the word shows nothing; 2026-11-23 run 2:
            # esc). When no tick saw the "x", the restored text is identical: the entry is fresh as it is and
            # no tick re-scans it (run 3: waiting for ticksScanned to go up timed out; ruling RW1-3). So wait
            # until the model is usable: a fresh entry with "resiko" and, the caret resting inside the word,
            # the bubble's own lookup (findings at the caret) returns it. The caret is not moved.
            A["settle"] = wait_recheck(rw, scanned0, "resiko", SETTLE_MAX_S, caret_inside=lambda: a < sel() < b)
            fresh = A["settle"]["status"] == "pass"
        else:
            for k in ("geometry", "focus", "title", "x_after_key", "first_key_hides"):
                A[k] = {"status": "fail", "why": "no bubble"}
        # F8 with the bubble hidden (Spike 1 finding 7: record only)
        if rw.bubble():
            acts.key("esc")
            wait_for(lambda: not rw.bubble(), 1.5)
        hook = rw.counters().get("hookInstalled")
        acts.key("f8")
        time.sleep(0.5)
        ext = bool(app.Selection.ExtendMode)
        acts.key("esc")
        time.sleep(0.4)
        if app.Selection.ExtendMode:
            app.Selection.ExtendMode = False
        A["f8_extend"] = {"status": "info", "extend_after_f8": ext, "hook_installed": hook}
        if not fresh:
            why = "no fresh model entry with 'resiko' after the x / Backspace edit within %.0f s" % SETTLE_MAX_S
            for k in ("esc", "move_out", "apply_click", "undo"):
                A[k] = {"status": "unmeasured", "why": why}
        else:
            # Esc hides the bubble and still reaches Word (ExtendMode set over COM goes off)
            h, _ = enter_word()
            if h:
                app.Selection.ExtendMode = True
                still = bool(rw.bubble())
                acts.key("esc")
                hidden, ms = wait_for(lambda: not rw.bubble(), 1.0)
                ext_after = bool(app.Selection.ExtendMode)
                if ext_after:
                    app.Selection.ExtendMode = False
                A["esc"] = {"status": "pass" if hidden and still and not ext_after else "fail", "hide_ms": ms,
                            "shown_before": still, "extend_after": ext_after}
                rw.shot("A4-esc")
            else:
                A["esc"] = {"status": "fail", "why": "bubble did not show on entering the word"}
            # moving out of the word hides it: Home (no finding at the start of the line). Not End: the caret at
            # the end touches the " ." finding (a caret at a finding's end is on it), whose bubble then shows.
            h, _ = enter_word()
            if h:
                acts.key("home")
                hidden, ms = wait_for(lambda: not rw.bubble(), HIDE_MS / 1000)
                A["move_out"] = {"status": "pass" if hidden else "fail", "hide_ms": ms}
            else:
                A["move_out"] = {"status": "fail", "why": "bubble did not show on entering the word"}
            # Terapkan with the real mouse, then one Ctrl+Z
            h, _ = enter_word()
            if h:
                elems = run_ps(UIA_WIN_PS, rw.out / "A-uia-bubble2.json", rw.out / "tmp", "-Hwnd", h) or []
                btn = next((e for e in elems if isinstance(e, dict) and e.get("n") == rw.labels["apply"]
                            and e.get("w", 0) > 0), None)
                if btn:
                    x, y, how = btn["x"] + btn["w"] // 2, btn["y"] + btn["h"] // 2, "uia"
                else:
                    (x, y), how = apply_button_point(client_rect_screen(h), dpi_of(h)), "layout"
                target = u32.WindowFromPoint(wintypes.POINT(x, y))
                if root_of(target) != h:
                    A["apply_click"] = {"status": "fail", "why": f"point ({x},{y}) via {how} is not on the bubble"}
                else:
                    acts.click(x, y)
                    time.sleep(1.0)
                    got = rw.text().rstrip("\r")
                    rw.shot("A5-applied")
                    f = spike1.focus_of(rw.main)
                    applied = got == s.replace("resiko", "risiko")
                    A["apply_click"] = {"status": "pass" if applied else "fail", "how": how, "point": (x, y),
                                        "text": got, "focus_after": f}
                    if f["focus"] == "_WwG":
                        acts.key("ctrl+z")
                        time.sleep(0.8)
                        back = rw.text().rstrip("\r")
                        A["undo"] = {"status": "pass" if back == s else "fail", "text": back}
                    else:
                        app.ActiveDocument.Undo(1)
                        A["undo"] = {"status": "fail", "why": f"focus after Terapkan is {f['focus']}, not _WwG"}
                    rw.shot("A6-undo")
            else:
                A["apply_click"] = {"status": "fail", "why": "bubble did not show on entering the word"}
        V["A"] = A

    if "B" in args.only:
        B: dict = {}
        acts.key("ctrl+end")
        acts.key("enter")
        time.sleep(0.5)
        due = None
        if dummy is not None:
            when = dt.datetime.now() + dt.timedelta(seconds=30)
            app.OnTime(when.strftime("%H:%M:%S"), "SKRW_Dummy")   # local time string: no timezone conversion
            due = time.time() + 30
            rw.dummy_due = due
            B["dummy_pending_target_after_arm"] = rw.counters().get("pendingTarget")
            time.sleep(5.5)                                  # our EYD tick is now cancelled and lost (> due + 3 s)
            acts.key("left")                                 # selection events: EydTickLost re-arms the chain
            acts.key("end")
            time.sleep(0.4)
        rw.run("SK_EYD_ResetCounters")
        t0 = tick()
        acts.text(TYPED_B, delay=0.04)
        t1 = tick()
        c = rw.counters()
        B["typing_ms"] = (t1 - t0) & 0xFFFFFFFF
        B["counters"] = c
        B.update(judge_typing_ticks(c, starts=1))
        time.sleep(3)
        B["foreign_input_after_wait"] = foreign_input_since(acts.last)
        B["no_lost_char"] = {"status": "pass" if TYPED_B in rw.text() else "fail"}
        rw.shot("B1-typed")
        if dummy is not None and due is not None:
            wait = due + 2 - time.time()
            if wait > 0:
                time.sleep(wait)
            fired = int(rw.run("SKRW_Fired"))
            rw.dummy_due = None
            B["dummy_ontime"] = {"status": "info", "fired": fired, "cancelled": fired == 0,
                                 "note": "accepted coexistence cost: the EYD tick cancels another pending OnTime"}
        V["B"] = B
    return V


# ====================================================================== scenario C (launches 2 and 3) and D
def scenario_c1(rw: RealWord) -> dict:
    """Launch 2: consent "ya" is in settings.json; eyd.check over COM writes the .lex."""
    app = rw.app
    C: dict = {}
    doc = app.ActiveDocument
    doc.Content.Text = TEXT_C
    doc.Content.LanguageID = 1057
    C["lex_path"] = json.loads(rw.run("SK_EYD_LexPathInfo") or "{}")
    if os.path.normcase(str(C["lex_path"].get("path") or LEX)) != os.path.normcase(str(LEX)):
        raise vq.AbortRun(f"the add-in's .lex is {C['lex_path'].get('path')}, not the snapshotted {LEX}")
    rw.run("SK_Run", "eyd.check", timeout=300)
    time.sleep(2)
    rw.shot("C1-check")
    lex_path = Path(C["lex_path"].get("path") or LEX)
    entries = lex_entries(lex_path.read_bytes()) if lex_path.exists() else []
    C["lex_entries_n"] = len(entries)
    C["lex_written"] = {"status": "pass" if "dimana" in entries and "Dimana" in entries else "fail",
                        "dimana": "dimana" in entries, "Dimana": "Dimana" in entries,
                        "analisa": "analisa" in entries}
    return C


def scenario_c2_d(rw: RealWord, args) -> dict:
    app = rw.app
    V: dict = {}
    rw.set_option("AutoCorrect.ReplaceText", lambda: bool(app.AutoCorrect.ReplaceText),
                  lambda v: setattr(app.AutoCorrect, "ReplaceText", v), False)
    rw.set_option("Options.CheckSpellingAsYouType", lambda: bool(app.Options.CheckSpellingAsYouType),
                  lambda v: setattr(app.Options, "CheckSpellingAsYouType", v), True)
    rw.prepare_doc(live=True)
    rw.check_modal()
    acts = rw.make_acts()
    rw.focus_body(acts)
    doc = app.ActiveDocument
    lex_path = Path(json.loads(rw.run("SK_EYD_LexPathInfo") or "{}").get("path") or LEX)
    analisa = "analisa" in (lex_entries(lex_path.read_bytes()) if lex_path.exists() else [])
    guard_ok = app.Languages(1057).ActiveSpellingDictionary is not None and bool(rw.run("SK_EYD_SpellAllowed", 1057))

    if "C" in args.only:
        C: dict = {"speller_guard": guard_ok}
        line = TEXT_C + (" Hasil analisa ini." if analisa else "")
        acts.text(line, delay=0.06)
        time.sleep(3)
        rw.shot("C2-typed")
        rw.assert_typed(line)
        # 2026-11-23 run: Word tags typed text with the input language (an ENG keyboard: en-US), whatever
        # prepare_doc set before, so the English speller drew the squiggles and the id-ID guard of
        # spelling_errors skipped the call (errors []). The document is Indonesian: the typed text gets id-ID
        # again (as the add-in's proofing.language does), then Word proofs it anew.
        C["typed_lang"] = typed_language(doc)
        # positive control for every absence check: a word the id-ID speller always flags, in a paragraph of
        # its own (inserted over COM, not typed), so an empty not-yet-proofed result never counts as "gone"
        doc.Content.InsertAfter("\r" + CONTROL_WORD)
        doc.Content.LanguageID = LANG_ID
        if guard_ok:                                     # review M2: a speller trigger only behind the guard
            doc.SpellingChecked = False
        C["lang_after_retag"] = int(doc.Content.LanguageID)                  # read only (M6)
        try:
            C["check_language"] = bool(app.CheckLanguage)                    # "Detect language automatically"
        except Exception as exc:  # noqa: BLE001
            C["check_language"] = repr(exc)
        want = ["dimana", "Dimana"] + (["analisa"] if analisa else [])
        if not guard_ok:
            for k in ("underline", "abaikan"):
                C[k] = {"status": "unmeasured", "why": "no Indonesian proofing tools (speller guard): not called"}
        else:
            errs, ms = wait_spelling(app, doc.Content, present=want + [CONTROL_WORD])
            C["underline"] = judge_spelling(errs, present=want)
            C["underline"]["proof_ms"] = ms
            rw.shot("C2-underline")
            # no restart (the consent given in the session) is launch 4: Word does not re-read removals from
            # the .lex in a session (run 3; ruling RW1-2), so that launch starts without the add-in's entries
            # (removed at the end of this launch) and measures the ADD direction.
            # Abaikan over COM removes it
            found = json.loads(rw.run("SK_EYD_CheckDoc") or "null") or {}
            f = next((x for x in found.get("findings", []) if x.get("teks") == "dimana"), None)
            if f is None:
                C["abaikan"] = {"status": "fail", "why": "no finding for 'dimana'"}
            else:
                ok = rw.run("SK_EYD_Ignore", f["id"], False)
                time.sleep(1)
                doc.SpellingChecked = False
                # only this "dimana" is ignored: "Dimana" stays listed (the control of this check)
                after, _ = wait_spelling(app, doc.Content, present=["Dimana"], absent=["dimana"])
                C["abaikan"] = judge_abaikan(errs, after)
                C["abaikan"]["ignore_returned"] = ok
            rw.shot("C3-abaikan")
        V["C"] = C

    if "D" in args.only:
        V["D"] = scenario_d(rw, acts)
    if "C" in args.only:
        # launch 4 must start with a .lex that holds none of the add-in's entries: the product removes them
        # now (D needed the "Dimana" underline first); the run's file restore puts the .lex back at the end
        V["C"]["owned_removed_for_l4"] = int(rw.run("SK_EYD_LexRemoveOwned"))   # -1: write failed (L4 stops)
    return V


def lex_facts(path: Path = LEX) -> dict:
    """What the exclude .lex holds of the scenario's words (read only)."""
    entries = lex_entries(path.read_bytes()) if path.exists() else []
    return {"exists": path.exists(), "entries": len(entries), **{w: w in entries for w in LEX_WORDS}}


def scenario_c4(rw: RealWord, at_launch: dict, removed_l3: int | None = None) -> dict:
    """Launch 4 (rulings RW1-2, RW1-4): the consent given in the session underlines without a Word restart and
    without harness help. Word started with a .lex holding none of the add-in's entries (launch 3 removed them
    before its Quit) and settings.json says lexConsent "tidak", so the launch writes nothing by itself. No real
    input: the text and the control word are inserted over COM and tagged id-ID. The click: eyd.lexToggle
    (Lainnya > Garis bawah Word untuk kata tidak baku: consent "ya", the .lex written, the add-in's underline
    refresh armed). From then on the harness sets no SpellingChecked: the words must be listed within
    ADD_WAIT_S by Word itself or by the add-in's refresh (path recorded); only when they are not, a forced
    re-proof is taken for the diagnosis (a fail). Then the consent is withdrawn the same way and what Word does
    is recorded (info: removals need a Word restart)."""
    app = rw.app
    C: dict = {"lex_at_launch": at_launch, "owned_removed_in_l3": removed_l3}
    if not at_launch.get("exists"):
        C["lex_at_launch"]["note"] = ("no .lex at launch (the add-in had created it, the L3 removal deleted it): "
                                      "L4 tests a .lex newly created in the session")
    if removed_l3 is not None and removed_l3 < 0:               # review M1: no clean start state
        C["no_restart"] = {"status": "unmeasured", "why": "the end-of-L3 removal (SK_EYD_LexRemoveOwned) "
                                                          "returned -1: the .lex was not written; L4 stopped"}
        return C
    rw.set_option("Options.CheckSpellingAsYouType", lambda: bool(app.Options.CheckSpellingAsYouType),
                  lambda v: setattr(app.Options, "CheckSpellingAsYouType", v), True)
    rw.check_modal()
    info = json.loads(rw.run("SK_EYD_LexPathInfo") or "{}")
    if os.path.normcase(str(info.get("path") or LEX)) != os.path.normcase(str(LEX)):
        raise vq.AbortRun(f"the add-in's .lex is {info.get('path')}, not the snapshotted {LEX}")
    doc = app.ActiveDocument
    doc.Content.Text = TEXT_C4 + "\r" + CONTROL_WORD
    doc.Content.LanguageID = LANG_ID
    guard_ok = app.Languages(LANG_ID).ActiveSpellingDictionary is not None and \
        bool(rw.run("SK_EYD_SpellAllowed", LANG_ID))
    C["speller_guard"] = guard_ok
    if not guard_ok:                                            # review M2: no speller trigger without it
        C["no_restart"] = {"status": "unmeasured", "why": "no Indonesian proofing tools (speller guard): not called"}
        return C
    doc.SpellingChecked = False                                 # proofs the new text, before the consent
    want = list(LEX_WORDS) + [CONTROL_WORD]
    before, ms = wait_spelling(app, doc.Content, present=[CONTROL_WORD], absent=list(LEX_WORDS))
    C["before_ms"] = ms
    rw.shot("C4-before")
    rw.run("SK_Run", "eyd.lexToggle")                    # the student's click; its notice is closed by run()
    C["lex_after_consent"] = lex_facts()
    rc = json.loads(rw.run("SK_EYD_LexRecheckInfo") or "null") or {}
    C["consent_recheck"] = rc                            # right after the click: due True = refresh armed
    after, facts = wait_consent_add(rw, app, doc.Content, want, ADD_WAIT_S)
    facts["refresh_armed"] = rc.get("due") is True
    C["consent_wait"] = facts
    forced = None
    if not spelling_settled(after, present=want):
        doc.SpellingChecked = False                      # diagnosis only: neither Word nor the add-in listed them
        forced, _ = wait_spelling(app, doc.Content, present=want)
    C["no_restart"] = judge_no_restart(before, after, CONTROL_WORD, forced, facts=facts, at_launch=at_launch)
    # RW1-5 (runs 7, 8: not listed in the session, replace and in-place writes alike): the product promises the
    # Word underline after a Word restart (msg.eyd.lexDone); the in-session add is recorded, never judged
    C["no_restart"]["judged"] = C["no_restart"]["status"]
    C["no_restart"]["status"] = "info"
    rw.shot("C4-consent")
    # withdrawal in the session (eyd.lexToggle off: owned entries removed, refresh armed): recorded only
    rw.run("SK_Run", "eyd.lexToggle")
    lf = lex_facts()
    gone, ms = wait_spelling(app, doc.Content, present=[CONTROL_WORD], absent=list(LEX_WORDS),
                             timeout=REMOVE_WAIT_S)
    C["remove_in_session"] = judge_remove_in_session(gone, CONTROL_WORD, [w for w in LEX_WORDS if lf[w]])
    C["remove_in_session"]["ms"] = ms
    rw.shot("C4-withdrawn")
    return C


def build_d_document(doc) -> dict:
    """Plain text, a heading, a list, a table (plain cell, heading cell, list cell) and a footnote, each with
    "resiko", appended through COM after what scenario C typed."""
    n0 = doc.Paragraphs.Count
    doc.Content.InsertAfter("\rData resiko di sini.\rJudul resiko bab\rButir resiko pertama\rTabel di bawah.\r")
    doc.Paragraphs(n0 + 2).Style = -2                       # wdStyleHeading1
    doc.Paragraphs(n0 + 3).Range.ListFormat.ApplyBulletDefault()
    tpar = doc.Paragraphs(doc.Paragraphs.Count).Range
    t = doc.Tables.Add(tpar, 2, 2)
    t.Cell(1, 1).Range.Text = "Isi resiko sel"
    t.Cell(1, 2).Range.Text = "kanan"
    t.Cell(2, 1).Range.Text = "Judul resiko tabel"
    t.Cell(2, 1).Range.Paragraphs(1).Style = -2
    t.Cell(2, 2).Range.Text = "Butir resiko tabel"
    t.Cell(2, 2).Range.Paragraphs(1).Range.ListFormat.ApplyBulletDefault()
    p1 = doc.Paragraphs(n0 + 1).Range
    fn = doc.Footnotes.Add(doc.Range(p1.End - 1, p1.End - 1))
    fn.Range.Text = "Catatan resiko kaki."
    doc.Content.LanguageID = 1057
    doc.StoryRanges(2).LanguageID = 1057
    doc.ActiveWindow.View.Type = 3                          # print layout
    return {"plain": doc.Paragraphs(n0 + 1).Range, "heading": doc.Paragraphs(n0 + 2).Range,
            "list": doc.Paragraphs(n0 + 3).Range, "table": t.Cell(1, 1).Range,
            "heading_table": t.Cell(2, 1).Range, "list_table": t.Cell(2, 2).Range, "footnote": fn.Range,
            "spell": doc.Paragraphs(1).Range}


def scenario_d(rw: RealWord, acts) -> dict:
    import spike2
    app = rw.app
    doc = app.ActiveDocument
    D: dict = {}
    places = build_d_document(doc)
    time.sleep(3)
    rw.run("SK_EYD_CheckDoc", timeout=300)                 # the model the right-click cache reads
    lab = rw.labels
    fix_resiko = lab["fix"].replace("{0}", "risiko")
    cases = [("plain", "resiko", "auto"), ("spell", "Dimana", "spell"), ("table", "resiko", "auto"),
             ("heading", "resiko", "auto"), ("list", "resiko", "auto"), ("footnote", "resiko", "auto"),
             ("heading_table", "resiko", "probe"), ("list_table", "resiko", "probe")]

    def right_click(name: str, word: str):
        rng = find_in(places[name], word)
        if rng is None:
            return None, None, f"'{word}' not found in {name}"
        app.ActiveWindow.ScrollIntoView(rng)
        rng.Select()
        rw.run("SK_EYD_FireRightClick")
        probe = rw.run("SK_EYD_CtxProbe") or ""
        expected = [x for x in probe.split("|") if x]
        pt = get_point(app.ActiveWindow, rng)
        if not pt:
            return None, expected, "no point (GetPoint)"
        left, top, w, h = pt
        rw.check_modal()
        base = {hh for hh, _, _ in vq.word_windows(rw.pid)}
        acts.rclick(left + max(1, w // 2), top + max(1, h // 2))
        time.sleep(1.2)
        dump = spike2.popup_dump(rw.pid, rw.out / f"D-uia-menu-{name}.json", rw.out / "tmp")
        new = [hh for hh, _, _ in vq.word_windows(rw.pid) if hh not in base]
        return (dump, new), expected, None

    def close_menu(new) -> list:
        acts.key("esc")
        time.sleep(0.6)
        still = [hh for hh in new if u32.IsWindowVisible(hh)]
        if still:
            acts.key("esc")
            time.sleep(0.6)
        return still

    for name, word, mode in cases:
        got, expected, err = right_click(name, word)
        if err:
            D[name] = {"status": "fail" if mode != "probe" else "info", "why": err}
            continue
        dump, new = got
        names = [it["n"] for it in spike2.menu_items(dump)]
        rw.shot(f"D-menu-{name}")
        res = judge_menu(names, expected, mode)
        if name == "plain" and res.get("status") == "pass":
            want = [fix_resiko, lab["ignore"], lab["kbbi"], lab["why"]]
            res["labels_from_lang"] = all(x in expected for x in want)
            if not res["labels_from_lang"]:
                res.update(status="fail", why=f"labels {expected} do not include {want}")
        still = close_menu(new)
        res["esc_closes"] = not still
        if still and res.get("status") == "pass":
            res.update(status="fail", why="Esc did not close the menu")
        D[name] = res

    # clicking the first item changes the word
    got, expected, err = right_click("plain", "resiko")
    if err:
        D["first_item_click"] = {"status": "fail", "why": err}
    else:
        dump, new = got
        first = expected[0] if expected else None
        el = next((e for e in dump if e.get("t") == "ControlType.MenuItem" and e.get("n") == first and e.get("w", 0) > 0),
                  None)
        if el is None:
            close_menu(new)
            D["first_item_click"] = {"status": "fail", "why": f"first item {first!r} not in the menu"}
        else:
            acts.click(el["x"] + el["w"] // 2, el["y"] + el["h"] // 2)
            time.sleep(1.0)
            txt = places["plain"].Text
            D["first_item_click"] = {"status": "pass" if "risiko" in txt and "resiko" not in txt else "fail",
                                     "item": first, "paragraph": txt}
            rw.shot("D-first-item")
    D["not_probed"] = {"status": "info", "menus": ["ContextMenuTextLinked", "ContextMenuHeadingLinked",
                                                   "ContextMenuGrammar"],
                       "note": "need a linked style / a grammar mark: manual-checklist rows"}
    return D


# ====================================================================== the run
def snapshot_all(ui_errors_key: str | None) -> dict:
    keys = REG_KEYS + ([ui_errors_key] if ui_errors_key else [])
    return {"reg": {k: reg_snapshot(k) for k in keys},
            "files": file_snapshot([SETTINGS, LEX] + USER_EYD),
            "normal": {"sha": sha(NORMAL), "mtime": NORMAL.stat().st_mtime if NORMAL.exists() else None},
            "layouts": keyboard_layouts(), "vbom": vbom_present()}


def house_checks(snap: dict, start: float, ours_alive: bool) -> dict:
    from wordsession import _recovery_files
    h: dict = {}
    h["normal_unchanged"] = {"status": "pass" if sha(NORMAL) == snap["normal"]["sha"] and
                             (NORMAL.stat().st_mtime if NORMAL.exists() else None) == snap["normal"]["mtime"]
                             else "fail"}
    h["files_restored"] = {"status": "pass" if files_match(snap["files"]) else "fail"}
    regs = {k: reg_snapshot(k) == v for k, v in snap["reg"].items()}
    h["registry_restored"] = {"status": "pass" if all(regs.values()) else "fail", "keys": regs}
    h["vbom_absent"] = {"status": "pass" if not vbom_present() else "fail"}
    h["layouts_unchanged"] = {"status": "pass" if keyboard_layouts() == snap["layouts"] else "fail"}
    left = word_pids()
    h["no_word_left"] = {"status": "pass" if not left and not ours_alive else "fail", "pids": sorted(left)}
    new = [n for n, m in _recovery_files().items() if m >= start]
    h["no_new_recovery_files"] = {"status": "pass" if not new else "fail", "files": new}
    return h


def real_run(args, out: Path) -> int:
    verdict: dict = {"started": dt.datetime.now().isoformat(timespec="seconds"), "args": vars(args) | {"out": str(out)}}
    facts = gather_preflight(args.idle_max_wait)
    if facts["backup"] == "restorable":
        try:
            verdict["crash_backup_restored"] = restore_crash_backup(CRASH_BACKUP, lambda: bool(word_pids()))
            facts["backup"] = "none"
        except Exception as exc:  # noqa: BLE001
            facts["backup"] = "blocked"
            verdict["crash_backup_error"] = repr(exc)
    reasons = preflight_decision(facts["words"], facts["idle_s"], facts["ram"], facts["backup"], facts["vbom"])
    verdict["preflight"] = {"facts": facts, "refuse": reasons}
    if reasons:
        verdict["refused"] = True
        print("REFUSED (exit 3):\n  - " + "\n  - ".join(reasons))
        _write(out, verdict, {})
        return EXIT_REFUSED

    for p in (SPIKES, ROOT / "tests"):
        if str(p) not in sys.path:
            sys.path.insert(0, str(p))
    import run_tests
    from wordsession import LeftoverGuard

    labels = lang_labels(_ui_language())
    ledger = Ledger()
    results: dict = {}
    run_tests.acquire_lock("eyd-realword (Tasks 39/40)")
    try:
        if word_pids():
            verdict["refused"] = True
            print("REFUSED (exit 3): a Word started while waiting for word.lock")
            _write(out, verdict, results)
            return EXIT_REFUSED
        start = time.time() - 2
        with LeftoverGuard("eyd-realword"):
            snap = snapshot_all(args.ui_errors_reg.split("|")[0] if args.ui_errors_reg else None)
            write_crash_backup(CRASH_BACKUP, snap["reg"], snap["files"])
            ours_alive = False
            try:
                if args.build:
                    rc = subprocess.run([sys.executable, str(ROOT / "tools" / "build.py")], cwd=ROOT).returncode
                    if rc != 0:
                        raise vq.AbortRun(f"tools/build.py exit {rc}")
                if args.install:
                    rc = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                                         str(ROOT / "installer" / "install.ps1")], cwd=ROOT).returncode
                    if rc != 0:
                        raise vq.AbortRun(f"installer/install.ps1 exit {rc}")
                ui_errors = {"forced_on": False}
                if args.ui_errors_reg:
                    key, name = args.ui_errors_reg.split("|", 1)
                    with winreg.CreateKeyEx(HKCU, key, 0, winreg.KEY_ALL_ACCESS) as k:
                        winreg.SetValueEx(k, name, 0, winreg.REG_DWORD, 1)
                    ui_errors = {"forced_on": True, "key": key, "value": name}
                dummy = None
                if not args.no_dummy and "B" in args.only:
                    from make_probe import make_probe
                    dummy = make_probe(out / "addin" / "SkrwDummy.dotm", [DUMMY_BAS])

                def launch(tag, body):
                    nonlocal ours_alive
                    rw = RealWord(tag, out, labels, ledger, args.idle_max_wait)
                    try:
                        rw.start()
                        if args.dotm:
                            rw.unload_startup_copy()
                            rw.load_addin(Path(args.dotm).resolve())
                        rw.res["scenarios"] = body(rw)
                    except vq.AbortRun as exc:
                        rw.res["aborted"] = str(exc)
                        verdict["aborted"] = f"{tag}: {exc}"
                    except vq.UserActive as exc:
                        rw.res["aborted"] = str(exc)
                        verdict["aborted"] = f"{tag}: {exc}"
                    except Exception as exc:  # noqa: BLE001 - recorded; Word is still closed and state restored
                        rw.res["aborted"] = repr(exc)
                        verdict["aborted"] = f"{tag}: {exc!r}"
                    finally:
                        rw.close()
                        ours_alive |= not rw.res.get("exited", True)
                        verdict.setdefault("crashguard", {})[tag] = rw.res.get("crashguard")
                    results[tag] = rw.res
                    return rw.res

                if {"A", "B"} & set(args.only):
                    launch("L1", lambda rw: {"gate": gate_ribbon(rw, ui_errors), **scenario_ab(rw, args, dummy)})
                if {"C", "D"} & set(args.only) and not verdict.get("aborted"):
                    raw = SETTINGS.read_bytes() if SETTINGS.exists() else b""
                    SETTINGS.parent.mkdir(parents=True, exist_ok=True)
                    SETTINGS.write_bytes(consent_settings(raw))
                    launch("L2", lambda rw: {"C1": scenario_c1(rw)})
                    if not verdict.get("aborted"):
                        launch("L3", lambda rw: {"gate": gate_ribbon(rw, ui_errors), **scenario_c2_d(rw, args)})
                if "C" in args.only and not verdict.get("aborted"):
                    # launch 4 (RW1-2): consent "tidak" in settings.json, so the launch writes no entries; launch
                    # 3 removed the add-in's entries from the .lex before its Quit. Both files are restored byte
                    # for byte at the end (snapshot above).
                    raw = SETTINGS.read_bytes() if SETTINGS.exists() else b""
                    SETTINGS.write_bytes(consent_settings(raw, "tidak"))
                    at_launch = lex_facts()
                    removed_l3 = (results.get("L3", {}).get("scenarios", {}).get("C", {})
                                  .get("owned_removed_for_l4"))
                    launch("L4", lambda rw: {"C": scenario_c4(rw, at_launch, removed_l3)})
            except vq.AbortRun as exc:
                verdict["aborted"] = str(exc)
            finally:
                verdict["restore"] = {"files": file_restore(snap["files"])}
                if word_pids():
                    verdict["restore"]["registry"] = "skipped: a WINWORD.EXE is alive; crash backup kept"
                    verdict["registry_restore_skipped"] = {"status": "fail", "backup": str(CRASH_BACKUP)}
                else:
                    ch = []
                    for k, v in snap["reg"].items():
                        ch += reg_restore(k, v)
                    verdict["restore"]["registry"] = ch
                    CRASH_BACKUP.unlink(missing_ok=True)
                verdict["house"] = house_checks(snap, start, ours_alive)
    finally:
        run_tests.release_lock()
    _judge_runs(verdict, results)
    _write(out, verdict, results)
    code = exit_code(verdict)
    for path, st in flatten(verdict):
        if st in ("fail", "unmeasured"):
            print(f"  {st.upper():<10} {path}")
    for line in crashguard_lines(verdict.get("checks", {})):
        print(line)
    print(f"exit {code}")
    return code


def _judge_runs(verdict: dict, results: dict) -> None:
    v: dict = {}
    for tag, res in results.items():
        sc = res.get("scenarios", {})
        for k in ("A", "B"):                            # review M6: timings and focus measured under a debugger
            if isinstance(sc.get(k), dict):
                sc[k]["measured_under_debugger"] = bool((res.get("crashguard") or {}).get("attached"))
        v[tag] = {"startup_copy_loaded": {"status": "pass" if res.get("startup_copy_loaded") else "fail"},
                  "quit_saved": {"status": "pass" if res.get("quit") == "ok" and res.get("exited") else "fail"},
                  "options_restored": {"status": "pass" if all(o.get("restored", False) for o in
                                                                 res.get("options", {}).values()) else "fail"},
                  "crashguard": judge_crashguard(res.get("crashguard")),
                  **sc}
        if "B" in sc and sc["B"].get("foreign_input_after_wait"):
            verdict["void"] = True
    verdict["checks"] = v


def _write(out: Path, verdict: dict, results: dict) -> None:
    out.mkdir(parents=True, exist_ok=True)
    (out / "run.json").write_text(json.dumps(results, indent=1, default=str), encoding="utf-8")
    (out / "verdict.json").write_text(json.dumps(verdict, indent=1, default=str), encoding="utf-8")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("out", type=Path)
    ap.add_argument("--dry-run", action="store_true", help="pre-flight + snapshot/restore round trips on temp "
                                                           "copies, no Word; prints the plan")
    ap.add_argument("--build", action="store_true", help="python tools/build.py first (under word.lock)")
    g = ap.add_mutually_exclusive_group()
    g.add_argument("--install", action="store_true", help="installer/install.ps1 (no Word may run)")
    g.add_argument("--dotm", help="test this .dotm without installing (STARTUP copy unloaded in our Word only)")
    ap.add_argument("--only", default="A,B,C,D", type=lambda s: [x.strip().upper() for x in s.split(",") if x.strip()])
    ap.add_argument("--idle-max-wait", type=float, default=600.0, help="seconds to wait for 60 s of idle")
    ap.add_argument("--ui-errors-reg", default="", help=r'"KEY|VALUE" under HKCU of "Show add-in user interface '
                                                        r'errors"; set to 1 for the run, restored after')
    ap.add_argument("--no-dummy", action="store_true", help="skip the dummy OnTime template of scenario B")
    a = ap.parse_args(argv)
    out = a.out.resolve()
    if a.dry_run:
        return dry_run(a, out)
    out.mkdir(parents=True, exist_ok=True)
    return real_run(a, out)


if __name__ == "__main__":
    sys.exit(main())
