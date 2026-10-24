"""EYD checker Spike 1 driver: modeless bubble, selection event, idle tick, position, focus, Esc hook,
shortcut candidates (questions 1-9 of Task 1). Findings, not product code.

    python docs/research/eyd/spikes/probes/spike1.py OUT_DIR [--shortcuts-only]

Phase 1 (hidden private Word, no real input): builds the probe with make_probe.py, unloads the STARTUP
templates of that process only, loads the probe, compiles it (Spike1_CompileCheck) and asks
Spike1_Shortcuts for every candidate (FindKey after ClearAll, Normal.dotm binding, AltGr per layout,
German 00000407, Polish 00000415 and US-International 00020409 loaded for the test only).

Phase 2 (real Word, rules of plan Task 39): no foreign WINWORD; PC idle >= 60 s; Word started from the
shell with /x /w, 15 s wait, exactly one blank "Document..."; keys only through vq.Input, and the run
stops when input arrives that we did not send. The probe is loaded with AddIns.Add(path, True),
unloaded the same way, and _forget_addin drops its registration. Word is quit with Saved = True.
Normal.dotm, the SkripsiKit settings.json and the Indonesian exclude .lex are hashed before/after
(settings.json is put back byte for byte if Word rewrote it). Exit 0 = every pass criterion met.
"""
from __future__ import annotations

import argparse
import ctypes
import gc
import hashlib
import json
import os
import re
import subprocess
import sys
import time
from ctypes import wintypes
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[4]
for p in (ROOT / "tools", ROOT / "tools" / "videoqa", ROOT / "tests", HERE):
    sys.path.insert(0, str(p))

import pythoncom  # noqa: E402

import realword  # noqa: E402
import vq  # noqa: E402
from conftest import _forget_addin  # noqa: E402
from make_probe import make_probe  # noqa: E402
from vbadialog import DialogWatchdog  # noqa: E402
from vbom import wait_exit, word_pids  # noqa: E402
from wordsession import LeftoverGuard, start_word  # noqa: E402

CANDIDATES = ["Ctrl+Alt+F7", "Ctrl+F7", "Ctrl+Alt+F8", "Ctrl+Shift+F8", "Ctrl+Alt+J", "Ctrl+Alt+W",
              "Ctrl+Alt+Q", "Ctrl+Alt+B", "Ctrl+Alt+X"]
CONTROLS = ["Ctrl+B", "Ctrl+Alt+E", "Ctrl+Alt+G"]      # sanity rows, never candidates
EXTRA_KLIDS = "00000407,00000415,00020409"              # German, Polish (Programmers), US-International
SOURCES = [HERE / "spike1.bas", HERE / "clsSpike1Events.cls", HERE / "frmSpike1.json"]
APPDATA = Path(os.environ["APPDATA"])
NORMAL = APPDATA / "Microsoft" / "Templates" / "Normal.dotm"
SETTINGS = APPDATA / "SkripsiKit" / "settings.json"
LEX = APPDATA / "Microsoft" / "UProof" / "ExcludeDictionaryID0421.lex"
BUBBLE_TITLE = "SKSpike1Bubble"
TYPED = "qwertyuiopasdfghjklz"                          # 20 characters, no space (no AutoCorrect)

k32 = ctypes.windll.kernel32
u32 = ctypes.windll.user32
k32.GetTickCount.restype = wintypes.DWORD


class LASTINPUTINFO(ctypes.Structure):
    _fields_ = [("cbSize", wintypes.UINT), ("dwTime", wintypes.DWORD)]


class GUITHREADINFO(ctypes.Structure):
    _fields_ = [("cbSize", wintypes.DWORD), ("flags", wintypes.DWORD), ("hwndActive", wintypes.HWND),
                ("hwndFocus", wintypes.HWND), ("hwndCapture", wintypes.HWND), ("hwndMenuOwner", wintypes.HWND),
                ("hwndMoveSize", wintypes.HWND), ("hwndCaret", wintypes.HWND), ("rcCaret", wintypes.RECT)]


def tick() -> int:
    return k32.GetTickCount()


def last_input() -> int:
    li = LASTINPUTINFO(ctypes.sizeof(LASTINPUTINFO), 0)
    u32.GetLastInputInfo(ctypes.byref(li))
    return li.dwTime


def idle_ms() -> int:
    return (tick() - last_input()) & 0xFFFFFFFF


def wait_user_idle(seconds: float, max_wait: float) -> float:
    t0 = time.time()
    while True:
        idle = idle_ms() / 1000
        if idle >= seconds:
            return idle
        if time.time() - t0 > max_wait:
            raise SystemExit(f"PC not idle for {seconds} s within {max_wait} s (owner active): no real input sent")
        time.sleep(min(5.0, seconds - idle + 0.5))


def focus_of(main: int):
    gi = GUITHREADINFO(cbSize=ctypes.sizeof(GUITHREADINFO))
    u32.GetGUIThreadInfo(vq.tid_of(main), ctypes.byref(gi))
    f = gi.hwndFocus or 0
    return {"fg": vq.win_class(u32.GetForegroundWindow()), "fg_is_main": u32.GetForegroundWindow() == main,
            "focus": vq.win_class(f) if f else "(0)", "active": vq.win_class(gi.hwndActive) if gi.hwndActive else "(0)"}


def sha(p: Path):
    return hashlib.sha256(p.read_bytes()).hexdigest() if p.exists() else None


def bubble(pid: int):
    for h, c, t in vq.word_windows(pid):
        if c == "ThunderDFrame" and t == BUBBLE_TITLE:
            return h
    return None


class Keys:
    """vq.Input plus a user-input check: stop when the last input is newer than our last send."""

    def __init__(self, inp: vq.Input, rec: list):
        self.inp, self.rec, self.last = inp, rec, tick()

    def _check(self):
        newer = (last_input() - self.last) & 0xFFFFFFFF
        if 250 < newer < 0x80000000:
            raise vq.AbortRun(f"input we did not send ({newer} ms after our last send): stopped")

    def key(self, combo: str):
        self._check()
        t = tick()
        self.inp.key(combo)
        self.last = tick()
        self.rec.append(("key", combo, t))
        return t

    def text(self, s: str, delay: float):
        t = tick()
        for ch in s:
            self._check()
            self.inp.text(ch, delay=0)
            self.last = tick()
            time.sleep(delay)
        self.rec.append(("text", s, t, tick()))
        return t


# ------------------------------------------------------------------ phase 1: shortcuts (hidden Word)
def norm_keys(k: str) -> str:
    parts = [p.strip().lower() for p in k.split("+")]
    mods = sorted(p for p in parts[:-1])
    return "+".join(mods + [parts[-1]])


def profile_keys() -> dict[str, set[str]]:
    out = {}
    for pid in ("ctrl", "alt"):
        data = json.loads((ROOT / "profiles" / "keys" / f"{pid}.json").read_text(encoding="utf-8"))
        out[pid] = {norm_keys(b["keys"]) for b in data["bindings"]}
    out["toggle"] = {norm_keys("Alt+Shift+0")}
    return out


def parse_altgr(field: str):
    """'4090409=0 4070407=1:40' -> [(hkl, n, [codes])]"""
    res = []
    for item in field.split():
        hkl, rest = item.split("=")
        n, _, codes = rest.partition(":")
        res.append((hkl, int(n), [int(c, 16) for c in codes.split(".")] if codes else []))
    return res


def shortcut_phase(probe: Path, out: Path) -> dict:
    pythoncom.CoInitialize()
    w, pids, guard = start_word()
    dog = DialogWatchdog(pids).start()
    res = {"pids": sorted(pids)}
    try:
        w.Visible = False
        w.DisplayAlerts = 0
        unloaded = []
        for ad in list(w.AddIns):
            try:
                if ad.Installed and "STARTUP" in str(ad.Path).upper():
                    ad.Installed = False                    # this process only; reloads at next start
                    unloaded.append(ad.Name)
            except Exception:  # noqa: BLE001
                pass
        res["unloaded_startup"] = unloaded
        res["word"] = f"{w.Version}.{w.Build}"
        doc = w.Documents.Add()                            # R29: a user document keeps ClearAll's host away
        ad = w.AddIns.Add(str(probe), True)
        res["compile"] = w.Run("Spike1_CompileCheck")
        raw = w.Run("Spike1_Shortcuts", ";".join(CANDIDATES + CONTROLS), EXTRA_KLIDS)
        ad.Installed = False
        ad = None
        _forget_addin(w, probe)
        doc.Close(0)
        doc = None
    finally:
        try:
            w.NormalTemplate.Saved = True
        except Exception:  # noqa: BLE001
            pass
        try:
            w.Quit(0)
        except Exception:  # noqa: BLE001
            pass
        w = None
        gc.collect()
        res["exited"] = wait_exit(pids, 30000)              # Quit returns before the process ends
        dog.stop()
        if guard is not None:
            guard.stop()
    if dog.messages:
        raise SystemExit("VBA dialog in hidden Word: " + " || ".join(dog.messages))
    (out / "shortcuts-raw.txt").write_text(raw, encoding="utf-8")
    prof = profile_keys()
    rows = []
    for line in raw.split("\n"):
        if not line or line.startswith("#"):
            res.setdefault("meta", []).append(line)
            continue
        keys, code, cmd, cat, normal, altgr = line.split("|")
        nk = norm_keys(keys)
        layouts = parse_altgr(altgr) if altgr else []
        altgr_hits = [(h, n, c) for h, n, c in layouts if n < 0 or any(x >= 0x20 for x in c)]
        row = {"keys": keys, "code": int(code), "findkey": cmd, "category": int(cat), "normal": normal,
               "altgr": altgr, "control": keys in CONTROLS,
               "native_free": cmd == "" and normal == "",
               "profile_ctrl_free": nk not in prof["ctrl"], "profile_alt_free": nk not in prof["alt"],
               "toggle_free": nk not in prof["toggle"], "not_sk_note_case": nk != norm_keys("Ctrl+Alt+G"),
               "altgr_safe": not altgr_hits, "altgr_hits": altgr_hits}
        row["free"] = (not row["control"] and row["native_free"] and row["profile_ctrl_free"]
                       and row["profile_alt_free"] and row["toggle_free"] and row["not_sk_note_case"]
                       and row["altgr_safe"])
        rows.append(row)
    res["rows"] = rows
    res["free"] = [r["keys"] for r in rows if r["free"]]
    return res


# ------------------------------------------------------------------ phase 2: real Word
def parse_log(path: Path):
    events = []
    for line in path.read_text(encoding="ascii", errors="replace").splitlines():
        m = re.match(r"(\d+) (\S+)(.*)", line)
        if not m:
            continue
        kv = dict(re.findall(r"(\w+)=(\S*)", m.group(3)))
        events.append({"t": int(m.group(1)), "kind": m.group(2), "kv": kv, "line": line})
    return events


def real_word_phase(probe: Path, out: Path, idle_max_wait: float) -> dict:
    res: dict = {"stages": {}}
    log = out / "spike1-log.txt"
    if log.exists():
        log.unlink()
    foreign = word_pids()
    if foreign:
        raise SystemExit(f"foreign WINWORD running {sorted(foreign)}: real-Word run paused (house rules)")
    res["idle_before_s"] = wait_user_idle(60, idle_max_wait)
    before = {"normal": sha(NORMAL), "normal_mtime": NORMAL.stat().st_mtime if NORMAL.exists() else None,
              "lex": sha(LEX), "settings": sha(SETTINGS)}
    settings_bytes = SETTINGS.read_bytes() if SETTINGS.exists() else None
    proc = subprocess.Popen([realword.EXE, "/x", "/w"])
    pid, main = proc.pid, None
    rec: list = []
    app = ad = ac_old = None
    try:
        for _ in range(90):
            time.sleep(1)
            ws = [x for x in vq.word_windows(pid) if x[1] == "OpusApp"]
            if ws:
                main = ws[0][0]
                break
        if not main:
            raise SystemExit("no Word window")
        time.sleep(15)
        app = realword.app_of(main)
        docs = [(d.Name, d.Content.Text) for d in app.Documents]
        modal = vq.modal_windows(pid, main)
        res["start_docs"], res["start_modal"] = docs, [x[1:] for x in modal]
        if len(docs) != 1 or not docs[0][0].startswith("Document") or docs[0][1] not in ("", "\r") or modal:
            raise SystemExit(f"not exactly one blank Document: {docs} modal={modal}")
        res["word"] = f"{app.Version}.{app.Build}"
        res["com_addins"] = [c.ProgId for c in app.COMAddIns if c.Connect]
        res["startup"] = [a.Name for a in app.AddIns if a.Installed]
        # Word's own AutoCorrect turns "resiko " into "risiko " in an Indonesian document (run 1), so the
        # bubble word would never be in the text: ReplaceText is off for this run and put back before Quit.
        try:
            entry = app.AutoCorrect.Entries("resiko").Value
        except Exception:  # noqa: BLE001
            entry = None
        ac_old = bool(app.AutoCorrect.ReplaceText)
        res["autocorrect"] = {"replace_text": ac_old, "entry_resiko": entry,
                              "doc_language": int(app.ActiveDocument.Content.LanguageID)}
        app.AutoCorrect.ReplaceText = False
        ad = app.AddIns.Add(str(probe), True)
        res["start"] = app.Run("Spike1_Start", str(log), str(int(main)))
        inp = vq.Input(main, pid, log=lambda *_: None)
        inp.guard()
        keys = Keys(inp, rec)
        time.sleep(1)

        # stage A: type, then let the ticks run idle
        a0 = keys.text("Hasil resiko tinggi ", delay=0.08)
        time.sleep(3.5)
        vq.shot(out / "s1-typed.png")
        res["stages"]["A"] = {"t0": a0, "t1": tick(), "focus": focus_of(main)}

        # stage B: Left x12, watch for the bubble after every press
        lefts, first = [], None
        for i in range(12):
            t = keys.key("left")
            lefts.append(t)
            end = time.time() + 0.45
            while time.time() < end:
                if first is None and bubble(pid):
                    first = {"press": i + 1, "python_ms": tick() - t}
                time.sleep(0.01)
        time.sleep(0.3)
        h = bubble(pid)
        res["stages"]["B"] = {"lefts": lefts, "first_visible": first, "bubble_rect": vq.win_rect(h) if h else None,
                              "focus": focus_of(main), "sel_start": app.Selection.Start}
        vq.shot(out / "s2-bubble.png")

        # stage C: 20 characters while the bubble shows
        c0 = keys.text(TYPED, delay=0.06)
        c1 = tick()
        time.sleep(0.3)
        res["stages"]["C"] = {"t0": c0, "t1": c1, "focus": focus_of(main), "bubble_after": bool(bubble(pid)),
                              "text": app.ActiveDocument.Content.Text}
        vq.shot(out / "s3-typed20.png")
        time.sleep(3.5)
        res["stages"]["C"]["bubble_after_ticks"] = bool(bubble(pid))
        vq.shot(out / "s3b-after-ticks.png")

        # stage D: Esc while the bubble shows (F8 extend mode proves Word still gets Esc)
        keys.key("end")
        keys.text(" resiko", delay=0.08)
        time.sleep(2)
        keys.key("left")
        time.sleep(0.4)
        keys.key("left")
        time.sleep(0.6)
        shown_before = bool(bubble(pid))
        keys.key("f8")
        time.sleep(0.5)
        ext_f8 = bool(app.Selection.ExtendMode)
        if not ext_f8:                                      # run 1: F8 did not switch extend mode on
            app.Selection.ExtendMode = True
        ext_before = bool(app.Selection.ExtendMode)
        vq.shot(out / "s4-before-esc.png")
        t_esc = keys.key("esc")
        time.sleep(0.8)
        res["stages"]["D"] = {"shown_before": shown_before, "extend_after_f8": ext_f8, "extend_before": ext_before,
                              "t_esc": t_esc,
                              "extend_after": bool(app.Selection.ExtendMode), "shown_after": bool(bubble(pid)),
                              "focus": focus_of(main)}
        vq.shot(out / "s5-after-esc.png")

        # stage E: continuous typing (~6 s) to see whether ticks are held back
        keys.key("end")
        time.sleep(0.3)
        e0 = keys.text("abcdefghij" * 12, delay=0.04)
        e1 = tick()
        time.sleep(3.5)
        res["stages"]["E"] = {"t0": e0, "t1": e1, "chars": 120, "focus": focus_of(main)}
        vq.shot(out / "s6-continuous.png")
        res["final_text"] = app.ActiveDocument.Content.Text
    except vq.AbortRun as exc:
        res["aborted"] = str(exc)
    finally:
        if app is not None:
            try:
                app.Run("Spike1_Stop")
            except Exception as exc:  # noqa: BLE001
                res["stop_error"] = str(exc)
            time.sleep(3.5)                                 # let a pending OnTime tick fire and end
            try:
                ad = ad or app.AddIns(probe.name)
                ad.Installed = False
            except Exception as exc:  # noqa: BLE001
                res["unload_error"] = str(exc)
            ad = None
            _forget_addin(app, probe)
            try:
                if ac_old is not None:
                    app.AutoCorrect.ReplaceText = ac_old
                    res["autocorrect"]["restored"] = bool(app.AutoCorrect.ReplaceText) == ac_old
            except Exception as exc:  # noqa: BLE001
                res["autocorrect_restore_error"] = str(exc)
            try:
                for d in list(app.Documents):
                    d.Saved = True
                app.NormalTemplate.Saved = True
                app.Quit(0)
            except Exception as exc:  # noqa: BLE001
                res["quit_error"] = str(exc)
            app = None
            gc.collect()
        try:
            proc.wait(timeout=30)
        except subprocess.TimeoutExpired:
            proc.kill()                                     # our own Word only
            res["killed"] = True
        if settings_bytes is not None and SETTINGS.exists() and SETTINGS.read_bytes() != settings_bytes:
            SETTINGS.write_bytes(settings_bytes)
            res["settings_restored"] = True
        res["after"] = {"normal": sha(NORMAL), "normal_mtime": NORMAL.stat().st_mtime if NORMAL.exists() else None,
                        "lex": sha(LEX), "settings": sha(SETTINGS)}
        res["before"] = before
        res["keys_sent"] = rec
    res["log"] = [e["line"] for e in parse_log(log)] if log.exists() else []
    return res


def judge(rw: dict, sc: dict) -> dict:
    ev = [dict(e) for e in parse_log(Path(rw["log_path"]))] if rw.get("log_path") else []
    shows = [e for e in ev if e["kind"] == "show"]
    sels = [e for e in ev if e["kind"] == "sel"]
    ticks = [e for e in ev if e["kind"] == "tick"]
    st = rw["stages"]
    c = {}
    # 1. bubble <= 300 ms after the arrow press that put the cursor into the word
    if shows and "B" in st:
        s0 = shows[0]
        t_focus = int(s0["kv"]["t_focus"])
        press = max(t for t in st["B"]["lefts"] if t <= int(s0["kv"]["t_event"]))
        c["bubble_ms"] = {"vba_event_to_focus": int(float(s0["kv"]["ms_event_to_focus"])),
                          "key_to_focus": t_focus - press, "python_visible": st["B"]["first_visible"],
                          "pass": t_focus - press <= 300}
    else:
        c["bubble_ms"] = {"pass": False, "why": "no show"}
    # 2. all 20 typed characters are in the document
    txt = st.get("C", {}).get("text", "")
    c["typed20"] = {"text": txt, "pass": TYPED in txt}
    # 3. foreground = Word main window, GetFocus = _WwG (VBA right after show, Python after B and C)
    vb = [(e["kv"].get("fg"), e["kv"].get("focus")) for e in shows]
    py = [st[k]["focus"] for k in ("B", "C", "D") if k in st]
    c["focus"] = {"vba_after_show": vb, "python": py,
                  "pass": bool(vb) and all(v == ("OpusApp", "_WwG") for v in vb)
                  and all(p["fg_is_main"] and p["focus"] == "_WwG" for p in py)}
    # 4. bubble top within one line height below the word
    gaps = [(int(e["kv"]["gap_px"]), int(e["kv"]["line_px"])) for e in shows]
    c["position"] = {"gap_line_px": gaps, "pass": bool(gaps) and all(0 <= g <= ln for g, ln in gaps)}
    # 5. no event or tick per keystroke (typing stages C and E)
    per = {}
    for k in ("C", "E"):
        if k in st:
            t0, t1 = st[k]["t0"], st[k]["t1"] + 200
            n_sel = sum(1 for e in sels if t0 <= e["t"] <= t1)
            tk = [e["t"] for e in ticks if t0 <= e["t"] <= t1]
            per[k] = {"ms": t1 - 200 - t0, "sel_events": n_sel, "ticks": len(tk),
                      "tick_gaps": [b - a for a, b in zip(tk, tk[1:])]}
    c["per_keystroke"] = {"stages": per, "pass": bool(per) and all(
        v["sel_events"] == 0 and v["ticks"] <= v["ms"] / 1000 + 1 for v in per.values())}
    # 6. Esc seen by the hook and still reaches Word
    d = st.get("D", {})
    esc = [e for e in ev if " hook esc " in e["line"]]
    c["esc"] = {"hook_lines": [e["line"] for e in esc], **d,
                "pass": bool(esc) and d.get("shown_before") and d.get("extend_before") is True
                and d.get("extend_after") is False and not d.get("shown_after")}
    # 7. at least 3 candidates free
    c["shortcuts"] = {"free": sc.get("free", []), "pass": len(sc.get("free", [])) >= 3}
    # house rules
    b, a = rw.get("before", {}), rw.get("after", {})
    c["house"] = {"normal_same": b.get("normal") == a.get("normal") and b.get("normal_mtime") == a.get("normal_mtime"),
                  "lex_same": b.get("lex") == a.get("lex"), "settings_same_after": b.get("settings") == a.get("settings"),
                  "no_word_left": not word_pids(),
                  "autocorrect_restored": rw.get("autocorrect", {}).get("restored", True)}
    c["all_pass"] = all(v.get("pass") for k, v in c.items() if isinstance(v, dict) and "pass" in v) \
        and all(c["house"].values()) and "aborted" not in rw
    # tick cadence while idle (stage A)
    if "A" in st:
        tk = [e["t"] for e in ticks if st["A"]["t0"] <= e["t"] <= st["A"]["t1"]]
        c["idle_tick_gaps"] = [b - a for a, b in zip(tk, tk[1:])]
    return c


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("out", type=Path)
    ap.add_argument("--shortcuts-only", action="store_true")
    ap.add_argument("--idle-max-wait", type=float, default=1800)
    a = ap.parse_args(argv)
    out = a.out.resolve()
    out.mkdir(parents=True, exist_ok=True)
    with LeftoverGuard("spike1"):
        probe = make_probe(out / "addin" / "Spike1Probe.dotm", SOURCES)
        sc = shortcut_phase(probe, out)
        (out / "shortcuts.json").write_text(json.dumps(sc, indent=1), encoding="utf-8")
        print("shortcuts free:", sc["free"])
        for r in sc["rows"]:
            print(f'  {r["keys"]:<14} findkey={r["findkey"]!r:<22} normal={r["normal"]!r} cat={r["category"]} '
                  f'ctrl={r["profile_ctrl_free"]} alt={r["profile_alt_free"]} altgr={r["altgr"]} free={r["free"]}')
        if a.shortcuts_only:
            return 0
        rw = real_word_phase(probe, out, a.idle_max_wait)
        rw["log_path"] = str(out / "spike1-log.txt")
    verdict = judge(rw, sc)
    (out / "realword.json").write_text(json.dumps(rw, indent=1, default=str), encoding="utf-8")
    (out / "verdict.json").write_text(json.dumps(verdict, indent=1, default=str), encoding="utf-8")
    for k, v in verdict.items():
        print(k, json.dumps(v, default=str)[:400])
    return 0 if verdict["all_pass"] else 1


if __name__ == "__main__":
    sys.exit(main())
