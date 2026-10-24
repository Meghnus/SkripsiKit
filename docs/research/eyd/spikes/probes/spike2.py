"""EYD checker Spike 2 driver: right-click menus from customUI14 (questions 1-4 of Task 2). Findings, not
product code.

    python docs/research/eyd/spikes/probes/spike2.py OUT_DIR [--discover] [--idle-max-wait S]

Two probe templates are built with make_probe.py (macro table always injected, F38):
* A: src/ribbon/customUI.xml as the 2006/01 part only (what the product ships today);
* B: the same 2006/01 part plus probes/spike2.xml as customUI14.xml (2009/07): the same ribbon with
  onLoad Spike2_OnLoad14, plus a contextMenus block (two buttons per menu: one getLabel counter, one static
  label; both getVisible and insertBeforeMso). --discover strips insertBeforeMso, so our buttons go to the
  end of each menu and the dump shows the menus' own first items and their AutomationIds.

Phase 1 (hidden private Word, no input): STARTUP templates unloaded for that process only, B loaded and
compiled (Spike2_CompileCheck), so a compile error can never show as a modal dialog in the visible Word.

Phase 2 (real Word, rules of plan Task 39 as in spike1.py): no foreign WINWORD; PC idle >= 60 s; /x /w,
15 s wait, exactly one blank "Document..."; all input through vq.Input (here a right-click added to it),
and the run stops when input arrives that we did not send. The STARTUP SkripsiKit.dotm is unloaded for this
Word process only (ribbon callbacks are found by macro name, so the product would answer the probe's SK_*
callbacks), and "Check spelling as you type" is switched on for the run and put back before Quit. The test
document is written through COM.
A is loaded, its tab selected with IRibbonUI.ActivateTab and the ribbon read by UI Automation (labels
"P:<id>"); A is unloaded; B is loaded and read the same way. Then real right-clicks at Window.GetPoint of
words in plain text, a misspelled word, a table, a heading, a list and a footnote; after each the popup
is read by UI Automation (item names in order), then Esc. Probes are unloaded with Installed = False and
_forget_addin; Word is quit with Saved = True. Normal.dotm, settings.json and the Indonesian exclude .lex
are hashed before/after. Exit 0 = every pass criterion met.
"""
from __future__ import annotations

import argparse
import gc
import json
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
import spike1  # noqa: E402  (idle check, input-abort Keys, hashes, log parser)
import vq  # noqa: E402
from conftest import _forget_addin  # noqa: E402
from make_probe import make_probe  # noqa: E402
from vbadialog import DialogWatchdog  # noqa: E402
from vbom import wait_exit, word_pids  # noqa: E402
from wordsession import LeftoverGuard, start_word  # noqa: E402

SOURCES = [HERE / "spike2.bas", HERE / "clsSpike2Events.cls"]
RIBBON06 = ROOT / "src" / "ribbon" / "customUI.xml"
RIBBON14 = HERE / "spike2.xml"
TAGS = {"Spell": "ContextMenuSpell", "Text": "ContextMenuText", "Table": "ContextMenuTextTable",
        "Heading": "ContextMenuHeading", "List": "ContextMenuList", "Footnotes": "ContextMenuFootnotes",
        "Footnote": "ContextMenuFootnote"}         # the brief's ContextMenuFootnotes does not exist (run 2)
MISSPELT = "xqzvbkt"
MISSPELT_TABLE = "zqxwvtk"
# (case, word, story 1 = main text / 2 = footnotes, mode visible, mode invalidate)
CASES = [
    ("text1", "pertama", 1, True, False),
    ("text2", "biasa", 1, True, False),
    ("spell", MISSPELT, 1, True, False),
    ("spell_sugg", "kalimta", 1, True, False),
    ("table", "tabel", 1, True, False),
    ("tablespell", MISSPELT_TABLE, 1, True, False),
    ("heading", "Judul", 1, True, False),
    ("list", "Butir", 1, True, False),
    ("footnote", "Catatan", 2, True, False),
    ("footref", "", 99, True, False),
    ("hidden_text", "pertama", 1, False, False),
    ("hidden_spell", MISSPELT, 1, False, False),
    ("inval_text1", "berisi", 1, True, True),
    ("inval_text2", "kata", 1, True, True),
]
MOUSEEVENTF_RIGHTDOWN, MOUSEEVENTF_RIGHTUP = 0x0008, 0x0010

POPUP_PS = r"""
param([int]$ProcId,[string]$Out)
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
$root=[Windows.Automation.AutomationElement]::RootElement
$pc=New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ProcessIdProperty,$ProcId)
$ct=[Windows.Automation.AutomationElement]::ControlTypeProperty
$nm=[Windows.Automation.AutomationElement]::NameProperty
$isMenu=New-Object Windows.Automation.AndCondition((New-Object Windows.Automation.PropertyCondition($ct,[Windows.Automation.ControlType]::Menu)),(New-Object Windows.Automation.PropertyCondition($nm,'Context Menu')))
$isItem=New-Object Windows.Automation.PropertyCondition($ct,[Windows.Automation.ControlType]::MenuItem)
$tops=$root.FindAll('Children',$pc)
$res=@()
$k=0
foreach($t in $tops){
  $tc=$t.Current
  foreach($m in $t.FindAll('Descendants',$isMenu)){
    $k++
    $mc=$m.Current
    $r=$mc.BoundingRectangle
    $res+=[pscustomobject]@{ctx=$k;win=$tc.ClassName;n=$mc.Name;t=$mc.ControlType.ProgrammaticName;x=[int]$r.X;y=[int]$r.Y;w=[int]$r.Width;h=[int]$r.Height;id=$mc.AutomationId;en=$mc.IsEnabled}
    foreach($e in $m.FindAll('Descendants',$isItem)){
      try{
        $c=$e.Current
        if($c.IsOffscreen){continue}
        $r=$c.BoundingRectangle
        $res+=[pscustomobject]@{ctx=$k;win=$tc.ClassName;n=$c.Name;t=$c.ControlType.ProgrammaticName;x=[int]$r.X;y=[int]$r.Y;w=[int]$r.Width;h=[int]$r.Height;id=$c.AutomationId;en=$c.IsEnabled}
      }catch{}
    }
  }
}
$res | ConvertTo-Json -Compress | Out-File -Encoding utf8 $Out
"""


def tick() -> int:
    return spike1.tick()


class RInput(vq.Input):
    """vq.Input plus a real right-click; the target must be the _WwG window of OUR Word."""

    def rclick(self, x: int, y: int):
        self.guard()
        vq.u32.SetCursorPos(int(x), int(y))
        time.sleep(0.3)
        h = vq.u32.WindowFromPoint(wintypes.POINT(int(x), int(y)))
        if not h or vq.pid_of(h) != self.pid or vq.win_class(h) != "_WwG":
            raise vq.AbortRun(f"right-click target ({x},{y}) is not our document window: hwnd={h}")
        self.guard()
        vq._send([vq._mouse(MOUSEEVENTF_RIGHTDOWN)])
        time.sleep(0.06)
        vq._send([vq._mouse(MOUSEEVENTF_RIGHTUP)])
        self.sent += 1
        self.log(f"rclick {x},{y}")


class Acts(spike1.Keys):
    """spike1.Keys (stops on input we did not send) plus the right-click."""

    def rclick(self, x: int, y: int):
        self._check()
        t = tick()
        self.inp.rclick(x, y)
        self.last = tick()
        self.rec.append(("rclick", x, y, t))
        return t


def popup_dump(pid: int, out: Path, tmp: Path) -> list:
    """Read-only UIA dump of Word's open "Context Menu" element and the menu items inside it (the popup is
    a child of the main window in the UIA tree; run 2). Sends no input."""
    tmp.mkdir(parents=True, exist_ok=True)
    ps1 = tmp / "uia_popup.ps1"
    ps1.write_text(POPUP_PS, encoding="utf-8")
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps1),
                    "-ProcId", str(pid), "-Out", str(out)], capture_output=True, timeout=240)
    try:
        data = json.loads(out.read_text(encoding="utf-8-sig"))
    except Exception:  # noqa: BLE001
        return []
    return data if isinstance(data, list) else [data]


def menu_items(dump: list) -> list:
    """Menu items of the context menu (descendants of the UIA "Context Menu" element), top to bottom."""
    items = [e for e in dump if e.get("t") == "ControlType.MenuItem" and e.get("n")]
    seen, out = set(), []
    for e in sorted(items, key=lambda e: (e["y"], e["x"])):
        k = (e["n"], e["x"], e["y"])
        if k not in seen:
            seen.add(k)
            out.append({"n": e["n"], "id": e.get("id", ""), "y": e["y"], "h": e["h"], "win": e.get("win")})
    return out


def is_ours(name: str) -> bool:
    return bool(re.match(r"SK(static )?(" + "|".join(TAGS) + r")\b", name))


def strip_insert_before(src: Path, dst: Path) -> Path:
    dst.write_text(re.sub(r' insertBeforeMso="[^"]*"', "", src.read_text(encoding="utf-8")), encoding="utf-8")
    return dst


# ------------------------------------------------------------------ phase 1: compile (hidden Word)
def compile_phase(probe: Path) -> dict:
    pythoncom.CoInitialize()
    w, pids, guard = start_word()
    dog = DialogWatchdog(pids).start()
    res = {"pids": sorted(pids)}
    try:
        w.Visible = False
        w.DisplayAlerts = 0
        for ad in list(w.AddIns):
            try:
                if ad.Installed and "STARTUP" in str(ad.Path).upper():
                    ad.Installed = False                    # this process only
            except Exception:  # noqa: BLE001
                pass
        doc = w.Documents.Add()
        ad = w.AddIns.Add(str(probe), True)
        res["compile"] = w.Run("Spike2_CompileCheck")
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
        res["exited"] = wait_exit(pids, 30000)
        dog.stop()
        if guard is not None:
            guard.stop()
    if dog.messages:
        raise SystemExit("VBA dialog in hidden Word: " + " || ".join(dog.messages))
    return res


# ------------------------------------------------------------------ phase 2: real Word
def build_document(app) -> dict:
    """Plain text, a misspelled word, a heading, a list, a table and a footnote, written through COM."""
    doc = app.ActiveDocument
    rng = doc.Content
    rng.Text = ("Kalimat pertama berisi kata biasa untuk diuji.\r"
                f"Ada kata {MISSPELT} yang salah eja di sini, juga kalimta.\r"
                "Judul Bab Uji\r"
                "Butir daftar pertama\r"
                "Tabel di bawah ini.\r"
                "Penutup.")
    doc.Content.LanguageID = 1057                           # id-ID
    doc.Content.NoProofing = False
    doc.Paragraphs(3).Style = -2                            # wdStyleHeading1
    doc.Paragraphs(4).Range.ListFormat.ApplyBulletDefault()
    p5 = doc.Paragraphs(5).Range
    after = doc.Range(p5.End, p5.End)
    after.InsertParagraphAfter()
    cell_par = doc.Paragraphs(6).Range
    t = doc.Tables.Add(cell_par, 2, 2)
    t.Cell(1, 1).Range.Text = "Isi sel tabel"
    t.Cell(1, 2).Range.Text = "sel kanan"
    t.Cell(2, 1).Range.Text = f"ada {MISSPELT_TABLE} juga"
    t.Cell(2, 2).Range.Text = "akhir"
    p1 = doc.Paragraphs(1).Range
    ref = doc.Range(p1.End - 1, p1.End - 1)
    fn = doc.Footnotes.Add(ref)
    fn.Range.Text = "Catatan kaki uji coba."
    doc.Content.LanguageID = 1057
    doc.StoryRanges(2).LanguageID = 1057
    app.ActiveWindow.View.Type = 3                          # print layout
    time.sleep(4)                                           # background spelling check
    errs = [e.Text for e in doc.Content.SpellingErrors]
    return {"paragraphs": [doc.Paragraphs(i).Range.Text for i in range(1, doc.Paragraphs.Count + 1)],
            "spelling_errors": errs, "check_as_you_type": bool(app.Options.CheckSpellingAsYouType),
            "style3": str(doc.Paragraphs(3).Style), "list4": int(doc.Paragraphs(4).Range.ListFormat.ListType),
            "tables": doc.Tables.Count, "footnotes": doc.Footnotes.Count}


def ribbon_read(app, pid: int, out: Path, name: str) -> dict:
    r = {"activate": app.Run("Spike2_ActivateTab")}
    time.sleep(2.5)
    vq.shot(out / f"ribbon-{name}.png")
    dump = vq.uia_dump(pid, out / f"uia-ribbon-{name}.json", out / "tmp")
    ours = [(e["n"], e["t"], e["w"], e["h"]) for e in dump if str(e.get("n", "")).startswith("P:")]
    r["items"] = ours
    r["state"] = app.Run("Spike2_State")
    return r


def load_probe(app, probe: Path, log: Path):
    ad = app.AddIns.Add(str(probe), True)
    time.sleep(3)                                           # ribbon onLoad + first label calls
    start = app.Run("Spike2_Start", str(log))
    return ad, start


def unload_probe(app, probe: Path, ad, res: dict, key: str):
    try:
        app.Run("Spike2_Stop")
    except Exception as exc:  # noqa: BLE001
        res[key + "_stop_error"] = str(exc)
    try:
        ad = ad or app.AddIns(probe.name)
        ad.Installed = False
    except Exception as exc:  # noqa: BLE001
        res[key + "_unload_error"] = str(exc)
    _forget_addin(app, probe)
    time.sleep(1.5)


def check_modal(pid: int, main: int):
    m = vq.modal_windows(pid, main)
    if m:
        raise vq.AbortRun(f"modal window in Word: {[x[1:] for x in m]}")


def real_word_phase(probe_a: Path, probe_b: Path, out: Path, idle_max_wait: float) -> dict:
    res: dict = {"cases": {}}
    log_a, log_b = out / "spike2-log-A.txt", out / "spike2-log-B.txt"
    for lg in (log_a, log_b):
        if lg.exists():
            lg.unlink()
    foreign = word_pids()
    if foreign:
        raise SystemExit(f"foreign WINWORD running {sorted(foreign)}: real-Word run paused (house rules)")
    res["idle_before_s"] = spike1.wait_user_idle(60, idle_max_wait)
    before = {"normal": spike1.sha(spike1.NORMAL),
              "normal_mtime": spike1.NORMAL.stat().st_mtime if spike1.NORMAL.exists() else None,
              "lex": spike1.sha(spike1.LEX), "settings": spike1.sha(spike1.SETTINGS)}
    settings_bytes = spike1.SETTINGS.read_bytes() if spike1.SETTINGS.exists() else None
    proc = subprocess.Popen([realword.EXE, "/x", "/w"])
    pid, main = proc.pid, None
    rec: list = []
    app = ad = None
    loaded = spell_old = None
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
        # Ribbon callbacks are looked up by macro name: with the product loaded, the probe's SK_GetLabel and
        # SK_RibbonOnLoad calls went to the product's subs (discovery run 1). The product template is
        # unloaded for this Word process only (STARTUP templates load again at the next start).
        res["product_unloaded"] = []
        for a_ in list(app.AddIns):
            if a_.Installed and a_.Name.lower() == "skripsikit.dotm":
                a_.Installed = False
                res["product_unloaded"].append(a_.Name)
        time.sleep(1)
        # The owner's Word has "Check spelling as you type" off (discovery run 1): no word is marked and the
        # spelling menu never shows. On for the run, put back before Quit (like AutoCorrect in Spike 1).
        spell_old = bool(app.Options.CheckSpellingAsYouType)
        res["spell_as_you_type"] = {"before": spell_old}
        app.Options.CheckSpellingAsYouType = True
        res["document"] = build_document(app)
        vq.shot(out / "s0-document.png")

        # ribbon, variant A (2006/01 part only)
        ad, res["start_A"] = load_probe(app, probe_a, log_a)
        loaded = probe_a
        check_modal(pid, main)
        res["ribbon_A"] = ribbon_read(app, pid, out, "A")
        unload_probe(app, probe_a, ad, res, "A")
        ad = loaded = None

        # ribbon, variant B (2006/01 + 2009/07 parts)
        ad, res["start_B"] = load_probe(app, probe_b, log_b)
        loaded = probe_b
        check_modal(pid, main)
        res["ribbon_B"] = ribbon_read(app, pid, out, "B")

        inp = RInput(main, pid, log=lambda *_: None)
        inp.guard()
        acts = Acts(inp, rec)
        time.sleep(1)
        for name, word, story, visible, inval in CASES:
            case: dict = {"word": word, "story": story, "visible": visible, "invalidate": inval}
            case["mode"] = app.Run("Spike2_SetMode", visible, inval)
            pt = app.Run("Spike2_PointOf", word, story)
            case["point"] = pt
            parts = pt.split()
            if len(parts) != 6 or not all(re.fullmatch(r"-?\d+", x) for x in parts):
                case["skipped"] = "no point"
                res["cases"][name] = case
                continue
            left, top, wd, ht = (int(x) for x in parts[:4])
            x, y = left + max(1, wd // 2), top + max(1, ht // 2)
            time.sleep(0.8)
            check_modal(pid, main)
            base = {h for h, _, _ in vq.word_windows(pid)}
            t_click = acts.rclick(x, y)
            time.sleep(1.2)
            case["t_click"] = t_click
            case["windows_open"] = [(h, c, t) for h, c, t in vq.word_windows(pid) if h not in base]
            vq.shot(out / f"menu-{name}.png")
            dump = popup_dump(pid, out / f"uia-menu-{name}.json", out / "tmp")
            case["t_dump"] = tick()
            items = menu_items(dump)
            case["items"] = items
            case["menus_uia"] = [{"n": e.get("n"), "id": e.get("id"), "x": e["x"], "y": e["y"], "w": e["w"], "h": e["h"]}
                                 for e in dump if e.get("t") == "ControlType.Menu"]
            case["ours"] = [(i, it["n"]) for i, it in enumerate(items) if is_ours(it["n"])]
            acts.key("esc")
            time.sleep(0.6)
            still = [h for h, _, _ in case["windows_open"] if vq.u32.IsWindowVisible(h)]
            case["open_after_esc"] = still
            if still:                                       # second Esc closes a sub-level, never more
                acts.key("esc")
                time.sleep(0.6)
            case["sel_after"] = app.Selection.Start
            res["cases"][name] = case
        app.Run("Spike2_SetMode", True, False)
        res["state_B"] = app.Run("Spike2_State")
    except vq.AbortRun as exc:
        res["aborted"] = str(exc)
    finally:
        if app is not None:
            if loaded is not None:
                unload_probe(app, loaded, ad, res, "final")
            ad = None
            for pr in (probe_a, probe_b):
                _forget_addin(app, pr)
            try:
                if spell_old is not None:
                    app.Options.CheckSpellingAsYouType = spell_old
                    res["spell_as_you_type"]["restored"] = bool(app.Options.CheckSpellingAsYouType) == spell_old
            except Exception as exc:  # noqa: BLE001
                res["spell_restore_error"] = str(exc)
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
        if settings_bytes is not None and spike1.SETTINGS.exists() \
                and spike1.SETTINGS.read_bytes() != settings_bytes:
            spike1.SETTINGS.write_bytes(settings_bytes)
            res["settings_restored"] = True
        res["after"] = {"normal": spike1.sha(spike1.NORMAL),
                        "normal_mtime": spike1.NORMAL.stat().st_mtime if spike1.NORMAL.exists() else None,
                        "lex": spike1.sha(spike1.LEX), "settings": spike1.sha(spike1.SETTINGS)}
        res["before"] = before
        res["input_sent"] = rec
    res["log_A"] = [e["line"] for e in spike1.parse_log(log_a)] if log_a.exists() else []
    res["log_B"] = [e["line"] for e in spike1.parse_log(log_b)] if log_b.exists() else []
    return res


def judge(rw: dict, discover: bool) -> dict:
    ev = spike1.parse_log(Path(rw["log_B_path"])) if Path(rw["log_B_path"]).exists() else []
    ev_a = spike1.parse_log(Path(rw["log_A_path"])) if Path(rw["log_A_path"]).exists() else []
    cs = rw.get("cases", {})
    c: dict = {}
    # question 1: which of our menus shows in which context
    shown = {}
    for name, case in cs.items():
        tags = sorted({re.match(r"SK(?:static )?(\w+)", n).group(1) for _, n in case.get("ours", [])})
        shown[name] = {"menus": [TAGS.get(t, t) for t in tags], "first_builtin":
                       next(({"n": it["n"], "id": it["id"]} for it in case.get("items", []) if not is_ours(it["n"])),
                            None), "n_items": len(case.get("items", []))}
    c["menus"] = shown
    # question 2: our two items are the first two items in the spelling and the text menu; also where they
    # are relative to Cut (insertBeforeMso="Cut")
    def first_two(name):
        ours = cs.get(name, {}).get("ours", [])
        return [i for i, _ in ours] == [0, 1]

    def before_cut(name):
        items = cs.get(name, {}).get("items", [])
        names = [it["n"] for it in items]
        ours = [i for i, _ in cs.get(name, {}).get("ours", [])]
        cut = names.index("Cut") if "Cut" in names else None
        return {"ours_at": ours, "cut_at": cut, "above": names[:ours[0]] if ours else None,
                "directly_before_cut": bool(ours) and cut is not None and ours == [cut - 2, cut - 1]}
    c["first"] = {"text": first_two("text1"), "spell": first_two("spell"),
                  "position": {n: before_cut(n) for n in cs if cs[n].get("items")},
                  "pass": first_two("text1") and first_two("spell")}
    # question 3: label of the dynamic button changes between two right-clicks on two words
    def label(name, tag):
        return next((n for _, n in cs.get(name, {}).get("ours", []) if n.startswith(f"SK{tag} #")), None)
    l1, l2 = label("text1", "Text"), label("text2", "Text")
    i1, i2 = label("inval_text1", "Text"), label("inval_text2", "Text")
    calls = {}
    for name, case in cs.items():
        t0, t1 = case.get("t_click"), case.get("t_dump")
        if t0 is None:
            continue
        win = [e for e in ev if t0 - 50 <= e["t"] <= t1]
        calls[name] = {"rclick": sum(e["kind"] == "rclick" for e in win),
                       "getlabel": sum(e["kind"] == "getlabel" for e in win),
                       "getvisible": sum(e["kind"] == "getvisible" for e in win),
                       "invalidated": [e["line"] for e in win if e["kind"] == "invalidated"],
                       "order": [e["kind"] for e in win if e["kind"] in ("rclick", "getlabel", "getvisible",
                                                                          "invalidated")][:6]}
    c["labels"] = {"text1": l1, "text2": l2, "inval_text1": i1, "inval_text2": i2, "calls": calls,
                   "pass": bool(l1 and l2 and l1 != l2)}
    # getVisible False hides our items
    hid = {n: cs.get(n, {}).get("ours") for n in ("hidden_text", "hidden_spell")}
    c["hidden"] = {"ours": hid, "pass": all(v == [] for v in hid.values())
                   and all(cs.get(n, {}).get("items") for n in hid)}
    # question 4 / ribbon unchanged: same items in A and B; A ran onLoad06 only, B onLoad14 only
    ra, rb = rw.get("ribbon_A", {}).get("items", []), rw.get("ribbon_B", {}).get("items", [])
    on_a = (sum(e["kind"] == "onload06" for e in ev_a), sum(e["kind"] == "onload14" for e in ev_a))
    on_b = (sum(e["kind"] == "onload06" for e in ev), sum(e["kind"] == "onload14" for e in ev))
    ids_a = sorted({e["kv"].get("id") for e in ev_a if e["kind"] == "rlabel"})
    ids_b = sorted({e["kv"].get("id") for e in ev if e["kind"] == "rlabel"})
    c["ribbon"] = {"n_A": len(ra), "n_B": len(rb), "same_items": ra == rb, "onload06_14_A": on_a,
                   "onload06_14_B": on_b, "label_ids_A": len(ids_a), "label_ids_B": len(ids_b),
                   "same_label_ids": ids_a == ids_b,
                   "diff": [x for x in ra if x not in rb] + [x for x in rb if x not in ra],
                   "pass": bool(ra) and ra == rb and ids_a == ids_b and on_a == (1, 0) and on_b == (0, 1)}
    b, a = rw.get("before", {}), rw.get("after", {})
    c["house"] = {"normal_same": b.get("normal") == a.get("normal") and b.get("normal_mtime") == a.get("normal_mtime"),
                  "lex_same": b.get("lex") == a.get("lex"), "settings_same_after": b.get("settings") == a.get("settings"),
                  "no_word_left": not word_pids(),
                  "spell_option_restored": rw.get("spell_as_you_type", {}).get("restored", False),
                  "menus_closed": all(not v.get("open_after_esc")
                                                                     for v in cs.values() if "items" in v)}
    keys = ["labels", "hidden", "ribbon"] + ([] if discover else ["first"])
    c["all_pass"] = all(c[k]["pass"] for k in keys) and all(c["house"].values()) and "aborted" not in rw
    return c


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("out", type=Path)
    ap.add_argument("--discover", action="store_true", help="no insertBeforeMso (find the first built-in items)")
    ap.add_argument("--idle-max-wait", type=float, default=1800)
    a = ap.parse_args(argv)
    out = a.out.resolve()
    out.mkdir(parents=True, exist_ok=True)
    xml14 = strip_insert_before(RIBBON14, out / "spike2-discover.xml") if a.discover else RIBBON14
    with LeftoverGuard("spike2"):
        probe_a = make_probe(out / "addin" / "Spike2A.dotm", SOURCES, RIBBON06)
        probe_b = make_probe(out / "addin" / "Spike2B.dotm", SOURCES, RIBBON06, xml14)
        cp = compile_phase(probe_b)
        print("compile:", cp)
        rw = real_word_phase(probe_a, probe_b, out, a.idle_max_wait)
    rw["log_A_path"], rw["log_B_path"] = str(out / "spike2-log-A.txt"), str(out / "spike2-log-B.txt")
    verdict = judge(rw, a.discover)
    (out / "realword.json").write_text(json.dumps(rw, indent=1, default=str), encoding="utf-8")
    (out / "verdict.json").write_text(json.dumps(verdict, indent=1, default=str), encoding="utf-8")
    for name, case in rw.get("cases", {}).items():
        print(f"[{name}] point={case.get('point')} items:")
        for i, it in enumerate(case.get("items", [])):
            print(f"   {i:2} {it['n']!r:<40} id={it['id']!r} win={it['win']}")
    for k, v in verdict.items():
        print(k, json.dumps(v, default=str)[:600])
    if "aborted" in rw:
        print("ABORTED:", rw["aborted"])
    return 0 if verdict["all_pass"] else 1


if __name__ == "__main__":
    sys.exit(main())
