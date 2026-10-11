"""Driver layer on top of session.VisibleWord: steps, screenshots, ribbon clicks (by accessibility
name), dialogs, COM state dumps. The scenario (run.py) only uses these methods."""
from __future__ import annotations

import json
import time
from pathlib import Path

from session import ROOT, STARTUP, VisibleWord, snapshot, diff  # noqa: F401
from vq import win_rect, AbortRun, Recorder, fg_desc, modal_windows, shot, uia_dump, win_class, win_text, word_windows  # noqa: F401

RPC_BUSY = (-2147418111, -2147417846, -2147417848, -2147023174, -2147023170, -2147352567)


class Drv:
    def __init__(self, work: Path, record: bool = False, pace: float = 1.0, tag: str = ""):
        self.work = work
        self.shots = "shots" + (f"-{tag}" if tag else "")
        self.states = "state" + (f"-{tag}" if tag else "")
        (work / self.shots).mkdir(parents=True, exist_ok=True)
        (work / self.states).mkdir(parents=True, exist_ok=True)
        self.v = VisibleWord(work, self.log)
        self.pace = pace           # multiplies the human pauses
        self.n = 0
        self.rec: Recorder | None = None
        self.record = record
        self.cap = []              # (t_start, t_end, caption)
        self.cur_cap = None
        self.cache = {}
        self.tab = None
        self.events = []           # log lines
        self.findings = []         # (step, note) auto-noticed oddities
        self.t0 = time.time()
        self._lf = open(work / "driver-log.txt", "a", encoding="utf-8")

    # ---------------------------------------------------------------- hang watchdog
    def start_watchdog(self, limit=150.0):
        """If OUR Word's main window stays 'not responding' for `limit` seconds, log it, screenshot and kill
        only that PID (a spinning macro would otherwise block the whole run)."""
        import threading
        import ctypes
        self.hung = False

        def loop():
            since = None
            while not getattr(self, "_wd_stop", False):
                time.sleep(3)
                try:
                    h = self.v.hwnd
                    hung = bool(ctypes.windll.user32.IsHungAppWindow(h))
                except Exception:  # noqa: BLE001
                    continue
                if hung:
                    since = since or time.time()
                    if time.time() - since > limit:
                        self.hung = True
                        self.log("WORD HUNG (not responding) for %.0fs - killing our Word %s" % (limit, self.pid))
                        try:
                            shot(self.work / self.shots / "HUNG.png")
                        except Exception:  # noqa: BLE001
                            pass
                        self.v.kill_ours()
                        return
                else:
                    since = None
        self._wd = threading.Thread(target=loop, daemon=True)
        self._wd.start()

    # ---------------------------------------------------------------- logging
    def log(self, msg):
        line = f"{time.strftime('%H:%M:%S')} {msg}"
        self.events.append(line)
        try:
            self._lf.write(line + "\n")
            self._lf.flush()
        except Exception:  # noqa: BLE001
            pass
        print(line, flush=True)

    @property
    def inp(self):
        return self.v.inp

    @property
    def app(self):
        return self.v.app

    @property
    def pid(self):
        return next(iter(self.v.pids))

    # ---------------------------------------------------------------- pacing / captions
    def pause(self, s=1.2):
        time.sleep(s * self.pace)

    def chapter(self, text):
        """Start a new on-screen caption (burned in later from these timestamps)."""
        t = self.rec.now() if self.rec else time.time() - self.t0
        if self.cur_cap:
            self.cap.append((self.cur_cap[0], t, self.cur_cap[1]))
        self.cur_cap = (t, text)
        self.log(f"=== {text}")

    def end_captions(self):
        t = self.rec.now() if self.rec else time.time() - self.t0
        if self.cur_cap:
            self.cap.append((self.cur_cap[0], t, self.cur_cap[1]))
            self.cur_cap = None
        (self.work / "captions.json").write_text(json.dumps(self.cap, ensure_ascii=False, indent=1), encoding="utf-8")

    # ---------------------------------------------------------------- evidence
    def snap(self, name, state=True):
        self.n += 1
        tag = f"{self.n:03d}-{name}"
        p = self.work / self.shots / f"{tag}.png"
        shot(p)
        self.log(f"shot {p.name}  t={self.rec.now() if self.rec else 0:.1f}")
        try:
            ws = [(c, t) for h, c, t in word_windows(self.pid) if h != self.v.hwnd and (c, t) != ("", "")]
            odd = [w for w in ws if w[0] not in ("#32770", "ThunderDFrame", "bosa_sdm_msword")]
            if odd:
                self.log(f"  other Word windows: {odd}"[:400])
        except Exception:  # noqa: BLE001
            pass
        if state:
            self.dump_state(tag)
        return p

    def com(self, fn, default=None, tries=4):
        for i in range(tries):
            try:
                return fn()
            except Exception as exc:  # noqa: BLE001
                hr = getattr(exc, "hresult", None)
                if hr in RPC_BUSY and i < tries - 1:
                    time.sleep(0.6)
                    continue
                self.log(f"COM error {exc!r}"[:300])
                return default
        return default

    def dump_state(self, tag):
        for i in range(3):
            lines = self._dump_state(tag)
            if not (lines and lines[-1].startswith("(state unavailable")):
                break
            time.sleep(1.5)
        return lines

    def _dump_state(self, tag):
        """Document state through COM (styles, list strings, pages, fields, sections)."""
        lines = []
        mods = modal_windows(self.pid, self.v.hwnd)
        if mods:
            lines.append("MODAL OPEN: " + "; ".join(f"{c}:{t!r}" for h, c, t in mods))
        try:
            app = self.app
            docs = app.Documents
            lines.append(f"docs={docs.Count} active={app.ActiveDocument.Name}")
            d = app.ActiveDocument
            ps = d.PageSetup
            lines.append(f"pages={d.ComputeStatistics(2)} sections={d.Sections.Count} paper={ps.PageWidth:.0f}x{ps.PageHeight:.0f} "
                         f"margins T{ps.TopMargin/28.35:.1f} B{ps.BottomMargin/28.35:.1f} L{ps.LeftMargin/28.35:.1f} R{ps.RightMargin/28.35:.1f}")
            lines.append(f"fieldcodes view={d.ActiveWindow.View.ShowFieldCodes} tables={d.Tables.Count} shapes={d.InlineShapes.Count} fields={d.Fields.Count}")
            for i, p in enumerate(d.Paragraphs, 1):
                if i > 160:
                    lines.append("... (truncated)")
                    break
                r = p.Range
                txt = r.Text.replace("\r", "").replace("\x07", "").replace("\f", "<FF>").replace("\x0c", "<FF>")[:70]
                try:
                    ls = r.ListFormat.ListString
                except Exception:  # noqa: BLE001
                    ls = ""
                st = p.Style.NameLocal if p.Style is not None else "?"
                try:
                    pg = r.Information(3)
                except Exception:  # noqa: BLE001
                    pg = "?"
                lines.append(f"{i:3d} p{pg} [{st}] {ls!r:8} {txt!r} f={r.Font.Name}/{r.Font.Size} ls={p.LineSpacing:.0f}/{p.LineSpacingRule} al={p.Alignment}")
            for i, f in enumerate(d.Fields, 1):
                if i > 80:
                    break
                try:
                    lines.append(f"F{i} type={f.Type} codes={f.ShowCodes} code={f.Code.Text.strip()[:50]!r} res={f.Result.Text.strip()[:40]!r}")
                except Exception:  # noqa: BLE001
                    lines.append(f"F{i} (unreadable)")
            for i, s in enumerate(d.Sections, 1):
                try:
                    f1 = s.Footers(1)
                    h1 = s.Headers(1)
                    pn = f1.PageNumbers
                    lines.append(f"S{i} start p{s.Range.Characters(1).Information(3)} footer={f1.Range.Text.strip()[:30]!r} header={h1.Range.Text.strip()[:30]!r} "
                                 f"pnFormat={pn.NumberStyle} restart={pn.RestartNumberingAtSection} start={pn.StartingNumber} "
                                 f"diffFirst={s.PageSetup.DifferentFirstPageHeaderFooter} linkF={f1.LinkToPrevious} pnCount={pn.Count} fieldsF={f1.Range.Fields.Count}")
                except Exception as exc:  # noqa: BLE001
                    lines.append(f"S{i} err {exc!r}"[:150])
        except Exception as exc:  # noqa: BLE001
            lines.append(f"(state unavailable: {exc!r})")
        (self.work / self.states / f"{tag}.txt").write_text("\n".join(lines), encoding="utf-8")
        return lines

    # ---------------------------------------------------------------- input helpers (all guarded)
    def key(self, combo, wait=1.0):
        self.inp.key(combo)
        self.pause(wait)

    def keys(self, *combos, wait=0.5):
        for c in combos:
            self.inp.key(c)
            self.pause(wait)

    def type(self, s, wait=0.8, delay=0.04):
        self.inp.text(s, delay=delay)
        self.pause(wait)

    # ---------------------------------------------------------------- ribbon through accessibility names
    def _dump(self, tag):
        return uia_dump(self.pid, self.work / "state" / f"uia-{tag}.json", self.work / "state")

    def find(self, name, types=("Button", "MenuItem", "TabItem", "CheckBox", "RadioButton", "Edit", "ComboBox",
                                "ListItem", "SplitButton", "ToggleButton"), dump=None, ymax=None, nth=0):
        d = dump if dump is not None else self._dump("find")
        c = [x for x in d if x["n"] == name and x["t"].split(".")[-1] in types and (ymax is None or x["y"] < ymax)]
        return (c[nth] if len(c) > nth else None), d

    def click_el(self, el, pause=1.2):
        self.inp.click(el["x"] + el["w"] // 2, el["y"] + el["h"] // 2)
        self.pause(pause)

    def tab_sk(self):
        el, _ = self.find("SkripsiKit", types=("TabItem",), ymax=140)
        if el is None:
            raise RuntimeError("tab SkripsiKit not found in accessibility tree")
        self.click_el(el, 1.0)

    def ribbon(self, name, menu=None, ymax=300, pause=1.5, group=None):
        """Click a SkripsiKit ribbon button by its label. menu= label of a dropdown to open first
        (then name is looked up among the opened items). group= collapsed group to open first."""
        self.tab_sk()
        steps = []
        if group:
            steps.append(group)
        if menu:
            steps.append(menu)
        for s in steps:
            el, d = self.find(s, types=("MenuItem", "SplitButton", "Button"), ymax=ymax)
            if el is None:
                raise RuntimeError(f"ribbon control {s!r} not found")
            self.click_el(el, 1.2)
        # now the target
        el, d = self.find(name, ymax=None if steps else ymax)
        if el is None:
            self.snap(f"MISSING-{name}", state=False)
            raise RuntimeError(f"ribbon control {name!r} not found (menu={menu} group={group})")
        self.click_el(el, pause)
        return el

    # ---------------------------------------------------------------- dialogs
    def modals(self):
        return modal_windows(self.pid, self.v.hwnd)

    def wait_modal(self, timeout=8.0):
        t = time.time()
        while time.time() - t < timeout:
            m = self.modals()
            if m:
                time.sleep(0.5)
                return self.modals()
            time.sleep(0.25)
        return []

    def modal_text(self):
        """Names of the labelled elements in the dialog windows (UI Automation, read only)."""
        mods = {h for h, c, t in self.modals()}
        d = self._dump("modal")
        return d

    def wait_gone(self, timeout=15.0, title_part=""):
        t = time.time()
        while time.time() - t < timeout:
            if not [m for m in self.modals() if title_part in m[2]]:
                time.sleep(0.4)
                return True
            time.sleep(0.25)
        return False

    def form_rect(self, title_part=""):
        for h, c, t in self.modals():
            if title_part in t:
                return win_rect(h)
        return None

    def form_click(self, title_part, dx, dy, pause=0.8):
        """Click at (dx, dy) relative to the top-left of the dialog window whose title contains title_part."""
        r = self.form_rect(title_part)
        if r is None:
            raise RuntimeError(f"form {title_part!r} not open")
        self.inp.click(r[0] + dx, r[1] + dy)
        self.pause(pause)

    def drain(self, answer="enter", note=""):
        """Dismiss any unexpected dialog (default answer = Enter) after screenshotting it."""
        k = 0
        while self.modals() and k < 5:
            k += 1
            m = self.modals()
            self.log(f"UNEXPECTED MODAL {note}: {[(c, t) for h, c, t in m]}")
            self.snap(f"modal-{note or 'x'}", state=False)
            self.key(answer, 1.0)

    def reset_zoom_ui(self):
        """Word remembers the zoom MODE chosen through COM (multi-page overview) for every new window of every
        later session - the owner's Word included. Put it back through the real Zoom dialog (100 %, no fit)."""
        try:
            self.drain("esc", "pre-zoom")
            d = self.app.ActiveDocument
            z = d.ActiveWindow.View.Zoom
            z.PageColumns = 1
            z.PageRows = 1
            z.PageFit = 0
            z.Percentage = 100
            self.inp.bring_front()
            time.sleep(0.8)
            self.inp.click(1888, 1112)           # status bar zoom label -> Zoom dialog
            if self.wait_modal(5):
                self.key("alt+1", 0.6)           # 100 %
                self.key("enter", 0.8)
            self.log(f"zoom reset: {z.Percentage}% fit={z.PageFit}")
        except Exception as exc:  # noqa: BLE001
            self.log(f"zoom reset failed: {exc!r}")

    # ---------------------------------------------------------------- doc helpers
    def new_doc(self):
        self.com(lambda: self.app.Documents.Add())
        self.pause(1.0)

    def doc_text(self):
        return self.com(lambda: self.app.ActiveDocument.Content.Text, "")
