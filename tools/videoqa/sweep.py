"""Fast (non-recorded) sweeps with real input:
  * keys   - every shortcut of both key profiles (JSON in profiles/keys), effect checked through COM + log
  * ribbon - every ribbon button / menu item of the SkripsiKit tab (clicked through UI Automation positions)

Results: work/sweep-results.json (+ lines in the driver log). Statuses: OK, NO-EFFECT, HIJACKED (another
app took the key), ERROR (product log ERROR), INCONCLUSIVE (ran without error; effect not observable).
Run after the build stages:  run.py --stages boot,setup,front,bab1,bab23,fig,lists,sweep --pace 0.2
"""
from __future__ import annotations

import json
import os
import time
from pathlib import Path

from vq import fg_desc, pid_of, u32

SK_LOG = Path(os.environ["APPDATA"]) / "SkripsiKit" / "log.txt"


def log_len():
    try:
        return SK_LOG.stat().st_size
    except OSError:
        return 0


def log_since(n):
    try:
        data = SK_LOG.read_bytes()[n:].decode("utf-8", "replace")
    except OSError:
        return []
    return [ln for ln in data.splitlines() if ln.strip()]


class Sweeper:
    def __init__(self, D, png):
        self.D, self.png = D, png
        self.app = D.app
        self.results = {}
        self.out = D.work / "sweep-results.json"
        if self.out.exists():
            try:
                self.results = json.loads(self.out.read_text(encoding="utf-8"))
            except Exception:  # noqa: BLE001
                self.results = {}

    # ---- helpers -----------------------------------------------------------------
    def doc(self):
        return self.app.ActiveDocument

    def prep(self, text="Uji", style=None, picture=False, table=False):
        sel = self.app.Selection
        sel.EndKey(6)
        sel.TypeParagraph()
        sel.Style = self.doc().Styles(style if style is not None else -1)
        sel.TypeText(text)
        if picture:
            self.doc().InlineShapes.AddPicture(str(self.png), False, True, sel.Range)
        if table:
            sel.TypeParagraph()
            t = self.doc().Tables.Add(sel.Range, 2, 2)
            t.Cell(1, 1).Range.Select()
            sel.TypeText("a")

    def sig(self):
        d = self.doc()
        lp = d.Paragraphs(d.Paragraphs.Count)
        return {"paras": d.Paragraphs.Count, "style": lp.Style.NameLocal, "text": lp.Range.Text[:60],
                "sections": d.Sections.Count, "tocs": d.TablesOfContents.Count, "fields": d.Fields.Count,
                "rule": lp.LineSpacingRule, "ls": lp.LineSpacing, "tables": d.Tables.Count,
                "tofs": sum(1 for f in d.Fields if f.Type == 13), "shapes": d.InlineShapes.Count,
                "lang": lp.Range.LanguageID,
                "footers": " | ".join(s.Footers(1).Range.Text.strip() + "/" + s.Headers(1).Range.Text.strip()
                                      for s in d.Sections)[:200]}

    def settle(self, note):
        D = self.D
        seen = []
        for _ in range(6):
            m = D.wait_modal(1.2)
            if not m:
                break
            for h, c, t in m:
                seen.append((c, t))
            h, c, t = m[0]
            D.snap(f"sweep-{note}-modal", state=False)
            if c == "#32770" or "Label" in t:
                D.key("enter", 0.8)
            else:
                D.key("esc", 0.8)
            D.wait_gone(8)
        return seen

    def stolen(self):
        h = u32.GetForegroundWindow()
        return bool(h) and pid_of(h) != self.D.pid

    def record(self, tag, status, detail, dialogs, msgs, stolen=""):
        r = {"status": status, "detail": detail, "dialogs": dialogs, "log": msgs[-3:], "stolen": stolen}
        self.results[tag] = r
        self.D.log(f"SWEEP {tag} -> {status} {detail} {dialogs} {msgs[-2:]}")
        self.out.write_text(json.dumps(self.results, ensure_ascii=False, indent=1), encoding="utf-8")
        return r

    def run_one(self, tag, note, act, check):
        D = self.D
        n0 = log_len()
        before = self.sig()
        act()
        D.pause(1.2)
        st = self.stolen()
        fgd = fg_desc() if st else ""
        dialogs = self.settle(note)
        if st:
            D.inp.click(1700, 700)     # our own window: dismisses a popup another app opened
            D.pause(0.8)
        after = self.sig()
        msgs = log_since(n0)
        try:
            ok, detail = check(before, after)
        except Exception as exc:  # noqa: BLE001
            ok, detail = None, f"check error {exc!r}"
        status = "OK" if ok else ("HIJACKED" if st else ("NO-EFFECT" if ok is False else "INCONCLUSIVE"))
        if status == "NO-EFFECT":
            D.snap(f"sweep-noeffect-{note}", state=False)
            D.key("esc", 0.6)             # close a KeyTip / Search box / flyout the key may have opened
        if any(" ERROR " in m for m in msgs):
            status = "ERROR"
        if ok is False and (dialogs or any(" INFO " in m for m in msgs)) and status == "NO-EFFECT":
            status = "OK-MESSAGE"      # ran and told the user why nothing changed
        return self.record(tag, status, detail, dialogs, msgs, fgd)


# ---------------------------------------------------------------------- checks
def style_is(sw, name_fn):
    def chk(b, a):
        want = name_fn()
        return a["style"] == want, f"style {b['style']!r} -> {a['style']!r} (want {want!r})"
    return chk


def spec(sw, action):
    doc = sw.doc
    named = lambda n: style_is(sw, lambda: n)  # noqa: E731
    fields_up = lambda b, a: (a["fields"] > b["fields"], f"fields {b['fields']}->{a['fields']}")  # noqa: E731
    rule = lambda w: (lambda b, a: (a["rule"] == w, f"rule {b['rule']}->{a['rule']} (want {w})"))  # noqa: E731
    changed = lambda k: (lambda b, a: (a[k] != b[k], f"{k} {b[k]!r}->{a[k]!r}"))  # noqa: E731
    anychg = lambda b, a: (b != a, "state changed" if b != a else "no change")  # noqa: E731
    noerr = lambda b, a: (None, "no error; effect not observable")  # noqa: E731
    if action.startswith("heading."):
        n = int(action.split(".")[1])
        return {}, style_is(sw, lambda: doc().Styles(-1 - n).NameLocal)
    table = {
        "title.nonchapter": ({}, named("SK Judul Non-Bab")), "title.subtitle": ({}, named("SK Subjudul")),
        "style.normal": ({"style": -3}, lambda b, a: (a["style"] != b["style"], f"style {b['style']!r}->{a['style']!r}")),
        "spacing.1": ({}, rule(0)), "spacing.15": ({}, rule(1)), "spacing.2": ({}, rule(2)),
        "toc.insert": ({}, changed("tocs")),
        "caption.figure": ({"picture": True}, fields_up), "caption.table": ({"table": True}, fields_up),
        "caption.appendix": ({}, fields_up), "caption.custom": ({}, fields_up),
        "list.figures": ({}, lambda b, a: (a["tofs"] > b["tofs"] or a["paras"] > b["paras"], f"lists {b['tofs']}->{a['tofs']}")),
        "list.tables": ({}, lambda b, a: (a["tofs"] > b["tofs"] or a["paras"] > b["paras"], f"lists {b['tofs']}->{a['tofs']}")),
        "list.appendices": ({}, lambda b, a: (a["tofs"] > b["tofs"] or a["paras"] > b["paras"], f"lists {b['tofs']}->{a['tofs']}")),
        "section.break": ({}, changed("sections")),
        "fields.update": ({}, noerr), "numbering.update": ({}, noerr), "format.copy": ({}, noerr),
        "format.paste": ({}, noerr), "remap.headings": ({}, noerr), "help.shortcuts": ({}, noerr),
    }
    if action in table:
        return table[action]
    if action.startswith("body."):
        return {}, named(f"SK Isi {action.split('.')[1]}")
    if action.startswith("list.") and action.split(".")[1].isdigit():
        return {}, named(f"SK Poin {action.split('.')[1]}")
    if action.startswith("page."):
        return {}, anychg
    return {}, noerr


# ---------------------------------------------------------------------- key sweep
def run_keys(D, args, png, root):
    sw = Sweeper(D, png)
    D.chapter("SWEEP shortcuts")
    D.com(lambda: D.app.Documents.Add())
    D.pause(1.0)
    profs = {k: json.loads((root / "profiles" / "keys" / f"{k}.json").read_text(encoding="utf-8"))["bindings"]
             for k in ("ctrl", "alt")}
    for pk in ("ctrl", "alt"):
        D.chapter(f"SWEEP shortcuts {pk}")
        D.ribbon("Gaya Alt" if pk == "alt" else "Gaya Ctrl", menu="Pengaturan", pause=1.0)
        sw.settle(f"profile-{pk}")
        order = [b for b in profs[pk] if b["action"] != "addin.toggle"]
        order.sort(key=lambda b: b["action"].startswith(("page.", "section.")))
        for b in order:
            kp, chk = spec(sw, b["action"])
            tag = f"key:{pk}:{b['keys']}:{b['action']}"
            if tag in sw.results and args.resume:
                continue
            try:
                sw.prep("Uji " + b["action"], style=kp.get("style"), picture=kp.get("picture", False),
                        table=kp.get("table", False))
                D.pause(0.3)
                r = sw.run_one(tag, b["action"], lambda k=b["keys"].lower(): D.key(k, 0.3), chk)
            except Exception as exc:  # noqa: BLE001
                sw.record(tag, "DRIVER-ERROR", repr(exc)[:200], [], [])
                D.drain("esc", "sweep-error")
            r = sw.results[tag]
            r["action"] = b["action"]
            r["keys"] = b["keys"]
            r["profile"] = pk
    sw.out.write_text(json.dumps(sw.results, ensure_ascii=False, indent=1), encoding="utf-8")
    D.snap("sweep-keys-end")


# ---------------------------------------------------------------------- ribbon sweep
RIBBON_ITEMS = [
    # (label, menu, group, action-id for the check, note)
    ("BAB", None, None, "heading.1"),
    ("Sub-bab level 2 (1.1)", "Sub-bab", None, "heading.2"),
    ("Sub-bab level 3 (1.1.1)", "Sub-bab", None, "heading.3"),
    ("Sub-bab level 4", "Sub-bab", None, "heading.4"),
    ("Sub-bab level 5", "Sub-bab", None, "heading.5"),
    ("Sub-bab level 6", "Sub-bab", None, "heading.6"),
    ("Judul Non-Bab", None, None, "title.nonchapter"),
    ("Subjudul", None, None, "title.subtitle"),
    ("Teks Biasa", None, None, "style.normal"),
    ("Petakan Ulang", "Lainnya", None, "remap.headings"),
    ("Isi level 1", "Paragraf Isi", None, "body.1"),
    ("Isi level 2", "Paragraf Isi", None, "body.2"),
    ("Isi level 3", "Paragraf Isi", None, "body.3"),
    ("Isi level 4", "Paragraf Isi", None, "body.4"),
    ("Poin level 1 (1.)", "Poin Bernomor", None, "list.1"),
    ("Poin level 2 (a.)", "Poin Bernomor", None, "list.2"),
    ("Poin level 3 (1))", "Poin Bernomor", None, "list.3"),
    ("Gambar", None, None, "caption.figure"),
    ("Tabel", None, None, "caption.table"),
    ("Lampiran", None, None, "caption.appendix"),
    ("Kustom...", None, None, "caption.custom"),
    ("Daftar Isi", None, None, "toc.insert"),
    ("Daftar Gambar", "Daftar Lain", None, "list.figures"),
    ("Daftar Tabel", "Daftar Lain", None, "list.tables"),
    ("Daftar Lampiran", "Daftar Lain", None, "list.appendices"),
    ("Daftar Kustom...", "Daftar Lain", None, "list.custom"),
    ("Rapikan Daftar Pustaka", "Daftar Lain", None, "biblio.format"),
    ("Cek Format", None, None, "format.check"),
    ("Perbarui Semua", None, None, "fields.update"),
    ("Generator", None, None, "pagegen.open"),
    ("Otomatis per BAB", None, None, "page.autoChapter"),
    ("Section Baru", "Nomor Manual", None, "section.break"),
    ("Romawi (i, ii)", "Nomor Manual", None, "page.roman"),
    ("Angka Bawah", "Nomor Manual", None, "page.arabicBottom"),
    ("Angka Kanan Atas", "Nomor Manual", None, "page.arabicTopRight"),
    ("Hapus Nomor", "Nomor Manual", None, "page.clear"),
    ("Ubah Format Bab", "Lainnya", None, "chapter.format"),
    ("Bahasa Pemeriksa Ejaan", "Lainnya", None, "proofing.language"),
    ("Daftar Shortcut", None, None, "help.shortcuts"),
    ("Tutorial", "Pengaturan", None, "help.tutorial"),
]


def run_ribbon(D, args, png):
    sw = Sweeper(D, png)
    D.chapter("SWEEP ribbon")
    D.com(lambda: D.app.Documents.Add())
    D.pause(1.0)
    D.com(lambda: D.app.Run("SK_SetTestMode", False))
    D.ribbon("Gaya Ctrl", menu="Pengaturan", pause=1.0)
    sw.settle("profile-ctrl")
    for label, menu, group, action in RIBBON_ITEMS:
        tag = f"ribbon:{menu + '>' if menu else ''}{label}"
        if tag in sw.results and args.resume:
            continue
        kp, chk = spec(sw, action) if action not in ("pagegen.open", "chapter.format", "proofing.language",
                                                    "help.tutorial", "list.custom") else ({}, lambda b, a: (None, "dialog/no state"))
        quiet = action == "help.tutorial"
        try:
            sw.prep("Uji " + action, style=kp.get("style"), picture=kp.get("picture", False), table=kp.get("table", False))
            D.pause(0.3)
            if quiet:
                D.com(lambda: D.app.Run("SK_SetTestMode", True))
            try:
                sw.run_one(tag, action, lambda: D.ribbon(label, menu=menu, group=group, pause=0.6), chk)
            finally:
                if quiet:
                    D.com(lambda: D.app.Run("SK_SetTestMode", False))
        except Exception as exc:  # noqa: BLE001
            sw.record(tag, "DRIVER-ERROR", repr(exc)[:200], [], [])
            D.drain("esc", "sweep-error")
    D.snap("sweep-ribbon-end")
