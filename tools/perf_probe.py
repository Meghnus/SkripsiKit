"""Times SkripsiKit's whole-document actions in a VISIBLE automation Word on a synthetic big thesis.

    python tools/perf_probe.py [--docx FILE] [--paras 1100] [--out result.json] [--only a,b]

Take .superpowers/word.lock first and make sure no foreign WINWORD runs (house rules).
The installed STARTUP SkripsiKit is switched off for this Word only and a copy of dist/SkripsiKit.dotm is
loaded; the add-in runs in test mode (no dialogs) with a private home folder, so the owner's settings stay.
Visible Word on purpose: Range.Information and friends cost minutes there that a hidden Word hides.
Timings go to stdout and --out (seconds, one row per step). Nothing is saved; Word is quit at the end.
"""
from __future__ import annotations

import argparse
import json
import shutil
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
sys.path.insert(0, str(ROOT / "tools" / "videoqa"))
from session import STARTUP, VisibleWord, diff, snapshot  # noqa: E402

ROWS: list[dict] = []


def timed(name, fn, *a):
    t = time.perf_counter()
    err, res = "", None
    try:
        res = fn(*a)
    except Exception as exc:  # noqa: BLE001
        err = repr(exc)[:160]
    dt = time.perf_counter() - t
    ROWS.append({"step": name, "s": round(dt, 3), "err": err, "res": str(res)[:80] if res is not None else ""})
    print(f"{time.strftime('%H:%M:%S')} {name:34s} {dt:8.2f} s  {err} {ROWS[-1]['res']}", flush=True)
    return res


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--docx")
    ap.add_argument("--paras", type=int, default=1100)
    ap.add_argument("--out", default=str(ROOT / "build" / "perf-result.json"))
    ap.add_argument("--only", default="")
    ap.add_argument("--dotm", default=str(ROOT / "dist" / "SkripsiKit.dotm"), help="the add-in build to time")
    ap.add_argument("--old", action="store_true", help="old-style thesis (typed numbers, no Heading styles)")
    a = ap.parse_args()
    only = {x for x in a.only.split(",") if x}
    work = Path(tempfile.mkdtemp(prefix="skperf-"))
    docx = Path(a.docx) if a.docx else work / "big.docx"
    if not a.docx:
        sys.path.insert(0, str(ROOT / "tools"))
        import perf_doc
        perf_doc.write(docx, a.paras, a.old)
    v = VisibleWord(work, print)
    try:
        v.preflight()
        t0 = time.perf_counter()
        v.start(STARTUP / "SkripsiKit.dotm")
        ROWS.append({"step": "word start (visible, blank doc)", "s": round(time.perf_counter() - t0, 3), "err": "", "res": ""})
        app = v.app
        for ad in list(app.AddIns):
            try:
                if "skripsikit" in ad.Name.lower() and ad.Installed:
                    ad.Installed = False
            except Exception:  # noqa: BLE001
                pass
        copy = work / "SkripsiKit.dotm"
        shutil.copy2(a.dotm, copy)
        timed("add-in load (AddIns.Add)", lambda: app.AddIns.Add(str(copy), True))
        app.Run("SK_SetTestMode", True)
        home = work / "skhome"
        home.mkdir(exist_ok=True)
        app.Run("SK_SetHome", str(home))
        app.Run("SK_ResetStartedFlag")
        timed("SK_Startup (AutoExec path)", app.Run, "SK_Startup")
        run = lambda *x: app.Run(*x)                                           # noqa: E731
        act = lambda i: app.Run("SK_Run", i)                                    # noqa: E731
        spec = json.dumps({"base": "umum", "presets": {}, "overrides": {}})

        def open_doc():
            for d in list(app.Documents):
                if d.Name.startswith("big"):
                    d.Saved = True
                    d.Close(0)
            d = app.Documents.Open(str(docx), False, False, False)
            d.ActiveWindow.View.ShowFieldCodes = False
            return d

        d = timed("open document", open_doc)
        timed("pages (Repaginate + ComputeStatistics)", lambda: (d.Repaginate(), d.ComputeStatistics(2))[1])
        print("paragraphs", d.Paragraphs.Count, "tables", d.Tables.Count, "sections", d.Sections.Count, flush=True)
        # ---- first-time setup on a fresh document
        g = lambda name: not only or name in only                               # noqa: E731
        if g("setup"):
            timed("First command on unstyled doc (style.normal)", act, "style.normal")
            d = timed("reopen fresh", open_doc)
        if g("setup"):
            timed("Setup Dokumen first time (SK_ApplySetupSafe)", run, "SK_ApplySetupSafe", spec)
            d = timed("reopen fresh", open_doc)
        # ---- remap (old document -> SkripsiKit styles)
        timed("Petakan Ulang preview (scan)", lambda: "%d items" % len(run("SK_RemapPreviewText").splitlines()))
        timed("Petakan Ulang apply (commit all)", run, "SK_RemapCommitAll")
        if g("setup"):
            timed("Setup Dokumen again (styled doc)", run, "SK_ApplySetupSafe", spec)
            timed("EnsureStyles (SK_EnsureStylesActive)", run, "SK_EnsureStylesActive")
            timed("numbering.update", act, "numbering.update")
        # ---- Samakan semua: label/visible on every right-click, then the action
        def place(find_text):
            r = d.Content
            r.Find.Text = find_text
            if r.Find.Execute():
                r.Collapse(1)
                r.Select()
                return True
            return False

        def probes(n):
            out = ""
            for _ in range(n):
                out = run("SK_SameCtxProbe")
            return out
        if g("same"):
            place("BAB III")
            timed("right-click label/visible x20 (heading)", probes, 20)
            timed("right-click EYD ctx probe x20", lambda: [run("SK_EYD_CtxProbe") for _ in range(20)][-1])
            sels = d.Paragraphs(1)
            # make one level-2 heading differ so Samakan has work
            r = d.Content
            r.Find.Style = d.Styles(-3)
            if r.Find.Execute():
                r.Paragraphs(1).LeftIndent = r.Paragraphs(1).LeftIndent + 18
                r.Collapse(1)
                r.Select()
            timed("Samakan semua (heading 2)", act, "layout.same")
            r = d.Content
            r.Find.Text = "ini"
            if r.Find.Execute():
                r.Paragraphs(1).FirstLineIndent = 40
                r.Collapse(1)
                r.Select()
                timed("right-click label/visible x20 (body)", probes, 20)
                timed("Samakan semua (body)", act, "layout.same")
        # ---- EYD
        if g("eyd"):
            timed("Periksa EYD (SK_EYD_CheckDoc)", run, "SK_EYD_CheckDoc")
            timed("EYD panel open", run, "SK_EYD_PanelOpen")
        # ---- Daftar Isi, fields, page numbers, landscape, PDF
        place("DAFTAR ISI")
        timed("Daftar Isi insert (toc.insert)", act, "toc.insert")
        place("DAFTAR TABEL")
        timed("Daftar Tabel insert (list.tables)", act, "list.tables")
        place("DAFTAR GAMBAR")
        timed("Daftar Gambar insert (list.figures)", act, "list.figures")
        if g("fields"):
            timed("Perbarui Semua (fields.update)", act, "fields.update")
        if g("pagenum"):
            timed("Page numbers: SK_PageGen", run, "SK_PageGen", 1, "kananAtas", False, False)
            timed("Page numbers: autoChapter", act, "page.autoChapter")
        pg = 0
        r = d.Range(d.Content.End // 2, d.Content.End)
        r.Find.Text = "Tabel lebar"
        if r.Find.Execute():
            pg = r.Information(3)
        if g("landscape"):
            timed(f"Landscape page {pg + 1}", run, "SK_Landscape", str(pg + 1), True)
            timed(f"Portrait page {pg + 1}", run, "SK_Landscape", str(pg + 1), False)
        if g("pdf"):
            timed("Ekspor PDF (export.pdf)", act, "export.pdf")
        if g("same"):
            # the same callbacks again in a finished thesis (Daftar Isi, lists, page numbers): they run on every right-click
            place("Kesimpulan") or place("ini")
            timed("right-click label/visible x20 (finished doc)", probes, 20)
            timed("right-click EYD ctx probe x20 (finished doc)", lambda: [run("SK_EYD_CtxProbe") for _ in range(20)][-1])
        if g("chapnum"):
            h2 = [p for p in d.Paragraphs if p.OutlineLevel == 2]
            mid = h2[len(h2) // 2]
            mid.Range.Select()
            timed("Ctrl+2 (heading.2)", act, "heading.2")
            timed("Perbarui Semua before", act, "fields.update")
            mid.Range.Select()
            timed("Nomor per BAB (chapnum.angka)", act, "chapnum.angka")
            timed("Ctrl+2 in that chapter", act, "heading.2")
            timed("right-click num menu x20", lambda: [run("SK_NumCtxProbe") for _ in range(20)][-1])
            timed("Perbarui Semua after", act, "fields.update")
            mid.Range.Select()
            timed("Nomor per BAB back (chapnum.default)", act, "chapnum.default")
        if g("biblio"):
            timed("Rapikan Daftar Pustaka (biblio.format)", act, "biblio.format")
            timed("Rapikan Daftar Pustaka again", act, "biblio.format")
        if g("blank"):
            p = d.Paragraphs(d.Paragraphs.Count // 2).Range.End
            for _ in range(2):
                d.Range(p, p).InsertBreak(7)                # an empty page in the middle
            run("SK_SetTestAnswer", True)
            timed("Hapus Halaman Kosong (page.removeBlank)", act, "page.removeBlank")
            timed("Hapus Halaman Kosong again (none)", act, "page.removeBlank")
            print("  ", str(run("SK_LastAsk"))[:80].replace("\r", " | "), "->", run("SK_LastMessage"), flush=True)
        if g("check"):
            timed("Cek Format (format.check)", act, "format.check")
            timed("Cek Format again", act, "format.check")
        if g("pagenum"):
            timed("Page numbers: toggle position", act, "page.togglePosition")
            timed("Page numbers: clear", act, "page.clear")
            outer = json.dumps({"base": "kampus-ipb", "presets": {}, "overrides": {}})      # a guideline with outer-side numbers
            timed("Setup Dokumen IPB (outer side)", run, "SK_ApplySetupSafe", outer)
            timed("Page numbers: autoChapter, outer side", act, "page.autoChapter")
        if g("outline"):
            app.Documents.Add().Activate()
            timed("Kerangka + sampul (blank doc)", lambda: run("SK_InsertOutline", run("SK_DefaultOutline"), True))
    finally:
        try:
            v.quit()
        except Exception:  # noqa: BLE001
            pass
        v.kill_ours()
        v.finish()
        for p in work.glob("*.pdf"):
            p.unlink(missing_ok=True)
        print("leftover diff:", diff(v.before, snapshot()) if v.before else "n/a")
        out = Path(a.out)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(ROWS, indent=1), encoding="utf-8")
        print("work dir (delete when done):", work)
    return 0


if __name__ == "__main__":
    sys.exit(main())
