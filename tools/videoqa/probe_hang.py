"""Diagnose the 'Daftar Gambar hangs Word with field codes shown' finding. Usage: probe_hang.py CASE
CASE A: codes ON, headings + figure caption, list.figures (no TOC)
CASE B: codes ON, + TOC first, then list.figures
CASE C: codes ON, TOC + caption, call FixTocBreaks only
CASE D: codes ON, TOC + caption, list.tables (a list that finds nothing) 
"""
import sys, time
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from drv import *
W = ROOT/".superpowers/sdd/2026-10-11-video-qa/work"
case = sys.argv[1]
D = Drv(W, pace=0.3, tag="probe")
v = D.v
try:
    v.preflight()
    v.start(STARTUP/"SkripsiKit.dotm")
    v.inp.bring_front(); time.sleep(1)
    D.start_watchdog(limit=45)
    app = v.app
    d = app.ActiveDocument
    v.view_saved = d.ActiveWindow.View.ShowFieldCodes
    d.ActiveWindow.View.ShowFieldCodes = True
    app.Run("SK_SetTestMode", True)
    def R(a): D.log("run " + a); app.Run("SK_Run", a)
    sel = app.Selection
    png = str(ROOT/".superpowers/sdd/2026-10-11-video-qa/work/assets/gambar1.png")
    def para(text, act=None):
        sel.EndKey(6); sel.TypeText(text)
        if act: R(act)
        sel.EndKey(6); sel.TypeParagraph()
    codes = case != "F"
    base = case[0]
    d.ActiveWindow.View.ShowFieldCodes = codes
    if base in ("E", "F"):
        titles = ("DAFTAR GAMBAR", "DAFTAR TABEL") if case in ("E4", "E6") else ("KATA PENGANTAR", "DAFTAR ISI", "DAFTAR GAMBAR", "DAFTAR TABEL")
        for t in titles:
            para(t, "title.nonchapter")
        para("PENDAHULUAN", "heading.1")
        para("Latar", "heading.2")
        sel.EndKey(6)
        d.InlineShapes.AddPicture(png, False, True, sel.Range)
        R("caption.figure")
        sel.EndKey(6); sel.TypeText("Judul gambar"); sel.EndKey(6); sel.TypeParagraph()
        def goto(txt):
            for i, p in enumerate(d.Paragraphs, 1):
                if p.Range.Text.strip() == txt and p.Style.NameLocal == "SK Judul Non-Bab":
                    p.Range.Select(); sel.Collapse(1); sel.EndKey(5); return
            raise RuntimeError("no " + txt)
        if case not in ("E2", "E4", "E6"):
            goto("DAFTAR ISI"); sel.TypeParagraph(); R("toc.insert")
        if case == "E3":
            sel.EndKey(6); sel.TypeParagraph(); sel.Style = d.Styles(-1)
        else:
            goto("DAFTAR GAMBAR"); sel.TypeParagraph()
            if case == "E6": sel.Style = d.Styles(-1)
        D.snap("before", state=False)
        t = time.time(); R("list.figures")
        D.log(f"CASE {case} finished OK in {time.time()-t:.1f}s")
        D.snap("after", state=False)
        raise SystemExit
    if case in ("B", "C", "D"):
        para("DAFTAR ISI", "title.nonchapter")
        D.log("toc"); R("toc.insert")
    para("PENDAHULUAN", "heading.1")
    para("Latar", "heading.2")
    sel.EndKey(6)
    d.InlineShapes.AddPicture(png, False, True, sel.Range)
    R("caption.figure")
    sel.EndKey(6); sel.TypeText("Judul gambar"); sel.EndKey(6); sel.TypeParagraph()
    D.log(f"fields before: {d.Fields.Count}  codes view={d.ActiveWindow.View.ShowFieldCodes}")
    D.snap("before", state=False)
    t = time.time()
    if case in ("A", "B"):
        R("list.figures")
    elif case == "C":
        D.log("FixTocBreaks"); app.Run("FixTocBreaks", d)
    elif case == "D":
        R("list.tables")
    D.log(f"CASE {case} finished OK in {time.time()-t:.1f}s")
    D.snap("after", state=False)
except SystemExit:
    pass
except Exception as exc:
    D.log(f"CASE {case} exception {exc!r} hung={getattr(D,'hung',None)}")
finally:
    try: D.v.quit()
    except Exception: pass
    D.v.kill_ours(); D.v.finish()
    print(diff(v.before, snapshot()))
