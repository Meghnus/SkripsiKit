import sys, time
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from drv import *
W = ROOT/".superpowers/sdd/2026-10-11-video-qa/work"
D = Drv(W, pace=0.3, tag="probe")
v = D.v
try:
    v.preflight()
    v.start(STARTUP/"SkripsiKit.dotm")
    v.inp.bring_front(); time.sleep(1)
    D.start_watchdog(limit=60)
    app = v.app; d = app.ActiveDocument
    v.view_saved = d.ActiveWindow.View.ShowFieldCodes
    d.ActiveWindow.View.ShowFieldCodes = False
    app.Run("SK_SetTestMode", True)
    sel = app.Selection
    sel.TypeText("Judul"); app.Run("SK_Run", "title.nonchapter")
    for n in ("SK Judul Non-Bab","SK Subjudul","Heading 1","Heading 2","Heading 3","SK Isi 1","SK Poin 1","Caption","Normal","Table of Figures","TOC 1"):
        try:
            st = d.Styles(n)
            nx = st.NextParagraphStyle.NameLocal
            pf = st.ParagraphFormat
            print(f"{n:18} next={nx:18} pageBreakBefore={pf.PageBreakBefore} keepNext={pf.KeepWithNext} align={pf.Alignment} first={pf.FirstLineIndent:.0f} left={pf.LeftIndent:.0f} font={st.Font.Name}/{st.Font.Size} bold={st.Font.Bold} lang={st.LanguageID}")
        except Exception as e: print(n, "ERR", e)
    print("Normal template style 'Normal' font", d.Styles(-1).Font.Name)
    # Undo test: heading, then undo
    sel.EndKey(6); sel.TypeParagraph(); sel.TypeText("Uji undo")
    app.Run("SK_Run", "heading.2")
    print("after heading:", sel.Paragraphs(1).Style.NameLocal, sel.Paragraphs(1).Range.ListFormat.ListString)
    d.Undo(1)
    print("after undo(1):", sel.Paragraphs(1).Style.NameLocal, repr(sel.Paragraphs(1).Range.ListFormat.ListString))
    print("autocorrect settings?", app.Options.AutoFormatAsYouTypeApplyNumberedLists)
except Exception as exc:
    print("ERR", repr(exc))
finally:
    try: D.v.quit()
    except Exception: pass
    D.v.kill_ours(); D.v.finish()
    print(diff(v.before, snapshot()))
