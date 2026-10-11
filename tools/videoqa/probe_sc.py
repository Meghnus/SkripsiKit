"""Where does the Heading 1 SEQ field end up in code view? (diagnosis for finding B1; no product changes)"""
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
    def codes(tag):
        out = [(f.Code.Text.strip()[:22], f.ShowCodes) for f in d.Fields]
        D.log(f"SC {tag}: visible={app.Visible} {out}")
    sel.TypeText("Satu"); app.Run("SK_Run", "heading.1"); codes("1 SK_Run via COM, visible")
    sel.EndKey(6); sel.TypeParagraph(); sel.TypeText("Dua"); app.Run("SK_Run", "heading.1"); codes("2 second heading")
    # same action with Word hidden
    app.Visible = False; time.sleep(0.5)
    sel.EndKey(6); sel.TypeParagraph(); sel.TypeText("Tiga"); app.Run("SK_Run", "heading.1"); codes("3 hidden Word")
    app.Visible = True; time.sleep(0.5); v.inp.bring_front()
    codes("4 after showing again")
    # without the custom undo record: call the worker directly
    sel.EndKey(6); sel.TypeParagraph(); sel.TypeText("Empat")
    try:
        app.Run("DoHeading", 1); codes("5 DoHeading directly (no undo record)")
    except Exception as e:
        D.log(f"SC 5 failed {e!r}")
    # what flips it back? set False explicitly and re-read after a screen refresh / Update
    for f in d.Fields: f.ShowCodes = False
    codes("6 after setting ShowCodes=False on all")
    d.Fields.Update(); codes("7 after Fields.Update")
    app.ScreenRefresh(); codes("8 after ScreenRefresh")
    d.Undo(1); d.Redo(1); codes("9 after Undo+Redo")
except Exception as exc:
    D.log(f"SC exception {exc!r}")
finally:
    try: D.v.quit()
    except Exception: pass
    D.v.kill_ours(); D.v.finish()
    print(diff(v.before, snapshot()))
