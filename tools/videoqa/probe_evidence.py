"""Evidence screenshots for findings that the main run could not keep (run: python probe_evidence.py PART).
PART g: Ctrl+Alt+G global-hotkey conflict (Google Drive overlay)       - dismissed with a click in Word
PART n: Daftar Gambar when no figure caption exists ("No table of figures entries found.")
PART h: Daftar Gambar after a non-bab title with field-code view ON (Word hangs; watchdog kills our Word)
"""
import sys, time
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from drv import *
W = ROOT/".superpowers/sdd/2026-10-11-video-qa/work"
part = sys.argv[1]
D = Drv(W, pace=0.5, tag="evidence")
v = D.v
try:
    v.preflight()
    v.start(STARTUP/"SkripsiKit.dotm")
    v.inp.bring_front(); time.sleep(1)
    D.start_watchdog(limit=40)
    app = v.app; d = app.ActiveDocument
    v.view_saved = d.ActiveWindow.View.ShowFieldCodes
    d.ActiveWindow.View.ShowFieldCodes = (part == "h")
    th = v.run_macro_async("SK_Startup"); D.wait_modal(15); D.key("enter", 1); D.wait_modal(5); D.key("enter", 1); th.join(10)
    sel = app.Selection
    if part == "g":
        sel.TypeText("Uji"); D.key("ctrl+shift+1", 1.5); D.wait_modal(3) and D.key("enter", 1)
        D.key("ctrl+alt+g", 2.0)
        D.snap("ctrl-alt-g-hijack", state=False)
        D.log("FG after Ctrl+Alt+G: " + fg_desc())
        D.inp.click(1700, 700); D.pause(1.0)
        D.snap("ctrl-alt-g-after-dismiss", state=False)
    elif part == "n":
        app.Run("SK_SetTestMode", False)
        sel.TypeText("DAFTAR GAMBAR"); D.key("ctrl+shift+1", 1.5); D.wait_modal(3) and D.key("enter", 1)
        D.key("end", 0.3); D.key("enter", 0.5)
        D.key("alt+shift+g", 2.0)
        D.wait_modal(3) and D.snap("list-no-captions-dialog", state=False)
        D.drain("enter", "n")
        D.snap("list-no-captions", state=False)
    elif part == "h":
        app.Run("SK_SetTestMode", True)
        png = str(ROOT/".superpowers/sdd/2026-10-11-video-qa/work/assets/gambar1.png")
        def R(a): app.Run("SK_Run", a)
        for t in ("DAFTAR GAMBAR",):
            sel.TypeText(t); R("title.nonchapter"); sel.EndKey(6); sel.TypeParagraph()
        sel.TypeText("PENDAHULUAN"); R("heading.1"); sel.EndKey(6); sel.TypeParagraph()
        d.InlineShapes.AddPicture(png, False, True, sel.Range); R("caption.figure")
        sel.EndKey(6); sel.TypeText("Judul gambar"); sel.EndKey(6); sel.TypeParagraph()
        d.Paragraphs(1).Range.Select(); sel.Collapse(1); sel.EndKey(5); sel.TypeParagraph()
        app.Run("SK_SetTestMode", False)
        D.snap("hang-before", state=False)
        D.log("pressing Alt+Shift+G now (expected: Word hangs)")
        D.inp.key("alt+shift+g"); time.sleep(8)
        D.snap("hang-after-8s", state=False)
        D.log("IsHung=" + str(bool(__import__('ctypes').windll.user32.IsHungAppWindow(v.hwnd))))
        for _ in range(30):
            time.sleep(2)
            if getattr(D, "hung", False): break
except Exception as exc:
    D.log(f"evidence {part} exception {exc!r}")
finally:
    try:
        if not getattr(D, "hung", False):
            D.drain("esc", "end"); D.v.quit()
    except Exception: pass
    D.v.kill_ours(); D.v.finish()
    print(diff(v.before, snapshot()))
