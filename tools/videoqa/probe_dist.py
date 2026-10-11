"""Verify a build in a VISIBLE Word without installing it (fix round 1 verification).
Usage: python tools/videoqa/probe_dist.py heading|ribbon [workdir]
The installed STARTUP copy is switched off for this Word process only and dist/SkripsiKit.dotm is loaded instead
(nothing in STARTUP or Normal.dotm is touched). `heading`: Heading 1 SEQ fields must not end in code view (B1).
`ribbon`: screenshot of the SkripsiKit tab at the current screen width (B7); writes ribbon.png into workdir."""
import shutil
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from drv import *  # noqa: E402,F403

mode = sys.argv[1] if len(sys.argv) > 1 else "heading"
W = Path(sys.argv[2]) if len(sys.argv) > 2 else ROOT / "build" / "probe-dist"
W.mkdir(parents=True, exist_ok=True)
D = Drv(W, pace=0.3, tag="dist")
v = D.v
try:
    v.preflight()
    v.start(STARTUP / "SkripsiKit.dotm")
    D.start_watchdog(limit=60)
    app = v.app
    v.view_saved = app.ActiveDocument.ActiveWindow.View.ShowFieldCodes
    for ad in list(app.AddIns):
        try:
            if "skripsikit" in ad.Name.lower() and ad.Installed:
                ad.Installed = False
        except Exception:  # noqa: BLE001
            pass
    copy = W / "SkripsiKit.dotm"
    shutil.copy2(ROOT / "dist" / "SkripsiKit.dotm", copy)
    app.AddIns.Add(str(copy), True)
    app.Run("SK_SetTestMode", True)
    home = W / "skhome"
    home.mkdir(exist_ok=True)
    app.Run("SK_SetHome", str(home))
    app.Run("SK_ResetStartedFlag")
    app.Run("SK_Startup")
    d = app.Documents.Add()
    d.ActiveWindow.View.ShowFieldCodes = False
    if mode == "heading":
        sel = app.Selection
        for text in ("Satu", "Dua"):
            sel.EndKey(6)
            sel.TypeText(text)
            app.Run("SK_Run", "heading.1")
            sel.EndKey(6)
            sel.TypeParagraph()
        D.log("heading SEQ ShowCodes: %s" % [f.ShowCodes for f in d.Fields])
    else:
        v.inp.bring_front()
        time.sleep(2)
        D.tab_sk()
        time.sleep(1.5)
        shot(W / "ribbon.png")
        D.log("ribbon screenshot " + str(W / "ribbon.png"))
except Exception as exc:  # noqa: BLE001
    D.log(f"exception {exc!r}")
finally:
    try:
        for ad in list(D.v.app.AddIns):
            if ad.Name == "SkripsiKit.dotm" and str(W).lower() in str(ad.Path).lower():
                ad.Delete()
    except Exception:  # noqa: BLE001
        pass
    try:
        D.v.quit()
    except Exception:  # noqa: BLE001
        pass
    D.v.kill_ours()
    D.v.finish()
    print(diff(v.before, snapshot()))
