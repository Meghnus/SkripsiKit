import sys, time
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from drv import *
W = ROOT/".superpowers/sdd/2026-10-11-video-qa/work"
D = Drv(W, pace=0.3)
v = D.v
try:
    v.preflight()
    v.start(STARTUP/"SkripsiKit.dotm")
    v.inp.bring_front(); time.sleep(1)
    print(fg_desc())
    v.inp.click(1400, 800); time.sleep(1.5)
    D.snap("c1", state=False)
    print(fg_desc())
finally:
    D.drain("esc","end")
    v.quit(); v.kill_ours(); v.finish()
    print(diff(v.before, snapshot()))
