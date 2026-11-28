"""Screenshots for the user guide, taken in a visible Word with real keystrokes (tools/videoqa driver).

    set SK_VQ_FOREIGN_WORD=<pid of a Word the owner keeps open>   (optional, never touched)
    python tools/videoqa/guide_shots.py

Full-screen shots plus the rectangle of each form go to .superpowers/sdd/2026-10-11-video-qa/work/shots-guide
and guide-rects.json; tools/videoqa/guide_crop.py crops them into docs/src/img. The document is a made-up
thesis (run.py's text). Settings and log are backed up and restored by the driver; the Word exclusion
dictionary question is answered "not now" so Word's own files stay as they are.
"""
from __future__ import annotations

import json
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import run  # noqa: E402
from drv import AbortRun, Drv  # noqa: E402
from vq import win_rect  # noqa: E402

WORK = run.WORK
RECTS: dict[str, dict] = {}


def snap(D, name, form=None):
    if "--only-ribbon" in sys.argv and name != "ribbon":
        return
    """Full-screen shot; with form= the title part of a dialog, its rectangle is kept for the crop. The
    mouse is parked on Word's status bar first (no hover highlight or tooltip in the shot)."""
    import ctypes
    l, t, r, b = win_rect(D.v.hwnd)
    ctypes.windll.user32.SetCursorPos(l + 40, b - 40)
    time.sleep(0.6)
    p = D.snap(name, state=False)
    entry = {"file": p.name, "word": list(win_rect(D.v.hwnd))}
    if form is not None:
        r = D.form_rect(form)
        entry["form"] = list(r) if r else None
    RECTS[name] = entry
    old = json.loads((WORK / "guide-rects.json").read_text(encoding="utf-8")) if (WORK / "guide-rects.json").exists() else {}
    old.update(RECTS)
    (WORK / "guide-rects.json").write_text(json.dumps(old, indent=1), encoding="utf-8")


def answer_lex_not_now(D):
    """The first Periksa EYD asks to put the non-standard words into Word's exclusion dictionary: not now."""
    for i in range(3):
        if not D.wait_modal(4):
            return
        if i > 0:                               # anything else: keep a shot to read, then leave it
            snap(D, f"eyd-extra-{i}")
            D.key("esc", 1.2)
            continue
        m = D.modals()                          # a SkripsiKit TaskDialog: click its "Tidak" (TD_ID_NO = 7)
        if m:
            import win32gui
            win32gui.PostMessage(m[0][0], 0x0400 + 102, 7, 0)     # TDM_CLICK_BUTTON
            D.pause(1.2)
            if not D.modals():
                continue
        el, _ = D.find("Tidak", types=("Button",))
        if el is not None:
            D.click_el(el, 1.2)
            continue
        m = D.modals()                          # a TaskDialog: "Tidak" is the right button of its footer
        if m:
            r = win_rect(m[0][0])
            D.inp.click(r[2] - 76, r[3] - 40)
            D.pause(1.2)


def st_boot(D):
    v = D.v
    v.preflight()
    v.reset_first_run()
    v.start(run.STARTUP / "SkripsiKit.dotm")
    import win32gui
    win32gui.ShowWindow(v.hwnd, 9)              # restore, move to the primary screen, maximize there
    win32gui.MoveWindow(v.hwnd, 40, 40, 1200, 800, True)
    win32gui.ShowWindow(v.hwnd, 3)
    time.sleep(1.0)
    D.log(f"word window {win_rect(v.hwnd)}")
    v.inp.bring_front()
    time.sleep(1.0)
    D.start_watchdog()
    th = None
    if not D.wait_modal(25):                    # a visible Word starts SkripsiKit itself (deferred start)
        th = v.run_macro_async("SK_Startup")
        D.wait_modal(20)
    if D.modals():
        D.pause(2.0)
        snap(D, "welcome", form="")
        D.key("enter", 1.5)                     # Mulai (Gaya Ctrl)
        if D.wait_modal(5):
            D.key("enter", 1.0)
    if th is not None:
        th.join(15)
    D.pause(2.0)
    v.app.ActiveDocument.ActiveWindow.View.ShowFieldCodes = False
    v.view_saved = False
    D.tab_sk()
    D.pause(2.0)
    snap(D, "ribbon")


def st_setup(D):
    D.ribbon("Setup Dokumen")
    D.wait_modal(8)
    D.pause(2.0)
    snap(D, "setup", form="Setup")
    D.key("esc", 1.0)
    D.wait_gone(10, "Setup")
    D.drain("esc", "setup-cancel")


# Owner 2026-11-28: the page shot shows a chapter with sub-bab titles and FULL paragraphs (several lines),
# so the title spacing and the alignment of the title text with the first line are visible. Made-up text.
BAB1 = [
    ("PENDAHULUAN", "ctrl+1"),
    ("Latar Belakang", "ctrl+2"),
    ("Media sosial kini menjadi bagian penting dari kehidupan mahasiswa. Hampir setiap hari mahasiswa membuka "
     "berbagai aplikasi untuk berkomunikasi, mencari informasi, dan mengikuti perkembangan berita. Kebiasaan ini "
     "memengaruhi cara mereka membaca, baik bacaan akademik maupun bacaan hiburan.", "alt+1"),
    ("Di sisi lain, perguruan tinggi menuntut mahasiswa membaca buku dan jurnal secara mendalam. Waktu yang "
     "tersita oleh media sosial dapat mengurangi minat baca terhadap sumber ilmiah. Oleh karena itu, hubungan "
     "antara penggunaan media sosial dan minat baca mahasiswa penting untuk diteliti.", "alt+1"),
    ("Perkembangan Teknologi Informasi", "ctrl+3"),
    ("Teknologi informasi berkembang sangat cepat dalam dua dekade terakhir. Telepon pintar membuat bacaan "
     "digital selalu tersedia, sehingga mahasiswa dapat membaca kapan saja dan di mana saja.", "alt+1"),
    ("Rumusan Masalah", "ctrl+2"),
    ("Berdasarkan latar belakang tersebut, rumusan masalah penelitian ini adalah seberapa besar pengaruh "
     "penggunaan media sosial terhadap minat baca mahasiswa.", "alt+1"),
]
BEATS: dict[str, float] = {}


def st_document(D):
    from vq import Recorder
    import promo
    D.com(lambda: setattr(D.app.ActiveDocument.Content, "LanguageID", 1057))   # Indonesian text
    run.st_front(D, None)
    rec = Recorder(WORK / "live-clip-raw.mp4", fps=30, region=promo.word_area(D.v.hwnd)).start()
    try:
        for text, key in BAB1:
            BEATS[text[:24]] = rec.now()
            run.line(D, text, key)
        run.line(D, "Data dimana diolah dengan analisa yang baik, lalu hasilnya di analisis kembali oleh peneliti.",
                 "alt+1", newline=False)
        D.pause(1.5)
        BEATS["end"] = rec.now()
    finally:
        rec.stop()
    (WORK / "live-clip-beats.json").write_text(json.dumps(BEATS, indent=1), encoding="utf-8")
    idx = D.com(lambda: next(i for i, p in enumerate(D.app.ActiveDocument.Paragraphs, 1)
                             if "PENDAHULUAN" in p.Range.Text), 1)
    run.goto_para(D, idx)
    D.com(lambda: setattr(D.app.ActiveWindow.ActivePane.View.Zoom, "Percentage", 100))
    D.com(lambda: D.app.ActiveWindow.ScrollIntoView(D.app.ActiveDocument.Paragraphs(idx).Range, True))
    D.pause(1.5)
    snap(D, "document")


def st_toc(D):
    run.st_toc(D, None)
    D.pause(1.5)
    snap(D, "toc")


def st_eyd(D):
    D.key("ctrl+end", 0.6)
    th = D.v.run_macro_async("SK_Run", "eyd.check")
    answer_lex_not_now(D)
    th.join(60)
    D.drain("esc", "eyd-check")
    D.pause(2.5)
    snap(D, "eyd-panel", form="Panel Periksa EYD")
    r = D.form_rect("Panel Periksa EYD")
    if r:
        D.inp.click(r[0] + 120, r[1] + 205)     # first finding: Word selects it, the bubble shows
        D.pause(2.5)
        snap(D, "eyd-bubble", form="Panel Periksa EYD")
    D.com(lambda: D.app.Run("EydClosePanel"))   # the modeless panel would count as an open form below
    D.pause(1.0)


def st_forms(D):
    D.key("alt+shift+/", 2.0)
    if D.wait_modal(5):
        D.pause(1.5)
        snap(D, "shortcuts", form="Shortcut")
        D.key("esc", 1.0)
        D.wait_gone(5)
    for button, title in (("Kerangka", "Kerangka"), ("Generator", "Generator")):
        D.ribbon(button, pause=2.0)
        if D.wait_modal(8):
            D.pause(1.5)
            snap(D, button.lower(), form=title)
            D.key("esc", 1.0)
            D.wait_gone(8, title)
        D.drain("esc", button)


def main():
    WORK.mkdir(parents=True, exist_ok=True)
    D = Drv(WORK, pace=0.8, tag="guide")
    status = "ok"
    try:
        stages = (st_boot, st_setup, st_document, st_toc, st_eyd, st_forms)
        if "--only-ribbon" in sys.argv:         # just Word's start and the tab (after a ribbon change)
            stages = (st_boot,)
        if "--lynk" in sys.argv:                # the page, the lists and EYD with the current layout
            stages = (st_boot, st_document, st_toc, st_eyd)
        for stage in stages:
            D.log(f"##### guide stage {stage.__name__}")
            stage(D)
    except AbortRun as exc:
        status = "ABORTED"
        D.log(f"ABORT: {exc}")
    except Exception as exc:  # noqa: BLE001
        status = "error"
        D.log(f"ERROR: {exc!r}")
    finally:
        try:
            if D.v.app is not None:
                try:
                    D.drain("esc", "end")
                except Exception:  # noqa: BLE001
                    pass
                D.v.quit()
        finally:
            D.v.kill_ours()
            D.v.finish()
            D.log(f"STATUS {status}")
    print(status)


if __name__ == "__main__":
    main()
