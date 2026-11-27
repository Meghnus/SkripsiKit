"""Short promo recording of SkripsiKit's key features in a visible Word (tools/videoqa driver).

    python tools/videoqa/promo.py --dry      # no video, snapshots only (check the clicks land)
    python tools/videoqa/promo.py            # records only the Word window -> work/video/promo-raw.mp4

Only the rectangle of the monitor Word is maximized on is recorded (owner 2026-11-27: Word only, nothing
else on screen). Captions go to work/promo-captions.json (seconds of the raw video) for tools/videoqa/
promo_cut.py. The document is run.py's made-up thesis; settings and log are restored by the driver.
"""
from __future__ import annotations

import json
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import run  # noqa: E402
from drv import AbortRun, Drv  # noqa: E402
from guide_shots import answer_lex_not_now  # noqa: E402
from vq import Recorder, win_rect  # noqa: E402

WORK = run.WORK
DRY = "--dry" in sys.argv


def park(D):
    """Mouse onto the empty area right of the page: no hover tooltip in the picture."""
    import ctypes
    l, t, r, b = win_rect(D.v.hwnd)
    ctypes.windll.user32.SetCursorPos(r - 120, (t + b) // 2)


def word_area(hwnd):
    """Work area of the monitor the (maximized) Word window is on: (x, y, w, h)."""
    import win32api
    mon = win32api.MonitorFromWindow(hwnd, 2)
    l, t, r, b = win32api.GetMonitorInfo(mon)["Work"]
    return l, t, r - l, b - t


class own_captions:
    """run.py's stages write their own tutorial captions; the promo keeps its one caption instead."""
    def __init__(self, D):
        self.D = D

    def __enter__(self):
        self.D.chapter = lambda text: self.D.log(f"(tutorial caption skipped) {text}")

    def __exit__(self, *exc):
        del self.D.chapter
        return False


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
    v.inp.bring_front()
    time.sleep(1.0)
    D.start_watchdog()
    th = None
    if not D.wait_modal(25):                    # a visible Word starts SkripsiKit itself (deferred start)
        th = v.run_macro_async("SK_Startup")
        D.wait_modal(20)
    if D.modals():
        D.key("enter", 1.5)                     # Mulai (Gaya Ctrl)
        if D.wait_modal(5):
            D.key("enter", 1.0)
    if th is not None:
        th.join(15)
    D.pause(1.0)
    v.app.ActiveDocument.ActiveWindow.View.ShowFieldCodes = False
    v.view_saved = False
    D.com(lambda: setattr(D.app.ActiveDocument.Content, "LanguageID", 1057))   # Indonesian text
    D.com(lambda: setattr(D.app.ActiveDocument.Styles(-1), "LanguageID", 1057))  # this document's Normal only
    D.reset_zoom_ui()                           # an earlier run's multi-page zoom is remembered by Word
    D.tab_sk()
    park(D)
    D.pause(1.0)
    if not DRY:
        area = word_area(v.hwnd)
        D.log(f"recording area {area}")
        D.rec = Recorder(WORK / "video" / "promo-raw.mp4", fps=20, region=area).start()
    D.chapter("SkripsiKit: skripsi rapi sesuai pedoman, langsung di Word")
    D.pause(3.0)


def st_setup(D):
    D.chapter("Pilih pedoman kampus: margin, font, spasi diatur sekali klik")
    D.ribbon("Setup Dokumen")
    D.wait_modal(8)
    D.pause(1.5)
    D.snap("promo-setup", state=False)
    D.form_click("Setup", 590, 170, 1.2)        # open the Pedoman list
    D.pause(1.2)
    D.snap("promo-setup-list", state=False)
    D.key("enter", 1.0)                         # keep Umum
    D.form_click("Setup", 643, 1024, 0.5)       # Terapkan
    D.wait_gone(25, "Setup")
    D.wait_modal(3)
    D.pause(1.0)
    D.key("enter", 1.0)                         # OK on the confirmation
    D.drain("enter", "setup-apply")
    D.pause(1.0)
    D.snap("promo-setup-applied")


def st_write(D):
    D.chapter("Judul BAB dan sub-bab bernomor otomatis: Ctrl+1, Ctrl+2, isi Alt+1")
    with own_captions(D):
        run.st_front(D, None)
        run.st_bab1(D, None)
    D.pause(1.5)


def st_fig(D):
    D.chapter("Caption gambar dan tabel bernomor sendiri")
    D.key("ctrl+end", 0.6)
    D.key("shift+home", 0.4)                    # st_bab1's last line ("Contoh salah") is replaced
    run.line(D, "HASIL DAN PEMBAHASAN", "ctrl+1")
    run.line(D, "Hasil survei penggunaan media sosial ditunjukkan pada gambar berikut.", "alt+1")
    img = str(run.make_images())
    D.com(lambda: D.app.ActiveDocument.InlineShapes.AddPicture(img, False, True, D.app.Selection.Range))
    D.com(lambda: D.app.ActiveDocument.InlineShapes(D.app.ActiveDocument.InlineShapes.Count).__setattr__("Width", 300))
    D.com(lambda: D.app.ActiveDocument.InlineShapes(D.app.ActiveDocument.InlineShapes.Count).__setattr__("Height", 169))
    D.pause(1.0)
    D.ribbon("Gambar", pause=1.5)
    D.drain("enter", "caption-figure")
    D.type("Grafik penggunaan media sosial mahasiswa", 0.8)
    D.key("end", 0.3)
    D.key("enter", 0.5)
    D.pause(1.5)
    D.snap("promo-fig")


def st_toc(D):
    D.chapter("Daftar isi otomatis: Ctrl+D")
    with own_captions(D):
        run.st_toc(D, None)
    D.pause(1.5)
    run.goto_para(D, run.idx_of(D, "DAFTAR GAMBAR"))
    D.key("end", 0.3)
    D.key("enter", 0.5)
    D.key("alt+shift+g", 1.5)                   # Daftar gambar
    D.drain("enter", "lof")
    D.pause(2.0)


def st_pages(D):
    D.chapter("Nomor halaman Romawi lalu angka mulai BAB I, sekali jalan")
    run.goto_para(D, 1)
    D.ribbon("Generator", pause=1.5)
    D.wait_modal(8)
    D.pause(1.5)
    D.snap("promo-pagegen", state=False)
    D.form_click("Generator", 110, 110, 1.0)     # KATA PENGANTAR: where Roman numbers start
    D.form_click("Generator", 555, 741, 0.5)     # Buat
    D.wait_gone(40, "Generator")
    D.drain("enter", "pagegen-done")
    D.pause(1.0)
    D.com(lambda: D.app.ActiveWindow.View.Zoom.__setattr__("PageColumns", 4))
    D.com(lambda: D.app.ActiveWindow.View.Zoom.__setattr__("PageRows", 2))
    D.com(lambda: D.app.ActiveWindow.ScrollIntoView(D.app.ActiveDocument.Paragraphs(1).Range, True))
    park(D)
    D.pause(3.5)
    D.snap("promo-pages", state=False)
    D.reset_zoom_ui()                           # back to one page at 100 % (Word remembers the zoom mode)
    D.pause(1.0)


def other_modals(D):
    """Open modal windows except the (modeless) EYD panel."""
    return [m for m in D.modals() if "Panel Periksa" not in m[2]]


def st_eyd(D):
    D.chapter("Periksa EYD Edisi V: kata tidak baku ditemukan, saran langsung")
    D.key("ctrl+end", 0.6)
    run.line(D, "Data dimana diolah dengan analisa yang baik, lalu hasilnya di analisis kembali oleh peneliti.",
             "alt+1", newline=False)
    D.com(lambda: setattr(D.app.ActiveDocument.Content, "LanguageID", 1057))   # Indonesian text
    D.pause(1.0)
    D.ribbon("Periksa EYD", group="Periksa", pause=1.0)
    for _ in range(12):                         # the first check may ask about Word's exclusion dictionary
        m = other_modals(D)
        if m:
            D.snap("promo-eyd-question", state=False)
            r = win_rect(m[0][0])
            el, _d = D.find("Tidak", types=("Button",))
            if el is not None:
                D.click_el(el, 1.2)
            else:                               # a TaskDialog: "Tidak" is the right button of its footer
                D.inp.click(r[2] - 76, r[3] - 40)
                D.pause(1.2)
        elif D.form_rect("Panel Periksa EYD"):
            break
        D.pause(0.5)
    D.pause(2.5)
    D.snap("promo-eyd-panel", state=False)
    r = D.form_rect("Panel Periksa EYD")
    if r:
        D.inp.click(r[0] + 120, r[1] + 205)     # first finding: Word selects it, the bubble shows
        D.pause(3.0)
        D.snap("promo-eyd-bubble", state=False)
        D.chapter("Pilih saran, klik Terapkan: teks langsung dibetulkan")
        D.inp.click(r[0] + 196, r[3] - 43)      # Terapkan yang dipilih: the panel lists the changes
        D.pause(2.5)
        D.snap("promo-eyd-list", state=False)
        D.inp.click(r[0] + 196, r[3] - 43)      # Terapkan (n) at the same place
        D.pause(2.0)
        for _ in range(3):                      # a confirmation, if any: its default button
            if not other_modals(D):
                break
            D.snap("promo-eyd-confirm", state=False)
            D.key("enter", 1.5)
        park(D)
        D.pause(3.0)
        D.snap("promo-eyd-applied", state=False)
    D.com(lambda: D.app.Run("EydClosePanel"))
    D.pause(1.0)


def st_pdf(D):
    D.chapter("Ekspor PDF siap dikumpulkan")
    path = str(WORK / "docs" / "skripsi-promo.docx")
    (WORK / "docs").mkdir(exist_ok=True)
    for f in (WORK / "docs").glob("skripsi-promo*"):
        f.unlink()
    D.com(lambda: D.app.ActiveDocument.SaveAs2(path, 16))
    D.pause(1.0)
    D.com(lambda: D.app.Run("SK_SetTestMode", True))    # quiet: the PDF must not open in the owner's viewer
    try:
        D.ribbon("Ekspor PDF", menu="Lainnya", pause=2.0)
        D.pause(4.0)
    finally:
        D.com(lambda: D.app.Run("SK_SetTestMode", False))
    D.log(f"PDF files: {sorted(p.name for p in (WORK / 'docs').glob('*.pdf'))}")
    D.snap("promo-pdf", state=False)


def main():
    WORK.mkdir(parents=True, exist_ok=True)
    (WORK / "video").mkdir(exist_ok=True)
    D = Drv(WORK, pace=0.4 if DRY else 0.8, tag="promo")
    status = "ok"
    try:
        for stage in (st_boot, st_setup, st_write, st_fig, st_toc, st_pages, st_eyd, st_pdf):
            D.log(f"##### promo stage {stage.__name__}")
            stage(D)
        D.end_captions()
        (WORK / "promo-captions.json").write_text(json.dumps(D.cap, ensure_ascii=False, indent=1), encoding="utf-8")
    except AbortRun as exc:
        status = "ABORTED"
        D.log(f"ABORT: {exc}")
    except Exception as exc:  # noqa: BLE001
        status = "error"
        import traceback
        D.log(f"ERROR: {exc!r}\n{traceback.format_exc()}")
        try:
            D.snap("promo-ERROR", state=False)
        except Exception:  # noqa: BLE001
            pass
    finally:
        try:
            if D.v.app is not None:
                try:
                    D.drain("esc", "end")
                    D.reset_zoom_ui()           # the owner's next Word opens at 100 %, one page
                except Exception:  # noqa: BLE001
                    pass
                D.v.quit()
        finally:
            if D.rec:
                D.rec.stop()
            D.v.kill_ours()
            D.v.finish()
            D.log(f"STATUS {status}")
    print(status)


if __name__ == "__main__":
    main()
