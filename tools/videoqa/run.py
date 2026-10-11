"""Scenario runner for the SkripsiKit video QA (visible Word, real keystrokes, screen recording).

    python tools/videoqa/run.py --stages 1-4 --pace 0.3            # exploration, no video
    python tools/videoqa/run.py --record --pace 1.0 --out pass1     # full tutorial run (video)
    python tools/videoqa/run.py --codes-check                       # field-codes-ON pre-check only

Every send goes through vq.Input (foreground guard). Nothing is saved outside work/.
"""
from __future__ import annotations

import argparse
import json
import sys
import time
import traceback
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from drv import AbortRun, Drv, ROOT, STARTUP, diff, snapshot  # noqa: E402
from vq import win_text  # noqa: E402

WORK = ROOT / ".superpowers" / "sdd" / "2026-10-11-video-qa" / "work"
PNG = WORK / "assets"

REMAP_ROW_X, REMAP_ROW_Y, REMAP_ROW_H, REMAP_EMPTY_Y = 140, 138, 19, 243   # tuned from remap-probe

TITLE = "PENGARUH MEDIA SOSIAL TERHADAP MINAT BACA MAHASISWA"


# --------------------------------------------------------------------------- small helpers
def make_images():
    PNG.mkdir(parents=True, exist_ok=True)
    from PIL import Image, ImageDraw
    p = PNG / "gambar1.png"
    if not p.exists():
        im = Image.new("RGB", (640, 360), (235, 242, 252))
        dr = ImageDraw.Draw(im)
        for i, h in enumerate((120, 200, 90, 260, 170)):
            dr.rectangle((60 + i * 110, 330 - h, 130 + i * 110, 330), fill=(43, 87, 154))
        dr.text((20, 15), "Grafik contoh", fill=(0, 0, 0))
        im.save(p)
    return p


def nav_top(D):
    D.key("ctrl+home", 0.5)


def goto_para(D, n):
    """Cursor to the start of paragraph n (1-based): like clicking on that line (Selection set through
    COM; Ctrl+Down is unreliable inside TOC fields)."""
    D.com(lambda: D.app.ActiveDocument.Paragraphs(n).Range.Select())
    D.com(lambda: D.app.Selection.Collapse(1))
    D.com(lambda: D.app.ActiveWindow.ScrollIntoView(D.app.Selection.Range, True))
    D.pause(0.6)


def line(D, text, style_key=None, wait=0.9, newline=True):
    """Type one paragraph, optionally style it, then start the next one."""
    D.type(text, wait=0.3)
    if style_key:
        D.key(style_key, wait)
        D.drain("enter", "after-" + style_key)
    if newline:
        D.key("end", 0.2)
        D.key("enter", 0.4)


def ask_yes_if_modal(D, note):
    m = D.wait_modal(2.5)
    if m:
        D.snap(f"ask-{note}", state=False)
        D.key("enter", 1.0)   # default button (Yes / OK)
        return True
    return False


# --------------------------------------------------------------------------- stages
def st_boot(D, args):
    v = D.v
    v.preflight()
    v.reset_first_run()
    v.start(STARTUP / "SkripsiKit.dotm")
    v.inp.bring_front()
    time.sleep(1.0)
    D.start_watchdog()
    d = v.app.ActiveDocument
    v.orig_codes = d.ActiveWindow.View.ShowFieldCodes
    D.log(f"original ShowFieldCodes in window = {v.orig_codes}")
    if args.codes_on:
        d.ActiveWindow.View.ShowFieldCodes = True
        v.view_saved = v.orig_codes
    else:
        d.ActiveWindow.View.ShowFieldCodes = False     # like conftest _quiet_word
        v.view_saved = v.orig_codes
    if args.record:
        D.rec = __import__("vq").Recorder(WORK / "video" / f"{args.out}-raw.mp4").start()
        D.log("recording started")
    D.chapter("1. Word terbuka: tab SkripsiKit di pita")
    D.snap("word-start", state=False)
    D.pause(1.5)
    th = v.run_macro_async("SK_Startup")       # AutoExec does not run in an automation-started Word
    m = D.wait_modal(20)
    D.chapter("Selamat datang: pilih gaya shortcut")
    D.snap("welcome", state=False)
    D.pause(2.5)
    D.key("enter", 1.5)                        # Mulai (Gaya Ctrl)
    if D.wait_modal(5):
        D.snap("welcome-confirm", state=False)
        D.pause(1.5)
        D.key("enter", 1.0)
    th.join(15)
    if v.macro_error:
        D.log(f"SK_Startup error {v.macro_error}")
    D.tab_sk()
    D.pause(2.0)
    D.snap("ribbon-tab", state=False)


def st_setup(D, args):
    D.chapter("2. Setup Dokumen: pilih pedoman")
    D.ribbon("Setup Dokumen")
    D.wait_modal(8)
    D.pause(1.5)
    D.snap("setup-umum", state=False)
    D.form_click("Setup", 590, 77, 1.2)         # open the Pedoman list
    D.snap("setup-list", state=False)
    D.pause(1.0)
    D.key("enter", 1.0)                         # keep Umum
    D.form_click("Setup", 622, 757, 0.5)        # Terapkan
    D.wait_gone(25, "Setup")
    D.wait_modal(3)
    D.snap("setup-done-msg", state=False)
    D.pause(1.0)
    D.key("enter", 1.0)                         # OK on the confirmation
    D.drain("enter", "setup-apply")
    D.pause(1.0)
    D.snap("setup-applied")
    D.chapter("Pedoman kampus lain (contoh ITS), lalu Batal")
    D.ribbon("Setup Dokumen")
    D.wait_modal(8)
    D.pause(1.0)
    D.form_click("Setup", 590, 77, 1.0)
    D.key("home", 0.5)
    D.key("down", 0.5)
    D.key("down", 0.5)                          # kampus-its
    D.key("enter", 1.5)
    D.snap("setup-its", state=False)
    D.pause(2.0)
    D.form_click("Setup", 805, 757, 0.5)        # Batal
    D.wait_gone(10, "Setup")
    D.drain("esc", "setup-cancel")


def st_front(D, args):
    D.chapter("3. Halaman judul: Ctrl+Shift+2 (Subjudul)")
    line(D, TITLE, "ctrl+shift+2")             # Subjudul
    ask_yes_if_modal(D, "first-style")
    D.snap("front-title")
    D.chapter("Kata Pengantar: Ctrl+Shift+1 (judul non-bab), isi: Alt+1")
    line(D, "KATA PENGANTAR", "ctrl+shift+1")
    line(D, "Puji syukur penulis panjatkan ke hadirat Allah SWT sehingga skripsi ini dapat diselesaikan.", "alt+1")
    D.chapter("Tempat Daftar Isi, Daftar Gambar, Daftar Tabel (judul non-bab)")
    line(D, "DAFTAR ISI", "ctrl+shift+1")
    line(D, "DAFTAR GAMBAR", "ctrl+shift+1")
    line(D, "DAFTAR TABEL", "ctrl+shift+1")
    D.snap("front-done")


def st_bab1(D, args):
    D.chapter("4. BAB I PENDAHULUAN dengan shortcut Ctrl+1")
    line(D, "PENDAHULUAN", "ctrl+1")
    D.snap("bab1-heading")
    flds = D.com(lambda: [f.ShowCodes for f in D.app.ActiveDocument.Fields], [])
    if any(flds):
        D.chapter(r"BUG B1: judul BAB menampilkan kode field { SEQ SKBab \h }")
        D.pause(3.0)
    D.chapter("Ctrl+2 = sub-bab 1.1, Ctrl+3 = 1.1.1, Alt+1 = paragraf isi")
    line(D, "Latar Belakang", "ctrl+2")
    line(D, "Media sosial kini menjadi bagian penting kehidupan mahasiswa dan memengaruhi kebiasaan membaca.", "alt+1")
    line(D, "Perkembangan Teknologi", "ctrl+3")
    line(D, "Teknologi informasi berkembang sangat cepat dan mengubah cara mahasiswa mencari bacaan.", "alt+1")
    D.snap("bab1-sub")
    line(D, "Rumusan Masalah", "ctrl+2")
    line(D, "Rumusan masalah penelitian ini adalah sebagai berikut.", "alt+1")
    D.chapter("Ctrl+Alt+1 / Ctrl+Alt+2 = poin bernomor")
    line(D, "Seberapa sering mahasiswa memakai media sosial", "ctrl+alt+1")
    line(D, "Bagaimana pengaruhnya terhadap minat baca", "ctrl+alt+1")
    line(D, "Platform yang paling banyak dipakai", "ctrl+alt+2")
    D.snap("bab1-list")
    D.key("enter", 0.6)                        # empty list item -> leaves the list
    D.key("ctrl+0", 0.8)                       # back to plain text
    D.type("Contoh salah", 0.4)
    D.key("ctrl+2", 1.2)
    D.chapter("Ctrl+Z membatalkan satu aksi SkripsiKit sekaligus")
    D.key("ctrl+z", 1.5)
    D.snap("bab1-done")
    D.key("ctrl+a", 0.1) if False else None


def st_bab23(D, args):
    D.chapter("5. BAB II (Ctrl+1) dan sub-bab: nomor melanjutkan otomatis")
    line(D, "TINJAUAN PUSTAKA", "ctrl+1")
    line(D, "Media Sosial", "ctrl+2")
    line(D, "Media sosial adalah platform daring untuk berbagi informasi dan berinteraksi.", "alt+1")
    line(D, "Minat Baca", "ctrl+2")
    line(D, "Minat baca adalah kecenderungan hati yang tinggi terhadap kegiatan membaca.", "alt+1")
    D.snap("bab2")
    # switch to Gaya Alt on the ribbon
    D.chapter("Ganti ke Gaya Alt di grup SkripsiKit")
    D.ribbon("Gaya Alt", menu="Pengaturan")
    D.wait_modal(3)
    D.drain("enter", "keys-alt")
    D.snap("keys-alt", state=False)
    D.chapter("Gaya Alt: Alt+1 = BAB, Alt+2 = sub-bab, Ctrl+Alt+Shift+1 = isi")
    line(D, "METODE PENELITIAN", "alt+1")
    line(D, "Desain Penelitian", "alt+2")
    line(D, "Penelitian ini memakai pendekatan kuantitatif dengan survei.", "ctrl+alt+shift+1")
    line(D, "Populasi dan Sampel", "alt+2")
    line(D, "Populasi adalah seluruh mahasiswa angkatan 2022 pada program studi terkait.", "ctrl+alt+shift+1")
    D.snap("bab3")
    D.chapter("Kembali ke Gaya Ctrl")
    D.ribbon("Gaya Ctrl", menu="Pengaturan")
    D.wait_modal(3)
    D.drain("enter", "keys-ctrl")
    D.snap("keys-ctrl", state=False)


def idx_of(D, text, style="SK Judul Non-Bab", nth=0):
    """1-based index of the paragraph in `style` whose text starts with `text` (read through COM, used
    only to navigate with real keys afterwards)."""
    paras = D.com(lambda: [(p.Range.Text, p.Style.NameLocal) for p in D.app.ActiveDocument.Paragraphs], [])
    hits = [i + 1 for i, (t, st) in enumerate(paras)
            if t.replace("", "").strip().startswith(text) and (style is None or st == style)]
    return hits[nth] if len(hits) > nth else None


def st_fig(D, args):
    D.chapter("6. Gambar, tabel, dan lampiran dengan caption otomatis")
    D.key("ctrl+end", 0.6)
    D.chapter("BAB IV, lalu sisipkan gambar")
    line(D, "HASIL DAN PEMBAHASAN", "ctrl+1")
    line(D, "Hasil Survei", "ctrl+2")
    line(D, "Hasil survei penggunaan media sosial ditunjukkan pada gambar berikut.", "alt+1")
    img = str(make_images())
    D.com(lambda: D.app.ActiveDocument.InlineShapes.AddPicture(img, False, True, D.app.Selection.Range))
    D.com(lambda: D.app.ActiveDocument.InlineShapes(D.app.ActiveDocument.InlineShapes.Count).__setattr__("Width", 300))
    D.com(lambda: D.app.ActiveDocument.InlineShapes(D.app.ActiveDocument.InlineShapes.Count).__setattr__("Height", 169))
    D.pause(1.0)
    D.snap("fig-picture")
    D.chapter("Caption gambar: tombol Gambar (Ctrl+Alt+G dipakai Google Drive di PC ini)")
    D.ribbon("Gambar", pause=1.5)               # caption gambar (Ctrl+Alt+G is taken by Google Drive on this PC)
    D.drain("enter", "caption-figure")
    D.snap("fig-caption")
    D.type("Grafik penggunaan media sosial mahasiswa", 0.8)
    D.key("end", 0.3)
    D.key("enter", 0.5)
    D.snap("fig-caption-typed")
    line(D, "Ringkasan data responden disajikan pada tabel berikut.", "alt+1")
    D.com(lambda: D.app.ActiveDocument.Tables.Add(D.app.Selection.Range, 3, 3))
    D.pause(1.0)
    D.com(lambda: D.app.ActiveDocument.Tables(1).Cell(1, 1).Range.Select())
    for i, t in enumerate(["Platform", "Jumlah", "Persen", "Instagram", "120", "40", "TikTok", "180", "60"]):
        D.type(t, 0.2)
        if i < 8:
            D.key("tab", 0.2)
    D.snap("tbl-filled")
    D.chapter("Caption tabel: Ctrl+Alt+T")
    D.key("ctrl+alt+t", 1.5)                    # caption tabel
    D.drain("enter", "caption-table")
    D.snap("tbl-caption")
    D.type("Data responden berdasarkan platform", 0.8)
    D.snap("tbl-caption-typed")
    D.key("ctrl+end", 0.6)
    D.key("enter", 0.4)
    D.chapter("Caption lampiran: Ctrl+Alt+L")
    line(D, "Kuesioner Penelitian", "ctrl+alt+l")  # caption lampiran
    D.snap("appendix-caption")


def st_toc(D, args):
    D.chapter("7. Daftar isi: Ctrl+D")
    n = idx_of(D, "DAFTAR ISI")
    goto_para(D, n)
    D.key("end", 0.3)
    D.key("enter", 0.5)
    D.key("ctrl+d", 1.5)                        # Daftar isi
    if D.wait_modal(4):
        D.snap("toc-depth", state=False)
        D.pause(1.5)
        D.key("enter", 1.5)
    D.drain("enter", "toc")
    D.snap("toc-inserted")


def st_lists(D, args):
    st_toc(D, args)
    D.chapter("Daftar gambar: Alt+Shift+G")
    n = idx_of(D, "DAFTAR GAMBAR")
    goto_para(D, n)
    D.key("end", 0.3)
    D.key("enter", 0.5)
    D.key("alt+shift+g", 1.5)
    D.drain("enter", "list-figures")
    D.snap("list-figures-inserted")
    pg = D.com(lambda: (D.app.ActiveDocument.Paragraphs(idx_of(D, "DAFTAR GAMBAR")).Range.Information(3),
                        D.app.ActiveDocument.Paragraphs(idx_of(D, "DAFTAR GAMBAR") + 1).Range.Information(3)))
    if pg and pg[0] != pg[1]:
        D.chapter(f"BUG: daftar gambar jatuh di halaman {pg[1]}, judulnya sendirian di halaman {pg[0]}")
        D.pause(3.0)
    D.chapter("Daftar tabel: Alt+Shift+T")
    n = idx_of(D, "DAFTAR TABEL")
    goto_para(D, n)
    D.key("end", 0.3)
    D.key("enter", 0.5)
    D.key("alt+shift+t", 1.5)
    D.drain("enter", "list-tables")
    D.snap("list-tables-inserted")
    D.chapter("Perbarui Semua: Alt+U")
    D.key("alt+u", 3.0)                         # Perbarui Semua
    D.drain("enter", "update-all")
    D.snap("lists-updated")
    D.chapter("Halaman depan: daftar isi, daftar gambar, daftar tabel")
    D.com(lambda: D.app.ActiveWindow.View.Zoom.__setattr__("PageColumns", 4))
    D.com(lambda: D.app.ActiveWindow.View.Zoom.__setattr__("PageRows", 2))
    D.com(lambda: D.app.ActiveWindow.ScrollIntoView(D.app.ActiveDocument.Paragraphs(idx_of(D, "DAFTAR ISI")).Range, True))
    D.pause(4.0)
    D.snap("lists-overview", state=False)
    D.com(lambda: D.app.ActiveWindow.View.Zoom.__setattr__("Percentage", 100))
    D.pause(1.0)



def view_report(D, label):
    """Log + store the field-code view of the window and every field's ShowCodes (B1 / R36 / R39 checks)."""
    def rd():
        d = D.app.ActiveDocument
        return {"doc": d.Name, "view": bool(d.ActiveWindow.View.ShowFieldCodes),
                "fields": len(d.Fields),
                "showcodes_true": [f.Code.Text.strip()[:30] for f in d.Fields if f.ShowCodes]}
    r = D.com(rd, {})
    D.log(f"VIEW {label}: {r}")
    p = WORK / "view-report.json"
    try:
        cur = json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}
    except Exception:  # noqa: BLE001
        cur = {}
    cur[f"{D.shots}:{label}"] = r
    p.write_text(json.dumps(cur, ensure_ascii=False, indent=1), encoding="utf-8")
    return r


def st_codesb1(D, args):
    """Owner's view ON (codes visible = correct Word behaviour, R39); after ONE Alt+F9 the heading must show results."""
    D.chapter("Cek B1: tampilan kode field aktif, lalu Alt+F9")
    view_report(D, "before-alt-f9")
    D.snap("codes-before-altf9")
    D.key("alt+f9", 1.5)
    r = view_report(D, "after-alt-f9")
    D.snap("codes-after-altf9")
    D.key("alt+f9", 1.5)                       # back to the owner's view (ON)
    view_report(D, "after-second-alt-f9")
    return r



def st_b8b16(D, args):
    """B8 (empty caption list message) and B16 (Styles gallery tile of Heading 1) on screen."""
    D.chapter("Cek B8/B16")
    line(D, "DAFTAR GAMBAR", "ctrl+shift+1")
    D.key("alt+shift+g", 1.5)
    m = D.wait_modal(4)
    D.snap("b8-message", state=False)
    D.key("enter", 1.0)
    D.snap("b8-after-ok")
    D.type("PENDAHULUAN", 0.3)
    D.key("ctrl+1", 1.0)
    el, _ = D.find("Home", types=("TabItem",), ymax=140)
    if el:
        D.click_el(el, 1.2)
    D.snap("b16-home-gallery", state=False)
    D.tab_sk()


def st_update(D, args):
    D.key("alt+u", 3.0)
    D.drain("enter", "update-all")
    D.snap("update-all")


def modal_step(D, note, answer="enter", timeout=4.0, hold=1.5):
    """Show a dialog if one opens within `timeout`, screenshot it, answer with a key."""
    m = D.wait_modal(timeout)
    if not m:
        D.log(f"(no dialog for {note})")
        return None
    info = [(c, t) for h, c, t in m]
    D.snap(f"dlg-{note}", state=False)
    D.pause(hold)
    D.key(answer, 1.0)
    D.wait_gone(10)
    return info


def st_pages(D, args):
    D.chapter("8. Nomor halaman: Generator (Romawi, lalu angka mulai BAB I)")
    goto_para(D, 1)
    D.ribbon("Generator", pause=1.5)
    D.wait_modal(8)
    D.log(f"pagegen rect {D.form_rect('Generator')}")
    D.pause(1.5)
    D.snap("pagegen-open", state=False)
    D.form_click("Generator", 110, 110, 1.0)     # KATA PENGANTAR: where Roman numbers start
    D.snap("pagegen-chosen", state=False)
    D.form_click("Generator", 555, 741, 0.5)     # Buat
    D.wait_gone(40, "Generator")
    D.drain("enter", "pagegen-done")
    D.pause(1.5)
    D.snap("pagegen-result")
    # look at the front matter footer and the first page of BAB I
    goto_para(D, idx_of(D, "KATA PENGANTAR"))
    D.pause(1.0)
    D.snap("pages-kata-pengantar", state=False)
    D.key("ctrl+end", 1.0)
    D.snap("pages-end", state=False)
    # several pages at once, like a student checking numbers in Print Preview / multi-page zoom
    D.com(lambda: D.app.ActiveWindow.View.Zoom.__setattr__("PageColumns", 4))
    D.com(lambda: D.app.ActiveWindow.View.Zoom.__setattr__("PageRows", 2))
    D.com(lambda: D.app.ActiveWindow.ScrollIntoView(D.app.ActiveDocument.Paragraphs(1).Range, True))
    D.pause(2.5)
    D.snap("pages-overview-1", state=False)
    D.pause(1.5)
    D.com(lambda: D.app.ActiveWindow.View.Zoom.__setattr__("Percentage", 100))
    D.pause(1.0)


def remap_doc(D):
    """New document with an old-style thesis typed as plain text (numbers typed by hand)."""
    D.com(lambda: D.app.Documents.Add())
    D.pause(1.5)
    # an old thesis has its numbers typed as plain text: switch Word's auto-numbered lists off while typing
    # (app option, restored right after; Word saves options at Quit)
    D.v.opt_saved = getattr(D.v, "opt_saved", {})
    for name in ("AutoFormatAsYouTypeApplyNumberedLists", "AutoFormatAsYouTypeApplyHeadings"):
        D.v.opt_saved[name] = D.com(lambda n=name: getattr(D.app.Options, n))
        D.com(lambda n=name: setattr(D.app.Options, n, False))
    for t in ["BAB I PENDAHULUAN", "1.1 Latar Belakang", "Ini adalah paragraf isi pada dokumen lama.",
              "BAB II TINJAUAN PUSTAKA", "2.1 Landasan Teori", "Paragraf lain pada dokumen lama.",
              "DAFTAR PUSTAKA", "Sumber rujukan ditulis di sini."]:
        D.type(t, 0.2)
        D.key("enter", 0.3)
    for name, val in D.v.opt_saved.items():
        D.com(lambda n=name, v=val: setattr(D.app.Options, n, v))
    D.snap("remap-before")


def st_remapprobe(D, args):
    remap_doc(D)
    D.key("alt+p", 2.0)
    D.wait_modal(6)
    D.snap("remap-probe", state=False)
    D.log(f"remap rect {D.form_rect('')}")
    D.key("esc", 1.0)


def st_remap(D, args):
    D.chapter("9. Petakan Ulang: dokumen lama dengan judul diketik manual")
    remap_doc(D)
    D.key("alt+p", 2.0)
    D.wait_modal(6)
    D.snap("remap-preview", state=False)
    D.pause(1.5)
    D.log(f"remap rect {D.form_rect('')}")
    D.chapter("Klik baris untuk mematikan tandanya; klik area kosong tidak mengubah apa pun")
    D.form_click("Petakan", REMAP_ROW_X, REMAP_ROW_Y + 4 * REMAP_ROW_H, 1.2)   # untick row 5 (DAFTAR PUSTAKA)
    D.snap("remap-row-off", state=False)
    D.pause(1.5)
    D.form_click("Petakan", REMAP_ROW_X, REMAP_EMPTY_Y, 1.0)                 # empty area: nothing changes
    D.snap("remap-empty-click", state=False)
    D.pause(1.5)
    D.chapter("Terapkan: hanya baris bertanda [x] yang dirapikan")
    D.key("enter", 1.0)                          # Terapkan (default button)
    modal_step(D, "remap-consent")               # first styling of a document with text: Yes/No question
    modal_step(D, "remap-done")                  # "4 judul sudah dirapikan"
    D.pause(1.0)
    D.snap("remap-after")
    sty = D.com(lambda: [(p.Range.Text.strip()[:25], p.Style.NameLocal) for p in D.app.ActiveDocument.Paragraphs
                         if p.Range.Text.strip()[:3] in ("BAB", "1.1", "2.1", "DAF")], [])
    D.log(f"REMAP RESULT {sty}")


def st_pdf(D, args):
    D.chapter("10. Ekspor PDF")
    main = D.com(lambda: [d.Name for d in D.app.Documents if d.Paragraphs.Count > 20], [])
    D.log(f"documents with the thesis: {main}")
    if main:
        D.com(lambda: D.app.Documents(main[0]).Activate())
    D.pause(1.0)
    D.log(f"active document for the export: {D.com(lambda: D.app.ActiveDocument.Name)}")
    path = str(WORK / "docs" / "skripsi-demo.docx")
    (WORK / "docs").mkdir(exist_ok=True)
    for f in (WORK / "docs").glob("skripsi-demo*"):
        f.unlink()
    D.com(lambda: D.app.ActiveDocument.SaveAs2(path, 16))
    D.pause(1.5)
    D.com(lambda: D.app.Run("SK_SetTestMode", True))    # quiet: the PDF must not open in the owner's viewer
    try:
        D.ribbon("Ekspor PDF", pause=2.0)
        D.pause(4.0)
        D.snap("pdf-1", state=False)
        D.ribbon("Ekspor PDF", pause=2.0)
        D.pause(4.0)
    finally:
        D.com(lambda: D.app.Run("SK_SetTestMode", False))
    files = sorted(p.name for p in (WORK / "docs").glob("*.pdf"))
    D.log(f"PDF files: {files}")
    D.snap("pdf-2", state=False)


def st_toggle(D, args):
    D.chapter("11. Matikan sementara dan nyalakan lagi; Reset ke Default")
    D.key("ctrl+end", 0.6)
    D.key("enter", 0.4)
    D.key("alt+shift+0", 2.0)                   # off
    modal_step(D, "toggle-off")
    D.snap("toggle-off", state=False)
    D.type("Teks uji", 0.5)
    D.key("ctrl+2", 0.8)                        # native Ctrl+2 (double spacing), not Sub-bab level 2
    D.key("ctrl+1", 0.8)                        # native Ctrl+1 (single spacing), not BAB
    D.snap("toggle-off-keys")
    D.key("alt+shift+0", 2.0)                   # on
    modal_step(D, "toggle-on")
    D.ribbon("SkripsiKit Aktif", pause=1.5)    # ribbon toggle off
    modal_step(D, "ribbon-off")
    D.snap("ribbon-off", state=False)
    D.ribbon("SkripsiKit Aktif", pause=1.5)    # on again
    modal_step(D, "ribbon-on")
    D.ribbon("Reset ke Default", menu="Pengaturan", pause=1.5)
    modal_step(D, "reset", answer="enter")
    modal_step(D, "reset2")
    D.snap("after-reset", state=False)


def st_shortcuts(D, args):
    D.chapter("12. Daftar Shortcut dan Cara Pakai")
    D.key("alt+shift+/", 2.0)
    D.wait_modal(5)
    D.snap("shortcuts-form", state=False)
    D.pause(2.0)
    D.key("esc", 1.0)
    D.wait_gone(5)
    D.ribbon("Daftar Shortcut", pause=2.0)
    D.wait_modal(5)
    D.snap("shortcuts-ribbon", state=False)
    D.key("esc", 1.0)
    D.wait_gone(5)


def resolved_profile(pid):
    import json as _j
    base = {}

    def merge(a, b):
        for k, v in b.items():
            if isinstance(v, dict) and isinstance(a.get(k), dict):
                merge(a[k], v)
            else:
                a[k] = v
    chain = []
    cur = pid
    while cur:
        d = _j.loads((ROOT / "profiles" / "format" / f"{cur}.json").read_text(encoding="utf-8"))
        chain.append(d)
        cur = d.get("extends")
    for d in reversed(chain):
        merge(base, d)
    return base


def st_profiles(D, args):
    """Every campus profile through the real Setup Dokumen form: margins, spacing, font, indent, heading size
    and numbering of what the student then types, compared with the profile JSON."""
    import sweep
    res = {}
    ids = sorted(p.stem for p in (ROOT / "profiles" / "format").glob("*.json"))
    only = [x for x in (args.only or "").split(",") if x]
    D.chapter("PROFIL kampus")
    for idx, pid in enumerate(ids):
        if only and pid not in only:
            continue
        D.chapter(f"Pedoman: {pid}")
        D.com(lambda: D.app.Documents.Add())
        D.pause(1.0)
        D.ribbon("Setup Dokumen")
        D.wait_modal(8)
        D.form_click("Setup", 590, 77, 0.8)
        D.key("home", 0.3)
        for _ in range(idx):
            D.key("down", 0.15)
        D.key("enter", 0.8)
        D.snap(f"prof-{pid}-form", state=False)
        D.form_click("Setup", 622, 757, 0.5)
        D.wait_gone(40, "Setup")
        modal_step(D, f"prof-{pid}-done")
        D.pause(1.0)
        D.type("Judul Uji", 0.3)
        D.key("ctrl+1", 1.0)
        modal_step(D, f"prof-{pid}-consent", timeout=1.5)
        D.key("end", 0.2)
        D.key("enter", 0.3)
        D.type("Sub Uji", 0.3)
        D.key("ctrl+2", 1.0)
        D.key("end", 0.2)
        D.key("enter", 0.3)
        D.type("Paragraf isi uji yang cukup panjang supaya terlihat jarak barisnya pada pedoman ini.", 0.3)
        D.key("alt+1", 1.0)
        D.snap(f"prof-{pid}-doc", state=False)
        e = resolved_profile(pid)
        d = D.app.ActiveDocument
        ps = d.PageSetup
        got = {"margin": [round(ps.TopMargin / 28.3465, 2), round(ps.BottomMargin / 28.3465, 2),
                          round(ps.LeftMargin / 28.3465, 2), round(ps.RightMargin / 28.3465, 2)],
               "mirror": bool(ps.MirrorMargins)}
        body = d.Styles("SK Isi 1")
        pf = body.ParagraphFormat
        got["bodyRule"] = pf.LineSpacingRule
        got["bodyLS"] = round(pf.LineSpacing, 1)
        got["bodyIndent"] = round(pf.FirstLineIndent / 28.3465, 2)
        got["bodyFont"] = f"{body.Font.Name}/{body.Font.Size}"
        got["h1size"] = d.Styles(-2).Font.Size
        got["h1list"] = d.Paragraphs(1).Range.ListFormat.ListString
        got["h2list"] = d.Paragraphs(2).Range.ListFormat.ListString
        m = e["page"]["margin"]
        want = {"margin": [m["top"], m["bottom"], m["left"], m["right"]], "mirror": bool(m.get("mirror", False)),
                "bodyRule": {1: 0, 1.5: 1, 2: 2}[e["body"]["lineSpacing"]], "bodyIndent": e["body"]["firstLineIndent"],
                "bodyFont": f"{e['body']['font']}/{float(e['body']['size'])}", "h1size": e["headings"]["1"]["size"]}
        lab = e["numbering"].get("chapterLabel", "")
        num = "I" if e["numbering"].get("chapterNumber", "roman") == "roman" else "1"
        want["h1list"] = (lab + " " + num).strip()
        bad = {k: (got[k], want[k]) for k in want if got.get(k) != want[k] and not
               (k == "bodyIndent" and abs(got[k] - want[k]) < 0.02) and not
               (k == "h1size" and abs(got[k] - want[k]) < 0.01) and not
               (k == "margin" and all(abs(x - y) < 0.02 for x, y in zip(got[k], want[k])))}
        res[pid] = {"got": got, "want": want, "mismatch": bad}
        D.log(f"PROFILE {pid} mismatch={bad} got={got}")
        (WORK / "profile-results.json").write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
        D.com(lambda: D.app.ActiveDocument.Saved.__class__)  # no-op
        D.com(lambda: setattr(D.app.ActiveDocument, "Saved", True))
        D.com(lambda: D.app.ActiveDocument.Close(0))
        D.pause(0.8)


def st_extra(D, args):
    """Smaller checks: page-number continue/restart keys, copy/paste format keys, Ctrl+Z, Enter after a title."""
    D.chapter("EXTRA")
    D.com(lambda: D.app.Documents.Add())
    D.pause(1.0)
    out = {}
    D.type("KATA PENGANTAR", 0.3)
    D.key("ctrl+shift+1", 1.0)
    modal_step(D, "extra-consent", timeout=1.5)
    D.key("end", 0.2)
    D.key("enter", 0.5)
    st = D.com(lambda: D.app.Selection.Paragraphs(1).Style.NameLocal)
    pb = D.com(lambda: D.app.Selection.Paragraphs(1).PageBreakBefore)
    out["enter-after-title"] = f"new paragraph style={st!r} pageBreakBefore={pb}"
    D.type("Isi kata pengantar.", 0.3)
    D.key("alt+1", 0.8)
    D.key("end", 0.2)
    D.key("enter", 0.3)
    D.key("alt+n", 1.5)                        # section break
    out["sections"] = D.com(lambda: D.app.ActiveDocument.Sections.Count)
    D.type("BAB", 0.2)
    D.key("alt+r", 1.2)                        # roman for this section
    D.snap("extra-roman")
    pn = lambda: D.com(lambda: (D.app.ActiveDocument.Sections(2).Footers(1).PageNumbers.RestartNumberingAtSection,
                                D.app.ActiveDocument.Sections(2).Footers(1).PageNumbers.NumberStyle,
                                D.app.ActiveDocument.Sections(2).Footers(1).PageNumbers.Count))
    out["after Alt+R (restart,style,count)"] = pn()
    D.key("alt+shift+[", 1.2)                  # Mulai dari 1
    out["after Alt+Shift+[ (restart)"] = pn()
    D.key("alt+shift+]", 1.2)                  # Lanjutkan
    out["after Alt+Shift+] (continue)"] = pn()
    # Ctrl+Z undoes the whole action
    D.key("end", 0.2)
    D.key("enter", 0.3)
    D.type("Uji undo", 0.3)
    D.key("ctrl+2", 1.0)
    before = D.com(lambda: D.app.Selection.Paragraphs(1).Style.NameLocal)
    D.key("ctrl+z", 1.0)
    after = D.com(lambda: D.app.Selection.Paragraphs(1).Style.NameLocal)
    out["undo ctrl+2"] = f"{before!r} -> after one Ctrl+Z {after!r}"
    # copy / paste format keys (Gaya Alt only): checked in the sweep; here just the Gaya Ctrl alt+q / alt+w do not exist
    D.log(f"EXTRA {json.dumps(out, ensure_ascii=False)}")
    (WORK / "extra-results.json").write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
    D.snap("extra-end")


def st_sweep_keys(D, args):
    import sweep
    sweep.run_keys(D, args, make_images(), ROOT)


def st_sweep_ribbon(D, args):
    import sweep
    sweep.run_ribbon(D, args, make_images())


def st_m3(D, args):
    """M3 spot check: a text paragraph with a small inline picture must NOT be centred by the Gambar caption."""
    D.chapter("Cek M3: paragraf teks dengan ikon kecil tidak ikut rata tengah")
    D.key("ctrl+end", 0.6)
    D.key("enter", 0.4)
    D.type("Teks dengan ikon kecil di dalam kalimat ", 0.4)
    img = str(make_images())
    D.com(lambda: D.app.ActiveDocument.InlineShapes.AddPicture(img, False, True, D.app.Selection.Range))
    n = D.com(lambda: D.app.ActiveDocument.InlineShapes.Count)
    D.com(lambda: D.app.ActiveDocument.InlineShapes(n).__setattr__("LockAspectRatio", True))
    D.com(lambda: D.app.ActiveDocument.InlineShapes(n).__setattr__("Width", 14))
    D.type(" lalu teks lanjutan.", 0.4)
    para = D.com(lambda: D.app.Selection.Paragraphs(1).Range.Start)
    D.ribbon("Gambar", pause=1.5)
    D.drain("enter", "m3-caption")
    al = D.com(lambda: D.app.ActiveDocument.Range(para, para + 1).Paragraphs(1).Alignment)
    D.log(f"M3 alignment of the text paragraph after Gambar caption = {al} (1 = centred)")
    D.snap("m3-after")
    (WORK / "m3-result.txt").write_text(f"alignment={al}", encoding="utf-8")


STAGES = {"boot": st_boot, "setup": st_setup, "front": st_front, "bab1": st_bab1, "bab23": st_bab23,
          "fig": st_fig, "toc": st_toc, "update": st_update, "lists": st_lists, "pages": st_pages, "remap": st_remap, "pdf": st_pdf,
          "toggle": st_toggle, "shortcuts": st_shortcuts, "sweepkeys": st_sweep_keys, "profiles": st_profiles, "extra": st_extra,
          "sweepribbon": st_sweep_ribbon, "remapprobe": st_remapprobe, "m3": st_m3, "codesb1": st_codesb1, "b8b16": st_b8b16}
ORDER = list(STAGES)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--stages", default="all")
    ap.add_argument("--record", action="store_true")
    ap.add_argument("--pace", type=float, default=1.0)
    ap.add_argument("--out", default="pass1")
    ap.add_argument("--codes-on", action="store_true")
    ap.add_argument("--codes-check", action="store_true")
    ap.add_argument("--tag", default="")
    ap.add_argument("--resume", action="store_true")
    ap.add_argument("--only", default="")
    args = ap.parse_args()
    WORK.mkdir(parents=True, exist_ok=True)
    for sub in ("shots", "state", "video"):
        (WORK / sub).mkdir(exist_ok=True)
    make_images()
    D = Drv(WORK, record=args.record, pace=args.pace, tag=args.tag)
    base = [n for n in ORDER if n not in ("sweepkeys", "sweepribbon", "profiles", "extra", "codesb1", "b8b16", "remapprobe", "m3")]
    names = base if args.stages == "all" else [n for n in args.stages.split(",") if n in STAGES]
    status = "ok"
    try:
        for n in names:
            D.log(f"##### stage {n}")
            try:
                STAGES[n](D, args)
                if n not in ("boot", "codesb1") and D.v.app is not None:
                    view_report(D, "after-" + n)
            except AbortRun:
                raise
            except Exception as exc:  # noqa: BLE001
                status = "stage-error"
                D.log(f"STAGE ERROR {n}: {exc!r}\n{traceback.format_exc()}")
                try:
                    D.snap(f"ERROR-{n}", state=False)
                    D.drain("esc", "stage-error")
                except AbortRun:
                    raise
                except Exception:  # noqa: BLE001
                    pass
        D.snap("final")
        D.end_captions()
    except AbortRun as exc:
        status = "ABORTED"
        D.log(f"ABORT: {exc}")
    finally:
        try:
            if D.v.app is not None:
                try:
                    D.drain("esc", "end")
                    D.reset_zoom_ui()
                except Exception:  # noqa: BLE001
                    pass
                D.v.quit()
        finally:
            if D.rec:
                D.rec.stop()
            D.v.kill_ours()
            D.v.finish()
            D.log("post-run diff: " + json.dumps(diff(D.v.before, snapshot()), ensure_ascii=False))
            D.log(f"STATUS {status}")


if __name__ == "__main__":
    main()
