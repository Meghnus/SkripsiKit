"""Cover and approval page of the campus guideline (Kerangka Dokumen, modCover): data profiles/covers/*.json."""
import json
import re
import shutil
import sys
from pathlib import Path

import pytest
from PIL import Image

from conftest import ROOT, run

sys.path.insert(0, str(ROOT / "tools"))
import gen_site_pages  # noqa: E402

COVERS = sorted((ROOT / "profiles" / "covers").glob("*.json"))
DATA = {p.stem: json.loads(p.read_text(encoding="utf-8")) for p in COVERS}
NO_DATA = {"kampus-undip-fisip", "kampus-undip-fpik", "kampus-unila"}      # guideline gives no usable rule or sample
LINE = {"text", "title", "size", "bold", "caps", "align", "height", "gap"}
PAGE = {"size", "bold", "align", "lineSpacing", "logo", "blocks"}
FIELDS = {"fields", "indent", "bold", "gap"}
TABLE = {"table", "widths", "align", "border", "header", "rowHeight", "bold", "gap"}
ALIGN = {"left", "center", "right", "justify"}
PLACEHOLDERS = set("""Judul Skripsi|Judul Tesis|Judul dalam Bahasa Inggris|Judul dalam Bahasa Arab|Anak Judul|Nama Mahasiswa
NIM|NPM|NRP|Student ID|Nomor Registrasi|Program Studi|Kode Program Studi|Jurusan|Departemen|Fakultas|Konsentrasi
Peminatan|Program Kekhususan|Bidang Pendidikan|Bidang Ilmu|Gelar|Semester|Kota|Bulan|Tahun|Tahun Hijriah|Hari|Tanggal
Tanggal Ujian|Tanggal Lulus|Tanggal Hijriah|Pukul|Tempat|NIP|NIK|NIDN|Kode Dosen|Kode Mata Kuliah|Nomor SK|Nomor Surat
Nilai|Hasil Ujian|Lama Revisi|Bentuk Skripsi|Bentuk Tugas Akhir|Logo Universitas|Logo Fakultas|Kop Surat Fakultas
Gambar Ilustrasi Penelitian|Nama Pembimbing|Nama Pembimbing I|Nama Pembimbing II|Nama Pembimbing III
Nama Ko-pembimbing|Nama Penguji I|Nama Penguji II|Nama Penguji III|Nama Penguji IV|Nama Penguji Utama
Nama Penguji Pendamping|Nama Ketua Penguji|Nama Ketua Sidang|Nama Sekretaris|Nama Ketua Panitia Ujian
Nama Sekretaris Panitia Ujian|Nama Kepala Bagian Sidang Ujian|Nama Ketua Program Studi|Nama Koordinator Program Studi
Nama Pengelola Program Studi|Nama Ketua Jurusan|Nama Ketua Departemen|Nama Dekan|Nama Wakil Dekan
Nama Wakil Dekan I""".replace("\n", "|").split("|"))
REMARK = re.compile(r"\||<|>|_{25}|tanda tangan\]|\bttd\b|maks\.|\bspasi\b|\bfont\b|\bpt\b|huruf kapital|tulis salah satu|"
                    r"jika diperlukan|contoh|XX|\*", re.I)


def texts(page):
    for b in page["blocks"]:
        if isinstance(b, list):
            yield from (ln if isinstance(ln, str) else ln["text"] for ln in b)
        else:
            yield from (c for row in b.get("fields") or b["table"] for c in row)


@pytest.mark.parametrize("path", COVERS, ids=lambda p: p.stem)
def test_cover_data(path):
    data = DATA[path.stem]
    assert data["id"] == path.stem and (ROOT / "profiles" / "format" / path.name).exists()
    assert {"id"} < set(data) <= {"id", "cover", "approval"}
    for part in ("cover", "approval"):
        if part not in data:
            continue
        page = data[part]
        assert set(page) <= PAGE and len(page["blocks"]) >= 4
        shown = [t for t in texts(page) if t.startswith("[Logo ")]           # an image never ships: a placeholder
        assert len(shown) == ("logo" in page) and (part == "approval" or shown)
        if shown:
            logo = page["logo"]
            assert 2 <= logo["height"] <= 6.5 and set(logo) <= {"height", "width", "source"}
            assert "width" not in logo or "source" in logo                  # a stated size names its page
            assert re.search(r"(hlm|PDF) \d", logo.get("source", "PDF 1"))
        titles = 0
        for b in page["blocks"]:
            if isinstance(b, list):
                assert b and b[-1] != ""                       # room to sign needs a name below it
                for ln in b:
                    if isinstance(ln, dict):
                        assert set(ln) <= LINE and len(ln) > 1 and ln["text"]
                        assert ln.get("align", "left") in ALIGN and 8 <= ln.get("size", 12) <= 20
                        titles += ln.get("title", False)
            elif "fields" in b:
                assert set(b) <= FIELDS and all(len(r) == 2 and r[0] for r in b["fields"])
            else:
                assert set(b) <= TABLE
                cols = len(b["table"][0])
                assert cols > 1 and all(len(r) == cols for r in b["table"])
                assert sum(b.get("widths", [100])) == 100 and len(b.get("widths", b["table"][0])) == cols
                al = b.get("align", "left")
                assert set([al] if isinstance(al, str) else al) <= ALIGN and (isinstance(al, str) or len(al) == cols)
        assert titles <= (part == "approval")
        for text in texts(page):
            assert not REMARK.search(text), text
            assert text == text.rstrip(" \n") and "  \n" not in text
            assert set(re.findall(r"\[([^\]]*)\]", text)) <= PLACEHOLDERS, text
            assert text.count("[") == text.count("]") and all(
                re.fullmatch(r"[^{}/]*/[^{}]*", v) for v in re.findall(r"\{([^}]*)\}", text)), text
        whole = "\n".join(texts(page))
        assert "[Judul " in whole and "[Nama Mahasiswa]" in whole or part == "approval", part


def test_campuses_without_data_are_known():
    campus = {p.stem for p in (ROOT / "profiles" / "format").glob("kampus-*.json")}
    assert campus - set(DATA) == NO_DATA
    assert {i for i, d in DATA.items() if "cover" not in d} == {"kampus-untan-feb-ep"}
    assert {i for i, d in DATA.items() if "approval" not in d} == {
        "kampus-mercubuana", "kampus-uinsa-fst", "kampus-umm-feb", "kampus-unair-fh", "kampus-unair-fst", "kampus-unm"}


def test_faculties_of_one_key_are_one_university():
    """LogoKey (modLogo): the second part of a campus id stands for the university."""
    names = {}
    for p in (ROOT / "profiles" / "format").glob("kampus-*.json"):
        name = gen_site_pages.split_name(json.loads(p.read_text(encoding="utf-8"))["name"])[0]
        parts = p.stem.split("-")
        key = "-".join(parts[1:3]) if parts[1] == "uin" else parts[1]
        names.setdefault(key, set()).add(gen_site_pages.FULL.get(name, name))
    assert {k: v for k, v in names.items() if len(v) > 1} == {}


# ---------------------------------------------------------------- in Word

OUTLINE = json.loads((ROOT / "profiles" / "outlines" / "skripsi.json").read_text(encoding="utf-8"))
PARTS = sum(it[0] not in ("cover", "body", "biblio", "toc") for it in OUTLINE["items"])
COVER, APPROVAL = "1" + "0" * (PARTS - 1), "01" + "0" * (PARTS - 2)
BOTH = "11" + "0" * (PARTS - 2)


@pytest.fixture
def logo(word, tmp_path):
    """logo(name, size, mode): path of a made-up image. The remembered logos are deleted before and after."""
    folder = Path(word.Run("SK_HomeDir")) / "logo"
    shutil.rmtree(folder, ignore_errors=True)

    def make(name, size=(400, 400), mode="RGB"):
        path = tmp_path / name
        path.parent.mkdir(parents=True, exist_ok=True)
        color = {"RGB": (20, 90, 160), "RGBA": (20, 90, 160, 90), "P": 3}[mode]
        Image.new(mode, size, color).save(path)
        return str(path)

    make.folder = folder
    yield make
    shutil.rmtree(folder, ignore_errors=True)


def setup(word, base):
    word.Run("SK_ApplySetup", json.dumps({"base": base, "presets": {}, "overrides": {}}))


def page_of(doc, pos):
    return doc.Range(pos, pos).Information(3)


def find(doc, text):
    r = doc.Content
    assert r.Find.Execute(text, True), text
    return r


def bottom(doc, pos):
    """Points left between the line at pos and the bottom margin."""
    r = doc.Range(pos, pos)
    ps = r.Sections(1).PageSetup
    return ps.PageHeight - ps.BottomMargin - r.Information(6)


@pytest.mark.parametrize("pid", [p.stem for p in COVERS])
def test_every_campus_fills_one_page_each(word, new_doc, pid, logo):
    doc = new_doc()
    setup(word, pid)
    assert word.Run("SK_InsertOutlineParts", "skripsi", BOTH)
    msg = word.Run("SK_LastMessage")
    own = [n for k, n in (("cover", "Sampul"), ("approval", "Lembar Pengesahan")) if k in DATA[pid]]
    assert " dan ".join(own) + " mengikuti pedoman " in msg and ("bentuk umum" in msg) == (len(own) < 2)
    if "cover" in DATA[pid]:
        cover = doc.Bookmarks("SK_SAMPUL").Range
        last = cover.End - 2                                                # inside the last line or cell
        assert (page_of(doc, cover.Start), page_of(doc, last)) == (1, 1)
        assert doc.Range(last, last).Information(12) or bottom(doc, last) < 110                                 # spread down to the foot of the page
        if "approval" in DATA[pid]:
            assert cover.Text.count("\r\r") == 0
    if "approval" in DATA[pid]:
        start = doc.Bookmarks("SK_SAMPUL").Range.End + 1
        while page_of(doc, start) == 1:
            start = doc.Range(start, start).Paragraphs(1).Range.End
        assert page_of(doc, start) == 2 and page_of(doc, doc.Content.End - 1) == 2
    assert doc.ComputeStatistics(2) == 2
    assert "|" not in doc.Content.Text and "{" not in doc.Content.Text
    shown = sum("logo" in DATA[pid].get(part, {}) for part in ("cover", "approval")) or 1
    assert word.Run("SK_UseLogo", logo("logo.png", (900, 900))) == shown    # with the logo in place too
    assert doc.ComputeStatistics(2) == 2 and doc.InlineShapes.Count == shown
    box = DATA[pid].get("cover", {}).get("logo", {"height": 3.5})
    pic = doc.InlineShapes(1)
    assert pic.Height == pytest.approx(min(box["height"], box.get("width", 8)) * 28.35, abs=1)
    assert pic.Width == pytest.approx(pic.Height, abs=1) and pic.LockAspectRatio


OLD = ["BAB LAMA", "Teks skripsi yang sudah ada.", "Paragraf kedua.", "Paragraf ketiga."]


def old_thesis(word, new_doc, base):
    doc = new_doc(OLD)
    setup(word, base)
    doc.Paragraphs(1).Range.Select()
    word.Selection.Collapse(1)
    run(word, "title.nonchapter")
    return doc


def test_only_the_cover_goes_before_an_existing_thesis(word, new_doc):
    doc = old_thesis(word, new_doc, "kampus-ui")
    before = doc.Content.Text
    looks = [(p.Style.NameLocal, p.Format.SpaceAfter, p.Format.Alignment) for p in doc.Paragraphs]
    doc.Paragraphs(3).Range.Select()                                        # the caret does not matter
    assert word.Run("SK_InsertOutlineParts", "skripsi", COVER)
    assert doc.Content.Text.endswith(before) and doc.Content.Text.startswith("[Logo Universitas]")
    n = doc.Paragraphs.Count
    assert [(p.Style.NameLocal, p.Format.SpaceAfter, p.Format.Alignment)
            for p in (doc.Paragraphs(i) for i in range(n - 3, n + 1))] == looks
    assert page_of(doc, find(doc, "BAB LAMA").Start) == 2
    assert doc.ComputeStatistics(2) == 2
    assert "Sampul mengikuti pedoman" in word.Run("SK_LastMessage")
    doc.Undo(1)
    assert doc.Content.Text == before and doc.Sections.Count == 1
    assert not doc.Bookmarks.Exists("SK_SAMPUL")


def test_only_the_approval_page_goes_to_the_caret(word, new_doc):
    doc = old_thesis(word, new_doc, "kampus-ub-fh")
    before = doc.Content.Text
    doc.Paragraphs(2).Range.Select()
    assert word.Run("SK_InsertOutlineParts", "skripsi", APPROVAL)
    text = doc.Content.Text
    assert text.startswith("\r".join(OLD[:2]) + "\rHALAMAN PENGESAHAN\r") and text.endswith("\r".join(OLD[2:]) + "\r")
    title, rest = find(doc, "HALAMAN PENGESAHAN"), find(doc, "Paragraf kedua.")
    assert title.Paragraphs(1).Style.NameLocal == "SK Judul Non-Bab"
    assert (page_of(doc, title.Start), page_of(doc, rest.Start)) == (2, 3)
    assert doc.Tables.Count == 2 and not doc.Tables(1).Borders.Enable       # Pembimbing I | II
    assert "Lembar Pengesahan mengikuti pedoman" in word.Run("SK_LastMessage")
    doc.Undo(1)
    assert doc.Content.Text == before and doc.Tables.Count == 0


def test_cover_keeps_the_page_numbers_of_the_thesis(word, new_doc):
    doc = new_doc(["PRAKATA", "isi", "PENDAHULUAN", "isi bab"])
    setup(word, "kampus-uny")
    doc.Paragraphs(1).Range.Select()
    run(word, "title.nonchapter")
    doc.Paragraphs(3).Range.Select()
    run(word, "heading.1")
    assert word.Run("SK_PageGen", 1, "", False, False)
    numbered = doc.Sections.Count
    assert word.Run("SK_InsertOutlineParts", "skripsi", COVER)
    assert doc.Sections.Count == numbered + 1
    first = doc.Sections(1)
    assert all(first.Footers(i).Range.Fields.Count + first.Headers(i).Range.Fields.Count == 0 for i in (1, 2, 3))
    front = doc.Sections(2)
    assert front.Footers(1).Range.Fields.Count == 1 and front.Footers(1).PageNumbers.NumberStyle == 2
    assert find(doc, "PRAKATA").Information(1) == 1


def test_general_pages_and_their_notice(word, new_doc):
    """No campus data: the outline's own cover and approval page, and the user is told so."""
    doc = new_doc()
    setup(word, "umum")
    assert word.Run("SK_InsertOutlineParts", "skripsi", BOTH)
    text = doc.Content.Text
    assert text.startswith("[JUDUL SKRIPSI]\r\rSKRIPSI") and "[Isi lembar pengesahan sesuai pedoman kampus.]" in text
    msg = word.Run("SK_LastMessage")
    assert "Sampul dan Lembar Pengesahan memakai bentuk umum" in msg and "mengikuti pedoman" not in msg
    doc = new_doc()
    setup(word, "kampus-unair-fh")                                          # a cover, but no approval page
    assert word.Run("SK_InsertOutlineParts", "skripsi", BOTH)
    msg = word.Run("SK_LastMessage")
    assert "Sampul mengikuti pedoman" in msg and "Lembar Pengesahan memakai bentuk umum" in msg


def test_general_cover_in_an_existing_thesis(word, new_doc):
    doc = old_thesis(word, new_doc, "umum")
    before = doc.Content.Text
    assert word.Run("SK_InsertOutlineParts", "skripsi", COVER)
    assert doc.Content.Text.startswith("[JUDUL SKRIPSI]") and doc.Content.Text.endswith(before)
    assert page_of(doc, find(doc, "BAB LAMA").Start) == 2


def test_proposal_cover_says_proposal(word, new_doc):
    doc = new_doc()
    setup(word, "kampus-uny")
    assert "1|Lembar Pengesahan" in word.Run("SK_OutlineParts", "proposal-skripsi").split("\n")
    assert word.Run("SK_InsertOutline", "proposal-skripsi", True)
    assert "\rPROPOSAL TUGAS AKHIR SKRIPSI\r" in doc.Content.Text


def test_whole_outline_with_numbers_and_toc(word, new_doc):
    """A letterhead above the page title (Trisakti) stays on the title's page when the generator splits it."""
    doc = new_doc()
    setup(word, "kampus-trisakti-feb")
    assert word.Run("SK_InsertOutline", "skripsi", True)
    toc = doc.TablesOfContents(1).Range.Text
    assert "TANDA PENGESAHAN SKRIPSI" in toc and "PENDAHULUAN" in toc
    assert "[JUDUL" not in toc and "UNIVERSITAS TRISAKTI" not in toc
    pages = doc.ComputeStatistics(2)
    assert word.Run("SK_PageGen", 1, "", False, False)
    assert doc.ComputeStatistics(2) == pages
    title = find(doc, "TANDA PENGESAHAN SKRIPSI")
    assert title.Information(3) == 2 and title.Information(1) == 1          # physical page 2, number i
    assert doc.Sections(2).Range.Text.startswith("UNIVERSITAS TRISAKTI")
    cover = doc.Sections(1)
    assert all(cover.Footers(i).Range.Fields.Count + cover.Headers(i).Range.Fields.Count == 0 for i in (1, 2, 3))
    setup(word, "kampus-trisakti-feb")
    run(word, "fields.update")
    assert doc.ComputeStatistics(2) == pages


def test_logo_is_remembered_for_the_whole_university(word, new_doc, logo):
    doc = new_doc()
    setup(word, "kampus-undip-feb")
    assert word.Run("SK_LogoFile") == ""
    source = logo("Foto saya \u00f1 \u6f22\u5b57/logo kampus.jpg", (800, 1000))      # spaces, characters outside ANSI
    assert word.Run("SK_UseLogo", source) == 0                              # nothing to replace yet
    Path(source).unlink()                                                   # the copy is what counts
    assert Path(word.Run("SK_LogoFile")) == logo.folder / "undip.jpg"
    assert word.Run("SK_InsertOutlineParts", "skripsi", COVER)
    pic = doc.InlineShapes(1)
    assert (pic.Height, pic.Width) == pytest.approx((4 * 28.35, 3.2 * 28.35), abs=1)   # box 4 x 3.5 cm
    assert pic.Type == 3 and "[Logo" not in doc.Content.Text                # embedded, not linked
    doc.Undo(1)
    assert doc.InlineShapes.Count == 0 and doc.Content.Text == "\r"
    doc = new_doc()
    setup(word, "kampus-undip-fh")
    assert word.Run("SK_InsertOutlineParts", "skripsi", COVER) and doc.InlineShapes.Count == 1
    setup(word, "kampus-ub-fh")                                             # asks for the faculty's logo
    assert word.Run("SK_LogoKey") == "kampus-ub-fh" and word.Run("SK_LogoFile") == ""
    setup(word, "umum")
    assert word.Run("SK_LogoKey") == "umum"


@pytest.mark.parametrize("name,size,mode,cm", [
    ("lebar.png", (1600, 200), "RGBA", (0.69, 5.5)), ("tinggi.gif", (100, 900), "P", (5.5, 0.61)),
    ("besar.png", (7000, 7000), "RGB", (5.5, 5.5)), ("kecil.bmp", (30, 30), "RGB", (5.5, 5.5))])
def test_logo_shapes_fit_the_box(word, new_doc, logo, name, size, mode, cm):
    doc = new_doc()
    setup(word, "kampus-ugm-fib")                                           # 5,5 cm across
    assert word.Run("SK_UseLogo", logo(name, size, mode)) == 0
    assert word.Run("SK_InsertOutlineParts", "skripsi", BOTH)
    pic = doc.InlineShapes(1)
    assert (pic.Height, pic.Width) == pytest.approx((cm[0] * 28.35, cm[1] * 28.35), abs=1)
    assert doc.ComputeStatistics(2) == 2


def test_logo_replaces_only_an_untouched_placeholder(word, new_doc, logo):
    doc = new_doc()
    setup(word, "kampus-ub-ft")                                             # a logo on both pages
    assert word.Run("SK_InsertOutlineParts", "skripsi", BOTH)
    find(doc, "[Logo Universitas]").Text = "logo saya sendiri"
    doc.Content.InsertAfter("\r[Logo Universitas]")                         # typed by the student
    assert word.Run("SK_UseLogo", logo("a.png")) == 1
    text = doc.Content.Text
    assert "logo saya sendiri" in text and text.count("[Logo Universitas]") == 1
    doc.Undo(1)
    assert doc.InlineShapes.Count == 0 and doc.Content.Text.count("[Logo Universitas]") == 2
    assert word.Run("SK_UseLogo", logo("b.png")) == 1                       # undone: still replaceable
    assert word.Run("SK_UseLogo", logo("c.png")) == 0 and doc.InlineShapes.Count == 1   # a picture is never touched


def test_bad_or_missing_logo_files(word, new_doc, logo, tmp_path):
    doc = new_doc()
    setup(word, "kampus-uny")
    text = tmp_path / "bukan gambar.png"
    text.write_text("ini teks, bukan gambar", encoding="utf-8")
    assert word.Run("SK_UseLogo", str(text)) == -1 and "tidak bisa dibaca" in word.Run("SK_LastMessage")
    assert word.Run("SK_UseLogo", str(tmp_path / "tidak ada.png")) == -1
    assert word.Run("SK_LogoFile") == ""
    broken = tmp_path / "rusak.png"
    broken.write_bytes(Path(logo("utuh.png")).read_bytes()[:20] + b"\0" * 40)
    assert word.Run("SK_UseLogo", str(broken)) == -1
    logo.folder.mkdir(exist_ok=True)
    shutil.copy(broken, logo.folder / "uny.png")                            # the remembered copy got damaged
    assert word.Run("SK_InsertOutlineParts", "skripsi", COVER)              # the cover comes all the same
    assert doc.InlineShapes.Count == 0 and "[Logo Universitas]" in doc.Content.Text
    assert word.Run("SK_UseLogo", logo("baik.png")) == 1
    Path(word.Run("SK_LogoFile")).unlink()                                  # deleted by hand afterwards
    doc = new_doc()
    setup(word, "kampus-uny")
    assert word.Run("SK_InsertOutlineParts", "skripsi", COVER)
    assert "[Logo Universitas]" in doc.Content.Text and "tidak bisa dibaca" not in word.Run("SK_LastMessage")


def test_choosing_a_logo_leaves_a_protected_document_alone(word, new_doc, logo):
    doc = new_doc()
    setup(word, "kampus-uny")
    assert word.Run("SK_InsertOutlineParts", "skripsi", COVER)
    doc.Protect(3)                                                          # read only
    assert word.Run("SK_UseLogo", logo("a.png")) == 0 and word.Run("SK_LogoFile")
    doc.Unprotect()
    assert doc.InlineShapes.Count == 0
    word.Run("SK_ForgetLogo")
    assert word.Run("SK_LogoFile") == ""


def test_title_size_does_not_reach_the_toc(word, new_doc):
    doc = new_doc()
    setup(word, "kampus-unri-feb")                                          # page title 14 pt, others 12
    assert word.Run("SK_InsertOutline", "skripsi", True)
    assert find(doc, "LEMBAR PENGESAHAN SKRIPSI").Font.Size == 14
    toc = doc.TablesOfContents(1).Range
    assert "LEMBAR PENGESAHAN SKRIPSI" in toc.Text and toc.Font.Size == 12


def test_cover_before_a_page_number_mark(word, new_doc):
    """Numbers set with "Nomor dari halaman ini" on page 1: they stay with that page, the cover has none."""
    doc = old_thesis(word, new_doc, "kampus-ui")
    doc.Content.InsertAfter("\r\x0cHalaman dua.")
    word.Run("SK_SetTestAnswer", False)                                     # page 1 is no cover
    try:
        assert word.Run("SK_SetPageNumberFrom", 1, "lowerRoman", "bottomCenter") == 1
    finally:
        word.Run("SK_SetTestAnswer", True)
    assert word.Run("SK_InsertOutlineParts", "skripsi", COVER)
    assert doc.Sections(1).Footers(1).Range.Fields.Count == 0
    assert doc.Sections(2).Footers(1).Range.Fields.Count == 1
    assert find(doc, "BAB LAMA").Information(3) == 2
    assert word.Run("SK_PageMarks") == "2|lowerRoman|bottomCenter"


def test_cover_before_a_table_at_the_document_start(word, new_doc):
    doc = new_doc(["", "Teks."])
    setup(word, "kampus-uny")
    doc.Tables.Add(doc.Range(0, 0), 1, 2).Cell(1, 1).Range.Text = "sel lama"
    assert word.Run("SK_InsertOutlineParts", "skripsi", COVER)
    assert doc.Content.Text.startswith("[JUDUL SKRIPSI]\r")
    assert find(doc, "sel lama").Information(3) == 2 and doc.Tables.Count == 1


def test_eyd_check_stays_quiet_on_the_inserted_pages(word, new_doc, eyd):
    doc = new_doc()
    setup(word, "kampus-ugm-psikologi")
    assert word.Run("SK_InsertOutlineParts", "skripsi", BOTH)
    found = eyd.doc_check()["findings"]
    assert found == [], [(f.get("aturan"), doc.Content.Text[f["mulai"]:f["mulai"] + f["panjang"]]) for f in found]


def test_insertion_time(word, new_doc):
    """A visible Word costs more; the budget here is far below the 3 s goal."""
    doc = new_doc(["Paragraf isi skripsi yang cukup panjang untuk satu baris."] * 1500)
    setup(word, "kampus-uns-fkip")
    import time
    t = time.perf_counter()
    assert word.Run("SK_InsertOutlineParts", "skripsi", BOTH)
    took = time.perf_counter() - t
    print(f"cover + approval page in a {doc.ComputeStatistics(2)}-page document: {took:.2f} s")
    assert took < 3
