"""Task 22: document extraction, skip zones and the offset map (modEydScan).

EydParagraphs(ActiveDocument) is read through SK_EYD_Paras (every item) / SK_EYD_Zones; findings
come from the engine on the extracted text (eyd.check in the item's zone), because the
full-document check is Task 23. Offsets are mapped back with SK_EYD_MapProbe.
"""
import json

import pytest

from eyd_util import (H1, H2, KUTIPAN, NONBAB, OBJ, PUSTAKA, DocBuilder, doc_paras, doc_zones,
                      eyd_setting, item_check, item_with, map_probe, para_at)

WD_FOOTNOTES, WD_ENDNOTES = 2, 3
ID_TEXT = ("Penelitian ini menganalisis hasil belajar siswa kelas lima pada mata pelajaran matematika "
           "di sekolah dasar negeri di kota Bandung selama satu semester penuh.")
EN_TEXT = ("The results of this study show that the students were more motivated after the treatment "
           "and their scores improved in every test.")


def rules(findings):
    return [f["aturan"] for f in findings]


def kd01(eyd, item):
    return [f for f in item_check(eyd, item) if f["aturan"] == "KD-01"]


def offset_of(item, needle):
    return item["text"].index(needle)


def probe(word, item, needle):
    return map_probe(word, item["i"], offset_of(item, needle), len(needle))


# ---------- bibliography zone (owner decision 10.13) ----------

@pytest.mark.parametrize("hstyle", [H1, NONBAB], ids=["heading1", "nonbab"])
@pytest.mark.parametrize("title", ["DAFTAR PUSTAKA", "Daftar Rujukan.", "References", "BIBLIOGRAFI"])
def test_bibliography_zone_by_heading_variants(eyd, new_doc, title, hstyle):
    b = DocBuilder(new_doc())
    b.para("KATA PENGANTAR", hstyle)
    b.para("Penulis berterima kasih kepada semua pihak dimana bantuan sangat berarti.")
    b.para("Tinjauan Referensi", H2)
    b.para("Bagian ini membahas teori dimana konsep utama dijelaskan.")
    b.para(title, hstyle)
    b.para("A. Buku", H2)
    b.para("Ali, A. (2020). Analisa data dimana hasil diolah. Jakarta: Penerbit Ilmu.")
    b.para("LAMPIRAN", NONBAB)
    b.para("Lampiran ini memuat data dimana hasil wawancara dicatat.")
    items = doc_paras(eyd.word)
    get = {i["text"]: i for i in items}
    assert (get["A. Buku"]["zone"], get["A. Buku"]["skipWhy"]) == ("skip", "pustaka")
    entry = item_with(items, "Analisa data")
    assert (entry["zone"], entry["skipWhy"]) == ("skip", "pustaka")
    assert get["LAMPIRAN"]["zone"] == "judul"
    assert get["Tinjauan Referensi"]["zone"] == "judul"            # a level-2 non-variant opens nothing
    assert item_with(items, "membahas teori")["zone"] == "isi"
    assert get["KATA PENGANTAR"]["zone"] == "judul"
    assert kd01(eyd, item_with(items, "berterima kasih"))           # KATA PENGANTAR is checked
    assert kd01(eyd, item_with(items, "Lampiran ini"))              # the zone closed at LAMPIRAN


def test_sk_daftar_pustaka_style_always_skipped(eyd, new_doc):
    b = DocBuilder(new_doc())
    b.para("Teori dimana dibahas di bab ini cukup luas.")
    b.para("Budi, B. (2019). Kajian dimana teori. Bandung: Pustaka.", PUSTAKA)
    z = doc_zones(eyd.word)
    assert [(r["zone"], r["skipWhy"]) for r in z] == [("isi", ""), ("skip", "pustaka")]


# ---------- quotes (P8, F7) ----------

def test_quotes_and_sk_kutipan_skipped(eyd, new_doc):
    b = DocBuilder(new_doc())
    b.para("Informan berkata gak tau dimana tempatnya.", KUTIPAN)
    b.para('Informan berkata "gak tau dimana tempatnya" lalu pergi.')
    items = doc_paras(eyd.word)
    assert (items[0]["zone"], items[0]["skipWhy"]) == ("skip", "kutipan")
    assert items[1]["zone"] == "isi"
    assert items[1]["text"] == "Informan berkata " + OBJ + " lalu pergi."
    assert not kd01(eyd, items[1])


@pytest.mark.parametrize("text", ['hasil "gak tau" tinggi', "hasil “gak tau” tinggi", 'hasil “gak tau" tinggi'],
                         ids=["straight", "curly", "mixed"])
def test_balanced_quotes_skipped_straight_and_curly(eyd, new_doc, text):
    DocBuilder(new_doc()).para(text)
    it = doc_paras(eyd.word)[0]
    assert it["text"] == "hasil " + OBJ + " tinggi"
    assert it["zone"] == "isi"                                      # "hasil" and "tinggi" are checked
    found = rules(item_check(eyd, it))
    assert "SP-04" not in found and "SP-01" not in found
    ph = [p.split(":") for p in it["ph"].split(";") if p]
    assert len(ph) == 1 and ph[0][3] == "P"
    m = map_probe(eyd.word, 1, 6, 1)                                # the placeholder spans the quote
    assert m["ok"] and m["text"] == text[6:15]


def test_unclosed_quote_skips_nothing(eyd, new_doc):
    b = DocBuilder(new_doc())
    b.para('ia berkata "gak tau dimana')
    b.para('lanjut" dimana')
    items = doc_paras(eyd.word)
    assert OBJ not in items[0]["text"] and OBJ not in items[1]["text"]
    assert kd01(eyd, items[0]) and kd01(eyd, items[1])


def test_quote_gaps_function(word):
    assert word.Run("QuoteGaps", 'a "b" c “d” e') == "2:3;8:3;"
    assert word.Run("QuoteGaps", 'a ” b "c') == ""
    assert word.Run("QuoteGaps", "tanpa petik") == ""


# ---------- gaps: absent vs skipped (F7) ----------

def test_absent_and_skipped_text_differ(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s1 = b.para("hasil sangat tinggi")
    s2 = b.para("hasil gak tinggi")
    b.word_range(s2, "gak ").NoProofing = True
    d.TrackRevisions = True
    try:
        b.word_range(s1, "sangat ").Delete()
    finally:
        d.TrackRevisions = False
    items = doc_paras(eyd.word)
    assert items[0]["text"] == "hasil tinggi"                       # absent: no placeholder
    assert items[1]["text"].count(OBJ) == 1                         # skipped: one placeholder
    assert items[1]["text"] == "hasil " + OBJ + " tinggi"


def test_tracked_deletion_is_not_checked(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Hasil dimana penelitian tinggi.")
    d.TrackRevisions = True
    try:
        b.word_range(s, "dimana ").Delete()
        b.rng(b.find(s, "tinggi", end=True)).InsertAfter(" dimana")
    finally:
        d.TrackRevisions = False
    it = doc_paras(eyd.word)[0]
    assert it["text"] == "Hasil penelitian tinggi dimana."
    hits = kd01(eyd, it)
    assert len(hits) == 1                                           # only the tracked insertion
    m = probe(eyd.word, it, "dimana")
    assert m["ok"] and m["text"] == "dimana"


def test_noproofing_run_is_gap(eyd, new_doc):
    b = DocBuilder(new_doc())
    s = b.para("Data gak valid dimana diolah.")
    b.word_range(s, "gak").NoProofing = True
    it = doc_paras(eyd.word)[0]
    assert it["text"] == "Data " + OBJ + " valid dimana diolah."
    assert it["ph"].endswith(":N;")
    assert it["zone"] == "isi" and kd01(eyd, it)


def test_noproofing_words_counted(eyd, new_doc):
    b = DocBuilder(new_doc())
    s = b.para("Responden menjawab gak tau sih ya pada wawancara.")
    b.word_range(s, "gak tau sih ya").NoProofing = True
    it = doc_paras(eyd.word)[0]
    assert it["npWords"] == 4
    assert it["text"].count(OBJ) == 1


def test_whole_noproofing_paragraph_is_data(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    b.para("Komentar warganet gak jelas dimana.")
    b.para(ID_TEXT)
    d.Paragraphs(1).Range.NoProofing = True
    items = doc_paras(eyd.word)
    assert (items[0]["zone"], items[0]["skipWhy"]) == ("skip", "data")
    assert items[0]["npWords"] == 5
    assert items[1]["zone"] == "isi"


# ---------- language (P2) ----------

def test_english_paragraph_tagged_id_skipped(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    b.para(ID_TEXT)
    b.para(EN_TEXT)
    d.Content.LanguageID = 1057
    items = doc_paras(eyd.word)
    assert (items[0]["lang"], items[0]["zone"]) == ("id", "isi")
    assert (items[1]["lang"], items[1]["zone"], items[1]["skipWhy"]) == ("en", "skip", "asing")


def test_short_paragraph_follows_document_majority(eyd, new_doc):
    b = DocBuilder(new_doc())
    b.para(ID_TEXT)
    b.para(ID_TEXT)
    b.para("Uji normalitas data dimana")
    it = item_with(doc_paras(eyd.word), "normalitas")
    assert it["lang"] == "?" and it["zone"] == "isi" and kd01(eyd, it)
    b = DocBuilder(new_doc())
    b.para(EN_TEXT)
    b.para(EN_TEXT)
    b.para("Table of the results")
    it = item_with(doc_paras(eyd.word), "Table of")
    assert it["lang"] == "?" and (it["zone"], it["skipWhy"]) == ("skip", "asing")
    assert json.loads(eyd.word.Run("SK_EYD_ExtractInfo"))["complete"] is True


def test_italic_tokens_do_not_count_toward_english_ratio(eyd, new_doc):
    b = DocBuilder(new_doc())
    b.para(ID_TEXT)
    text = "Penelitian ini memakai framework dataset deep learning dan machine learning transformer dimana"
    s = b.para(text)
    pos = 0
    for t in ["framework", "dataset", "deep", "learning", "machine", "learning", "transformer"]:
        i = text.index(t, pos)
        b.rng(s + i, s + i + len(t)).Italic = True
        pos = i + len(t)
    assert len(text.split()) == 12
    it = item_with(doc_paras(eyd.word), "framework")
    assert it["zone"] != "skip"
    assert it["lang"] in ("?", "id") and it["langWords"] == 5
    assert it["ital"]
    assert kd01(eyd, it)


# ---------- EydParagraphAt (F12) ----------

def _biblio_doc(new_doc):
    b = DocBuilder(new_doc())
    b.para("DAFTAR PUSTAKA", H1)
    b.para("A. Buku", H2)
    b.para("Ali, A. (2020). Analisa data dimana. Jakarta: Ilmu.")
    b.para("Budi, B. (2019). Kajian teori dimana. Bandung: Pustaka.")
    b.para("Citra, C. (2018). Metode riset dimana. Surabaya: Kampus.")
    b.para("LAMPIRAN", NONBAB)
    b.para("Lampiran ini memuat data dimana diolah.")


def test_paragraph_at_finds_bibliography_zone_statelessly(eyd, new_doc):
    _biblio_doc(new_doc)
    eyd.word.Run("SK_EYD_SetWalkTimeCap", False)                    # the paragraph cap only: no flake under load
    try:
        it = para_at(eyd.word, 5)                                   # the third entry, no EydParagraphs first
        assert (it["zone"], it["skipWhy"]) == ("skip", "pustaka")
        assert it["story"] == "m" and "Metode riset" in it["text"]
        assert para_at(eyd.word, 2)["skipWhy"] == "pustaka"         # "A. Buku" (level 2) inside the zone
        assert para_at(eyd.word, 1)["zone"] == "judul"
        assert para_at(eyd.word, 6)["zone"] == "judul"
        it = para_at(eyd.word, 7)
        assert (it["zone"], it["skipWhy"]) == ("isi", "") and kd01(eyd, it)
    finally:
        eyd.word.Run("SK_EYD_SetWalkTimeCap", True)


def test_bibliography_opener_by_direct_outline_level(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    b.para("Bab ini ditutup dimana simpulan ditulis.")
    b.para("DAFTAR PUSTAKA")
    b.para("Ali, A. (2020). Analisa data dimana. Jakarta: Ilmu.")
    b.para("Budi, B. (2019). Kajian teori dimana. Bandung: Pustaka.")
    d.Paragraphs(2).OutlineLevel = 1                                # Normal style, level 1 set directly (I1)
    items = doc_paras(eyd.word)
    assert (items[1]["zone"], items[1]["headingLevel"]) == ("judul", 1)
    for it in items[2:]:
        assert (it["zone"], it["skipWhy"]) == ("skip", "pustaka"), it["text"]
    assert items[0]["zone"] == "isi"
    eyd.word.Run("SK_EYD_SetWalkTimeCap", False)
    try:
        for i in (3, 4):
            it = para_at(eyd.word, i)
            assert (it["zone"], it["skipWhy"]) == ("skip", "pustaka"), i
        assert para_at(eyd.word, 2)["zone"] == "judul"
        assert para_at(eyd.word, 1)["zone"] == "isi"
    finally:
        eyd.word.Run("SK_EYD_SetWalkTimeCap", True)


def test_paragraph_at_error_gives_peta(eyd, new_doc):
    DocBuilder(new_doc()).para("Paragraf ini dimana diperiksa.")
    eyd.word.Run("SK_EYD_SetAtFault", True)
    try:
        it = para_at(eyd.word, 1)
    finally:
        eyd.word.Run("SK_EYD_SetAtFault", False)
    assert (it["zone"], it["skipWhy"], it["text"], it["story"]) == ("skip", "peta", "", "m")
    assert para_at(eyd.word, 1)["zone"] == "isi"


def test_failed_run_reports_incomplete(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Isi badan dimana teks utama.")
    b.note(d.Footnotes, b.find(s, "badan", end=True), "Catatan kaki dimana sumber.")
    eyd.word.Run("SK_EYD_SetRunFault", True)
    try:
        items = doc_paras(eyd.word)
        info = json.loads(eyd.word.Run("SK_EYD_ExtractInfo"))
    finally:
        eyd.word.Run("SK_EYD_SetRunFault", False)
    assert info["complete"] is False
    assert [i["story"] for i in items] == ["m"]                     # what was read before the failure
    doc_paras(eyd.word)
    assert json.loads(eyd.word.Run("SK_EYD_ExtractInfo"))["complete"] is True


def test_hidden_text_heading_matches_in_both_paths(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("DAFTAR RAHASIA PUSTAKA", H1)
    b.word_range(s, "RAHASIA ").Font.Hidden = True
    b.para("A. Buku", H2)
    b.para("Ali, A. (2020). Analisa data dimana. Jakarta: Ilmu.")
    items = doc_paras(eyd.word)
    assert items[0]["text"] == "DAFTAR PUSTAKA" and items[0]["zone"] == "judul"
    assert [(i["zone"], i["skipWhy"]) for i in items[1:]] == [("skip", "pustaka")] * 2
    eyd.word.Run("SK_EYD_SetWalkTimeCap", False)
    try:
        for i in (2, 3):
            it = para_at(eyd.word, i)
            assert (it["zone"], it["skipWhy"]) == ("skip", "pustaka"), i
    finally:
        eyd.word.Run("SK_EYD_SetWalkTimeCap", True)


def test_paragraph_at_note_story_key(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Paragraf dengan dua catatan di sini.")
    b.note(d.Footnotes, b.find(s, "sini", end=True), "Catatan kedua dimana sumber.")
    b.note(d.Footnotes, b.find(s, "Paragraf", end=True), "Catatan pertama.")
    b.note(d.Endnotes, b.find(s, "dua", end=True), "Catatan akhir dimana data.")
    it = json.loads(eyd.word.Run("SK_EYD_NoteParagraphAt", "f", 2))
    assert (it["story"], it["zone"]) == ("f2", "catatan") and "Catatan kedua" in it["text"]
    assert kd01(eyd, it)
    assert json.loads(eyd.word.Run("SK_EYD_NoteParagraphAt", "f", 1))["story"] == "f1"
    assert json.loads(eyd.word.Run("SK_EYD_NoteParagraphAt", "e", 1))["story"] == "e1"
    full = item_with(doc_paras(eyd.word), "Catatan kedua")
    one = json.loads(eyd.word.Run("SK_EYD_NoteParagraphAt", "f", 2))
    for k in ("story", "start", "end", "text", "segs", "ph", "zone", "skipWhy"):
        assert one[k] == full[k], k


def test_paragraph_at_follows_doc_language(eyd, new_doc):
    DocBuilder(new_doc()).para("Table of the results")
    it = para_at(eyd.word, 1, "en")
    assert it["lang"] == "?" and (it["zone"], it["skipWhy"]) == ("skip", "asing")
    it = para_at(eyd.word, 1, "id")
    assert it["lang"] == "?" and (it["zone"], it["skipWhy"]) == ("isi", "")


def test_paragraph_at_unknown_zone_is_skipped(eyd, new_doc):
    b = DocBuilder(new_doc())
    b.para("Paragraf pertama berisi teks biasa.")
    b.para("Paragraf kedua berisi teks biasa.")
    b.para("Paragraf ketiga dimana teks diperiksa.")
    eyd.word.Run("SK_EYD_SetWalkCap", 1)
    try:
        it = para_at(eyd.word, 3)
        assert (it["zone"], it["skipWhy"]) == ("skip", "peta")
    finally:
        eyd.word.Run("SK_EYD_SetWalkCap", 0)
    it = para_at(eyd.word, 3)
    assert (it["zone"], it["skipWhy"]) == ("isi", "")


def test_paragraph_at_matches_full_extraction(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Menurut penelitian terdahulu  dimana hasilnya baik dan gak tau.")
    b.citation(b.find(s, "  ") + 1)
    b.word_range(s, "gak").NoProofing = True
    b.word_range(s, "hasilnya").Italic = True
    b.note(d.Footnotes, b.find(s, "baik", end=True), "Catatan dimana sumber data.")
    full = doc_paras(eyd.word)
    one = para_at(eyd.word, 1)
    for k in ("story", "start", "end", "text", "segs", "ph", "ital", "npWords", "zone", "skipWhy", "lang"):
        assert one[k] == full[0][k], k


def test_paragraph_at_in_multi_paragraph_field_result(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Sebelum  sesudah")
    f = d.Fields.Add(b.rng(s + 8), -1, 'QUOTE "x"', False)
    f.Result.Text = "baris satu dimana\rbaris dua dimana\rbaris tiga dimana"
    it = para_at(eyd.word, 2)
    assert it["text"] == OBJ
    full = doc_paras(eyd.word)
    assert full[1]["text"] == OBJ
    assert full[0]["text"] == "Sebelum " + OBJ and full[2]["text"] == OBJ + " sesudah"
    for i in (1, 2, 3):                                             # M4: first, middle and last paragraph
        one = para_at(eyd.word, i)
        for k in ("start", "end", "text", "segs", "ph", "zone", "skipWhy"):
            assert one[k] == full[i - 1][k], (i, k)


# ---------- stories (R1) ----------

def test_story_coverage_v1(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Isi badan dimana teks utama.")
    b.para("Tabel berikut memuat data.")
    d.Content.InsertParagraphAfter()
    t = d.Tables.Add(d.Paragraphs(d.Paragraphs.Count).Range, 1, 2)
    t.Cell(1, 1).Range.Text = "Sel dimana pertama"
    t.Cell(1, 2).Range.Text = "biasa"
    b.note(d.Footnotes, b.find(s, "badan", end=True), "Catatan kaki dimana sumber.")
    b.note(d.Endnotes, b.find(s, "utama", end=True), "Catatan akhir dimana sumber.")
    d.Sections(1).Headers(1).Range.Text = "KATAHEADER dimana kepala."
    d.Sections(1).Footers(1).Range.Text = "KATAFOOTER dimana kaki."
    d.Shapes.AddTextbox(1, 72, 500, 220, 40).TextFrame.TextRange.Text = "KATATEKSBOKS dimana kotak."
    items = doc_paras(eyd.word)
    for needle, story, zone in [("Isi badan", "m", "isi"), ("Sel dimana", "m", "tabel"),
                                ("Catatan kaki", "f1", "catatan"), ("Catatan akhir", "e1", "catatan")]:
        it = item_with(items, needle)
        assert (it["story"], it["zone"]) == (story, zone), needle
        assert kd01(eyd, it), needle
        m = probe(eyd.word, it, "dimana")
        assert m["ok"] and m["text"] == "dimana" and m["story"] == story, needle
    for word in ("KATAHEADER", "KATAFOOTER", "KATATEKSBOKS"):
        assert not any(word in i["text"] for i in items)
    assert len(doc_zones(eyd.word)) == len(items)
    stories = [i["story"] for i in items]
    assert stories.index("f1") > max(k for k, v in enumerate(stories) if v == "m")
    assert stories.index("e1") > stories.index("f1")


def test_table_cell_and_footnote_paragraphs_listed_with_zone(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Paragraf dengan catatan.")
    d.Content.InsertParagraphAfter()
    t = d.Tables.Add(d.Paragraphs(d.Paragraphs.Count).Range, 2, 2)
    for i, txt in enumerate(["sel satu", "sel dua", "sel tiga", ""], 1):
        t.Range.Cells(i).Range.Text = txt
    n = b.note(d.Footnotes, b.find(s, "catatan", end=True), "Baris satu catatan.")
    n.Range.InsertParagraphAfter()
    d.Footnotes(1).Range.InsertAfter("Baris dua catatan.")
    b.note(d.Footnotes, b.find(s, "Paragraf", end=True), "Catatan kedua.")
    items = doc_paras(eyd.word)
    cells = [i for i in items if i["text"].startswith("sel ")]
    assert [c["zone"] for c in cells] == ["tabel"] * 3
    notes = [(i["story"], i["zone"]) for i in items if i["story"] != "m"]
    assert notes == [("f1", "catatan"), ("f2", "catatan"), ("f2", "catatan")]
    assert item_with(items, "Catatan kedua")["text"].startswith(OBJ)    # the note reference mark, 1:1
    assert item_with(items, "Baris satu")["story"] == "f2"


# ---------- offset map (R1, Review Focus 2) ----------

def test_offset_map_across_runs_hyperlinks_smart_tags(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    b.smart(["Penelitian di kota ", ("City", "Bandung"), " dimana data diambil."])
    s = b.para("Kegiatan olah raga dimana siswa aktif.")
    b.rng(b.find(s, "olah"), b.find(s, "olah") + 2).Bold = True
    s = b.para("Silakan lihat situs dimana data lengkap.")
    d.Hyperlinks.Add(Anchor=b.word_range(s, "situs"), Address="http://contoh.ac.id/")
    assert "<w:smartTag " in d.Content.WordOpenXML
    items = doc_paras(eyd.word)
    smart = item_with(items, "Bandung")
    for needle in ("Bandung", "dimana"):
        m = probe(eyd.word, smart, needle)
        assert m["ok"] and m["text"] == needle
    runs = item_with(items, "olah raga")
    assert probe(eyd.word, runs, "olah raga")["text"] == "olah raga"
    link = item_with(items, "Silakan")
    assert link["text"] == "Silakan lihat " + OBJ + " dimana data lengkap."
    m = probe(eyd.word, link, "dimana")
    assert m["ok"] and m["text"] == "dimana"
    for it in (smart, runs, link):
        for f in kd01(eyd, it):
            m = map_probe(eyd.word, it["i"], f["mulai"], f["panjang"])
            assert m["text"] == f["teks"]


@pytest.mark.parametrize("codes", [False, True], ids=["results", "codes"])
def test_finding_after_citation_field_maps_exactly(eyd, new_doc, codes):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Menurut penelitian terdahulu  dimana hasilnya baik.")
    b.citation(b.find(s, "  ") + 1)
    view = d.ActiveWindow.View
    view.ShowFieldCodes = codes
    try:
        it = doc_paras(eyd.word)[0]
        assert it["text"] == "Menurut penelitian terdahulu " + OBJ + " dimana hasilnya baik."
        hits = kd01(eyd, it)
        assert len(hits) == 1
        m = map_probe(eyd.word, 1, hits[0]["mulai"], hits[0]["panjang"])
        assert m["ok"] and m["text"] == "dimana"
        assert d.Range(m["start"], m["end"]).Fields.Count == 0
    finally:
        view.ShowFieldCodes = False


def test_hidden_text_is_absent(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Hasil RAHASIA dimana penelitian.")
    b.word_range(s, "RAHASIA ").Font.Hidden = True
    s2 = b.para("SELURUHNYA tersembunyi dimana.")
    b.rng(s2, b.find(s2, "dimana.", end=True)).Font.Hidden = True
    items = doc_paras(eyd.word)
    assert items[0]["text"] == "Hasil dimana penelitian."
    assert probe(eyd.word, items[0], "dimana")["text"] == "dimana"
    assert (items[1]["text"], items[1]["zone"], items[1]["skipWhy"]) == ("", "skip", "tersembunyi")


# ---------- settings and fallbacks ----------

def test_skip_italic_setting(eyd, new_doc):
    b = DocBuilder(new_doc())
    b.para(ID_TEXT)
    s = b.para("Dia bilang nggak mau datang.")
    b.word_range(s, "nggak").Italic = True
    it = item_with(doc_paras(eyd.word), "Dia bilang")
    assert "nggak" in it["text"]
    assert any(f["teks"] == "nggak" for f in item_check(eyd, it))
    with eyd_setting(eyd, "skipItalic", "true"):
        it = item_with(doc_paras(eyd.word), "Dia bilang")
        assert it["text"] == "Dia bilang " + OBJ + " mau datang."
        assert not any(f["teks"] == "nggak" for f in item_check(eyd, it))


def test_unmappable_paragraph_counted_not_checked(eyd, new_doc):
    b = DocBuilder(new_doc())
    b.para("Kalimat PETAUJI dimana rusak.")
    b.para("Kalimat lain dimana baik.")
    eyd.word.Run("SK_EYD_SetMapFault", "PETAUJI")
    try:
        items = doc_paras(eyd.word)
    finally:
        eyd.word.Run("SK_EYD_SetMapFault", "")
    assert (items[0]["zone"], items[0]["skipWhy"], items[0]["text"], items[0]["segs"]) == ("skip", "peta", "", "")
    assert items[1]["zone"] == "isi"
    assert [r["skipWhy"] for r in doc_zones(eyd.word)] == ["", ""]


def test_caption_rule_needs_seq_first(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s1 = b.para("Lihat  dan  berikut")
    s2 = b.para("Gambar  .  Alur penelitian")
    s3 = b.para("Alur penelitian dimana data diolah.")
    d.Paragraphs(3).Style = d.Styles(-35)                           # built-in Caption style (wdStyleCaption)
    d.Fields.Add(b.rng(b.find(s2, "  .") + 1 + 3), -1, "SEQ Gambar \\* ARABIC", False)
    d.Fields.Add(b.rng(b.find(s2, "  .") + 1), -1, "STYLEREF 1 \\s", False)
    d.Fields.Add(b.rng(b.find(s1, "  berikut") + 1), -1, "SEQ Tabel \\* ARABIC", False)
    d.Fields.Add(b.rng(b.find(s1, "  dan") + 1), -1, "REF bm \\h", False)
    items = doc_paras(eyd.word)
    assert items[0]["zone"] == "isi"                                # REF first: not a caption (M7)
    assert items[1]["zone"] == "keterangan", (items[1]["text"], items[1]["ph"])   # STYLEREF, then SEQ
    assert items[2]["zone"] == "keterangan" and kd01(eyd, items[2]) # the Caption style alone


def test_heading_case_from_profile(eyd, new_doc):
    d = new_doc()
    d.Variables.Add("SkripsiKit.Profile", '{"base":"kampus-ipb"}')
    b = DocBuilder(d)
    b.para("Kerangka Berpikir", -4)                                 # Heading 3; kampus-ipb: headings.3.case = title
    b.para("Latar Belakang", H2)
    items = doc_paras(eyd.word)
    assert (items[0]["zone"], items[0]["headingLevel"], items[0]["headingCase"]) == ("judul", 3, "title")
    assert eyd.word.Run("SK_ProfileValue", "umum", "headings.3.case") == "sentence"   # so level 3 came from ipb
    assert items[1]["headingCase"] == eyd.word.Run("SK_ProfileValue", "kampus-ipb", "headings.2.case")


def test_whole_noproofing_paragraph_with_field_is_data(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    s = b.para("Komentar warganet  gak jelas.")
    b.citation(b.find(s, "  ") + 1)
    b.para(ID_TEXT)
    d.Paragraphs(1).Range.NoProofing = True
    items = doc_paras(eyd.word)
    assert (items[0]["zone"], items[0]["skipWhy"]) == ("skip", "data")


def test_language_scan_curly_apostrophe_and_soft_hyphen(eyd, new_doc):
    b = DocBuilder(new_doc())
    b.para("Mereka berkata don't stop pada pe\u00adnelitian dan pengum\x1fpulan data siswa kelas lima.")
    b.para("Mereka berkata don\u2019t stop pada penelitian dan pengumpulan data siswa kelas lima.")
    items = doc_paras(eyd.word)
    assert items[0]["langWords"] == items[1]["langWords"] == 12


def test_code_arabic_caption_list_zones(eyd, new_doc):
    d = new_doc()
    b = DocBuilder(d)
    b.para(ID_TEXT)
    s = b.para("print(x) dimana kode")
    d.Paragraphs(2).Range.Font.Name = "Consolas"
    b.para("بسم الله الرحمن الرحيم dan seterusnya")
    s = b.para("Tabel  Hasil uji dimana data")
    d.Fields.Add(b.rng(s + 6), -1, "SEQ Tabel \\* ARABIC", False)
    b.para("Butir pertama dimana daftar")
    d.Paragraphs(5).Range.ListFormat.ApplyBulletDefault()
    z = [(r["zone"], r["skipWhy"]) for r in doc_zones(eyd.word)]
    assert z == [("isi", ""), ("skip", "kode"), ("skip", "arab"), ("keterangan", ""), ("poin", "")]


def test_heading_level_and_case(eyd, new_doc):
    b = DocBuilder(new_doc())
    b.para("BAB I PENDAHULUAN", H1)
    b.para("Latar Belakang", H2)
    b.para(ID_TEXT)
    items = doc_paras(eyd.word)
    assert [(i["zone"], i["headingLevel"]) for i in items] == [("judul", 1), ("judul", 2), ("isi", 0)]
    assert all("headingCase" in i for i in items)


def test_is_biblio_heading(word):
    for t in ("DAFTAR PUSTAKA", "  Daftar   Rujukan.: ", "References\r", "BIBLIOGRAFI;"):
        assert word.Run("IsBiblioHeading", t), t
    for t in ("Tinjauan Referensi", "Daftar Isi", ""):
        assert not word.Run("IsBiblioHeading", t), t
