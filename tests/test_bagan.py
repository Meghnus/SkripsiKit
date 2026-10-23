"""Bagan & Jadwal (owner: "buatkan ketiganya"): schedule table, flow chart, organisation chart.
Code: src/vba/modBagan.bas, form src/forms/frmGantt.*."""
import json

from conftest import cm, cursor_in_para, run

GREY = 12632256            # wdColorGray25
NO_FILL = -16777216        # wdColorAutomatic


def cell_text(tbl, r, c):
    return tbl.Cell(r, c).Range.Text.rstrip("\r\x07")


def para_of(doc, rng_start):
    return doc.Range(rng_start, rng_start).Paragraphs(1)


def caption_style(doc):
    return doc.Styles(-35).NameLocal          # wdStyleCaption


# ---- Tabel Jadwal ---------------------------------------------------------------------------------

def test_gantt_table_with_caption_above(word, new_doc):
    doc = new_doc()
    assert word.Run("SK_InsertGantt", 4, "month", 6)
    assert doc.Tables.Count == 1
    tbl = doc.Tables(1)
    assert [cell_text(tbl, 1, c) for c in (1, 2, 3)] == ["No", "Kegiatan", "Bulan ke-"]
    assert [cell_text(tbl, 2, c) for c in range(3, 9)] == ["1", "2", "3", "4", "5", "6"]
    assert [cell_text(tbl, r, 1) for r in range(3, 7)] == ["1", "2", "3", "4"]
    assert [cell_text(tbl, r, 2) for r in range(3, 7)] == [f"[Kegiatan {i}]" for i in range(1, 5)]
    assert tbl.Cell(4, 2).Range.Paragraphs(1).Style.NameLocal == "SK Isi Tabel"
    assert tbl.Range.WordOpenXML.count("<w:tblHeader/>") == 2   # header rows repeat on the next page
    cap = para_of(doc, tbl.Range.Start - 1)
    assert cap.Style.NameLocal == caption_style(doc)
    assert cap.Range.Text.startswith("Tabel 1")            # no BAB yet: sequential number
    assert cap.KeepWithNext
    sec = doc.Sections(1).PageSetup
    width = sum(tbl.Cell(3, c).Width for c in range(1, 9))
    assert width <= sec.PageWidth - sec.LeftMargin - sec.RightMargin + 1
    assert abs(tbl.Cell(3, 1).Width - cm(1)) < 1


def test_gantt_in_weeks_after_a_chapter(word, new_doc):
    doc = new_doc(["Pendahuluan", "Teks isi."])
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    cursor_in_para(doc, doc.Paragraphs.Count)
    assert word.Run("SK_InsertGantt", 2, "week", 16)
    tbl = doc.Tables(1)
    assert cell_text(tbl, 1, 3) == "Minggu ke-"
    assert cell_text(tbl, 2, 18) == "16"
    assert para_of(doc, tbl.Range.Start - 1).Range.Text.startswith("Tabel 1.1")
    assert doc.Paragraphs(2).Range.Text.startswith("Teks isi.")          # the text stays above


def test_gantt_single_undo(word, new_doc):
    doc = new_doc()
    word.Run("SK_EnsureStylesActive")
    assert word.Run("SK_InsertGantt", 3, "month", 4)
    doc.Undo(1)
    assert doc.Tables.Count == 0 and doc.Content.Text.strip("\r") == ""


def test_gantt_input_checks(word):
    err = lambda r, p: word.Run("SK_GanttInputError", r, p)  # noqa: E731
    assert err("5", "6") == "" and err(" 50 ", "24") == ""
    for bad in ("0", "51", "-1", "2.5", "abc", ""):
        assert "kegiatan" in err(bad, "6"), bad
    for bad in ("0", "25", "1e3", ""):
        assert "bulan" in err("5", bad), bad


def test_gantt_not_inside_a_table(word, new_doc):
    doc = new_doc()
    assert word.Run("SK_InsertGantt", 2, "month", 3)
    doc.Tables(1).Cell(3, 2).Range.Select()
    word.Run("SK_ClearLastMessage")
    assert not word.Run("SK_InsertGantt", 2, "month", 3)
    assert "dalam tabel" in word.Run("SK_LastMessage") and doc.Tables.Count == 1


def test_shade_toggles_the_selected_cells(word, new_doc):
    doc = new_doc()
    assert word.Run("SK_InsertGantt", 3, "month", 6)
    tbl = doc.Tables(1)
    doc.Range(tbl.Cell(3, 4).Range.Start, tbl.Cell(3, 6).Range.End).Select()
    run(word, "chart.shade")
    assert [tbl.Cell(3, c).Shading.BackgroundPatternColor for c in (3, 4, 5, 6, 7)] == \
        [NO_FILL, GREY, GREY, GREY, NO_FILL]
    doc.Range(tbl.Cell(3, 4).Range.Start, tbl.Cell(3, 6).Range.End).Select()
    run(word, "chart.shade")
    assert {tbl.Cell(3, c).Shading.BackgroundPatternColor for c in (4, 5, 6)} == {NO_FILL}


def test_shade_outside_a_table_explains(word, new_doc):
    new_doc(["x"])
    assert "Pilih dulu sel jadwal" in run(word, "chart.shade")


def test_gantt_menu_in_quiet_mode_and_form_defaults(word, new_doc):
    new_doc()
    assert "Tabel Jadwal Kegiatan" in run(word, "chart.gantt")
    unit, uid, rows, periods, btn_top, height = word.Run("SK_FormProbe", "gantt").split("|")
    assert (unit, uid, rows, periods) == ("Bulan", "month", "5", "6")
    assert float(btn_top.replace(",", ".")) + 24 < float(height.replace(",", "."))


# ---- Bagan (SmartArt) ---------------------------------------------------------------------------

def test_flow_chart_inline_with_caption_below(word, new_doc):
    doc = new_doc(["Teks sebelum bagan."])
    cursor_in_para(doc, 1)
    run(word, "chart.flow")
    assert doc.InlineShapes.Count == 1 and doc.InlineShapes(1).HasSmartArt
    pic = doc.InlineShapes(1).Range.Paragraphs(1)
    assert pic.Style.NameLocal == "SK Gambar"
    assert doc.Paragraphs(1).Range.Text.startswith("Teks sebelum bagan.")
    cap = pic.Next()
    assert cap.Style.NameLocal == caption_style(doc) and cap.Range.Text.startswith("Bagan 1")
    assert word.Run("SK_ChartNodes", 1) == ("1:[Identifikasi masalah]|1:[Kajian pustaka]|1:[Pengumpulan data]|"
                                            "1:[Analisis data]|1:[Kesimpulan dan saran]")
    assert word.Selection.Start == cap.Range.End - 1           # the caret waits for the caption title


def test_org_chart_nodes(word, new_doc):
    doc = new_doc()
    run(word, "chart.org")
    assert doc.InlineShapes.Count == 1 and doc.InlineShapes(1).HasSmartArt
    nodes = word.Run("SK_ChartNodes", 1).split("|")
    assert nodes[0] == "1:Ketua"
    assert nodes[1:] == ["2a:Sekretaris", "2a:Bendahara", "2:Koordinator Acara", "2:Koordinator Konsumsi",
                         "2:Koordinator Perlengkapan", "2:Koordinator Humas"]
    assert doc.InlineShapes(1).Range.Paragraphs(1).Next().Range.Text.startswith("Bagan 1")


def test_two_charts_are_numbered_per_chapter(word, new_doc):
    doc = new_doc(["Pendahuluan", ""])
    cursor_in_para(doc, 1)
    run(word, "heading.1")
    cursor_in_para(doc, 2)
    run(word, "chart.flow")
    word.Selection.EndKey(6)                                  # wdStory
    word.Selection.TypeParagraph()
    run(word, "chart.org")
    caps = [p.Range.Text for p in doc.Paragraphs if p.Style.NameLocal == caption_style(doc)]
    assert [c[:9] for c in caps] == ["Bagan 1.1", "Bagan 1.2"]


def test_chart_single_undo(word, new_doc):
    doc = new_doc()
    word.Run("SK_EnsureStylesActive")
    run(word, "chart.flow")
    assert doc.InlineShapes.Count == 1
    doc.Undo(1)
    assert doc.InlineShapes.Count == 0 and doc.Content.Text.strip("\r") == ""


def test_chart_not_inside_a_table(word, new_doc):
    doc = new_doc()
    assert word.Run("SK_InsertGantt", 2, "month", 3)
    doc.Tables(1).Cell(3, 2).Range.Select()
    assert "dalam tabel" in run(word, "chart.org")
    assert doc.InlineShapes.Count == 0


def test_english_thesis_label(word, new_doc):
    doc = new_doc()
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {"numbering": "chapter"}, "overrides": {}}))
    run(word, "chart.flow")
    cap = doc.InlineShapes(1).Range.Paragraphs(1).Next()
    assert cap.Range.Text.startswith("Chart 1")
