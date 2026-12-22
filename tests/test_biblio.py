"""biblio.format ("Rapikan Daftar Pustaka"): only the paragraph format of the bibliography entries changes.
Every test that builds a list compares the document XML without its paragraph properties before and after:
text, order, character format, fields and content controls must be byte-identical."""
import json
import re
import time

import pytest

from conftest import ROOT, cm, run

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
PKG = ('<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/_rels/.rels" '
       'pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships '
       'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
       'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
       'Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part><pkg:part pkg:name="/word/document.xml" '
       'pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">'
       f'<pkg:xmlData><w:document {W}><w:body>%s</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>')
E1 = "Contoh, A. (2020). Metode penelitian yang cukup panjang supaya barisnya lebih dari satu. Jakarta: Alfa."
E2 = "Misal, B. (2019). Teori umum. Bandung: Beta."
E3 = "Umpama, C. (2021). Statistika dasar. Bogor: Gama."
MSG = json.loads((ROOT / "profiles" / "lang" / "id.json").read_text(encoding="utf-8"))
NONCHAPTER = "SK Judul Non-Bab"
UMUM = json.loads((ROOT / "profiles" / "format" / "umum.json").read_text(encoding="utf-8"))["name"]


def msg(key, *args):
    s = MSG["msg.biblio." + key]
    for i, a in enumerate(args):
        s = s.replace("{%d}" % i, str(a))
    return s


def lines(m):
    return re.split(r"[\r\n]+", m)


def title_style(doc, name=NONCHAPTER):
    try:
        return doc.Styles(name)
    except Exception:
        st = doc.Styles.Add(name, 1)
        st.ParagraphFormat.OutlineLevel = 1
        return st


def make(new_doc, texts, heads=("Daftar Pustaka",)):
    doc = new_doc(texts)
    for i, t in enumerate(texts, 1):
        if t in heads:
            doc.Paragraphs(i).Style = title_style(doc)
    return doc


def body_xml(doc, drop_ppr=True):
    x = doc.Content.WordOpenXML
    x = x[x.index("<w:body>"):x.index("</w:body>")]
    x = re.sub(r' w:rsid\w*="[^"]*"', "", x)
    if drop_ppr:
        x = re.sub(r"<w:pPr>.*?</w:pPr>|<w:pPr/>", "", x, flags=re.S)
    return x


def fields(doc):
    return [(f.Type, f.Code.Text, f.Result.Text, f.Locked) for f in doc.Fields]


def look(p):
    f = p.ParagraphFormat if hasattr(p, "BaseStyle") else p.Format        # a style / a paragraph
    return tuple(round(v, 1) for v in (f.LeftIndent, f.FirstLineIndent, f.SpaceBefore, f.SpaceAfter, f.LineSpacing)) + (f.Alignment,)


def tidy(p, hang=1.27, after=12, spacing=12.0):
    left, first, before, aft, line, al = look(p)
    return (abs(left - cm(hang)) < 0.2 and abs(first + cm(hang)) < 0.2 and before == 0 and aft == after
            and abs(line - spacing) < 0.1 and al == 0)


def para(doc, needle):
    for p in doc.Paragraphs:
        if needle in p.Range.Text:
            return p
    raise AssertionError(needle)


def act(word, doc):
    """Runs the action and checks the safety contract."""
    before, f = body_xml(doc), fields(doc)
    text = doc.Content.Text
    m = run(word, "biblio.format")
    assert doc.Content.Text == text
    assert fields(doc) == f
    assert body_xml(doc) == before
    return m


def run_xml(text, italic=False):
    return f'<w:r>{"<w:rPr><w:i/></w:rPr>" if italic else ""}<w:t xml:space="preserve">{text}</w:t></w:r>'


def p_xml(inner, style=None):
    ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    return f"<w:p>{ppr}{inner}</w:p>"


def fld(kind):
    return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'


def field_paras(code, entries):
    out = []
    for i, e in enumerate(entries):
        a = fld("begin") + f'<w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r>' + fld("separate") if i == 0 else ""
        z = fld("end") if i == len(entries) - 1 else ""
        out.append(p_xml(a + run_xml(e[:12]) + run_xml(e[12:], italic=True) + z))
    return "".join(out)


def sdt(inner, tag="MENDELEY_BIBLIOGRAPHY", lock=None):
    lk = f'<w:lock w:val="{lock}"/>' if lock else ""
    return f'<w:sdt><w:sdtPr>{lk}<w:tag w:val="{tag}"/><w:id w:val="7340911"/></w:sdtPr><w:sdtContent>{inner}</w:sdtContent></w:sdt>'


def xml_doc(new_doc, inner, tail="Lampiran penutup"):
    """Isi, the heading, the given body XML, then a closing title."""
    doc = new_doc()
    doc.Content.InsertXML(PKG % (p_xml(run_xml("Isi bab.")) + p_xml(run_xml("Daftar Pustaka")) + inner
                                 + p_xml(run_xml(tail)) + p_xml(run_xml("Isi lampiran."))))
    for t in ("Daftar Pustaka", tail):
        para(doc, t).Style = title_style(doc)
    return doc


# ---------- typed lists ----------

def test_typed_list_gets_the_profile_values_and_nothing_else_changes(word, new_doc):
    doc = make(new_doc, ["Isi bab.", "Daftar Pustaka", E2, "", E1, E3])
    para(doc, "Umpama").Alignment = 3
    para(doc, "Misal").SpaceBefore = 10
    r = para(doc, "Contoh").Range
    ital = doc.Range(r.Start + 18, r.Start + 35)
    ital.Font.Italic = True
    others = [look(doc.Paragraphs(i)) for i in (1, 2, 4)]
    styles = [p.Style.NameLocal for p in doc.Paragraphs]
    m = act(word, doc)
    assert all(tidy(doc.Paragraphs(i)) for i in (3, 5, 6)), [look(p) for p in doc.Paragraphs]
    assert [look(doc.Paragraphs(i)) for i in (1, 2, 4)] == others          # body, heading, empty paragraph
    assert [p.Style.NameLocal for p in doc.Paragraphs] == styles
    assert ital.Font.Italic == -1 and doc.Range(r.Start, r.Start + 18).Font.Italic == 0
    assert [p.Range.Text[:5] for p in doc.Paragraphs][2:] == ["Misal", "\r", "Conto", "Umpam"]    # not sorted
    assert lines(m) == [msg("done", 3), msg("values", UMUM, "1,27", "1", "12")]


def test_old_document_is_not_styled(word, new_doc):
    doc = make(new_doc, ["Isi.", "Daftar Pustaka", E1])
    normal = (doc.Styles(-1).Font.Name, doc.Styles(-1).Font.Size, look(doc.Paragraphs(1)))
    act(word, doc)
    assert (doc.Styles(-1).Font.Name, doc.Styles(-1).Font.Size, look(doc.Paragraphs(1))) == normal
    assert word.Run("SK_StyleStamp") == ""


@pytest.mark.parametrize("base", ["kampus-untan-feb"])
def test_profile_with_its_own_values(word, new_doc, base):
    doc = make(new_doc, ["Isi.", "Daftar Pustaka", E1, E2])
    word.Run("SK_SetDocSpec", json.dumps({"base": base, "presets": {}, "overrides": {}}))
    m = act(word, doc)
    assert tidy(doc.Paragraphs(3), 1.75, 6) and tidy(doc.Paragraphs(4), 1.75, 6), look(doc.Paragraphs(3))
    assert "1,75 cm" in m and "6 pt" in m


def test_line_spacing_multiple(word, new_doc):
    doc = make(new_doc, ["Isi.", "Daftar Pustaka", E1])
    word.Run("SK_SetDocSpec", json.dumps({"base": "umum", "presets": {},
                                          "overrides": {"bibliography": {"lineSpacing": 1.15}}}))
    act(word, doc)
    assert tidy(doc.Paragraphs(3), spacing=13.8), look(doc.Paragraphs(3))
    act(word, doc)
    assert tidy(doc.Paragraphs(3), spacing=13.8)


def test_undo_is_one_step(word, new_doc):
    doc = make(new_doc, ["Isi.", "Daftar Pustaka", E1, E2])
    bib = doc.Styles(-266)
    para(doc, "Misal").Style = bib
    before, st = body_xml(doc, False), look(bib)
    act(word, doc)
    assert body_xml(doc, False) != before and look(bib) != st
    doc.Undo(1)
    assert body_xml(doc, False) == before and look(bib) == st


# ---------- headings and zones ----------

def test_zone_ends_at_lampiran_and_skips_table_and_subheading(word, new_doc):
    doc = make(new_doc, ["Isi.", "Daftar Pustaka", "Buku", E1, "Jurnal", E2, "sel", "Lampiran", "Isi lampiran."],
               heads=("Daftar Pustaka", "Lampiran"))
    para(doc, "Buku").Style = doc.Styles(-3)                                    # Heading 2
    j = para(doc, "Jurnal")
    j.Range.Font.Bold = True                                                    # a typed sub-heading
    r = para(doc, "sel").Range
    r.ConvertToTable("|", 1, 1)
    keep = [look(para(doc, t)) for t in ("Buku", "Jurnal", "sel", "Isi lampiran")]
    m = act(word, doc)
    assert tidy(para(doc, "Contoh")) and tidy(para(doc, "Misal"))
    assert [look(para(doc, t)) for t in ("Buku", "Jurnal", "sel", "Isi lampiran")] == keep
    assert m.startswith(msg("done", 2))


@pytest.mark.parametrize("title", ["LAMPIRAN", "Lampiran 1. Kuesioner Penelitian", "RIWAYAT HIDUP"])
def test_unformatted_title_after_the_list_ends_the_zone(word, new_doc, title):
    doc = make(new_doc, ["Isi.", "Daftar Pustaka", E1, title, "Isi sesudahnya, bukan entri."])
    keep = [look(doc.Paragraphs(i)) for i in (4, 5)]
    act(word, doc)
    assert tidy(doc.Paragraphs(3))
    assert [look(doc.Paragraphs(i)) for i in (4, 5)] == keep


def test_typed_title_on_a_new_page_ends_the_zone(word, new_doc):
    doc = make(new_doc, ["Isi.", "Daftar Pustaka", E1, "KUESIONER PENELITIAN", "Isi sesudahnya."])
    doc.Paragraphs(4).Alignment = 1
    doc.Paragraphs(4).PageBreakBefore = True
    keep = look(doc.Paragraphs(5))
    act(word, doc)
    assert tidy(doc.Paragraphs(3)) and look(doc.Paragraphs(5)) == keep


@pytest.mark.parametrize("how", ["bold", "centred", "outline"])
def test_heading_typed_by_hand(word, new_doc, how):
    doc = new_doc(["Isi bab yang menyebut daftar pustaka dan referensi.", "DAFTAR PUSTAKA", E1])
    p = doc.Paragraphs(2)
    if how == "bold":
        p.Range.Font.Bold = True
    elif how == "centred":
        p.Alignment = 1
    else:
        p.OutlineLevel = 1
    act(word, doc)
    assert tidy(doc.Paragraphs(3))


def test_heading_in_a_toc_is_not_mistaken(word, new_doc):
    doc = make(new_doc, ["Daftar Isi", "x", "Pendahuluan", "Isi bab pertama.", "Daftar Pustaka", E1],
               heads=("Daftar Isi", "Pendahuluan", "Daftar Pustaka"))
    r = doc.Paragraphs(2).Range
    r.MoveEnd(1, -1)
    # \n: no page numbers, so the TOC line reads exactly like the heading
    doc.Fields.Add(r, -1, 'TOC \\n \\o "1-1" \\u', False)
    toc = [p for p in doc.TablesOfContents(1).Range.Paragraphs]
    assert any(p.Range.Text.strip() == "Daftar Pustaka" for p in toc)
    for p in toc:
        p.Range.Font.Bold = True                                                # looks like a typed title
    keep = [look(p) for p in toc] + [look(para(doc, "Isi bab pertama"))]
    m = act(word, doc)
    assert [look(p) for p in toc] + [look(para(doc, "Isi bab pertama"))] == keep
    assert tidy(para(doc, "Contoh")) and m.startswith(msg("done", 1))


def test_toc_typed_by_hand_is_not_mistaken(word, new_doc):
    doc = new_doc(["DAFTAR ISI", "BAB I PENDAHULUAN\t1", "BAB V PENUTUP........60", "DAFTAR PUSTAKA", "LAMPIRAN", "Isi bab."])
    doc.Paragraphs(4).Range.Font.Bold = True
    before = body_xml(doc, False)
    assert lines(act(word, doc)) == lines(msg("none"))
    assert body_xml(doc, False) == before


def test_several_bibliographies(word, new_doc):
    doc = make(new_doc, ["Bab satu", "Isi.", "Referensi", E1, "Bab dua", "Isi dua.", "Daftar Pustaka", E2, E3],
               heads=("Bab satu", "Bab dua", "Referensi", "Daftar Pustaka"))
    m = act(word, doc)
    assert all(tidy(doc.Paragraphs(i)) for i in (4, 8, 9)) and not tidy(doc.Paragraphs(6))
    assert m.startswith(msg("done", 3))


def test_no_bibliography_and_empty_bibliography(word, new_doc):
    doc = new_doc(["Isi yang menyebut daftar pustaka saja.", E1])
    before = body_xml(doc, False)
    assert lines(act(word, doc)) == lines(msg("none"))
    assert body_xml(doc, False) == before
    doc = make(new_doc, ["Isi.", "Daftar Pustaka", ""])
    assert lines(act(word, doc)) == lines(msg("empty"))


# ---------- reference managers ----------

@pytest.mark.parametrize("code", [
    'ADDIN ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY',
    "ADDIN Mendeley Bibliography CSL_BIBLIOGRAPHY", "ADDIN EN.REFLIST"])
def test_managed_field_is_untouched(word, new_doc, code):
    doc = xml_doc(new_doc, field_paras(code, [E1, E2, E3]))
    assert doc.Fields.Count == 1 and code in doc.Fields(1).Code.Text
    m = act(word, doc)
    assert all(tidy(para(doc, t)) for t in ("Contoh", "Misal", "Umpama"))
    assert not tidy(para(doc, "Isi lampiran"))
    assert msg("managed") in lines(m) and m.startswith(msg("done", 3))


def test_builtin_bibliography_style_gets_the_format(word, new_doc):
    doc = xml_doc(new_doc, field_paras("ADDIN ZOTERO_BIBL {} CSL_BIBLIOGRAPHY", [E1, E2]))
    bib = doc.Styles(-266)
    for t in ("Contoh", "Misal"):
        para(doc, t).Style = bib
    act(word, doc)
    f = bib.ParagraphFormat
    assert abs(f.LeftIndent - cm(1.27)) < 0.2 and abs(f.FirstLineIndent + cm(1.27)) < 0.2 and f.SpaceAfter == 12
    assert tidy(para(doc, "Contoh")) and para(doc, "Contoh").Style.NameLocal == bib.NameLocal
    new = para(doc, "Misal")
    new.Reset()                                                                 # only the style is left
    assert tidy(new)


def test_content_control_is_formatted_and_kept(word, new_doc):
    doc = xml_doc(new_doc, sdt("".join(p_xml(run_xml(e)) for e in (E1, E2))))
    assert doc.ContentControls.Count == 1
    m = act(word, doc)
    assert tidy(para(doc, "Contoh")) and tidy(para(doc, "Misal"))
    assert msg("managed") in m


@pytest.mark.parametrize("lock", ["contentLocked", "sdtContentLocked"])
def test_locked_content_control_stays_locked(word, new_doc, lock):
    doc = xml_doc(new_doc, sdt("".join(p_xml(run_xml(e)) for e in (E1, E2)), lock=lock) + p_xml(run_xml(E3)))
    cc = doc.ContentControls(1)
    locks = cc.LockContents, cc.LockContentControl
    assert cc.LockContents
    keep = [look(para(doc, t)) for t in ("Contoh", "Misal")]
    m = act(word, doc)
    cc = doc.ContentControls(1)
    assert (cc.LockContents, cc.LockContentControl) == locks
    assert [look(para(doc, t)) for t in ("Contoh", "Misal")] == keep
    assert tidy(para(doc, "Umpama"))
    assert m.startswith(msg("done", 1)) and msg("locked", 2) in m


# ---------- numbered lists ----------

def test_typed_numbers_with_a_tab(word, new_doc):
    doc = make(new_doc, ["Isi.", "Daftar Pustaka"] + [f"[{i}]\t{E1}" for i in range(1, 13)])
    m = act(word, doc)
    assert all(tidy(doc.Paragraphs(i)) for i in range(3, 15))
    r = doc.Paragraphs(14).Range
    first = doc.Range(r.Start + 5, r.Start + 5).Information(5)                  # the text after "[12]<tab>"
    left = doc.Range(r.Start, r.Start).Information(5)
    assert abs(first - left - cm(1.27)) < 1, (first, left)
    assert m.startswith(msg("done", 12)) and "bernomor" not in m


@pytest.mark.parametrize("why", ["tabstop", "space"])
def test_typed_numbers_that_cannot_be_aligned_keep_their_layout(word, new_doc, why):
    sep = "\t" if why == "tabstop" else " "
    doc = make(new_doc, ["Isi.", "Daftar Pustaka", f"[1]{sep}{E1}", f"[2]{sep}{E2}"])
    for i in (3, 4):
        p = doc.Paragraphs(i)
        p.LeftIndent, p.FirstLineIndent = 18, -18
        if why == "tabstop":
            p.TabStops.Add(18)
    m = act(word, doc)
    for i in (3, 4):
        assert look(doc.Paragraphs(i)) == (18, -18, 0, 12, 12, 0)
        assert sum(t.CustomTab for t in doc.Paragraphs(i).TabStops) == (1 if why == "tabstop" else 0)
    assert lines(m) == [msg("done", 2), msg("valuesNoIndent", UMUM, "1", "12"), msg("numbered", 2)]


def test_automatic_numbers_are_kept(word, new_doc):
    doc = make(new_doc, ["Isi.", "Daftar Pustaka", E1, E2, E3])
    r = doc.Range(doc.Paragraphs(3).Range.Start, doc.Paragraphs(5).Range.End)
    lt = doc.ListTemplates.Add(False)
    lv = lt.ListLevels(1)
    lv.NumberFormat, lv.NumberStyle, lv.TrailingCharacter = "[%1]", 0, 0
    lv.NumberPosition, lv.TextPosition = 0, 28
    r.ListFormat.ApplyListTemplate(lt)
    m = act(word, doc)
    assert [doc.Paragraphs(i).Range.ListFormat.ListString for i in (3, 4, 5)] == ["[1]", "[2]", "[3]"]
    p = doc.Paragraphs(3)
    assert p.Format.SpaceAfter == 12 and p.Format.FirstLineIndent < 0 and p.Format.LeftIndent > 0
    assert m.startswith(msg("done", 3))


def test_style_that_hides_the_gap_is_reported(word, new_doc):
    """List Paragraph (Word's own numbering button) has "Don't add space between paragraphs of the same style"."""
    doc = make(new_doc, ["Isi.", "Daftar Pustaka", E1, E2])
    for i in (3, 4):
        doc.Paragraphs(i).Style = doc.Styles(-180)
    assert doc.Styles(-180).NoSpaceBetweenParagraphsOfSameStyle
    assert msg("noGap") in lines(act(word, doc))
    assert tidy(doc.Paragraphs(3))


def test_long_document_stays_quick(word, new_doc):
    """Only the hits of the search words and the zone are visited, not every paragraph of the document."""
    doc = make(new_doc, ["Isi bab yang cukup panjang."] * 3000 + ["Daftar Pustaka"] + [E1, E2] * 75)
    t0 = time.perf_counter()
    m = run(word, "biblio.format")
    took = time.perf_counter() - t0
    assert m.startswith(msg("done", 150))
    assert took < 20, took
