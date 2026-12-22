"""format.check ("Cek Format"): what still deviates from the guideline, without false alarms, and without a trace
in the document. Hand-made documents are written as plain WordprocessingML (no SkripsiKit style, direct format
only), so every deviation is seeded in exactly one place."""
import json
import re
import shutil
import sys
import zipfile
from xml.sax.saxutils import escape

import pytest

from conftest import ROOT, WD_DO_NOT_SAVE, cm, cursor_in_para, run, write_png

sys.path.insert(0, str(ROOT / "tools"))
import perf_doc  # noqa: E402

LANG = json.loads((ROOT / "profiles" / "lang" / "id.json").read_text(encoding="utf-8"))
NS = perf_doc.NS
LONG = ("Penelitian ini membahas kebiasaan membaca siswa sekolah dasar dan pengaruhnya terhadap hasil belajar "
        "bahasa Indonesia di kelas tinggi selama satu semester penuh. Data dikumpulkan lewat angket dan tes. ")
ENTRY = ("Contoh, A. B. (2020). Metode penelitian pendidikan yang cukup panjang supaya barisnya pasti lebih dari "
         "satu baris. Jakarta: Penerbit Alfa.")
SPEC = {"base": "umum", "presets": {}, "overrides": {}}


def check(word):
    msg = run(word, "format.check")
    res = json.loads(word.Run("SK_CekJson"))
    res["message"] = msg
    res["by"] = {r["id"]: r for r in res["rows"]}
    return res


def texts(res):
    return [r["text"] for r in res["rows"]]


# ---------- documents made with SkripsiKit ----------

def para_index(doc, needle, nth=1):
    for i, p in enumerate(doc.Paragraphs, 1):
        if needle in p.Range.Text:
            nth -= 1
            if nth == 0:
                return i
    raise AssertionError(needle)


def outline_doc(word, new_doc, base, practice=False, fill=True):
    doc = new_doc()
    spec = dict(SPEC, base=base)
    if practice:
        spec["repoPractice"] = True
    word.Run("SK_ApplySetup", json.dumps(spec))
    assert word.Run("SK_InsertOutline", "skripsi", True)
    if fill:
        rng = doc.Content
        while rng.Find.Execute("[...]"):
            rng.Text = LONG.strip()
            rng.Collapse(0)
            rng.End = doc.Content.End
        rng = doc.Content
        assert rng.Find.Execute("[Tulis daftar pustaka di sini, urut abjad.]")
        rng.Text = ENTRY
        rng.InsertParagraphAfter()
        doc.Range(rng.End - 1, rng.End - 1).InsertAfter(ENTRY.replace("Contoh", "Misal"))
    return doc


@pytest.mark.parametrize("base", ["umum", "kampus-undip-feb", "kampus-uny", "kampus-unimed-fip"])
def test_setup_and_outline_give_no_finding(word, new_doc, base):
    outline_doc(word, new_doc, base, fill=False)
    res = check(word)
    assert texts(res) == [] and res["chosen"] is True
    assert res["message"].startswith("Tidak ditemukan perbedaan pada bagian yang diperiksa.")
    assert "sesuai pedoman" not in res["message"].lower()
    assert LANG["cek.notChecked"] in res["message"] and LANG["cek.note.noPages"] in res["notes"]


@pytest.mark.parametrize("base", ["umum", "kampus-undip-feb", "kampus-uny", "kampus-unimed-fip"])
def test_a_filled_document_with_captions_notes_and_page_numbers_gives_no_finding(word, new_doc, base, tmp_path):
    doc = outline_doc(word, new_doc, base, practice=(base == "kampus-unimed-fip"))
    body = para_index(doc, LONG[:30])
    doc.Footnotes.Add(doc.Range(doc.Paragraphs(body).Range.End - 2, doc.Paragraphs(body).Range.End - 2), Text="Catatan kaki contoh.")
    r = doc.Paragraphs(para_index(doc, LONG[:30], 5)).Range
    r.InsertParagraphAfter()
    t = doc.Paragraphs(para_index(doc, LONG[:30], 5) + 1).Range
    tbl = doc.Tables.Add(t, 2, 2)
    tbl.Cell(1, 1).Range.Text = "Sel"
    tbl.Cell(1, 1).Range.Select()
    run(word, "caption.table")
    word.Selection.TypeText("Data responden")
    i = para_index(doc, LONG[:30], 3)
    doc.Paragraphs(i).Range.InsertParagraphAfter()
    doc.InlineShapes.AddPicture(str(write_png(tmp_path)), False, True, doc.Paragraphs(i + 1).Range)
    cursor_in_para(doc, i + 1)
    run(word, "caption.figure")
    word.Selection.TypeText("Alur penelitian")
    titles = word.Run("SK_TitleListText").split("\n")
    front = next(int(t.split("|")[0]) for t in titles if "KATA PENGANTAR" in t)
    assert word.Run("SK_PageGen", front, "", True, False) is True
    nums = word.Run("SK_SectionNumbers")
    assert "lowerRoman" in nums and "?" not in nums
    res = check(word)
    assert texts(res) == [], res["message"]
    assert res["body"] >= 10
    assert LANG["cek.note.noPages"] not in res["notes"]


def test_repository_practice_and_own_setup_values_are_the_measure(word, new_doc):
    """repoPractice moves the body number to the top right; an override of the user is compared, not the guide's."""
    doc = outline_doc(word, new_doc, "kampus-unimed-fip")
    spec = {"base": "kampus-unimed-fip", "presets": {}, "overrides": {"body": {"size": 11}, "page": {"margin": {"left": 3}}}}
    word.Run("SK_ApplySetup", json.dumps(spec))
    assert texts(check(word)) == []
    word.Run("SK_SetDocSpec", json.dumps(dict(SPEC, base="kampus-unimed-fip")))      # the setup changes, the text stays
    res = check(word)
    assert "Margin kiri 3 cm, seharusnya 4 cm (1 bagian)" in texts(res)
    assert res["by"]["bodySize"]["text"].startswith("Ukuran huruf isi 11 pt, seharusnya 12 pt (")
    assert doc.Variables("SkripsiKit.Profile").Value == json.dumps(dict(SPEC, base="kampus-unimed-fip"),
                                                                  separators=(",", ":"))


def test_an_undone_setup_is_not_the_measure_and_is_not_written_back(word, new_doc):
    doc = outline_doc(word, new_doc, "umum")
    assert word.Run("SK_ApplySetupSafe", json.dumps(dict(SPEC, overrides={"page": {"margin": {"top": 2}}}))) is True
    stored = doc.Variables("SkripsiKit.Profile").Value
    doc.Undo()
    assert abs(doc.Sections(1).PageSetup.TopMargin - cm(4)) < 1
    assert not [t for t in texts(check(word)) if t.startswith("Margin")]
    assert doc.Variables("SkripsiKit.Profile").Value == stored


# ---------- hand-made documents ----------

def run_xml(t, bold=False, italic=False, size=None, font=None, caps=False):
    rpr = (f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/>' if font else "") + ("<w:b/>" if bold else "") \
        + ("<w:i/>" if italic else "") + ("<w:caps/>" if caps else "") + (f'<w:sz w:val="{int(size * 2)}"/>' if size else "")
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{escape(t)}</w:t></w:r>'


def fld(code, shown):
    c = '<w:r><w:fldChar w:fldCharType="%s"/></w:r>'
    return (c % "begin" + f'<w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r>' + c % "separate"
            + run_xml(shown) + c % "end")


def twips(v):
    return round(v * 567)


def P(t="", jc="both", first=1.27, left=0.0, right=0.0, line=360, rule="auto", after=0, before=0, inner=None, style=None,
      ppr="", sect="", **r):
    ind = f'<w:ind w:left="{twips(left)}" w:right="{twips(right)}" ' + \
        (f'w:hanging="{twips(-first)}"/>' if first < 0 else f'w:firstLine="{twips(first)}"/>')
    st = f'<w:pStyle w:val="{style}"/>' if style else ""
    return (f'<w:p><w:pPr>{st}{ppr}<w:spacing w:before="{before * 20}" w:after="{after * 20}" w:line="{line}" w:lineRule="{rule}"/>'
            f'{ind}<w:jc w:val="{jc}"/>{sect}</w:pPr>{inner if inner is not None else run_xml(t, **r) if t else ""}</w:p>')


def H(t, level=1, **kw):
    """A numbered title by Word's own Heading styles, formatted by hand."""
    kw = {"jc": "center" if level == 1 else "left", "first": 0, "bold": True, **kw}
    return P(t, style=kw.pop("style", f"Heading{level}"), **kw)


def typed(t, level=1, **kw):
    return H(t, level, style=None, **kw)


def cap(label, no, t, inner=None, **kw):
    kw = {"jc": "center", "first": 0, "line": 240, **kw}
    return P(inner=run_xml(label + " ") + (fld(f"SEQ {label} \\* ARABIC", no) if inner is None else inner) + run_xml(" " + t), **kw)


def table(*cells):
    # tblLook stated: without it Word fills in one of two values at random when it saves (10 of 240, checked or not)
    cells = cells or ("Sel satu", "Sel dua")
    tc = "".join(f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{P(c, jc="left", first=0, line=240, size=10)}</w:tc>' for c in cells)
    return (f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>{"<w:gridCol w:w=%s3000%s/>" % (chr(34), chr(34)) * len(cells)}'
            f'</w:tblGrid><w:tr>{tc}</w:tr></w:tbl>')


def picture(n=1):
    b = perf_doc.Builder()
    b.fig = n - 1
    b.figure()
    return b.body[0]


def entry(t=ENTRY, **kw):
    return P(t, **{"jc": "left", "left": 1.27, "first": -1.27, "line": 240, "after": 12, **kw})


def sect(top=4, bottom=3, left=4, right=3, w=11906, h=16838, land=False, refs="", fmt="", title=False, gutter=0):
    o = ' w:orient="landscape"' if land else ""
    return (f'<w:sectPr>{refs}<w:type w:val="nextPage"/><w:pgSz w:w="{w}" w:h="{h}"{o}/><w:pgMar w:top="{twips(top)}" w:right="{twips(right)}" '
            f'w:bottom="{twips(bottom)}" w:left="{twips(left)}" w:header="850" w:footer="850" w:gutter="{twips(gutter)}"/>'
            + (f'<w:pgNumType w:fmt="{fmt}"/>' if fmt else "") + ("<w:titlePg/>" if title else "") + "</w:sectPr>")


def brk(**kw):
    return P("", first=0, sect=sect(**kw))


NUM = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering %s><w:abstractNum w:abstractNumId="0">'
       '<w:nsid w:val="10000001"/><w:multiLevelType w:val="multilevel"/><w:tmpl w:val="20000001"/>'
       '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperRoman"/><w:pStyle w:val="Heading1"/><w:suff w:val="space"/><w:lvlText w:val="BAB %%1"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl>'
       '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading2"/><w:isLgl/><w:lvlText w:val="%%1.%%2"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr></w:lvl>'
       '<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading3"/><w:isLgl/><w:lvlText w:val="%%1.%%2.%%3"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr></w:lvl>'
       '</w:abstractNum><w:abstractNum w:abstractNumId="1"><w:nsid w:val="10000002"/><w:multiLevelType w:val="singleLevel"/><w:tmpl w:val="20000002"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
       '<w:lvlText w:val="%%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>'
       '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>') % NS
STYLES = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {NS}><w:docDefaults><w:rPrDefault><w:rPr>'
          '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/><w:lang w:val="id-ID"/>'
          '</w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
          + "".join(f'<w:style w:type="paragraph" w:styleId="Heading{n}"><w:name w:val="heading {n}"/><w:basedOn w:val="Normal"/><w:pPr>'
                    f'<w:numPr><w:ilvl w:val="{n - 1}"/><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="{n - 1}"/></w:pPr></w:style>' for n in (1, 2, 3))
          + '<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/></w:style></w:styles>')
W2 = NS.split('"')[1]


def hf_part(kind, inner, ppr=""):
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:{kind} {NS}><w:p><w:pPr>{ppr}</w:pPr>{inner}</w:p></w:{kind}>'


def write_docx(path, body, parts=None, notes=()):
    """parts: name -> XML of header / footer parts; their relationship id is the name without '.xml'."""
    parts = parts or {}
    office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    main = "application/vnd.openxmlformats-officedocument.wordprocessingml."
    over = [("document.xml", main + "document.main+xml"), ("styles.xml", main + "styles+xml"), ("numbering.xml", main + "numbering+xml"),
            ("footnotes.xml", main + "footnotes+xml")] + [(n, main + re.match("[a-z]+", n).group(0) + "+xml") for n in parts]
    rel = [("rSt", "styles", "styles.xml"), ("rNu", "numbering", "numbering.xml"), ("rFn", "footnotes", "footnotes.xml"),
           ("rIdImg", "image", "media/g.png")] + [(n[:-4], re.match("[a-z]+", n).group(0), n) for n in parts]
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", head + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
                   + "".join(f'<Override PartName="/word/{n}" ContentType="{t}"/>' for n, t in over) + "</Types>")
        z.writestr("_rels/.rels", head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   f'<Relationship Id="rId1" Type="{office}/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr("word/_rels/document.xml.rels", head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + "".join(f'<Relationship Id="{i}" Type="{office}/{t}" Target="{n}"/>' for i, t, n in rel) + "</Relationships>")
        z.writestr("word/document.xml", f'{head}<w:document {NS}><w:body>{body}</w:body></w:document>')
        z.writestr("word/styles.xml", STYLES)
        z.writestr("word/numbering.xml", NUM)
        z.writestr("word/footnotes.xml", perf_doc.footnotes_xml(notes).replace('<w:pStyle w:val="FootnoteText"/>', "")
                   .replace('<w:r><w:t xml:space="preserve"> ', '<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve"> '))
        z.writestr("word/media/g.png", perf_doc.png())
        for n, x in parts.items():
            z.writestr("word/" + n, x)


def note(i):
    return f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="{i}"/></w:r>'


RIGHT, CENTER = '<w:jc w:val="right"/>', '<w:jc w:val="center"/>'
PAGE = fld("PAGE", "1")
TOC = P(jc="left", first=0, line=240, inner=fld('TOC \\o "1-3" \\h', "BAB I PENDAHULUAN\t1"))


def refs(**kw):
    return "".join(f'<w:{n.split("_")[0]}Reference w:type="{n.split("_")[1]}" r:id="{rid}"/>' for n, rid in kw.items())


# page numbers: front bottom centre in Roman; chapters top right, their first page bottom centre
PARTS = {"footer1.xml": hf_part("ftr", PAGE, CENTER), "header1.xml": hf_part("hdr", PAGE, RIGHT),
         "header2.xml": hf_part("hdr", run_xml(" ")), "footer2.xml": hf_part("ftr", run_xml(" "))}
FRONT = {"refs": refs(header_default="header2", footer_default="footer1"), "fmt": "lowerRoman"}
CHAP = {"refs": refs(header_default="header1", footer_default="footer2", footer_first="footer1", header_first="header2"), "title": True}


def b(tag, **kw):
    """A body paragraph recognisable by its first words."""
    return P(f"{tag} {LONG}", **kw)


def hand(**over):
    """A correct thesis (profile umum) formatted by hand, as named blocks in order; over replaces single blocks."""
    d = {
        "cover": P("JUDUL SKRIPSI YANG AGAK PANJANG", jc="center", first=0, bold=True, size=14) + P("Nama Mahasiswa", jc="center", first=0),
        "coverEnd": brk(),
        "preface": P("KATA PENGANTAR", jc="center", first=0, bold=True) + P("Prakata " + LONG, line=240, first=0),
        "tocHead": P("DAFTAR ISI", jc="center", first=0, bold=True, ppr="<w:pageBreakBefore/>"), "toc": TOC,
        "frontEnd": brk(**FRONT),
        "h1": H("PENDAHULUAN"), "h2": H("Latar Belakang", 2), "p1": b("Alfa"), "p2": b("Beta"), "h3": H("Masalah umum", 3), "p3": b("Gama"),
        "capT": cap("Tabel", "1", "Data responden"), "tbl": table(), "p4": b("Delta"),
        "pic": picture(), "capF": cap("Gambar", "1", "Alur penelitian"), "p5": b("Epsilon"),
        "note1": P(inner=run_xml("Zeta " + LONG.strip()) + note(1)), "chapEnd": brk(**CHAP),
        "h1b": H("TINJAUAN PUSTAKA"), "h2b": H("Teori Dasar", 2), "p6": b("Eta"), "note2": P(inner=run_xml("Teta " + LONG.strip()) + note(2)),
        "p7": b("Iota"), "chapEnd2": brk(**CHAP), "h1c": H("PENUTUP"), "p8": b("Kapa"), "chapEnd3": brk(**CHAP),
        "bibHead": P("DAFTAR PUSTAKA", jc="center", first=0, bold=True), "bib1": entry(), "bib2": entry(ENTRY.replace("Contoh", "Misal")),
        "bib3": entry(ENTRY.replace("Contoh", "Umpama")), "end": sect(**CHAP),
    }
    assert set(over) <= set(d), set(over) - set(d)
    d.update(over)
    return "".join(d.values())


@pytest.fixture
def opened(word, tmp_path):
    docs = []

    def make(body, parts=PARTS, notes=("Catatan satu.", "Catatan dua."), spec=SPEC, name="uji.docx"):
        path = tmp_path / name
        write_docx(path, body, parts, notes)
        doc = word.Documents.Open(str(path), False, False, False)
        docs.append(doc)
        doc.Activate()
        if spec:
            word.Run("SK_SetDocSpec", json.dumps(spec))
        return doc

    yield make
    for d in docs:
        try:
            d.Close(WD_DO_NOT_SAVE)
        except Exception:
            pass


def test_a_correct_hand_formatted_document_gives_no_finding(word, opened):
    doc = opened(hand())
    names = {p.Style.NameLocal for p in doc.Paragraphs}
    assert not [n for n in names if n.startswith("SK ")]
    res = check(word)
    assert texts(res) == [], res["message"]
    assert res["body"] == 10
    assert word.Run("SK_SectionNumbers") == ("none,none,none,arabic;bottomCenter,none,none,lowerRoman;"
                                             "topRight,bottomCenter,none,arabic;topRight,bottomCenter,none,arabic;"
                                             "topRight,bottomCenter,none,arabic;topRight,bottomCenter,none,arabic")


def test_typed_numbers_are_the_only_finding_of_a_correct_typed_document(word, opened):
    """No Heading style, no field: "BAB I" on its own line or not, 1.1, "Tabel 1": found as titles, compared, right."""
    doc = opened(hand(h1=typed("BAB I") + typed("PENDAHULUAN"), h2=typed("1.1 Latar Belakang", 2), h3=typed("1.1.1 Masalah umum", 3),
                      h1b=typed("BAB II TINJAUAN PUSTAKA"), h2b=typed("2.1 Teori Dasar", 2), h1c=typed("BAB III PENUTUP"),
                      capT=cap("Tabel", "", "Data responden", inner=run_xml("1.1")), capF=cap("Gambar", "", "Alur", inner=run_xml("1.1")),
                      toc=P("BAB I PENDAHULUAN\t1", jc="left", first=0) + P("1.1 Latar Belakang\t1", jc="left", first=0)))
    res = check(word)
    assert texts(res) == ["Nomor judul diketik manual, seharusnya otomatis (6 judul)",
                          "Nomor caption diketik manual, seharusnya otomatis (2 caption)"], res["message"]
    assert [p[3].strip() for p in res["by"]["headTyped"]["places"]][:3] == ["BAB I", "1.1 Latar Belakang", "1.1.1 Masalah umum"]
    assert LANG["cek.note.tocTyped"] in res["notes"]
    assert doc.TablesOfContents.Count == 0


BAD_HEAD = {"footerL.xml": hf_part("ftr", PAGE, '<w:jc w:val="left"/>'), "headerC.xml": hf_part("hdr", PAGE, CENTER)}
LAND = {"w": 16838, "h": 11906, "land": True}
SEEDS = [
    # (changed blocks, row id, its whole text, start of the place)
    ({"end": sect(w=12240, h=15840, **CHAP)}, "paper", "Ukuran kertas Letter (21,6 x 27,9 cm), seharusnya A4 (21 x 29,7 cm) (1 bagian)", "DAFTAR PUSTAKA"),
    ({"chapEnd": brk(top=3, **CHAP)}, "mTop", "Margin atas 3 cm, seharusnya 4 cm (1 bagian)", "PENDAHULUAN"),
    ({"chapEnd": brk(bottom=2.5, **CHAP)}, "mBottom", "Margin bawah 2,5 cm, seharusnya 3 cm (1 bagian)", "PENDAHULUAN"),
    ({"chapEnd2": brk(left=3, **CHAP)}, "mLeft", "Margin kiri 3 cm, seharusnya 4 cm (1 bagian)", "TINJAUAN PUSTAKA"),
    ({"chapEnd2": brk(right=2.5, **CHAP)}, "mRight", "Margin kanan 2,5 cm, seharusnya 3 cm (1 bagian)", "TINJAUAN PUSTAKA"),
    ({"p2": b("Beta", font="Calibri")}, "bodyFont", "Jenis huruf isi Calibri, seharusnya Times New Roman (1 paragraf)", "Beta"),
    ({"p2": b("Beta", size=11)}, "bodySize", "Ukuran huruf isi 11 pt, seharusnya 12 pt (1 paragraf)", "Beta"),
    ({"p6": b("Eta", line=276), "p2": b("Beta", line=480), "p7": b("Iota", line=480)}, "bodyLines",
     "Spasi baris isi 2 / 1,15, seharusnya 1,5 (3 paragraf)", "Beta"),
    ({"p2": b("Beta", line=300, rule="exact")}, "bodyLines", "Spasi baris isi tepat 15 pt, seharusnya 1,5 (1 paragraf)", "Beta"),
    ({"p6": b("Eta", jc="left")}, "bodyAlign", "Perataan isi rata kiri, seharusnya rata kiri-kanan (1 paragraf)", "Eta"),
    ({"p2": b("Beta", first=0)}, "bodyIndent", "Inden baris pertama isi 0 cm, seharusnya 1,27 cm (1 paragraf)", "Beta"),
    ({"h1b": H("TINJAUAN PUSTAKA", size=14)}, "headSize.1", "Ukuran huruf judul BAB 14 pt, seharusnya 12 pt (1 judul)", "TINJAUAN"),
    ({"h2": H("Latar Belakang", 2, bold=False)}, "headBold.2", "Huruf sub-bab level 2 tidak tebal, seharusnya tebal (1 judul)", "Latar"),
    ({"h3": H("Masalah umum", 3, italic=True)}, "headItalic.3", "Huruf sub-bab level 3 miring, seharusnya tidak miring (1 judul)", "Masalah"),
    ({"h1c": H("PENUTUP", jc="left")}, "headAlign.1", "Perataan judul BAB rata kiri, seharusnya rata tengah (1 judul)", "PENUTUP"),
    ({"h1b": H("Tinjauan Pustaka")}, "headCaps.1", "Huruf judul BAB bukan kapital, seharusnya kapital semua (1 judul)", "Tinjauan"),
    ({"h2b": H("2.1 Teori Dasar", 2)}, "headTyped", "Nomor judul diketik manual, seharusnya otomatis (1 judul)", "2.1 Teori"),
    ({"frontEnd": brk(refs=FRONT["refs"])}, "pageFrontStyle",
     "Nomor halaman bagian depan memakai angka (1, 2, 3), seharusnya Romawi kecil (i, ii, iii) (1 bagian)", "KATA PENGANTAR"),
    ({"frontEnd": brk(refs=refs(header_default="header1", footer_default="footer2"), fmt="lowerRoman")}, "pageFrontPos",
     "Letak nomor halaman bagian depan kanan atas, seharusnya tengah bawah (1 bagian)", "KATA PENGANTAR"),
    ({"frontEnd": brk(refs=refs(header_default="header2", footer_default="footer2"))}, "pageFrontNone",
     "Nomor halaman bagian depan tidak ada, seharusnya Romawi kecil (i, ii, iii)", "KATA PENGANTAR"),
    ({"chapEnd2": brk(fmt="upperRoman", **CHAP)}, "pageBodyStyle",
     "Nomor halaman isi memakai Romawi besar (I, II, III), seharusnya angka (1, 2, 3) (1 bagian)", "TINJAUAN"),
    ({"chapEnd2": brk(refs=refs(header_default="headerC", footer_default="footer2", footer_first="footer1", header_first="header2"), title=True),
      "chapEnd3": brk(**CHAP)}, "pageBodyPos", "Letak nomor halaman isi tengah atas, seharusnya kanan atas (1 bagian)", "TINJAUAN"),
    ({"chapEnd2": brk(refs=refs(footer_first="footerL"), title=True), "chapEnd3": brk(**CHAP)}, "pageChapter",
     "Letak nomor halaman pertama bab kiri bawah, seharusnya tengah bawah (1 bab)", "TINJAUAN"),
    ({"capT": cap("Tabel", "", "Data responden", inner=run_xml("1"))}, "capTyped", "Nomor caption diketik manual, seharusnya otomatis (1 caption)", "Tabel 1"),
    ({"capT": table(), "tbl": cap("Tabel", "1", "Data responden")}, "capTable", "Caption tabel di bawah tabel, seharusnya di atas tabel (1 caption)", "Tabel 1"),
    ({"pic": cap("Gambar", "1", "Alur penelitian"), "capF": picture()}, "capFigure",
     "Caption gambar di atas gambar, seharusnya di bawah gambar (1 caption)", "Gambar 1"),
    ({"capF": cap("Gambar", "1", "Alur penelitian", jc="left")}, "capAlign", "Perataan caption rata kiri, seharusnya rata tengah (1 caption)", "Gambar 1"),
    ({"bib2": entry(ENTRY.replace("Contoh", "Misal"), left=0, first=0)}, "bibHang",
     "Inden gantung daftar pustaka 0 cm, seharusnya 1,27 cm (1 entri)", "Misal"),
    ({"bib2": entry(ENTRY.replace("Contoh", "Misal"), line=360)}, "bibLines", "Spasi baris daftar pustaka 1,5, seharusnya 1 (1 entri)", "Misal"),
    ({"bib2": entry(ENTRY.replace("Contoh", "Misal"), after=0)}, "bibGap", "Jarak antarentri daftar pustaka 0 pt, seharusnya 12 pt (1 entri)", "Misal"),
    ({"tocHead": "", "toc": ""}, "tocMissing", "Daftar isi belum ada", "PENDAHULUAN"),
    ({"toc": ""}, "tocMissing", "Daftar isi belum ada", "DAFTAR ISI"),
    ({"toc": TOC.replace("\t1<", "\tError! Bookmark not defined.<")}, "tocError",
     "Daftar isi memuat pesan kesalahan Word, bukan nomor halaman (1 baris)", "BAB I PENDAHULUAN"),
]


@pytest.mark.parametrize("blocks,kind,text,place", SEEDS, ids=[f"{i}-{s[1]}" for i, s in enumerate(SEEDS)])
def test_one_seeded_error_is_found_alone_at_its_place(word, request, opened, blocks, kind, text, place):
    if kind.startswith("headItalic"):
        request.getfixturevalue("eyd")                       # the English word list tells a foreign title
    opened(hand(**blocks), {**PARTS, **BAD_HEAD})
    res = check(word)
    assert texts(res) == [text], res["message"]
    row = res["rows"][0]
    assert row["id"] == kind and row["places"][0][3].lstrip("\x0c").startswith(place)
    assert row["hint"] and not row["hint"].startswith("cek.")
    assert word.Run("SK_CekGo", 1, 1) == ""
    assert word.Selection.Range.Text.lstrip("\x0c").startswith(place)
    assert "- " + text in res["message"]


def test_mirror_margins_and_gutter(word, opened):
    doc = opened(hand())
    doc.PageSetup.MirrorMargins = True
    assert texts(check(word)) == ["Margin cermin (cetak bolak-balik) aktif, seharusnya tidak aktif"]
    doc.PageSetup.MirrorMargins = False
    for s in doc.Sections:                                   # 3 cm and 1 cm for the binding: the reader sees 4 cm
        s.PageSetup.LeftMargin = cm(3)
        s.PageSetup.Gutter = cm(1)
    assert texts(check(word)) == []


def test_a_landscape_section_may_turn_its_margins_either_way(word, opened):
    for m in ({"top": 4, "right": 4, "bottom": 3, "left": 3}, {"top": 3, "left": 4, "right": 3, "bottom": 4}, {}):
        wide = brk(**CHAP) + b("Lebar") + brk(refs=refs(header_default="header2", footer_default="footer2"), **LAND, **m)
        doc = opened(hand(p8=b("Kapa") + wide + b("Lamda")), name=f"land{len(m)}{m.get('left', 0)}.docx")
        res = check(word)
        assert not [t for t in texts(res) if t.startswith(("Margin", "Ukuran"))], (m, res["message"])
        doc.Close(WD_DO_NOT_SAVE)
    wide = brk(**CHAP) + b("Lebar") + brk(refs=refs(header_default="header1", footer_default="footer2"), top=1, **LAND)
    opened(hand(p8=b("Kapa") + wide + b("Lamda")), name="landbad.docx")
    assert [t for t in texts(check(word)) if t.startswith("Margin atas 1 cm")]


def test_footnote_size_and_restart(word, opened):
    doc = opened(hand())
    doc.Footnotes(2).Range.Font.Size = 12
    res = check(word)
    assert texts(res) == ["Ukuran huruf catatan kaki 12 pt, seharusnya 10 pt (1 catatan)"]
    assert "Catatan dua" in res["rows"][0]["places"][0][3] and res["rows"][0]["places"][0][0] == "f"
    assert word.Run("SK_CekGo", 1, 1) == "" and word.Selection.StoryType == 2
    doc.Footnotes(2).Range.Font.Size = 10
    for s in doc.Sections:
        s.Range.FootnoteOptions.NumberingRule = 1             # every section starts at 1
    res = check(word)
    assert texts(res) == ["Nomor catatan kaki mulai dari 1 di setiap bab, seharusnya berlanjut dari bab sebelumnya (1 bab)"]
    assert res["rows"][0]["places"][0][3].startswith("Teta")
    word.Run("SK_SetDocSpec", json.dumps(dict(SPEC, overrides={"footnote": {"restart": "perChapter"}})))
    assert texts(check(word)) == []
    for s in doc.Sections:
        s.Range.FootnoteOptions.NumberingRule = 0
    assert texts(check(word)) == ["Nomor catatan kaki berlanjut dari bab sebelumnya, seharusnya mulai dari 1 di setiap bab (1 bab)"]


# ---------- nothing else is reported as body text ----------

def bullet(t):
    return P(t, jc="left", first=0, line=240, ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>')


EQ = ('<w:p><w:pPr><w:jc w:val="left"/></w:pPr><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>'
      + "y=a+bx+cz+" * 12 + "e</m:t></m:r></m:oMath></w:p>")
EN = ("The results of the study show that the reading habit of students is related to the score of the final test in "
      "all of the schools, and this was also found by other researchers. ")
ODD = {"line": 240, "jc": "left", "first": 0, "size": 11}
ZONES = {
    "cover of one page with a number from page 2": {"coverEnd": brk(refs=FRONT["refs"], title=True)},
    "line above a chapter title": {"h1b": P("Bagian kedua", jc="center", first=0) + H("TINJAUAN PUSTAKA")},
    "typed footnote": {"p2": P("1Contoh, " + LONG, **ODD)},
    "instruction under the bibliography title": {"bib1": P("Daftar pustaka disusun menurut abjad. " + LONG, **ODD)},
    "cover": {"cover": P("Diajukan untuk memenuhi sebagian syarat memperoleh gelar Sarjana Pendidikan pada Fakultas Contoh Universitas Contoh", jc="center", first=0, line=240, size=14)},
    "front matter": {"preface": P("LEMBAR PENGESAHAN", jc="center", first=0, bold=True) + b("Skripsi", **ODD) * 2 + P("KATA PENGANTAR", jc="center", first=0, bold=True) + b("Prakata", **ODD)},
    "abstract": {"preface": P("ABSTRAK", jc="center", first=0, bold=True) + b("Abstrak", **ODD) + P("KATA PENGANTAR", jc="center", first=0, bold=True) + b("Prakata")},
    "automatic list": {"p2": bullet(LONG) + bullet(LONG)},
    "typed list": {"p2": P("1. " + LONG, **ODD) + P("a) " + LONG, **ODD) + P("- " + LONG, **ODD) + P("\u2022\t" + LONG, left=1, **{**ODD, "first": -0.6})},
    "block quote": {"p2": b("Kutipan", left=1.27, **ODD) + b("Kutipan", left=1.27, right=1.27, **ODD) + b("Lanjut", first=0)},
    "quoted paragraph": {"p2": P("\u201c" + LONG.strip() + "\u201d (Contoh, 2020: 15)", **ODD)},
    "verse": {"p2": b("Terjemahan", italic=True, **ODD) + b("Tengah", **{**ODD, "jc": "center"})},
    "interview": {"p2": P("Informan 1: " + LONG, **ODD)},
    "table": {"tbl": table("Sel yang berisi kalimat panjang. " + LONG, "Sel")},
    "caption and source": {"capF": cap("Gambar", "1", "Alur penelitian yang cukup panjang namanya sampai lebih dari satu baris di halaman ini juga")
                           + P("Sumber: " + LONG, **{**ODD, "size": 10}), "p5": b("Epsilon", first=0)},
    "picture paragraph": {"pic": picture(), "p5": P(inner=run_xml("Ikon ") + re.search(r"<w:r><w:drawing>.*?</w:r>", picture(7), re.S).group(0) + run_xml(LONG), **ODD)},
    "equation": {"p2": EQ + b("dengan", first=0)},
    "code": {"p2": P("print('" + LONG + "')", font="Courier New", **{**ODD, "size": 10})},
    "English quotation": {"p2": P(EN, **ODD)},
    "Arabic": {"p2": P("\u0628\u0633\u0645 \u0627\u0644\u0644\u0647 " * 12, **ODD)},
    "bibliography": {"bib2": P("[2] " + ENTRY, left=0, jc="left", first=0, line=240, after=12)},
    "appendix": {"bib3": entry(ENTRY.replace("Contoh", "Umpama")) + P("LAMPIRAN", jc="center", first=0, bold=True) + b("Lampiran satu", **ODD) + brk(**CHAP)
                 + b("Formulir", **ODD), "end": sect(top=1, bottom=1, left=1, right=1, w=12240, h=15840, **CHAP)},
    "exact spacing of the same height": {"p1": b("Alfa", line=360, rule="exact"), "p2": b("Beta", line=414, rule="exact")},
    "indent typed with Tab": {"p2": P(inner="<w:r><w:tab/></w:r>" + run_xml(LONG), first=0)},
    "short lines": {"p2": P("Uraiannya sebagai berikut:", **ODD) + P("Contoh pendek.", **ODD)},
    "sentence that starts with a figure number": {"p5": P("Gambar 1 menunjukkan alur penelitian. " + LONG)},
    "foreign title in italics": {"h3": H("Balanced Scorecard", 3, italic=True)},
    "chapter mentioned in the text": {"p2": P("BAB II membahas teori yang dipakai dalam penelitian ini serta penelitian terdahulu. " + LONG)},
    "text frame": {"p2": P("Kotak " + LONG, ppr='<w:framePr w:w="3000" w:h="900" w:wrap="around" w:vAnchor="text" w:hAnchor="text" w:y="1"/>', **ODD)},
}


@pytest.mark.parametrize("zone", ZONES)
def test_no_false_alarm(word, eyd, opened, zone):
    opened(hand(**ZONES[zone]))
    res = check(word)
    assert texts(res) == [], res["message"]


def test_bibliography_paragraphs_without_a_year_are_counted_in_the_notes(word, opened):
    opened(hand(**ZONES["instruction under the bibliography title"]))
    assert LANG["cek.note.noYear"].replace("{0}", "1") in check(word)["notes"]


def test_what_could_not_be_judged_is_counted_in_the_notes(word, opened):
    two = P(inner=run_xml(LONG) + run_xml("Huruf lain di tengah.", font="Arial"))
    opened(hand(p2=b("Kutipan", left=1.27) + b("Kutipan", left=1.27), p6=two))
    res = check(word)
    assert texts(res) == []
    assert LANG["cek.note.unsure"].replace("{0}", "2") in res["notes"]
    assert LANG["cek.note.mixed"].replace("{0}", "1") in res["notes"]
    assert LANG["cek.note.fixed"] in res["notes"]


def test_english_thesis_has_english_body_text(word, opened):
    blocks = {k: P(EN * 2) for k in ("p1", "p3", "p4", "p5", "p6", "p7", "p8")}
    opened(hand(p2=P(EN * 2, line=480), **blocks))
    assert texts(check(word)) == ["Spasi baris isi 2, seharusnya 1,5 (1 paragraf)"]


def test_deleted_text_is_not_judged(word, opened):
    doc = opened(hand(p2=b("Beta", size=10)))
    doc.TrackRevisions = True
    doc.Paragraphs(para_index(doc, "Beta")).Range.Delete()
    doc.TrackRevisions = False
    assert doc.Revisions.Count >= 1
    assert texts(check(word)) == []


# ---------- page numbers in other shapes ----------

TABS = '<w:tabs><w:tab w:val="center" w:pos="4513"/><w:tab w:val="right" w:pos="9026"/></w:tabs>'
TAB = "<w:r><w:tab/></w:r>"
SHAPES = [
    ("header", hf_part("hdr", TAB * 2 + PAGE, TABS), "topRight"), ("footer", hf_part("ftr", TAB + PAGE, TABS), "bottomCenter"),
    ("header", hf_part("hdr", TAB + PAGE), "?"),
    ("footer", hf_part("ftr", '<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r>' + PAGE), "bottomRight"),
    ("header", hf_part("hdr", PAGE, '<w:framePr w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="1"/>'), "topRight"),
    ("footer", hf_part("ftr", '<w:sdt><w:sdtContent>' + PAGE + "</w:sdtContent></w:sdt>", CENTER), "bottomCenter"),
    ("footer", hf_part("ftr", '<w:fldSimple w:instr=" PAGE   \\* MERGEFORMAT "><w:r><w:t>1</w:t></w:r></w:fldSimple>', RIGHT), "bottomRight"),
    ("header", hf_part("hdr", run_xml("BAB SATU")), "none"),
]


@pytest.mark.parametrize("kind,part,want", SHAPES, ids=[f"{i}-{s[2]}" for i, s in enumerate(SHAPES)])
def test_page_number_position_is_read_from_the_header_xml(word, opened, kind, part, want):
    opened(b("Alfa") + sect(refs=refs(**{f"{kind}_default": f"{kind}1"})), {f"{kind}1.xml": part})
    assert word.Run("SK_SectionNumbers") == f"{want},none,none,arabic"


def test_a_field_switch_sets_the_number_style(word, opened):
    part = hf_part("ftr", fld("PAGE \\* roman", "i"), CENTER)
    opened(b("Alfa") + sect(refs=refs(footer_default="footer1")), {"footer1.xml": part})
    assert word.Run("SK_SectionNumbers") == "bottomCenter,none,none,lowerRoman"


# ---------- no guideline, no chapter ----------

def test_a_document_without_a_guideline_says_which_profile_is_used(word, opened):
    opened(hand(), spec=None)
    res = check(word)
    assert res["chosen"] is False and texts(res) == []
    assert LANG["cek.sum.noProfile"].replace("{0}", res["profile"]) in res["message"] and "Umum" in res["profile"]
    assert json.loads(word.Run("SK_FormProbe", "cekformat:"))["setup"] is True


def test_a_document_without_chapters_is_not_called_clean(word, new_doc):
    new_doc([LONG, LONG])
    res = check(word)
    assert LANG["cek.sum.noChapter"] in res["message"] and LANG["cek.note.noChapter"] in res["notes"]
    assert not [r for r in res["rows"] if r["id"].startswith(("body", "head", "toc"))]


# ---------- read-only ----------

def docx_parts(path):
    out = {}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith("word/") and n.endswith((".xml", ".rels")):
                x = z.read(n).decode("utf-8")
                x = re.sub(r' w\w*:(?:rsid\w*|paraId|textId|durableId|anchorId|editId)="[^"]*"', "", x)
                out[n] = re.sub(r"<w:rsids>.*?</w:rsids>|<w1[45]:docId[^>]*>", "", x, flags=re.S)
    return out


@pytest.mark.parametrize("numbered", [True, False], ids=["with headers", "without headers"])
def test_the_check_leaves_no_trace_in_the_document(word, tmp_path, numbered):
    """Saved after a check, the file holds the same parts with the same content as saved without one. Both are laid
    out first, as a document on the screen is (Word then completes old tables by itself)."""
    src = tmp_path / "asal.docx"
    body = hand(p2=b("Beta", size=10), h2=H("Latar Belakang", 2, bold=False))
    if not numbered:
        body = re.sub(r"<w:(?:header|footer)Reference [^>]*>", "", body)
    write_docx(src, body, PARTS if numbered else {}, ("Catatan satu.", "Catatan dua."))
    saved = {}
    for name in ("tanpa", "dengan"):
        path = tmp_path / f"{name}.docx"
        shutil.copy(src, path)
        doc = word.Documents.Open(str(path), False, False, False)
        try:
            doc.Activate()
            word.Selection.SetRange(5, 9)
            doc.Repaginate()
            doc.Saved = True
            if name == "dengan":
                bms, variables, styles = doc.Bookmarks.Count, doc.Variables.Count, doc.Styles.Count
                assert len(check(word)["rows"]) == 2
                assert doc.Saved is True
                assert (word.Selection.Start, word.Selection.End) == (5, 9)
                assert (doc.Bookmarks.Count, doc.Variables.Count, doc.Styles.Count) == (bms, variables, styles)
            out = tmp_path / f"{name}-hasil.docx"
            doc.SaveAs2(str(out), 16)
        finally:
            doc.Close(WD_DO_NOT_SAVE)
        saved[name] = docx_parts(tmp_path / f"{name}-hasil.docx")
    assert sorted(saved["tanpa"]) == sorted(saved["dengan"])
    # once shapes were in a header in this Word session (page-number boxes), any Range.WordOpenXML makes Word move on
    # its internal shape-id numbers in the settings; the check needs that export to read the sections
    ids = lambda x: re.sub(r'<w:hdrShapeDefaults>.*?</w:hdrShapeDefaults>|(?<=spidmax=")\d+|(?<= data=")\d+', "", x)  # noqa: E731
    for part, x in saved["tanpa"].items():
        y = saved["dengan"][part]
        if part == "word/settings.xml":
            x, y = ids(x), ids(y)
        assert x == y, part


def test_undo_and_redo_are_unaffected(word, opened):
    doc = opened(hand())
    p = doc.Paragraphs(para_index(doc, "Beta"))
    p.Range.InsertBefore("Tambahan ")
    check(word)
    assert doc.Undo() is True
    assert not doc.Paragraphs(para_index(doc, "Beta")).Range.Text.startswith("Tambahan")
    check(word)
    assert doc.Redo() is True
    assert doc.Paragraphs(para_index(doc, "Beta")).Range.Text.startswith("Tambahan")


def test_a_protected_document_is_checked_too(word, opened):
    doc = opened(hand(p2=b("Beta", size=10)))
    doc.Protect(3)
    try:
        assert texts(check(word)) == ["Ukuran huruf isi 10 pt, seharusnya 12 pt (1 paragraf)"]
    finally:
        doc.Unprotect()


# ---------- the panel ----------

def probe(word, ops=""):
    return json.loads(word.Run("SK_FormProbe", "cekformat:" + ops))


def test_panel_rows_and_navigation(word, opened):
    doc = opened(hand(p2=b("Beta", size=10), p4=b("Delta", size=10), p7=b("Iota", size=10), h2=H("Latar Belakang", 2, bold=False)))
    check(word)
    shown = probe(word)
    assert shown["rows"] == ["Ukuran huruf isi 10 pt, seharusnya 12 pt (3 paragraf)",
                             "Huruf sub-bab level 2 tidak tebal, seharusnya tebal (1 judul)"]
    assert shown["summary"].startswith("2 jenis perbedaan") and shown["setup"] is False and shown["pos"] == ""
    assert "Sampul" in shown["notes"]
    shown = probe(word, "row=1")
    assert shown["pos"] == "1 dari 3" and shown["nav"] is True and shown["hint"] == LANG["cek.fix.bodySize"]
    assert word.Selection.Text.startswith("Beta")
    for ops, want, pos in (("row=1;next", "Delta", "2 dari 3"), ("row=1;next;next", "Iota", "3 dari 3"),
                           ("row=1;next;next;next", "Beta", "1 dari 3"), ("row=1;prev", "Iota", "3 dari 3")):
        assert probe(word, ops)["pos"] == pos and word.Selection.Text.startswith(want), ops
    assert probe(word, "row=2")["nav"] is False and word.Selection.Text.startswith("Latar")
    # the text above grew: the places move along; the place itself changed: said, nothing selected
    doc.Range(0, 0).InsertBefore("Kata tambahan di sampul. ")
    assert probe(word, "row=1;next")["pos"] == "2 dari 3" and word.Selection.Text.startswith("Delta")
    r = doc.Paragraphs(para_index(doc, "Delta")).Range
    doc.Range(r.Start, r.Start + 5).Text = "Ganti"
    assert probe(word, "row=1;next")["hint"] == LANG["cek.panel.changed"] and word.Selection.Text.startswith("Beta")
    # another document in front: the click brings the checked one back
    other = word.Documents.Add()
    try:
        probe(word, "row=2")
        assert word.ActiveDocument.FullName == doc.FullName
        for i in (para_index(doc, "Beta"), para_index(doc, "Ganti"), para_index(doc, "Iota")):
            doc.Paragraphs(i).Range.Font.Size = 12
        assert probe(word, "recheck")["rows"] == ["Huruf sub-bab level 2 tidak tebal, seharusnya tebal (1 judul)"]
        doc.Close(WD_DO_NOT_SAVE)
        assert probe(word, "row=1")["hint"] == LANG["cek.panel.closed"]
    finally:
        other.Close(WD_DO_NOT_SAVE)


def test_english_interface(word, opened):
    opened(hand(p2=b("Beta", line=480)))
    run(word, "settings.langEn")
    try:
        assert texts(check(word)) == ["Body line spacing 2, should be 1.5 (1 paragraphs)"]
    finally:
        run(word, "settings.langId")


def test_every_kind_has_its_texts():
    vba = (ROOT / "src" / "vba" / "modCekFormat.bas").read_text(encoding="ascii")
    lst = (ROOT / "src" / "vba" / "modCekHasil.bas").read_text(encoding="ascii")
    kinds = " ".join(re.findall(r'"([^"]*)"', lst[lst.index("KIND_ORDER As String"):lst.index("Private mKinds")])).split()
    assert len(kinds) == len(set(kinds)) == 35
    for lang in ("id", "en"):
        table_ = json.loads((ROOT / "profiles" / "lang" / f"{lang}.json").read_text(encoding="utf-8"))
        for k in kinds:
            assert table_[f"cek.k.{k}"] and table_[f"cek.fix.{k}"], (lang, k)
    used = set(re.findall(r'(?:AddDev|CheckNumberStyle) "(\w+)"', vba)) | {"mTop", "mBottom", "mLeft", "mRight", "capTable", "capFigure"}
    assert used == set(kinds)
    seeded = {s[1].split(".")[0] for s in SEEDS} | {"mirror", "noteSize", "noteRestart", "blankPage"}   # test_blank_pages
    assert seeded == set(kinds)                                          # every kind has a seeded error above


def test_the_engine_reads_nothing_that_changes_or_lays_out_the_document():
    for name in ("modCekBaca.bas", "modCekFormat.bas", "modCekHasil.bas", "modCekSeksi.bas"):
        code = "\n".join(ln.split("'")[0] for ln in (ROOT / "src" / "vba" / name).read_text(encoding="ascii").splitlines()
                         if not ln.strip().startswith("'"))
        for bad in (".Headers", ".Footers", ".Information(", "InlineShape.Range", "ComputeStatistics", "LinkToPrevious", "ScreenUpdating",
                    ".Paragraphs(i", "para.LeftIndent", "para.OutlineLevel", "para.Alignment"):
            assert bad not in code, (name, bad)


# ---------- speed ----------

def test_big_document_timing(word, tmp_path):
    path = tmp_path / "besar.docx"
    perf_doc.write(path, 2600)
    doc = word.Documents.Open(str(path), False, False, False)
    try:
        doc.Activate()
        res = check(word)
        ms = sum(res["stages"].values())
        print(ms, "ms", res["stages"], doc.Paragraphs.Count, "paragraphs", res["body"], "body")
        assert res["body"] > 1500
        assert ms < 30000, res["stages"]              # 3-10 s measured, by the load of the machine
    finally:
        doc.Close(WD_DO_NOT_SAVE)
