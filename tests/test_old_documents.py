"""Round 3 / task 8a: documents that already have content (owner report on an old assignment file).

The first SkripsiKit command on such a document asks once: (a) tidy the old titles first (remap
preview), (b) use SkripsiKit without automatic title numbers, (c) cancel. Choice (b) must leave every
number and list the user made exactly as it was. Independently of the choice, linking the Heading
styles to SK_Bab must never number or restyle the user's own styles that are based on a Heading
style (Word shares numbering through BaseStyle; see KeepUserNumbering in modStyles).

The test document is written as a .docx so that it has exactly the structure of the owner's file:
a custom title style "BAB/Daftar Isi" based on Heading 2 with "automatically update"; "SubJudul 1"
based on it with its own list ("1.1.") but no own list level; Word's "TOC Heading" (based on
Heading 1) on an empty paragraph; an empty Heading 1 paragraph; a lettered list.
"""
import json
import zipfile

import pytest

from conftest import WD_DO_NOT_SAVE, cursor_in_para, run

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

STYLES = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles {W}>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>
 <w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="360" w:after="80"/><w:outlineLvl w:val="0"/></w:pPr>
 <w:rPr><w:sz w:val="40"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>
 <w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr>
 <w:rPr><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/>
 <w:qFormat/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="BABDaftarIsi"><w:name w:val="BAB/Daftar Isi"/>
 <w:basedOn w:val="Heading2"/><w:autoRedefine/><w:qFormat/><w:pPr><w:jc w:val="center"/></w:pPr>
 <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="SubJudul1"><w:name w:val="SubJudul 1"/>
 <w:basedOn w:val="BABDaftarIsi"/><w:qFormat/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr>
 <w:ind w:left="709" w:hanging="567"/><w:jc w:val="both"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Heading1"/>
 <w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>
</w:styles>"""

NUMBERING = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering {W}>
<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>
 <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="SubJudul1"/><w:lvlText w:val="1.%1. "/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
 <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>
 <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%3."/><w:lvlJc w:val="right"/><w:pPr><w:ind w:left="2160" w:hanging="180"/></w:pPr></w:lvl>
</w:abstractNum>
<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>
 <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1080" w:hanging="360"/></w:pPr></w:lvl>
 <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1800" w:hanging="360"/></w:pPr></w:lvl>
</w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>"""

BODY = "Pada awalnya ilmu psikologi adalah bagian dari ilmu filsafat yang membahas jiwa manusia."
PARAS = [  # (style id or None, numId or None, text)
    (None, None, "RANGKUMAN DAN LATIHAN BAB 4"),
    ("TOCHeading", None, ""),
    ("BABDaftarIsi", None, "Daftar Isi"),
    ("Heading1", None, ""),
    ("BABDaftarIsi", None, "KATA PENGANTAR"),
    (None, None, "Puji syukur saya panjatkan kepada Tuhan Yang Maha Esa atas selesainya tugas ini."),
    ("BABDaftarIsi", None, "BAB 4"),
    ("BABDaftarIsi", None, "PSIKOLOGI DENGAN FILSAFAT"),
    (None, None, BODY),
    ("SubJudul1", None, "Pengertian Psikologi"),
    ("ListParagraph", None, "Secara etimologis istilah psikologi berasal dari bahasa Yunani."),
    ("SubJudul1", None, "Pengertian Filsafat"),
    ("ListParagraph", 2, "Filsafat adalah sekumpulan sikap dan kepercayaan."),
    ("ListParagraph", 2, "Filsafat adalah proses kritik pemikiran."),
    ("SubJudul1", None, "Hubungan Filsafat dengan Psikologi"),
    (None, None, "Filsafat itu mempertanyakan jawaban, sedangkan psikologi mencari jawaban."),
]
I_BODY = 9          # 1-based paragraph index of BODY
I_BAB4 = 7


def _para(style, num, text):
    ppr = ""
    if style or num:
        ppr = "<w:pPr>"
        if style:
            ppr += f'<w:pStyle w:val="{style}"/>'
        if num:
            ppr += f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{num}"/></w:numPr>'
        ppr += "</w:pPr>"
    run_ = f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>' if text else ""
    return f"<w:p>{ppr}{run_}</w:p>"


def write_old_docx(path):
    body = "".join(_para(*p) for p in PARAS)
    doc = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}'
           '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" '
           'w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>')
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
          '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
          '</Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>')
    drels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
             '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
             '</Relationships>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/document.xml", doc)
        z.writestr("word/_rels/document.xml.rels", drels)
        z.writestr("word/styles.xml", STYLES)
        z.writestr("word/numbering.xml", NUMBERING)
    return path


@pytest.fixture
def old_doc(word, tmp_path):
    opened = []

    def make():
        path = write_old_docx(tmp_path / f"lama{len(opened)}.docx")
        doc = word.Documents.Open(str(path), False, False, False)
        doc.Activate()
        opened.append(doc)
        return doc

    yield make
    for d in opened:
        try:
            d.Close(WD_DO_NOT_SAVE)
        except Exception:
            pass
    word.Run("SK_SetTestChoice", "")
    word.Run("SK_SetTestAnswer", True)


def state(doc):
    """(style, list string, text) of every paragraph."""
    out = []
    for i in range(1, doc.Paragraphs.Count + 1):
        p = doc.Paragraphs(i)
        out.append((p.Style.NameLocal, p.Range.ListFormat.ListString, p.Range.Text.rstrip("\r")))
    return out


def list_sigs(doc):
    sigs = []
    for lt in doc.ListTemplates:
        sigs.append("|".join(f"{lv.NumberFormat}#{lv.NumberStyle}#{lv.LinkedStyle}" for lv in lt.ListLevels))
    return sigs


def pages(doc):
    doc.Repaginate()
    return doc.ComputeStatistics(2)


def asks(word):
    return word.Run("SK_ChoiceAskCount")


def test_original_structure_is_as_in_the_owner_file(word, old_doc):
    doc = old_doc()
    s = state(doc)
    assert s[2] == ("BAB/Daftar Isi", "", "Daftar Isi")
    assert [x[1] for x in s if x[0] == "SubJudul 1"] == ["1.1. ", "1.2. ", "1.3. "]
    assert [x[1] for x in s if x[2].startswith("Filsafat adalah")] == ["a.", "b."]
    assert doc.Styles("BAB/Daftar Isi").AutomaticallyUpdate
    derived = word.Run("SK_HeadingDerivedStyles")
    assert "BAB/Daftar Isi:0:" in derived and "SubJudul 1:1:1" in derived and "TOC Heading:0:" in derived


def test_choice_b_keeps_every_number_and_style(word, old_doc):
    doc = old_doc()
    before = state(doc)
    sigs = list_sigs(doc)
    n0 = asks(word)
    word.Run("SK_SetTestChoice", "b")
    cursor_in_para(doc, I_BODY)
    msg = run(word, "body.1")
    assert "gagal" not in msg.lower(), msg
    assert asks(word) == n0 + 1
    assert word.Run("SK_OwnNumbering")
    assert word.Run("SK_DocProfileValue", "numbering.preset") == "tanpa-nomor"
    after = state(doc)
    assert len(after) == len(before)
    assert after[I_BODY - 1] == ("SK Isi 1", "", BODY)            # only the paragraph the user formatted
    for i, (b, a) in enumerate(zip(before, after), 1):
        if i != I_BODY:
            assert a == b, (i, b, a)
    assert after[3] == ("Heading 1", "", "")                       # the empty Heading 1: no "BAB I"
    assert doc.Styles(-2).ListTemplate is None and doc.Styles(-3).ListTemplate is None
    assert set(sigs) <= set(list_sigs(doc))                        # no list template of the user edited
    assert word.Run("SK_StyleStamp")

    # the dialog comes only once; later commands keep working
    run(word, "body.1")
    assert asks(word) == n0 + 1
    cursor_in_para(doc, I_BAB4)
    run(word, "heading.1")                                         # a title without automatic number
    p = doc.Paragraphs(I_BAB4)
    assert p.Style.NameLocal == "Heading 1" and p.Range.ListFormat.ListString == ""
    assert p.Range.Text.startswith("BAB 4")                        # the typed number stays
    now = state(doc)
    for i in range(1, len(before) + 1):
        if i not in (I_BODY, I_BAB4):
            assert now[i - 1] == before[i - 1], (i, before[i - 1], now[i - 1])
    end = doc.Content.End - 1
    doc.Range(end, end).InsertParagraphAfter()
    cursor_in_para(doc, doc.Paragraphs.Count)
    run(word, "caption.figure")
    cap = doc.Paragraphs(doc.Paragraphs.Count)
    assert cap.Range.Text.startswith("Gambar 1"), cap.Range.Text   # sequential: no chapter count
    assert "Gambar 1." not in cap.Range.Text
    doc.Range(doc.Content.End - 1, doc.Content.End - 1).InsertParagraphAfter()
    cursor_in_para(doc, doc.Paragraphs.Count)
    run(word, "toc.insert")
    assert doc.TablesOfContents.Count == 1
    cursor_in_para(doc, 1)
    msg = run(word, "page.arabicBottom")
    assert "gagal" not in msg.lower(), msg
    assert any(f.Type == 33 for sec in doc.Sections for f in sec.Footers(1).Range.Fields)   # wdFieldPage
    assert asks(word) == n0 + 1
    final = state(doc)
    # (the page command may turn the empty page-break paragraph at the top of page 2 into the
    # section break, task 4; the numbered and titled paragraphs are compared)
    for name in ("SubJudul 1", "BAB/Daftar Isi", "List Paragraph"):
        assert ([x[1:] for x in final if x[0] == name] ==
                [x[1:] for x in before if x[0] == name and x[2] != "BAB 4"]), name


def test_choice_b_page_count_and_texts(word, old_doc):
    doc = old_doc()
    texts = [x[2] for x in state(doc)]
    word.Run("SK_SetTestChoice", "b")
    cursor_in_para(doc, I_BODY)
    run(word, "body.1")
    assert [x[2] for x in state(doc)] == texts
    assert pages(doc) >= 1


def test_choice_c_changes_nothing_and_asks_again(word, old_doc):
    doc = old_doc()
    before = state(doc)
    normal = (doc.Styles(-1).Font.Name, doc.Styles(-1).Font.Size, doc.Styles(-1).ParagraphFormat.LineSpacingRule)
    sigs = list_sigs(doc)
    n0 = asks(word)
    word.Run("SK_SetTestChoice", "c")
    cursor_in_para(doc, I_BODY)
    msg = run(word, "body.1")
    assert "Dibatalkan" in msg
    assert state(doc) == before
    assert (doc.Styles(-1).Font.Name, doc.Styles(-1).Font.Size,
            doc.Styles(-1).ParagraphFormat.LineSpacingRule) == normal
    assert list_sigs(doc) == sigs
    assert doc.Variables.Count == 0
    run(word, "heading.1")
    assert asks(word) == n0 + 2                                     # cancel is not a decision
    assert state(doc) == before


def test_choice_a_opens_the_preview_and_numbers_nothing_before_apply(word, old_doc):
    doc = old_doc()
    doc.Paragraphs(I_BODY).Range.InsertBefore("BAB I PENDAHULUAN\r")    # a typed title the preview knows
    body_i = I_BODY + 1
    assert doc.Paragraphs(I_BODY).Style.NameLocal == doc.Styles(-1).NameLocal
    before = state(doc)
    word.Run("SK_SetTestChoice", "a")
    word.Run("SK_SetTestAnswer", False)                             # the preview is closed unapplied
    cursor_in_para(doc, body_i)
    run(word, "body.1")
    assert state(doc) == before                                     # the command itself did not run
    assert doc.Variables.Count == 0 and not word.Run("SK_StyleStamp")
    word.Run("SK_SetTestAnswer", True)                              # this time the preview is applied
    msg = run(word, "body.1")
    assert "dirapikan" in msg, msg
    after = state(doc)
    assert after[3] == ("Heading 1", "BAB I", "")                   # the user's real (empty) Heading 1
    assert after[I_BODY - 1][0] == "Heading 1" and after[I_BODY - 1][1] == "BAB II"
    assert after[body_i - 1] == before[body_i - 1]                  # still not run: only the remap
    assert word.Run("SK_StyleStamp") and not word.Run("SK_OwnNumbering")
    # the user's own title styles keep their numbers (none) in the numbered document
    for i, (b, a) in enumerate(zip(before, after), 1):
        if i not in (4, I_BODY):
            assert a == b, (i, b, a)


def test_choice_a_scans_the_document_once(word, old_doc):
    """Owner 2026-11-27: on a 1,900-paragraph book choice (a) scanned the whole document three times
    (RemapFromChoice, DoRemap, frmRemap; about 7 s each, no repaint) and Word showed "Not Responding".
    The scan is now kept for the next step (same document, same length, within 120 s) and shows its
    progress on the status bar with DoEvents while gRemapBusy keeps other document commands out."""
    from pathlib import Path
    doc = old_doc()
    doc.Paragraphs(I_BODY).Range.InsertBefore("BAB I PENDAHULUAN\r")
    word.Run("SK_SetTestChoice", "a")
    word.Run("SK_SetTestAnswer", False)
    cursor_in_para(doc, I_BODY + 1)
    n0 = word.Run("SK_RemapScanCount")
    run(word, "body.1")
    assert word.Run("SK_RemapScanCount") - n0 == 1
    src = Path(__file__).resolve().parents[1] / "src"
    remap = (src / "vba" / "modRemap.bas").read_text(encoding="ascii")
    assert "Set c = RemapTake(ActiveDocument)" in remap and "RemapKeep ActiveDocument, c" in remap
    assert "mKeptEnd = doc.Content.End And age < 120" in remap and "DoEvents" in remap
    assert "Set mItems = RemapTake(ActiveDocument)" in (src / "forms" / "frmRemap.vba").read_text(encoding="ascii")
    assert "gRemapBusy Then" in (src / "vba" / "modDispatch.bas").read_text(encoding="ascii")
    # the real cost (owner 2026-11-27, measured on a copy of a 350-page book): Range.Information made a
    # visible Word lay the pages out for every paragraph, 160-200 s; Tables.Count: 6 s
    assert "Information(" not in remap and "Range.Tables.Count > 0" in remap


def test_choice_a_without_titles_says_so(word, old_doc):
    doc = old_doc()
    before = state(doc)
    word.Run("SK_SetTestChoice", "a")
    cursor_in_para(doc, I_BODY)
    msg = run(word, "body.1")
    assert "Tidak ditemukan judul lama" in msg
    assert state(doc) == before and doc.Variables.Count == 0


def test_numbered_document_does_not_hijack_user_styles(word, old_doc):
    """Even with automatic numbers (Setup, desimal): styles based on a Heading style keep their own
    look and numbers; nothing is moved into Heading N; Heading 1 itself is numbered."""
    doc = old_doc()
    before = state(doc)
    sigs = list_sigs(doc)
    word.Run("SK_ApplySetup", json.dumps({"base": "umum", "presets": {"numbering": "desimal"}, "overrides": {}}))
    after = state(doc)
    for i, (b, a) in enumerate(zip(before, after), 1):
        if i == 4:
            assert a == ("Heading 1", "BAB I", "")                  # a real Heading 1 is a chapter
        else:
            assert a == b, (i, b, a)
    assert doc.Styles(-3).ListTemplate is not None
    assert len(list_sigs(doc)) >= len(sigs)
    run(word, "numbering.update")                                   # restyling again changes nothing
    assert state(doc)[2:] == after[2:]
    doc.Paragraphs(I_BODY).Range.Select()
    word.Selection.Collapse(1)
    run(word, "heading.2")
    assert doc.Paragraphs(I_BODY).Range.ListFormat.ListString == "1.1"
    assert [x[1] for x in state(doc) if x[0] == "SubJudul 1"] == ["1.1. ", "1.2. ", "1.3. "]
    assert [x[1] for x in state(doc) if x[0] == "BAB/Daftar Isi"] == ["", "", "", ""]


def test_setup_switches_own_document_to_numbers_knowingly(word, old_doc):
    doc = old_doc()
    word.Run("SK_SetTestChoice", "b")
    cursor_in_para(doc, I_BODY)
    run(word, "body.1")
    assert word.Run("SK_OwnNumbering")
    spec = json.dumps({"base": "umum", "presets": {"numbering": "desimal"}, "overrides": {}})
    word.Run("SK_SetTestAnswer", False)
    assert word.Run("SK_ApplySetupSafe", spec) is False             # declined: still own numbering
    assert word.Run("SK_OwnNumbering") and doc.Styles(-2).ListTemplate is None
    word.Run("SK_SetTestAnswer", True)
    assert word.Run("SK_ApplySetupSafe", spec) is True
    assert not word.Run("SK_OwnNumbering")
    cursor_in_para(doc, I_BAB4)
    run(word, "heading.1")
    assert doc.Paragraphs(4).Range.ListFormat.ListString == "BAB I"   # the empty Heading 1
    assert doc.Paragraphs(I_BAB4).Range.ListFormat.ListString == "BAB II"
    assert [x[1] for x in state(doc) if x[0] == "SubJudul 1"] == ["1.1. ", "1.2. ", "1.3. "]
    assert all(x[1] == "" for x in state(doc) if x[0] == "BAB/Daftar Isi")


def test_new_documents_are_not_asked(word, new_doc):
    n0 = asks(word)
    doc = new_doc()
    run(word, "heading.1")
    assert asks(word) == n0
    assert doc.Paragraphs(1).Range.ListFormat.ListString == "BAB I"


def test_dialog_form_texts(word, new_doc):
    new_doc(["x"])
    cap, remap, own, cancel, choice = word.Run("SK_FormProbe", "olddoc").split("|")
    assert remap == "Rapikan judul lama dulu (pratinjau)"
    assert own == "Pakai tanpa nomor judul otomatis"
    assert cancel == "Batal" and choice == "c"


def test_cover_only_document_is_numbered_without_the_dialog(word, new_doc):
    """Owner round 4: a cover typed before the first Ctrl+1 is not an old document with titles of its
    own; the dialog (whose choice b left Ctrl+1 without BAB I) is not shown, the title is numbered."""
    doc = new_doc(["TUGAS BIOTEKNOLOGI", "Disusun oleh: Nama Mahasiswa (123)", "UNIVERSITAS CONTOH", ""])
    n0 = asks(word)
    word.Run("SK_SetTestChoice", "b")              # the answer that would switch numbers off
    try:
        cursor_in_para(doc, 4)
        msg = run(word, "heading.1")
        assert "gagal" not in msg.lower(), msg
        assert asks(word) == n0
        assert not word.Run("SK_OwnNumbering")
        assert doc.Paragraphs(4).Range.ListFormat.ListString == "BAB I"
    finally:
        word.Run("SK_SetTestChoice", "")


def test_own_numbering_left_by_an_older_version_is_offered_once(word, new_doc):
    """Owner round 4: a document an older version left without automatic numbers asks once, on a
    title command, whether to turn them on; Yes numbers the titles made so far without doubling."""
    doc = new_doc(["BAB I PENDAHULUAN", "Latar Belakang", "Isi."])
    word.Run("SK_SetTestChoice", "b")
    try:
        cursor_in_para(doc, 1)
        run(word, "heading.1")
        cursor_in_para(doc, 2)
        run(word, "heading.2")
    finally:
        word.Run("SK_SetTestChoice", "")
    assert word.Run("SK_OwnNumbering")
    assert doc.Paragraphs(2).Range.ListFormat.ListString == ""     # choice b made now: not asked
    doc.Variables("SkripsiKit.NumbersAsked").Delete()              # as the older version left it
    word.Run("SK_SetTestAnswer", False)
    run(word, "heading.2")
    assert word.Run("SK_OwnNumbering")                              # No: stays without numbers
    assert doc.Variables("SkripsiKit.NumbersAsked").Value == "1"
    doc.Variables("SkripsiKit.NumbersAsked").Delete()
    word.Run("SK_SetTestAnswer", True)
    run(word, "heading.2")
    assert not word.Run("SK_OwnNumbering")
    p1 = doc.Paragraphs(1).Range
    assert p1.ListFormat.ListString == "BAB I"
    assert "BAB" not in p1.Text and "PENDAHULUAN" in p1.Text      # the typed "BAB I" is not doubled
    assert doc.Paragraphs(2).Range.ListFormat.ListString == "1.1"
    word.Run("SK_SetTestAnswer", False)                             # asked once: No now changes nothing
    run(word, "heading.2")
    assert not word.Run("SK_OwnNumbering")
