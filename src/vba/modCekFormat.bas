Attribute VB_Name = "modCekFormat"
Option Explicit

' "Cek Format" (action format.check), part 2: compares what the reader sees in the open document with the values
' of its guideline profile. modCekBaca reads the document, modCekHasil keeps the list and shows it.
'
' READ-ONLY CONTRACT: the check never changes the document: no text, format, style, field, bookmark, document
' variable, undo entry, selection or Saved flag. The profile comes from ProfileInForce, which writes nothing.
' WHEN UNSURE, NOTHING IS REPORTED: a false alarm costs a student more than a miss. What was left out is said in
' the notes: a fixed one for whole areas, counted ones for body paragraphs that could not be judged.

Private Const TOL_PAGE As Double = 1.45          ' points: 0.05 cm
Private Const TOL_INDENT As Double = 2.86        ' points: 0.1 cm
Private Const TOL_SIZE As Double = 0.51          ' points
Private Const TOL_LINES As Double = 0.04         ' lines
Private Const TOL_GAP As Double = 2              ' points between bibliography entries
Private Const PT_PER_CM As Double = 28.3464567
Private Const X_STYLES As String = "kutip quote kode code abstra pustaka bibliog referen sumber source keterangan " & _
    "caption judul sampul cover poin bullet number rumus equation persamaan tabel table gambar figure html macro toc"
Private Const EN_WORDS As String = " the of and in to is that for with as are by was this from which be an were on or it have has can not "

Private mpr As Object                            ' the profile
Private mBodyStyle As Object                     ' style name -> False when its text is never body text

Public Sub DoCekFormat()
    Dim doc As Document, wasSaved As Boolean, lErrNum As Long, sErrDesc As String, chosen As Boolean
    Set doc = ActiveDocument
    wasSaved = doc.Saved
    On Error GoTo Fail
    Set mpr = ProfileInForce(doc, chosen)
    Set gCekProfile = mpr
    CekBegin ShownName(mpr, "Umum"), chosen
    CekStage "sections"
    CekRead doc
    CekStage "body"
    CheckPages
    CheckBody
    CekStage "titles"
    CheckTitles
    CheckCaptions
    CheckPageNumbers
    CekStage "entries"
    CheckBiblio doc
    CekStage "notes"
    CheckNotes doc
    CekStage "toc"
    CheckToc doc
    CheckBlankPages doc
    CekForget
    CekKeepSaved doc, wasSaved
    CekShow doc
    Exit Sub
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    CekForget
    CekKeepSaved doc, wasSaved
    CekFailed
    Err.Raise lErrNum, "DoCekFormat", sErrDesc
End Sub

' Empty pages, in no guideline but the reader sees them first. The check never makes Word lay out pages, so it
' only names the sure ones: two page breaks with nothing between them. Hapus Halaman Kosong (modBlankPages)
' looks at the real pages and finds more.
Private Sub CheckBlankPages(ByVal doc As Document)
    Dim i As Long, k As Long, from As Long, brk As Long, t As String, parts As Variant
    from = -1                                        ' where the page began that is empty so far, -1 = none
    For i = 1 To gParaN
        If i > 1 Then If gPara(i).s <> gPara(i - 1).e Then from = -1           ' a table or a list between
        t = gPara(i).t
        If Right$(t, 1) = Chr$(12) Or Len(t) <> gPara(i).e - gPara(i).s Then   ' a section break; fields inside
            from = -1
        ElseIf InStr(t, Chr$(12)) = 0 Then
            If Not gPara(i).blank Then from = -1
        Else
            parts = Split(t, Chr$(12))
            brk = gPara(i).s
            For k = 0 To UBound(parts) - 1
                brk = brk + Len(parts(k)) + 1        ' just after this page break
                If from >= 0 And OnlyBlanks(parts(k)) Then
                    If ShowsNothing(doc.Range(from, brk)) Then AddDev "blankPage", "place", "", "", PlaceIn(doc.Range(from, brk))
                End If
                from = brk
            Next k
            If Not OnlyBlanks(parts(UBound(parts))) Then from = -1
        End If
    Next i
End Sub

' ---------- texts of values ----------

Private Function Cm(ByVal pt As Double) As String
    Cm = T("cek.v.cm", NumText(Round(pt / PT_PER_CM, 2)))
End Function

' cek.v.<what> or cek.v.<what>No.
Private Function YesNo(ByVal what As String, ByVal v As Boolean) As String
    If v Then YesNo = T("cek.v." & what) Else YesNo = T("cek.v." & what & "No")
End Function

Private Function AlignText(ByVal al As Long) As String
    Select Case al
        Case wdAlignParagraphLeft: AlignText = T("cek.v.left")
        Case wdAlignParagraphCenter: AlignText = T("cek.v.center")
        Case wdAlignParagraphRight: AlignText = T("cek.v.right")
        Case Else: AlignText = T("cek.v.justify")
    End Select
End Function

' Every way of justifying is one; onOneLine: justified looks like left on a title or a caption.
Private Function SameAlign(ByVal al As Long, ByVal want As Long, ByVal onOneLine As Boolean) As Boolean
    Dim justified As Boolean
    justified = Not (al = wdAlignParagraphLeft Or al = wdAlignParagraphCenter Or al = wdAlignParagraphRight)
    SameAlign = (al = want) Or (justified And (want = wdAlignParagraphJustify Or (onOneLine And want = wdAlignParagraphLeft)))
End Function

' ---------- paper and margins ----------

' a (points) equals b (cm).
Private Function Near(ByVal a As Double, ByVal b As Double) As Boolean
    Near = (Abs(a - b * PT_PER_CM) <= TOL_PAGE)
End Function

Private Function SamePaper(ByVal paper As String, ByVal w As Double, ByVal h As Double) As Boolean
    Dim pw As Double, ph As Double
    PaperCm paper, pw, ph
    SamePaper = Near(w, pw) And Near(h, ph)
    If SamePaper Then Exit Function
    Select Case UCase$(paper)                        ' the same paper under the sizes printer drivers give it
        Case "F4": SamePaper = Near(h, 33) And (Near(w, 21) Or Near(w, 21.59))
        Case "KUARTO": SamePaper = Near(w, 21.59) And Near(h, 27.94)
    End Select
End Function

Private Function PaperText(ByVal w As Double, ByVal h As Double) As String
    Dim n As Variant
    For Each n In Array("A4", "Letter", "Legal", "F4", "Kuarto", "B5", "A5")
        If SamePaper(CStr(n), w, h) Then PaperText = T("form.frmSetup.paper." & n): Exit Function
    Next n
    PaperText = T("cek.v.size", NumText(Round(w / PT_PER_CM, 1)), NumText(Round(h / PT_PER_CM, 1)))
End Function

' Every section. A landscape page turns the margins: SkripsiKit's way, Word's own way, or not at all (all three
' are used and no guideline rules it). Sections after the title LAMPIRAN hold scans and forms: not judged.
Private Sub CheckPages()
    Dim k As Long, paper As String, t1 As Double, b1 As Double, l1 As Double, r1 As Double, skipped As Long
    Dim turned As Boolean, wantLand As Boolean, mirror As Boolean
    paper = PStr(mpr, "page.paper", "A4")
    wantLand = (LCase$(PStr(mpr, "page.orientation", "portrait")) = "landscape")
    t1 = PNum(mpr, "page.margin.top", 4)
    b1 = PNum(mpr, "page.margin.bottom", 3)
    l1 = PNum(mpr, "page.margin.left", 4) + PNum(mpr, "page.margin.gutter", 0)       ' the reader sees the sum
    r1 = PNum(mpr, "page.margin.right", 3)
    For k = 1 To gSecN
        With gSec(k)
            If gAppendix >= 0 And .s >= gAppendix Then
                skipped = skipped + 1
            Else
                If Not SamePaper(paper, IIf(.land, .h, .w), IIf(.land, .w, .h)) Then
                    AddDev "paper", "section", PaperText(IIf(.land, .h, .w), IIf(.land, .w, .h)), T("form.frmSetup.paper." & paper), PlaceAt(.s)
                End If
                turned = (.land And Not wantLand)
                If Not turned Then
                    CheckMargins k, t1, b1, l1, r1
                ElseIf Not (MarginsAre(k, t1, b1, l1, r1) Or MarginsAre(k, r1, l1, t1, b1)) Then
                    CheckMargins k, l1, r1, b1, t1
                End If
            End If
        End With
    Next k
    mirror = gMirrored
    If mirror <> PBool(mpr, "page.margin.mirror", False) And Abs(l1 - r1) > 0.05 Then
        AddDev "mirror", "doc", YesNo("mirror", mirror), YesNo("mirror", Not mirror), PlaceAt(0)
    End If
    If skipped > 0 Then AddNote T("cek.note.lampiran", skipped)
End Sub

Private Function MarginsAre(ByVal k As Long, ByVal t1 As Double, ByVal b1 As Double, ByVal l1 As Double, ByVal r1 As Double) As Boolean
    MarginsAre = Near(gSec(k).m(1), t1) And Near(gSec(k).m(2), b1) And Near(gSec(k).m(3), l1) And Near(gSec(k).m(4), r1)
End Function

Private Sub CheckMargins(ByVal k As Long, ByVal t1 As Double, ByVal b1 As Double, ByVal l1 As Double, ByVal r1 As Double)
    Dim i As Long, want As Variant, ids As Variant
    want = Array(t1, b1, l1, r1)
    ids = Array("mTop", "mBottom", "mLeft", "mRight")
    For i = 0 To 3
        If Not Near(gSec(k).m(i + 1), want(i)) Then AddDev ids(i), "section", Cm(gSec(k).m(i + 1)), Cm(want(i) * PT_PER_CM), PlaceAt(gSec(k).s)
    Next i
End Sub

' ---------- line spacing ----------

' The spacing in lines; exact = True for "exactly / at least n pt" (then in points).
Private Function SpacingOf(ByVal rule As Long, ByVal ls As Single, ByRef exact As Boolean) As Double
    exact = False
    Select Case rule
        Case wdLineSpaceSingle: SpacingOf = 1
        Case wdLineSpace1pt5: SpacingOf = 1.5
        Case wdLineSpaceDouble: SpacingOf = 2
        Case wdLineSpaceMultiple: SpacingOf = PointsToLines(ls)
        Case Else
            SpacingOf = ls
            exact = True
    End Select
End Function

' True when a spacing is what "want" lines look like. A fixed height counts as the same when it is want lines of
' 12 pt, of the font size, or of the font's own line height (Times New Roman: 1.15 x size): all three are in use.
Private Function SameLines(ByVal rule As Long, ByVal ls As Single, ByVal size As Double, ByVal want As Double) As Boolean
    Dim exact As Boolean, v As Double
    v = SpacingOf(rule, ls, exact)
    If Not exact Then
        SameLines = (Abs(v - want) <= TOL_LINES)
        Exit Function
    End If
    If size = CEK_UNDEF Then size = PNum(mpr, "body.size", 12)
    If rule = wdLineSpaceAtLeast And v <= 1.15 * size + 0.6 Then
        SameLines = (Abs(want - 1) <= TOL_LINES)     ' the font's own height is more: single spacing
    Else
        SameLines = (Abs(v - 12 * want) <= 0.6 Or Abs(v - size * want) <= 0.6 Or Abs(v - 1.15 * size * want) <= 0.6)
    End If
End Function

Private Function LinesText(ByVal rule As Long, ByVal ls As Single) As String
    Dim exact As Boolean
    LinesText = NumText(Round(SpacingOf(rule, ls, exact), 2))
    If exact Then LinesText = T("cek.v.exact", LinesText)
End Function

' ---------- body text ----------

Private Function IsBodyStyle(ByVal sn As String) As Boolean
    Dim w As Variant, ok As Boolean
    If Not mBodyStyle.Exists(sn) Then
        ok = (sn <> ST_SUBTITLE)
        For Each w In Split(X_STYLES, " ")
            If InStr(1, sn, w, vbTextCompare) > 0 Then ok = False: Exit For
        Next w
        mBodyStyle(sn) = ok
    End If
    IsBodyStyle = mBodyStyle(sn)
End Function

' The quotation from the first character on is most of the paragraph.
Private Function IsQuoted(ByVal c As String) As Boolean
    Dim q As Variant, j As Long
    Select Case AscW(c)
        Case 34, 39, 171, 8216, 8220
            For Each q In Array(34, 39, 187, 8217, 8221)
                If InStrRev(c, ChrW$(q)) > j Then j = InStrRev(c, ChrW$(q))
            Next q
            IsQuoted = (j > Len(c) * 0.6)
    End Select
End Function

' "Sumber: ...", "Informan 1: ...", "H1: ...": a label, a definition or a transcript, not running text.
Private Function HasLabel(ByVal c As String) As Boolean
    Dim j As Long
    j = InStr(c, ": ")                               ' with a space: not the page of a citation (2019:45)
    If j > 1 And j <= 30 Then HasLabel = (UBound(Split(Trim$(Left$(c, j - 1)), " ")) <= 3)
End Function

' Starts like running text: a letter, a digit, a quotation mark or a bracket; not a bullet typed by hand.
Private Function StartsAsText(ByVal c As String) As Boolean
    Dim ch As String
    ch = Left$(c, 1)
    StartsAsText = (UCase$(ch) <> LCase$(ch)) Or InStr("0123456789""'([", ch) > 0 Or AscW(ch) = 8220 Or AscW(ch) = 8216
End Function

' "B" = running text to compare, "?" = perhaps running text, "" = something else.
Private Function BodyKind(ByVal i As Long, ByVal preset As String, ByVal firstCm As Double) As String
    Dim k As Long, ok As Boolean
    With gPara(i)
        If Len(.c) < CEK_BODY_MIN Or .isList Or .pic Or .skip Or .lvl > 0 Or .head > 0 Or Len(.cap) > 0 Then Exit Function
        If .it = True Or .b = True Then Exit Function            ' a quotation, a verse, a hypothesis
        If .fi < -TOL_INDENT Then Exit Function                  ' a typed list with a hanging indent
        If Not IsBodyStyle(.sn) Or IsCodeFont(.fn) Then Exit Function
        If InStr(2, .t, vbTab) > 0 Or InStr(.t, Chr$(11)) > 0 Then Exit Function      ' the first may be the indent
        If ParseManualNumber(.c) <> "NONE|0|0" Or Not StartsAsText(.c) Then Exit Function
        If .c Like "*[" & ChrW$(&H600) & "-" & ChrW$(&H6FF) & "]*" Then Exit Function      ' Arabic
        If .c Like "#[A-Za-z]*" Or .c Like "##[A-Za-z]*" Then Exit Function       ' a typed footnote
        If IsQuoted(.c) Or HasLabel(.c) Then Exit Function
        BodyKind = "?"
        If .al = wdAlignParagraphCenter Or .al = wdAlignParagraphRight Then Exit Function
        If Abs(.ri - CmToPt(PNum(mpr, "bodyIndent.Normal.right", 0))) > TOL_INDENT Then Exit Function
        ok = IndentIs(i, PNum(mpr, "bodyIndent.Normal.left", 0))
        If .sn Like ST_BODY_PREFIX & "[1-9]" Then
            ok = ok Or IndentIs(i, PNum(mpr, "bodyIndent." & .sn & ".left", TextPos(preset, CLng(Right$(.sn, 1)), firstCm)))
        ElseIf PStr(mpr, "body.underHeading", "margin") = "headingText" Then
            For k = 2 To 6
                ok = ok Or IndentIs(i, TextPos(preset, k, firstCm))
            Next k
        End If
        If ok Then BodyKind = "B"                                ' any other left indent: a quotation or a point
    End With
End Function

Private Function IndentIs(ByVal i As Long, ByVal wantCm As Double) As Boolean
    IndentIs = (Abs(gPara(i).li - CmToPt(wantCm)) <= TOL_INDENT)
End Function

' Share of common English words: running English has them everywhere, Indonesian never.
Private Function IsEnglish(ByVal c As String) As Boolean
    Dim w As Variant, n As Long, hits As Long
    For Each w In Split(LCase$(c), " ")
        If Len(w) > 0 Then
            n = n + 1
            If InStr(EN_WORDS, " " & w & " ") > 0 Then hits = hits + 1
        End If
    Next w
    IsEnglish = (hits >= 3 And hits >= 0.15 * n)
End Function

' A thesis written in English: then English paragraphs are its body text, not quotations.
Private Function IsEnglishDocument() As Boolean
    Dim i As Long, n As Long, hits As Long
    For i = 1 To gParaN
        If gPara(i).zone = "B" And Len(gPara(i).c) >= CEK_BODY_MIN Then
            n = n + 1
            If IsEnglish(gPara(i).c) Then hits = hits + 1
            If n = 30 Then Exit For
        End If
    Next i
    IsEnglishDocument = (hits * 2 > n)
End Function

Private Sub CheckBody()
    Dim i As Long, k As String, wantFont As String, wantSize As Double, wantLines As Double, wantAl As Long, firstCm As Double
    Dim normalFirst As Double, first As Double, preset As String, after As Boolean, lastCut As Long, enDoc As Boolean
    Dim ln As Boolean, al As Boolean, fn As Boolean, fz As Boolean, ind As Boolean, n As Long, unsure As Long, mixed As Long
    Set mBodyStyle = CreateObject("Scripting.Dictionary")
    preset = PStr(mpr, "numbering.preset", "desimal")
    wantFont = PStr(mpr, "body.font", "Times New Roman")
    wantSize = PNum(mpr, "body.size", 12)
    wantLines = PNum(mpr, "body.lineSpacing", 1.5)
    wantAl = AlignOf(PStr(mpr, "body.align", "justify"))
    firstCm = PNum(mpr, "body.firstLineIndent", 1.27)
    normalFirst = PNum(mpr, "bodyIndent.Normal.firstLine", firstCm)
    enDoc = IsEnglishDocument()
    For i = 1 To gParaN
        With gPara(i)
            If Not .blank Then
                If .cut <> lastCut Then after = False            ' a table or a list lies in between
                lastCut = .cut
                k = ""
                If .zone = "B" Then k = BodyKind(i, preset, firstCm)
                If k = "B" Then
                    first = normalFirst
                    If .sn Like ST_BODY_PREFIX & "[1-9]" Then first = PNum(mpr, "bodyIndent." & .sn & ".firstLine", first)
                    fn = (Len(.fn) > 0 And StrComp(Left$(.fn, Len(wantFont)), wantFont, vbTextCompare) <> 0)
                    fz = (.fz <> CEK_UNDEF And Abs(.fz - wantSize) > TOL_SIZE)
                    ln = Not SameLines(.rule, .ls, .fz, wantLines)
                    al = Not SameAlign(.al, wantAl, False)
                    ind = (Abs(.fi - CmToPt(first)) > TOL_INDENT)
                    ' an indent typed with Tab or spaces looks right; after a list, a quotation, a table or a
                    ' formula the paragraph may go on without one
                    If Left$(.t, 1) = vbTab Or Left$(.t, 3) = "   " Then ind = False
                    If Not after And Abs(.fi) <= TOL_INDENT Then ind = False
                    If (fn Or fz Or ln Or al Or ind) And Not enDoc Then If IsEnglish(.c) Then k = "?"
                End If
                If k = "B" Then
                    n = n + 1
                    If Len(.fn) = 0 Or .fz = CEK_UNDEF Then mixed = mixed + 1
                    If fn Then AddDev "bodyFont", "para", .fn, wantFont, PlaceOf(i)
                    If fz Then AddDev "bodySize", "para", NumText(.fz), NumText(wantSize), PlaceOf(i)
                    If ln Then AddDev "bodyLines", "para", LinesText(.rule, .ls), NumText(wantLines), PlaceOf(i)
                    If al Then AddDev "bodyAlign", "para", AlignText(.al), AlignText(wantAl), PlaceOf(i)
                    If ind Then AddDev "bodyIndent", "para", Cm(.fi), Cm(first * PT_PER_CM), PlaceOf(i)
                ElseIf k = "?" Then
                    unsure = unsure + 1
                End If
                after = (k = "B" Or .head > 0)
            End If
        End With
    Next i
    CekBodyCount n
    If unsure > 0 Then AddNote T("cek.note.unsure", unsure)
    If mixed > 0 Then AddNote T("cek.note.mixed", mixed)
    If gFirstChapter < 0 Then
        AddNote T("cek.note.noChapter")
    ElseIf n = 0 Then
        AddNote T("cek.note.noBody")
    End If
End Sub

' ---------- titles ----------

' A title all in italics is often a foreign term ("Balanced Scorecard"): half its words in the English list.
Private Function IsForeignTitle(ByVal c As String) As Boolean
    Dim en As Object, w As Variant, n As Long, hits As Long
    Set en = EydEnglish()
    For Each w In Split(LCase$(Replace(Replace(c, "-", " "), ",", " ")), " ")
        If Len(w) > 2 And Not w Like "*[!a-z]*" Then
            n = n + 1
            If en.Exists(w) Then hits = hits + 1
        End If
    Next w
    IsForeignTitle = (en.Count = 0 Or hits * 2 >= n)              ' no list: unsure
End Function

' More small letters than capitals.
Private Function IsSmallLetters(ByVal c As String) As Boolean
    Dim j As Long, ch As String, n As Long
    For j = 1 To Len(c)
        ch = Mid$(c, j, 1)
        If ch <> UCase$(ch) Then
            n = n + 1
        ElseIf ch <> LCase$(ch) Then
            n = n - 1
        End If
    Next j
    IsSmallLetters = (n > 0)
End Function

Private Sub CheckTitles()
    Dim i As Long, lv As Long, k As String, wantAl As Long, want As Boolean, size As Double, ownNumbers As Boolean
    ownNumbers = (PStr(mpr, "numbering.preset", "desimal") = "tanpa-nomor")
    For i = 1 To gParaN
        lv = gPara(i).head
        If lv > 0 And gPara(i).zone = "B" Then
            k = "headings." & lv & "."
            With gPara(i)
                size = PNum(mpr, k & "size", 12)
                If .fz <> CEK_UNDEF And Abs(.fz - size) > TOL_SIZE Then AddDev "headSize", "title", NumText(.fz), NumText(size), PlaceOf(i), lv
                want = PBool(mpr, k & "bold", True)
                If .b <> CEK_UNDEF And (.b = True) <> want Then AddDev "headBold", "title", YesNo("bold", Not want), YesNo("bold", want), PlaceOf(i), lv
                want = PBool(mpr, k & "italic", False)
                If .it <> CEK_UNDEF And (.it = True) <> want Then
                    If Not want Then want = IsForeignTitle(.c)
                    If (.it = True) <> want Then AddDev "headItalic", "title", YesNo("italic", Not want), YesNo("italic", want), PlaceOf(i), lv
                End If
                wantAl = AlignOf(PStr(mpr, k & "align", "left"))
                If Not SameAlign(.al, wantAl, True) Then AddDev "headAlign", "title", AlignText(.al), AlignText(wantAl), PlaceOf(i), lv
                If PBool(mpr, k & "capsInGuide", False) And IsSmallLetters(.c) Then
                    If Not CekAllCaps(i) Then AddDev "headCaps", "title", YesNo("caps", False), YesNo("caps", True), PlaceOf(i), lv
                End If
                If .typed And Not ownNumbers Then AddDev "headTyped", "title", YesNo("auto", False), YesNo("auto", True), PlaceOf(i)
            End With
        End If
    Next i
End Sub

' ---------- captions ----------

' Above or below is judged only when a table (for "Tabel") or a picture (for "Gambar") stands right beside the
' caption on one side and neither on the other.
Private Sub CheckCaptions()
    Dim i As Long, wantAl As Long, wantAbove As Boolean, before As Boolean, after As Boolean, isTable As Boolean
    wantAl = AlignOf(PStr(mpr, "captions.align", "center"))
    For i = 1 To gParaN
        With gPara(i)
            If Len(.cap) > 0 And Not .skip Then
                If Not CekHasSeq(i) Then AddDev "capTyped", "caption", YesNo("auto", False), YesNo("auto", True), PlaceOf(i)
                If Not SameAlign(.al, wantAl, True) Then AddDev "capAlign", "caption", AlignText(.al), AlignText(wantAl), PlaceOf(i)
                isTable = (.cap = "table")
                wantAbove = isTable Or (PStr(mpr, "captions.figurePosition", "below") = "above")
                before = TableNext(i, -1) Or PictureNext(i, -1)
                after = TableNext(i, 1) Or PictureNext(i, 1)
                If before <> after And after <> wantAbove Then
                    If TableNext(i, IIf(after, 1, -1)) = isTable Then
                        AddDev IIf(isTable, "capTable", "capFigure"), "caption", YesNo("above", after), YesNo("above", wantAbove), PlaceOf(i)
                    End If
                End If
            End If
        End With
    Next i
End Sub

' ---------- bibliography ----------

Private Function HasYear(ByVal c As String) As Boolean
    HasYear = (c Like "*[12][0-9][0-9][0-9]*") Or InStr(c, "n.d.") > 0 Or InStr(c, "t.t.") > 0
End Function

Private Sub CheckBiblio(ByVal doc As Document)
    Dim z As Variant, it As Variant, para As Paragraph, r As Range, pf As ParagraphFormat, hang As Double, lines As Double, gap As Double
    Dim autos As Boolean, n As Long, yearless As Long, prevEnd As Long, prevAfter As Double, dist As Double, prevAt As Variant, closed As Object, sn As String, st As Style
    hang = CmToPt(PNum(mpr, "bibliography.hanging", 1.27))
    lines = PNum(mpr, "bibliography.lineSpacing", 1)
    gap = PNum(mpr, "bibliography.spaceAfter", 12)
    If gBiblio.Count = 0 Then AddNote T("cek.note.noBiblio")
    Set closed = CreateObject("Scripting.Dictionary")            ' styles that hide the gap: not judged
    For Each z In gBiblio
        prevEnd = -1
        If z(3).Count > 0 Then                                   ' 12 ms per read in a visible Word: asked once
            Set pf = doc.Range(z(3)(1).Range.Start, z(3)(z(3).Count).Range.End).ParagraphFormat
            autos = (pf.SpaceBeforeAuto <> 0 Or pf.SpaceAfterAuto <> 0)
        End If
        For Each it In z(3)
            n = n + 1
            BusyBreathe n
            Set para = it
            Set r = para.Range
            If Not HasYear(r.Text) Then                          ' an instruction or a verse, not surely an entry
                yearless = yearless + 1
                GoTo NextEntry
            End If
            Set pf = para.Format
            Set st = para.Style
            sn = st.NameLocal
            If Not closed.Exists(sn) Then closed(sn) = st.NoSpaceBetweenParagraphsOfSameStyle
            If Not SameLines(pf.LineSpacingRule, pf.LineSpacing, r.Font.Size, lines) Then
                AddDev "bibLines", "entry", LinesText(pf.LineSpacingRule, pf.LineSpacing), NumText(lines), PlaceIn(r)
            End If
            If Abs(-pf.FirstLineIndent - hang) > TOL_INDENT Then
                If r.End - r.Start >= CEK_BODY_MIN Then          ' one line: nothing to see
                    If NumberKind(para, hang) = NUM_NONE Then AddDev "bibHang", "entry", Cm(IIf(pf.FirstLineIndent < 0, -pf.FirstLineIndent, 0)), Cm(hang), PlaceIn(r)
                End If
            End If
            ' an empty line in between: the gap is typed, not judged
            If autos Then If pf.SpaceBeforeAuto <> 0 Then prevEnd = -1
            If prevEnd = r.Start And Not closed(sn) And prevAfter >= 0 Then
                dist = prevAfter + pf.SpaceBefore
                If Abs(dist - gap) > TOL_GAP Then AddDev "bibGap", "entry", NumText(Round(dist, 1)), NumText(gap), PlaceAt(prevAt)
            End If
            prevEnd = r.End
            prevAt = r.Start
            prevAfter = pf.SpaceAfter
            If autos Then If pf.SpaceAfterAuto <> 0 Then prevAfter = -1
NextEntry:
        Next it
    Next z
    If yearless > 0 Then AddNote T("cek.note.noYear", yearless)
End Sub

' ---------- footnotes ----------

Private Sub CheckNotes(ByVal doc As Document)
    Dim story As Range, para As Paragraph, want As Double, v As Single, n As Long, mixed As Long
    If doc.Footnotes.Count = 0 Then Exit Sub
    want = PNum(mpr, "footnote.size", 10)
    Set story = doc.StoryRanges(wdFootnotesStory)
    If Abs(story.Font.Size - want) > TOL_SIZE Then               ' also when mixed
        For Each para In story.Paragraphs
            n = n + 1
            BusyBreathe n
            v = para.Range.Font.Size
            If v = CEK_UNDEF Then
                mixed = mixed + 1
            ElseIf Abs(v - want) > TOL_SIZE Then
                If Not IsBlankPara(para) Then AddDev "noteSize", "note", NumText(v), NumText(want), PlaceIn(para.Range, "f")
            End If
        Next para
    End If
    If mixed > 0 Then AddNote T("cek.note.mixedNotes", mixed)
    CheckNoteNumbers doc
End Sub

' The number the first footnote of every chapter shows (Word's rules: see modFootnotes).
Private Sub CheckNoteNumbers(ByVal doc As Document)
    Dim c As Long, k As Long, a As Long, b As Long, ref As Long, before As Long, shown As Long, found As String, perChap As Boolean
    Dim notes As Object
    perChap = FootnotesPerChapter(mpr)
    For c = 1 To gChapters.Count
        BusyBreathe c
        a = gPara(gChapters(c)).s
        If c < gChapters.Count Then
            b = gPara(gChapters(c + 1)).s
        ElseIf gBack >= 0 Then
            b = gBack
        Else
            b = doc.Content.End
        End If
        Set notes = doc.Range(a, b).Footnotes
        If notes.Count > 0 Then
            ref = notes(1).Reference.Start
            before = doc.Range(0, ref).Footnotes.Count
            k = SectionAt(ref)
            Select Case gSec(k).noteRule
                Case "eachPage": shown = 0
                Case "eachSect": shown = 1 + doc.Range(gSec(k).s, ref).Footnotes.Count
                Case Else: shown = gSec(k).noteStart + before
            End Select
            found = ""
            If shown = 0 Then
                found = "notePage"
            ElseIf perChap And shown <> 1 Then
                found = "noteOn"
            ElseIf Not perChap And shown = 1 And before > 0 Then
                found = "noteChapter"
            End If
            If Len(found) > 0 Then
                AddDev "noteRestart", "chapter", T("cek.v." & found), T(IIf(perChap, "cek.v.noteChapter", "cek.v.noteOn")), PlaceAt(ref)
            End If
        End If
    Next c
End Sub

Private Function SectionAt(ByVal pos As Long) As Long
    For SectionAt = gSecN To 2 Step -1
        If gSec(SectionAt).s <= pos Then Exit Function
    Next SectionAt
End Function

' ---------- page numbers ----------

Private Function PosText(ByVal pos As String) As String
    If pos = "none" Then PosText = T("cek.v.none") Else PosText = PositionLabel(pos, mpr)
End Function

' A front title whose page surely carries a number; 0 = none.
Private Function FrontTitle() As Long
    Dim i As Long
    For i = 1 To gParaN
        If gPara(i).zone <> "F" Then Exit For
        If gPara(i).non Then
            Select Case UCase$(gPara(i).c)
                Case "DAFTAR ISI", "KATA PENGANTAR", "PRAKATA", "ABSTRAK", "DAFTAR TABEL", "DAFTAR GAMBAR"
                    FrontTitle = i
                    Exit Function
            End Select
        End If
    Next i
End Function

Private Sub CheckNumberStyle(ByVal kind As String, ByVal k As Long, ByVal want As String, ByVal place As Variant)
    If gSec(k).fmt <> "?" And gSec(k).fmt <> want Then AddDev kind, "section", StyleLabel(gSec(k).fmt), StyleLabel(want), place
End Sub

Private Sub CheckPageNumbers()
    Dim k As Long, j As Long, all As String, frontShown As Boolean, frontAt As Long, it As Variant, pos As String
    Dim frontPos As String, frontFmt As String, bodyPos As String, bodyFmt As String, chapPos As String
    For k = 1 To gSecN
        all = all & Join(gSec(k).pos, " ") & " "
    Next k
    If InStr(all, "?") > 0 Then AddNote T("cek.note.pagesUnknown")
    If Not (all Like "*top*" Or all Like "*bottom*") Then
        If InStr(all, "?") = 0 Then AddNote T("cek.note.noPages")
        Exit Sub
    End If
    If gFirstChapter < 0 Then AddNote T("cek.note.pagesNoChapter"): Exit Sub
    frontPos = PStr(mpr, "pageNumbers.front.position", "bottomCenter")
    frontFmt = PStr(mpr, "pageNumbers.front.style", "lowerRoman")
    bodyPos = PStr(mpr, "pageNumbers.body.position", "topRight")
    bodyFmt = PStr(mpr, "pageNumbers.body.style", "arabic")
    chapPos = PStr(mpr, "pageNumbers.body.chapterFirstPage", "bottomCenter")
    frontAt = FrontTitle()
    For k = 1 To gSecN
        pos = gSec(k).pos(1)
        If gSec(k).e <= gFirstChapter Then
            If pos <> "none" Then frontShown = True
            If gSec(k).first And gSec(k).pos(2) = "none" Then    ' a cover of one page never shows that number
                If Not PageBetween(gSec(k).s, gSec(k).e - 1) Then pos = "?"
            End If
            If pos <> "none" And pos <> "?" Then
                CheckNumberStyle "pageFrontStyle", k, frontFmt, PlaceAt(gSec(k).s)
                If pos <> frontPos And Not gSec(k).land Then AddDev "pageFrontPos", "section", PosText(pos), PosText(frontPos), PlaceAt(gSec(k).s)
            End If
        ElseIf (gBack < 0 Or gSec(k).s < gBack) And pos <> "?" Then
            If pos <> "none" Then
                CheckNumberStyle "pageBodyStyle", k, bodyFmt, PlaceAt(gSec(k).s)
                If frontAt > 0 And gSec(k).s < gFirstChapter Then
                    If gPara(frontAt).s >= gSec(k).s Then        ' the front matter shares the section of BAB I
                        frontShown = True
                        CheckNumberStyle "pageFrontStyle", k, frontFmt, PlaceOf(frontAt)
                    End If
                End If
            End If
            ' a plain number on a turned page: its place is not judged; even pages may carry the mirrored one
            If pos <> bodyPos And Not gSec(k).land And Not (gOddEven And gSec(k).pos(3) = bodyPos) Then
                AddDev "pageBodyPos", "section", PosText(pos), PosText(bodyPos), PlaceAt(gSec(k).s)
            End If
        End If
    Next k
    If frontAt > 0 And Not frontShown Then AddDev "pageFrontNone", "doc", T("cek.v.none"), StyleLabel(frontFmt), PlaceOf(frontAt)
    For Each it In gChapters
        k = SectionAt(gPara(it).s)
        pos = gSec(k).pos(1)
        If gSec(k).first Then
            j = Neighbour(it, -1)
            If j > 0 Then If gPara(j).s < gSec(k).s Then j = 0
            If j = 0 And Not TableBetween(gSec(k).s, gPara(it).s) Then
                pos = gSec(k).pos(2)                             ' the title opens the section: its first page
            ElseIf Not PageBetween(gSec(k).s, gPara(it).s) Then
                pos = "?"                                        ' text before it, perhaps on the same page
            End If
        End If
        If pos <> "?" And pos <> chapPos And Not (gOddEven And gSec(k).pos(3) = chapPos) Then
            AddDev "pageChapter", "chapter", PosText(pos), PosText(chapPos), PlaceOf(it)
        End If
    Next it
End Sub

' ---------- table of contents ----------

Private Sub CheckToc(ByVal doc As Document)
    Dim x As TableOfContents, f As TableOfFigures, i As Long, j As Long, titleAt As Long
    For Each x In doc.TablesOfContents
        CheckTocErrors x.Range
    Next x
    For Each f In doc.TablesOfFigures
        CheckTocErrors f.Range
    Next f
    If doc.TablesOfContents.Count > 0 Then Exit Sub
    For i = 1 To gParaN
        If gPara(i).non And UCase$(gPara(i).c) = "DAFTAR ISI" Then titleAt = i: Exit For
    Next i
    If titleAt > 0 Then
        j = titleAt
        For i = 1 To 2                                           ' perhaps "Halaman" above the first line
            If TableNext(j, 1) Then AddNote T("cek.note.tocTyped"): Exit Sub
            j = Neighbour(j, 1)
            If j = 0 Then Exit For
            If TocLine(gPara(j).c) Then AddNote T("cek.note.tocTyped"): Exit Sub
        Next i
        AddDev "tocMissing", "doc", "", "", PlaceOf(titleAt)
    ElseIf gChapters.Count >= 3 And PStr(mpr, "docType", "skripsi") = "skripsi" Then
        AddDev "tocMissing", "doc", "", "", PlaceOf(gChapters(1))
    Else
        AddNote T("cek.note.noToc")                              ' one chapter in its own file, a short paper
    End If
End Sub

' "Error! Bookmark not defined." in Word's own language where the page number belongs, or a list Word found
' nothing for.
Private Sub CheckTocErrors(ByVal r As Range)
    Dim para As Paragraph, w As Variant, n As Long, t As String
    t = NewReader(r).Text
    If InStr(t, "! ") = 0 And InStr(t, "No table of ") = 0 Then Exit Sub
    For Each para In r.Paragraphs
        n = n + 1
        BusyBreathe n
        t = NewReader(para.Range).Text
        For Each w In Array("Error! ", "Kesalahan! ", "Galat! ", "No table of contents entries", "No table of figures entries")
            If InStr(1, t, w, vbTextCompare) > 0 Then AddDev "tocError", "line", "", "", PlaceIn(para.Range): Exit For
        Next w
    Next para
End Sub
