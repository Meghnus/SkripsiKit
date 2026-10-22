Attribute VB_Name = "modPageNum"
Option Explicit

Private Const HF_PRIMARY As Long = 1
Private Const HF_FIRST As Long = 2
Private Const HF_EVEN As Long = 3

' ---------- primitives ----------

Public Sub UnlinkSection(ByVal sec As Section)
    Dim i As Long
    If sec.Index = 1 Then Exit Sub
    For i = 1 To 3
        sec.Headers(i).LinkToPrevious = False
        sec.Footers(i).LinkToPrevious = False
    Next i
End Sub

Public Function HasPageField(ByVal r As Range) As Boolean
    Dim f As Field
    For Each f In r.Fields
        If f.Type = wdFieldPage Then HasPageField = True: Exit Function
    Next f
End Function

Private Function IsBlankText(ByVal s As String) As Boolean
    s = Replace(s, vbCr, "")
    s = Replace(s, vbTab, "")
    s = Replace(s, " ", "")
    s = Replace(s, Chr$(160), "")
    s = Replace(s, Chr$(11), "")
    s = Replace(s, Chr$(7), "")
    IsBlankText = (Len(s) = 0)
End Function

' Paragraph that carries the first PAGE field of a story (Nothing if none).
Private Function FieldPara(ByVal r As Range) As Paragraph
    Dim f As Field
    For Each f In r.Fields
        If f.Type = wdFieldPage Then Set FieldPara = f.Code.Paragraphs(1): Exit Function
    Next f
End Function

' Remove our PAGE fields. The paragraph that carried the number is left in place (empty): deleting
' paragraph marks inside header/footer stories makes Word persist "show field codes" on exit, and
' PutPageNumber re-uses that trailing empty paragraph, so repeated runs never add paragraphs.
Private Sub RemovePageFields(ByVal r As Range)
    Dim i As Long
    For i = r.Fields.Count To 1 Step -1
        If r.Fields(i).Type = wdFieldPage Then r.Fields(i).Delete
    Next i
End Sub

Public Sub ClearSectionNumbers(ByVal sec As Section)
    Dim i As Long
    UnlinkSection sec
    For i = 1 To 3
        RemovePageFields sec.Headers(i).Range
        RemovePageFields sec.Footers(i).Range
    Next i
End Sub

' The number lives in its own paragraph; user text in the header/footer is never reformatted.
' Returns the range of that paragraph (including its mark).
Private Function DedicatedPara(ByVal hf As HeaderFooter) As Range
    Dim r As Range, lastR As Range, cleanable As Boolean, n As Long
    Set r = hf.Range
    On Error Resume Next
    cleanable = (hf.Shapes.Count = 0 And r.InlineShapes.Count = 0)   ' anchors in blank text must survive
    If Err.Number <> 0 Then cleanable = False
    On Error GoTo 0
    n = r.Paragraphs.Count
    If n = 1 And IsBlankText(r.Text) Then
        Set lastR = r.Paragraphs(1).Range
    ElseIf n > 1 Then
        Set lastR = r.Paragraphs(n).Range
        If Not (IsBlankText(lastR.Text) And lastR.Fields.Count = 0) Then Set lastR = Nothing
    End If
    If lastR Is Nothing Then
        hf.Range.InsertParagraphAfter
        Set r = hf.Range
        Set lastR = r.Paragraphs(r.Paragraphs.Count).Range
    ElseIf cleanable And Len(lastR.Text) > 1 Then
        lastR.MoveEnd wdCharacter, -1
        lastR.Delete
        Set r = hf.Range
        Set lastR = r.Paragraphs(r.Paragraphs.Count).Range
    End If
    Set DedicatedPara = lastR
End Function

Public Sub PutPageNumber(ByVal sec As Section, ByVal hf As Long, ByVal position As String)
    Dim target As HeaderFooter, pr As Range, r As Range
    RemovePageFields sec.Headers(hf).Range
    RemovePageFields sec.Footers(hf).Range
    If position = "none" Then Exit Sub
    If Left$(position, 3) = "top" Then Set target = sec.Headers(hf) Else Set target = sec.Footers(hf)
    Set pr = DedicatedPara(target)
    Select Case position
        Case "topRight", "bottomRight": pr.ParagraphFormat.Alignment = wdAlignParagraphRight
        Case "topLeft", "bottomLeft": pr.ParagraphFormat.Alignment = wdAlignParagraphLeft
        Case Else: pr.ParagraphFormat.Alignment = wdAlignParagraphCenter
    End Select
    pr.ParagraphFormat.FirstLineIndent = 0
    pr.ParagraphFormat.LeftIndent = 0
    Set r = pr.Duplicate
    r.Collapse wdCollapseStart
    r.Fields.Add r, wdFieldPage
End Sub

Public Sub SetNumbering(ByVal sec As Section, ByVal style As String, ByVal restart As Boolean)
    With sec.Headers(HF_PRIMARY).PageNumbers
        If style = "lowerRoman" Then
            .NumberStyle = wdPageNumberStyleLowercaseRoman
        Else
            .NumberStyle = wdPageNumberStyleArabic
        End If
        .IncludeChapterNumber = False
        .RestartNumberingAtSection = restart
        If restart Then .StartingNumber = 1
    End With
End Sub

Private Sub NumberCurrentSection(ByVal style As String, ByVal position As String)
    Dim sec As Section
    Set sec = Selection.Sections(1)
    UnlinkSection sec
    sec.PageSetup.DifferentFirstPageHeaderFooter = False
    ClearSectionNumbers sec
    PutPageNumber sec, HF_PRIMARY, position
    SetNumbering sec, style, True
End Sub

' ---------- actions on the current section ----------

Public Sub DoSectionBreak()
    Selection.Collapse wdCollapseStart
    Selection.InsertBreak wdSectionBreakNextPage
    UnlinkSection Selection.Sections(1)
End Sub

Public Sub DoPageRoman()
    NumberCurrentSection "lowerRoman", PStr(GetDocProfile(ActiveDocument), "pageNumbers.front.position", "bottomCenter")
End Sub

Public Sub DoPageArabic(ByVal position As String)
    NumberCurrentSection "arabic", position
End Sub

Public Sub DoTogglePosition()
    Dim sec As Section, pos As String
    Set sec = Selection.Sections(1)
    UnlinkSection sec
    If HasPageField(sec.Headers(HF_PRIMARY).Range) Then pos = "bottomCenter" Else pos = "topRight"
    PutPageNumber sec, HF_PRIMARY, pos
End Sub

Public Sub DoPageClear()
    Dim sec As Section
    Set sec = Selection.Sections(1)
    ClearSectionNumbers sec
    sec.PageSetup.DifferentFirstPageHeaderFooter = False
End Sub

Public Sub DoPageContinue(ByVal restart As Boolean)
    With Selection.Sections(1).Headers(HF_PRIMARY).PageNumbers
        .RestartNumberingAtSection = restart
        If restart Then .StartingNumber = 1
    End With
End Sub

' ---------- chapter detection ----------

Public Function ChapterParagraphs(ByVal doc As Document) As Collection
    Dim c As New Collection, para As Paragraph, h1 As String
    h1 = doc.Styles(wdStyleHeading1).NameLocal
    For Each para In doc.Paragraphs
        If ParaStyleName(para) = h1 Then c.Add para
    Next para
    Set ChapterParagraphs = c
End Function

Public Function TitleParagraphs(ByVal doc As Document) As Collection
    Dim c As New Collection, para As Paragraph, h1 As String, nm As String
    h1 = doc.Styles(wdStyleHeading1).NameLocal
    For Each para In doc.Paragraphs
        nm = ParaStyleName(para)
        If nm = h1 Then
            c.Add para
        ElseIf nm = ST_NONCHAPTER Then
            If Not IsBlankPara(para) Then c.Add para         ' an empty title paragraph is not a title (B11)
        End If
    Next para
    Set TitleParagraphs = c
End Function

Public Function SK_TitleListText() As String
    Dim codesHidden As Boolean
    Dim c As Collection, i As Long, para As Paragraph, kind As String, t As String, out As String
    On Error GoTo Fail
    codesHidden = HideFieldCodes()
    FailPoint "titlelist"
    Set c = TitleParagraphs(ActiveDocument)
    For i = 1 To c.Count
        Set para = c(i)
        If ParaStyleName(para) = ST_NONCHAPTER Then kind = "NONBAB" Else kind = "BAB"
        t = Replace(Replace(para.Range.Text, Chr$(11), " "), vbCr, "")
        t = Trim$(t)
        If kind = "BAB" Then
            On Error Resume Next
            If Len(para.Range.ListFormat.ListString) > 0 Then t = para.Range.ListFormat.ListString & " " & t
            On Error GoTo Fail
        End If
        t = Left$(t, 70)
        If Len(out) > 0 Then out = out & vbLf
        out = out & i & "|" & kind & "|" & t
    Next i
    SK_TitleListText = out
Done:
    RestoreFieldCodes codesHidden
    Exit Function
Fail:
    WriteLog "ERROR SK_TitleListText err=" & Err.Number & " " & Err.Description
    SK_TitleListText = ""
    Resume Done
End Function

' A paragraph holding only blanks and manual page breaks (Ctrl+Enter), no field, picture or shape.
Private Function IsBreakFiller(ByVal para As Paragraph) As Boolean
    Dim n As Long, rg As Object
    If para.Range.Information(wdWithInTable) Then Exit Function
    If Not IsBlankText(Replace(para.Range.Text, Chr$(12), "")) Then Exit Function
    If para.Range.Fields.Count > 0 Or para.Range.InlineShapes.Count > 0 Then Exit Function
    If para.Range.Bookmarks.Count > 0 Then Exit Function    ' m6: a REF / hyperlink target must survive
    n = 1
    On Error Resume Next
    Set rg = para.Range
    n = rg.ContentControls.Count                    ' m6: late-bound, guarded
    If n > 0 Then Exit Function
    n = 1
    n = para.Range.ShapeRange.Count                 ' floating shapes anchored here must survive
    On Error GoTo 0
    IsBreakFiller = (n = 0)
End Function

' Old Word (2007/2010) keeps a Ctrl+Enter page break at the start of the next paragraph.
Private Sub StripLeadingPageBreaks(ByVal para As Paragraph)
    Do While Len(para.Range.Text) > 1
        If para.Range.Characters(1).Text <> Chr$(12) Then Exit Do
        para.Range.Characters(1).Delete
    Loop
End Sub

' Page break(s) typed at the very end of a text paragraph, just before its mark.
Private Sub StripTrailingPageBreaks(ByVal doc As Document, ByVal para As Paragraph)
    Dim e As Long
    Do
        e = para.Range.End
        If e - para.Range.Start < 2 Then Exit Do
        If doc.Range(e - 2, e - 1).Text <> Chr$(12) Then Exit Do
        doc.Range(e - 2, e - 1).Delete
    Loop
End Sub

' Put para at the start of a section without splitting it: the break goes just before the
' previous paragraph's mark and the then-empty paragraph mark is removed, so paragraph and
' chapter counts do not change and no empty numbered heading appears.
' I4: blank lines and manual page breaks (Ctrl+Enter) right before para are removed first: the
' section break replaces them, and an existing section break before them is reused, so no page
' holding only a break (a printed blank page) is left behind.
Private Sub EnsureSectionStart(ByVal doc As Document, ByVal para As Paragraph)
    Dim start As Long, secStart As Long, runStart As Long, prev As Paragraph, q As Paragraph
    Dim r As Range, e As Paragraph
    StripLeadingPageBreaks para
    start = para.Range.Start
    secStart = para.Range.Sections(1).Range.Start
    If secStart = start Then Exit Sub
    runStart = start
    Set q = para.Previous
    Do While Not q Is Nothing
        If q.Range.Start < secStart Then Exit Do       ' ends with the previous section's break
        If Not IsBreakFiller(q) Then Exit Do
        runStart = q.Range.Start
        Set q = q.Previous
    Loop
    If runStart < start Then
        doc.Range(runStart, start).Delete
        Set para = doc.Range(runStart, runStart).Paragraphs(1)
        start = para.Range.Start
        If para.Range.Sections(1).Range.Start = start Then Exit Sub   ' existing break (or document start)
    End If
    Set prev = para.Previous
    If Not prev Is Nothing Then
        If Not prev.Range.Information(wdWithInTable) Then
            StripTrailingPageBreaks doc, prev
            start = para.Range.Start
            doc.Range(start - 1, start - 1).InsertBreak wdSectionBreakNextPage
            Set r = doc.Range(start, start + 1)          ' prev's old paragraph mark, now an empty paragraph
            If r.Text = vbCr Then r.Delete               ' merged paragraph keeps the heading's own mark
            Exit Sub
        End If
    End If
    ' fallback (document start or right after a table): break at the heading start, neutralise the empty part
    doc.Range(start, start).InsertBreak wdSectionBreakNextPage
    Set e = doc.Range(start, start).Paragraphs(1)
    e.Style = doc.Styles(wdStyleNormal)
    e.Range.ListFormat.RemoveNumbers
    e.PageBreakBefore = False
End Sub

' ---------- automatic per-chapter numbering ----------

' Page numbering of one body section: chapter first page and other pages per the profile.
Private Sub FormatBodySection(ByVal sec As Section, ByVal p As Object, ByVal restart As Boolean)
    Dim bodyPos As String, firstPos As String
    bodyPos = PStr(p, "pageNumbers.body.position", "topRight")
    firstPos = PStr(p, "pageNumbers.body.chapterFirstPage", "bottomCenter")
    ClearSectionNumbers sec
    If firstPos <> bodyPos Then
        sec.PageSetup.DifferentFirstPageHeaderFooter = True
        PutPageNumber sec, HF_FIRST, firstPos
    Else
        sec.PageSetup.DifferentFirstPageHeaderFooter = False
    End If
    PutPageNumber sec, HF_PRIMARY, bodyPos
    SetNumbering sec, "arabic", restart
End Sub

' I5: a body section that does not open a chapter (e.g. a landscape table section inside BAB IV):
' the ordinary page position, no different first page, numbering continues.
Private Sub FormatContinuationSection(ByVal sec As Section, ByVal p As Object)
    ClearSectionNumbers sec
    sec.PageSetup.DifferentFirstPageHeaderFooter = False
    PutPageNumber sec, HF_PRIMARY, PStr(p, "pageNumbers.body.position", "topRight")
    SetNumbering sec, "arabic", False
End Sub

' True when the section's first paragraph is a chapter heading or a non-chapter title.
Private Function OpensWithTitle(ByVal doc As Document, ByVal sec As Section) As Boolean
    Dim nm As String
    nm = ParaStyleName(sec.Range.Paragraphs(1))
    OpensWithTitle = (nm = doc.Styles(wdStyleHeading1).NameLocal Or nm = ST_NONCHAPTER)
End Function

' Break before every paragraph in c (last to first, so earlier positions stay valid).
Private Sub EnsureStarts(ByVal doc As Document, ByVal c As Collection)
    Dim i As Long
    For i = c.Count To 1 Step -1
        EnsureSectionStart doc, c(i)
    Next i
End Sub

Private Sub ClearPageBreakBefore(ByVal c As Collection)
    Dim i As Long
    For i = 1 To c.Count
        c(i).PageBreakBefore = False
    Next i
End Sub

Public Sub AutoChapter(ByVal doc As Document, Optional ByVal p As Object = Nothing)
    Dim chapters As Collection, i As Long
    If p Is Nothing Then Set p = GetDocProfile(doc)
    Set chapters = ChapterParagraphs(doc)
    If chapters.Count = 0 Then
        Notify "Belum ada BAB di dokumen ini. Tandai judul bab dulu (shortcut BAB), lalu ulangi."
        Exit Sub
    End If
    EnsureStarts doc, chapters
    Set chapters = ChapterParagraphs(doc)
    ClearPageBreakBefore chapters
    For i = 1 To chapters.Count
        FormatBodySection chapters(i).Range.Sections(1), p, (i = 1)
    Next i
End Sub

' ---------- generator ----------

Private Function PrimaryPosition(ByVal sec As Section) As String
    Dim para As Paragraph
    Set para = FieldPara(sec.Headers(HF_PRIMARY).Range)
    If Not para Is Nothing Then
        Select Case para.Alignment
            Case wdAlignParagraphLeft: PrimaryPosition = "topLeft"
            Case wdAlignParagraphCenter: PrimaryPosition = "topCenter"
            Case Else: PrimaryPosition = "topRight"
        End Select
        Exit Function
    End If
    Set para = FieldPara(sec.Footers(HF_PRIMARY).Range)
    If Not para Is Nothing Then
        Select Case para.Alignment
            Case wdAlignParagraphLeft: PrimaryPosition = "bottomLeft"
            Case wdAlignParagraphRight: PrimaryPosition = "bottomRight"
            Case Else: PrimaryPosition = "bottomCenter"
        End Select
        Exit Function
    End If
    PrimaryPosition = "none"
End Function

Private Function MirrorPosition(ByVal pos As String) As String
    Select Case pos
        Case "topRight": MirrorPosition = "topLeft"
        Case "topLeft": MirrorPosition = "topRight"
        Case "bottomRight": MirrorPosition = "bottomLeft"
        Case "bottomLeft": MirrorPosition = "bottomRight"
        Case Else: MirrorPosition = pos
    End Select
End Function

' First non-chapter title that comes after the last chapter heading (the bibliography), or Nothing.
Private Function FindBiblioPara(ByVal doc As Document) As Paragraph
    Dim chapters As Collection, lastStart As Long, para As Variant
    Set chapters = ChapterParagraphs(doc)
    If chapters.Count = 0 Then Exit Function
    lastStart = chapters(chapters.Count).Range.Start
    For Each para In TitleParagraphs(doc)
        If ParaStyleName(para) = ST_NONCHAPTER And para.Range.Start > lastStart Then
            Set FindBiblioPara = para
            Exit Function
        End If
    Next para
End Function

' List string + text of a title paragraph, e.g. "BAB I Pendahuluan".
Private Function ChapterLabel(ByVal para As Paragraph) As String
    Dim t As String, ls As String
    t = Trim$(Replace(Replace(para.Range.Text, Chr$(11), " "), vbCr, ""))
    On Error Resume Next
    ls = para.Range.ListFormat.ListString
    On Error GoTo 0
    If Len(ls) > 0 Then t = ls & " " & t
    ChapterLabel = t
End Function

' Returns True when the layout was generated, False when the request was rejected (a message was shown).
Public Function PageGen(ByVal startIndex As Long, ByVal layout As String, ByVal biblioBottom As Boolean, _
                        ByVal oddEven As Boolean) As Boolean
    Dim doc As Document, p As Object, spec As Object
    Dim titles As Collection, chapters As Collection, startPara As Paragraph, biblioPara As Paragraph
    Dim romanIdx As Long, chapIdx As Long, biblioIdx As Long, sec As Section, firstPos As String
    Set doc = ActiveDocument

    ' validate first: a rejected request must not change the saved layout
    Set chapters = ChapterParagraphs(doc)
    If chapters.Count = 0 Then
        Notify "Belum ada BAB di dokumen ini. Tandai judul bab dulu, lalu jalankan generator lagi."
        Exit Function
    End If
    Set titles = TitleParagraphs(doc)
    If startIndex < 1 Or startIndex > titles.Count Then
        Notify "Pilih judul tempat nomor Romawi dimulai."
        Exit Function
    End If
    Set startPara = titles(startIndex)
    If startPara.Range.Start > chapters(1).Range.Start Then
        Notify "Judul awal nomor Romawi harus berada sebelum BAB pertama. Saat ini BAB pertama adalah '" & _
               ChapterLabel(chapters(1)) & "' di halaman " & chapters(1).Range.Information(wdActiveEndAdjustedPageNumber) & "."
        Exit Function
    End If
    If startPara.Range.Start = chapters(1).Range.Start Then
        ' the chosen title is itself the first BAB (e.g. KATA PENGANTAR given Ctrl+1)
        If chapters.Count < 2 Then
            Notify "Belum ada BAB lain di dokumen ini. Tandai judul bab dulu, lalu jalankan generator lagi."
            Exit Function
        End If
        If Not Ask(ChapterLabel(startPara) & " bergaya BAB (judul bab). Ubah menjadi Judul Non-Bab lalu lanjutkan?") Then Exit Function
        ApplyNonChapterTitle startPara
        Set chapters = ChapterParagraphs(doc)
        Set titles = TitleParagraphs(doc)       ' same index: the converted paragraph stays in document order
        Set startPara = titles(startIndex)
    End If

    Set spec = GetDocSpec(doc)
    spec("presets")("pagenum") = layout
    SetDocSpec doc, spec
    Set p = GetDocProfile(doc)

    ' section starts, applied from the end of the document to the start
    If biblioBottom Then
        Set biblioPara = FindBiblioPara(doc)
        If Not biblioPara Is Nothing Then EnsureSectionStart doc, biblioPara
    End If
    EnsureStarts doc, chapters
    EnsureSectionStart doc, startPara

    Set titles = TitleParagraphs(doc)
    Set chapters = ChapterParagraphs(doc)
    ClearPageBreakBefore chapters
    romanIdx = titles(startIndex).Range.Sections(1).Index
    chapIdx = chapters(1).Range.Sections(1).Index
    biblioIdx = 0
    If biblioBottom Then
        Set biblioPara = FindBiblioPara(doc)
        If Not biblioPara Is Nothing Then biblioIdx = biblioPara.Range.Sections(1).Index
    End If
    firstPos = PStr(p, "pageNumbers.body.chapterFirstPage", "bottomCenter")

    For Each sec In doc.Sections
        If sec.Index < romanIdx Then
            ClearSectionNumbers sec
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
            SetNumbering sec, "arabic", False
        ElseIf sec.Index < chapIdx Then
            ClearSectionNumbers sec
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
            PutPageNumber sec, HF_PRIMARY, PStr(p, "pageNumbers.front.position", "bottomCenter")
            SetNumbering sec, "lowerRoman", (sec.Index = romanIdx)
        ElseIf biblioIdx > 0 And sec.Index >= biblioIdx Then    ' Daftar Pustaka and every section after it (M12)
            ClearSectionNumbers sec
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
            PutPageNumber sec, HF_PRIMARY, firstPos
            SetNumbering sec, "arabic", False
        ElseIf OpensWithTitle(doc, sec) Then
            FormatBodySection sec, p, (sec.Index = chapIdx)
        Else
            FormatContinuationSection sec, p
        End If
    Next sec

    For Each sec In doc.Sections
        sec.PageSetup.OddAndEvenPagesHeaderFooter = oddEven
        If oddEven And sec.Index >= romanIdx Then
            PutPageNumber sec, HF_EVEN, MirrorPosition(PrimaryPosition(sec))
        End If
    Next sec
    PageGen = True
End Function

Public Function SK_PageGen(ByVal startIndex As Long, ByVal layout As String, ByVal biblioBottom As Boolean, _
                           ByVal oddEven As Boolean) As Boolean
    Dim undoOpen As Boolean, screenWas As Boolean, codesHidden As Boolean
    Dim lErrNum As Long, sErrDesc As String
    On Error GoTo Fail
    codesHidden = HideFieldCodes()
    screenWas = Application.ScreenUpdating
    Application.ScreenUpdating = False
    undoOpen = BeginUndo("pagegen")
    SK_PageGen = PageGen(startIndex, layout, biblioBottom, oddEven)
Done:
    On Error Resume Next
    If undoOpen Then EndUndo
    Application.ScreenUpdating = screenWas
    RestoreFieldCodes codesHidden
    Exit Function
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR action=pagegen word=" & Application.Version & " err=" & lErrNum & " " & sErrDesc
    Notify "Maaf, pembuatan nomor halaman gagal." & vbCr & "Rincian: " & sErrDesc & vbCr & _
           "Catatan lengkap: " & SK_HomeDir() & "\log.txt", True
    Resume Done
End Function

Public Sub PageReset(ByVal doc As Document)
    Dim sec As Section
    For Each sec In doc.Sections
        ClearSectionNumbers sec
        sec.PageSetup.DifferentFirstPageHeaderFooter = False
        sec.PageSetup.OddAndEvenPagesHeaderFooter = False
        SetNumbering sec, "arabic", False
    Next sec
End Sub

Public Sub SK_PageReset()
    Dim codesHidden As Boolean, ok As Boolean
    On Error GoTo Fail
    codesHidden = HideFieldCodes()
    FailPoint "pagereset"
    PageReset ActiveDocument
    ok = True
Done:
    RestoreFieldCodes codesHidden
    If ok Then Notify "Nomor halaman dihapus dari semua bagian. Pemisah bagian (section break) tetap ada; " & _
           "hapus manual bila tidak diperlukan."
    Exit Sub
Fail:
    WriteLog "ERROR SK_PageReset err=" & Err.Number & " " & Err.Description
    Notify "Maaf, nomor halaman gagal dihapus." & vbCr & "Rincian: " & Err.Description, True
    Resume Done
End Sub
