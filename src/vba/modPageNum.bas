Attribute VB_Name = "modPageNum"
Option Explicit

Private Const HF_PRIMARY As Long = 1
Private Const HF_FIRST As Long = 2
Private Const HF_EVEN As Long = 3
Private Const MARK_PREFIX As String = "SK_PN_"       ' page-number marks (see "page-number marks")
Private Const COVER_VAR As String = "SK_Cover"
Private Const COVER_MARK As String = "SK_SAMPUL"     ' bookmark on a cover that Kerangka Dokumen inserted

' ---------- the outer side (two-sided printing) ----------
'
' "outside" / "outsideBottom" (profile positions pageNumbers.*.position, and marks): in the header / footer,
' odd pages right, even pages left. PutPageNumber resolves them per header, so a caller only passes them on;
' it also has to switch odd/even headers on (a document-wide Word setting) and fill the even header.
' A chapter's first page has one header for odd and even pages, so there they mean the right side (a chapter
' of a two-sided book opens on a right-hand page); chapterFirstPage equal to the body position needs no
' first-page header and follows the page's side.

Public Function IsOutside(ByVal position As String) As Boolean
    IsOutside = (position = "outside" Or position = "outsideBottom")
End Function

' The fixed position of an outer number in header / footer hf (any other position: unchanged).
Private Function SidePosition(ByVal position As String, ByVal hf As Long) As String
    SidePosition = position
    If position = "outside" Then SidePosition = "topRight"
    If position = "outsideBottom" Then SidePosition = "bottomRight"
    If IsOutside(position) And hf = HF_EVEN Then SidePosition = MirrorPosition(SidePosition)
End Function

Private Function BodyPosition(ByVal p As Object) As String
    BodyPosition = PStr(p, "pageNumbers.body.position", "topRight")
End Function

' Front-matter position. An outer one belongs to two-sided printing: with a one-sided body position
' (chosen in the Generator or in Setup over the campus rule) it is the plain right side.
Private Function FrontPosition(ByVal p As Object) As String
    FrontPosition = PStr(p, "pageNumbers.front.position", "bottomCenter")
    If Not IsOutside(BodyPosition(p)) Then FrontPosition = SidePosition(FrontPosition, HF_PRIMARY)
End Function

' True when the document's own profile (without a layout chosen over it) numbers the outer side.
Public Function ProfileNumbersOutside(ByVal doc As Document) As Boolean
    Dim spec As Object
    Set spec = GetDocSpec(doc)
    If spec("presets").Exists("pagenum") Then spec("presets").Remove "pagenum"
    ProfileNumbersOutside = IsOutside(BodyPosition(ProfileFromSpec(spec)))
End Function

' ---------- primitives ----------

' LAST_TO_FIRST: every loop that rewrites the headers / footers of several sections runs from the last
' section to the first. Once the Word session has read an InlineShape.Range (another add-in may; the EYD
' extraction no longer does, ShapeSpans in modEydScan; it also makes these loops several times slower),
' formatting a section can quietly link the previous section's footer to its own again; the page
' generator then lost the front-matter number (2026-11-26, test_pagemarks then test_pagenum in one
' worker). From the end, that previous section is formatted afterwards and keeps its own footer.

Public Sub UnlinkSection(ByVal sec As Section)
    Dim i As Long
    If sec.Index = 1 Then Exit Sub
    For i = 1 To 3
        UnlinkStory sec.Headers(i)
        UnlinkStory sec.Footers(i)
    Next i
End Sub

' LinkToPrevious = False on one header / footer of a section after the first. Once anything in this
' Word session has read an InlineShape.Range (another add-in may; the EYD extraction no longer does), Word
' refuses the second unlink of the same section within one macro with 4605 "there is no previous
' section" until it has processed its pending messages (a few ms later, longer on a busy machine);
' visible and hidden Word alike (hang-and-bench-report.md). The same state can also make Word accept
' the assignment without an error and leave the story linked (the Page Generator lost its front-matter
' numbers after test_pagemarks' inline-shape test, 2026-11-26). So while 4605 comes back or the story is
' still linked: DoEvents and try again, for at most UNLINK_WAIT seconds; any other error, or 4605 after
' that, is raised as before.
Private Sub UnlinkStory(ByVal hf As HeaderFooter)
    Const UNLINK_WAIT As Single = 3
    Dim n As Long, src As String, desc As String, t0 As Single, retry As Boolean
    On Error Resume Next
    hf.LinkToPrevious = False
    n = Err.Number
    retry = (n = 4605)
    If n = 0 Then retry = StillLinked(hf)                         ' (StillLinked clears Err: only when n = 0)
    If retry Then
        t0 = Timer
        Do
            Err.Clear
            DoEvents
            hf.LinkToPrevious = False
            n = Err.Number
            If n = 0 Then
                If Not StillLinked(hf) Then Exit Do
            ElseIf n <> 4605 Then
                Exit Do
            End If
        Loop While Timer >= t0 And Timer - t0 < UNLINK_WAIT        ' Timer >= t0: midnight wrap ends it
    End If
    src = Err.Source
    desc = Err.Description
    On Error GoTo 0
    If n <> 0 Then Err.Raise n, src, desc
End Sub

Private Function StillLinked(ByVal hf As HeaderFooter) As Boolean
    On Error Resume Next
    StillLinked = hf.LinkToPrevious
End Function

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
Public Function FieldPara(ByVal r As Range) As Paragraph
    Dim f As Field
    For Each f In r.Fields
        If f.Type = wdFieldPage Then Set FieldPara = f.Code.Paragraphs(1): Exit Function
    Next f
End Function

' Remove our PAGE fields. The paragraph that carried the number is left in place (empty): deleting
' paragraph marks inside header/footer stories makes Word persist "show field codes" on exit, and
' PutPageNumber re-uses that trailing empty paragraph, so repeated runs never add paragraphs.
Public Sub RemovePageFields(ByVal r As Range)
    Dim i As Long
    For i = r.Fields.Count To 1 Step -1
        If r.Fields(i).Type = wdFieldPage Then r.Fields(i).Delete
    Next i
End Sub

' Word shows the first-page (hf 2) or even-page (hf 3) header and footer of a section only once that
' option is on; until then they are mostly empty. Before SkripsiKit switches the option on, they get a
' copy of the primary header and footer, so the running text (and a number made by hand) stays on those
' pages; the caller then places or removes the number there as usual (final review #5, #6). A story
' linked to the previous section like its primary one inherits that section's copy.
Private Sub CopyPrimaryTo(ByVal sec As Section, ByVal hf As Long)
    CopyStory sec.Headers(HF_PRIMARY), sec.Headers(hf), sec.Index
    CopyStory sec.Footers(HF_PRIMARY), sec.Footers(hf), sec.Index
End Sub

Private Sub CopyStory(ByVal src As HeaderFooter, ByVal dst As HeaderFooter, ByVal secIndex As Long)
    Dim s As Range, d As Range
    If secIndex > 1 Then
        If dst.LinkToPrevious And src.LinkToPrevious Then Exit Sub
        UnlinkStory dst
    End If
    ' everything but the last paragraph mark, which stays the target's own and takes the source's
    ' format: no paragraph is added or deleted (see RemovePageFields)
    Set s = src.Range.Duplicate
    s.MoveEnd wdCharacter, -1
    Set d = dst.Range.Duplicate
    d.MoveEnd wdCharacter, -1
    If s.End > s.Start Then
        d.FormattedText = s.FormattedText
    ElseIf d.End > d.Start Then
        d.Text = ""
    End If
    dst.Range.Paragraphs.Last.Style = src.Range.Paragraphs.Last.Style
    dst.Range.Paragraphs.Last.Format = src.Range.Paragraphs.Last.Format
End Sub

Public Sub ClearSectionNumbers(ByVal sec As Section)
    Dim i As Long
    UnlinkSection sec
    For i = 1 To 3
        RemovePageFields sec.Headers(i).Range
        RemovePageFields sec.Footers(i).Range
        RemoveBoxes sec, i                       ' number boxes of landscape pages (modLandscape)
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
    position = SidePosition(position, hf)
    RemovePageFields sec.Headers(hf).Range
    RemovePageFields sec.Footers(hf).Range
    RemoveBoxes sec, hf
    If position = "none" Then Exit Sub
    If Left$(position, 3) = "top" Then Set target = sec.Headers(hf) Else Set target = sec.Footers(hf)
    Set pr = DedicatedPara(target)
    Select Case position
        Case "topRight", "bottomRight": pr.ParagraphFormat.Alignment = wdAlignParagraphRight
        Case "topLeft", "bottomLeft": pr.ParagraphFormat.Alignment = wdAlignParagraphLeft
        Case "topCenter", "bottomCenter": pr.ParagraphFormat.Alignment = wdAlignParagraphCenter
        Case Else: pr.ParagraphFormat.Alignment = wdAlignParagraphCenter   ' unknown: centred, footer
    End Select
    pr.ParagraphFormat.FirstLineIndent = 0
    pr.ParagraphFormat.LeftIndent = 0
    Set r = pr.Duplicate
    r.Collapse wdCollapseStart
    r.Fields.Add r, wdFieldPage
End Sub

Public Sub SetNumbering(ByVal sec As Section, ByVal style As String, ByVal restart As Boolean)
    With sec.Headers(HF_PRIMARY).PageNumbers
        Select Case style
            Case "lowerRoman": .NumberStyle = wdPageNumberStyleLowercaseRoman
            Case "upperRoman": .NumberStyle = wdPageNumberStyleUppercaseRoman
            Case Else: .NumberStyle = wdPageNumberStyleArabic
        End Select
        .IncludeChapterNumber = False
        .RestartNumberingAtSection = restart
        If restart Then .StartingNumber = 1
    End With
End Sub

' ---------- actions on the current section ----------

Public Sub DoSectionBreak()
    Selection.Collapse wdCollapseStart
    Selection.InsertBreak wdSectionBreakNextPage
    UnlinkSection Selection.Sections(1)
    MidChapterNotice SyncFootnoteNumbers(ActiveDocument)   ' the new section: its chapter's footnote count
    ContinueAsBody Selection.Paragraphs(1)      ' break typed after a centred title (task 8b)
End Sub

' page.roman / page.arabic* / page.clear: a mark from the caret page on (see "page-number marks").
' style "front" = lower Roman at the profile's front-matter position.
Public Sub DoPageMark(ByVal style As String, ByVal position As String)
    Dim doc As Document, r As Range, asked As Long, used As Long, msg As String
    Set doc = ActiveDocument
    If position = "front" Then position = FrontPosition(GetDocProfile(doc))
    Set r = Selection.Range.Duplicate
    r.Collapse wdCollapseStart
    asked = r.Information(wdActiveEndPageNumber)
    used = SetPageNumberFrom(doc, asked, style, position)
    If used = 0 Then Exit Sub
    msg = MarkMessage(doc, used, style, position)
    If used <> asked Then msg = msg & vbCr & T("msg.page.coverSkipped")
    Notify msg
End Sub

' page.togglePosition: top <-> bottom for the mark that governs the caret's section; a section
' that no mark governs (numbers made by hand or by the generator) is toggled on its own as before.
' A "chapter" or "outside" mark is a pattern, not one position: it is kept (final review #9), and so are
' unmarked numbers on the outer side (the generator's).
Public Sub DoTogglePosition()
    Dim doc As Document, sec As Section, cur As String, evenPos As String, pos As String, gov As Variant
    Set doc = ActiveDocument
    Set sec = Selection.Sections(1)
    cur = StoryPosition(sec, HF_PRIMARY)
    If Left$(cur, 3) = "top" Then pos = "bottomCenter" Else pos = "topRight"
    gov = GoverningMark(ReadMarks(doc), sec.Index)
    If IsEmpty(gov) Then
        evenPos = "none"
        If sec.PageSetup.OddAndEvenPagesHeaderFooter Then evenPos = StoryPosition(sec, HF_EVEN)
        If evenPos <> cur And evenPos = MirrorPosition(cur) Then
            Notify T("msg.page.togglePattern", PositionLabel(IIf(Left$(cur, 3) = "top", "outside", "outsideBottom"), Nothing))
            Exit Sub
        End If
        UnlinkSection sec
        PutPageNumber sec, HF_PRIMARY, pos
        If evenPos <> "none" Then PutPageNumber sec, HF_EVEN, pos
        LandscapeNumbers doc
        Exit Sub
    End If
    If gov(3) = "none" Then
        Notify T("msg.page.noneHere")
        Exit Sub
    End If
    If gov(4) = "chapter" Or IsOutside(CStr(gov(4))) Then
        Notify T("msg.page.togglePattern", PositionLabel(CStr(gov(4)), GetDocProfile(doc)))
        Exit Sub
    End If
    SetDocVar doc, CStr(gov(0)), gov(3) & "|" & pos
    RecomputePageNumbers doc, True
    Notify MarkMessage(doc, PageOf(doc.Bookmarks(CStr(gov(0))).Range), CStr(gov(3)), pos)
End Sub

Public Sub DoPageContinue(ByVal restart As Boolean)
    With Selection.Sections(1).Headers(HF_PRIMARY).PageNumbers
        .RestartNumberingAtSection = restart
        If restart Then .StartingNumber = 1
    End With
End Sub

' ---------- chapter detection ----------

Public Function ChapterParagraphs(ByVal doc As Document) As Collection
    Set ChapterParagraphs = StyleParagraphs(doc, doc.Styles(wdStyleHeading1))
End Function

' The titles of the document in order: every Heading 1 paragraph and every non-empty ST_NONCHAPTER one.
' Two Finds for the styles and a merge by position (a read of every paragraph's style is seconds on a
' long document).
Public Function TitleParagraphs(ByVal doc As Document) As Collection
    Dim c As New Collection, a As Collection, b As Collection, st As Style
    Dim i As Long, j As Long, pa As Paragraph, pb As Paragraph, it As Variant
    Set a = StyleParagraphs(doc, doc.Styles(wdStyleHeading1))
    Set b = New Collection
    On Error Resume Next
    Set st = doc.Styles(ST_NONCHAPTER)
    On Error GoTo 0
    If Not st Is Nothing Then
        For Each it In StyleParagraphs(doc, st)
            Set pb = it
            If Not IsBlankPara(pb) Then b.Add pb                 ' an empty title paragraph is not a title (B11)
        Next it
    End If
    i = 1
    j = 1
    Do While i <= a.Count Or j <= b.Count
        If i > a.Count Then
            c.Add b(j)
            j = j + 1
        ElseIf j > b.Count Then
            c.Add a(i)
            i = i + 1
        Else
            Set pa = a(i)
            Set pb = b(j)
            If pa.Range.Start <= pb.Range.Start Then
                c.Add pa
                i = i + 1
            Else
                c.Add pb
                j = j + 1
            End If
        End If
    Loop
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
Public Function IsBreakFiller(ByVal para As Paragraph) As Boolean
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
Public Sub EnsureSectionStart(ByVal doc As Document, ByVal para As Paragraph)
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

' Page numbering of one body section: chapter first page and other pages per the profile (the even
' header is the caller's, after every section has its primary one).
Private Sub FormatBodySection(ByVal sec As Section, ByVal p As Object, ByVal restart As Boolean)
    Dim bodyPos As String, firstPos As String
    bodyPos = BodyPosition(p)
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
    PutPageNumber sec, HF_PRIMARY, BodyPosition(p)
    SetNumbering sec, "arabic", False
End Sub

' True when the section's first paragraph is a chapter heading or a non-chapter title.
Public Function OpensWithTitle(ByVal doc As Document, ByVal sec As Section) As Boolean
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
        Notify T("msg.page.noChapterAuto")
        Exit Sub
    End If
    EnsureStarts doc, chapters
    Set chapters = ChapterParagraphs(doc)
    ClearPageBreakBefore chapters
    If ReadMarks(doc).Count > 0 Then
        ' the document is numbered by marks: BAB I becomes an "arabic, chapter pattern" mark, so a
        ' later mark command does not undo the chapter numbering (and earlier marks stay)
        SetMarkAtSection doc, chapters(1).Range.Sections(1), "arabic", "chapter"
        RecomputePageNumbers doc, True
        SyncFootnoteNumbers doc
        Exit Sub
    End If
    For i = chapters.Count To 1 Step -1                ' last to first: see LAST_TO_FIRST
        FormatBodySection chapters(i).Range.Sections(1), p, (i = 1)
    Next i
    AutoChapterEvenPages doc, p, chapters
    LandscapeNumbers doc
    SyncFootnoteNumbers doc                            ' sections made here: footnote starts (modFootnotes)
End Sub

' Even pages after AutoChapter: nothing to do in a document without odd/even headers, unless the profile
' numbers the outer side.
Private Sub AutoChapterEvenPages(ByVal doc As Document, ByVal p As Object, ByVal chapters As Collection)
    Dim pos() As String, bodyPos As String, wasOddEven As Boolean, i As Long, first As Long, sec As Section
    bodyPos = BodyPosition(p)
    wasOddEven = doc.Sections(1).PageSetup.OddAndEvenPagesHeaderFooter
    If Not (wasOddEven Or IsOutside(bodyPos)) Then Exit Sub
    ReDim pos(1 To doc.Sections.Count)
    If Not wasOddEven Then
        ' the other sections show on even pages what they show on odd ones; one inside a chapter (a landscape
        ' page) that carries the body number gets the outer side. A linked section follows the one before it.
        first = chapters(1).Range.Sections(1).Index
        For i = doc.Sections.Count To 1 Step -1
            Set sec = doc.Sections(i)
            If Not (i > 1 And sec.Headers(HF_PRIMARY).LinkToPrevious And sec.Footers(HF_PRIMARY).LinkToPrevious) Then
                UnlinkSection sec
                pos(i) = StoryPosition(sec, HF_PRIMARY)
                If i > first And pos(i) = SidePosition(bodyPos, HF_PRIMARY) Then pos(i) = bodyPos
            End If
        Next i
    End If
    For i = 1 To chapters.Count
        pos(chapters(i).Range.Sections(1).Index) = MirrorPosition(bodyPos)      ' an outer position stays itself
    Next i
    SetEvenPages doc, pos, Not wasOddEven
End Sub

' Odd/even headers on; pos(i) = the number position on the even pages of section i ("" = leave them as they
' are). copyText: the even headers and footers first get the text of the primary ones.
Private Sub SetEvenPages(ByVal doc As Document, ByRef pos() As String, ByVal copyText As Boolean)
    Dim i As Long
    EvenHeadersOn doc, copyText
    For i = doc.Sections.Count To 1 Step -1             ' last to first: see LAST_TO_FIRST
        BusyBreathe i                                ' let Word repaint
        If Len(pos(i)) > 0 Then PutPageNumber doc.Sections(i), HF_EVEN, pos(i)
    Next i
End Sub

' Switches odd/even headers on; copyText: they first get the text of the primary ones (see CopyPrimaryTo).
' It is one setting for the whole document, written once and after every copy: a write between two copies laid
' the document out again each time, and copying the next header then crashed Word (wwlib, 2026-12-22, 390 pages).
Private Sub EvenHeadersOn(ByVal doc As Document, ByVal copyText As Boolean)
    Dim i As Long
    If copyText Then
        For i = doc.Sections.Count To 1 Step -1         ' last to first: see LAST_TO_FIRST
            BusyBreathe i                            ' let Word repaint
            CopyPrimaryTo doc.Sections(i), HF_EVEN
        Next i
    End If
    If Not doc.Sections(1).PageSetup.OddAndEvenPagesHeaderFooter Then doc.Sections(1).PageSetup.OddAndEvenPagesHeaderFooter = True
End Sub

' ---------- page-number marks: numbers "from this page on" (round 3) ----------
'
' A MARK says: from its page to the end of the document, or up to the next mark, pages carry
' numbers of <style> at <position>. Marks live in the document (they survive save / reopen): a
' collapsed bookmark SK_PN_<n> at the start of the mark's section plus a document variable of the
' same name holding "style|position". A mark belongs to the section that holds its bookmark.
'   style:    arabic | lowerRoman | upperRoman | none
'   position: topLeft | topCenter | topRight | bottomLeft | bottomCenter | bottomRight
'             chapter = sections that open with a BAB / non-chapter title get the profile's
'                       pageNumbers.body.chapterFirstPage on their first page; every other page
'                       gets pageNumbers.body.position (no extra section breaks are made)
'             outside = odd pages right, even pages left, in the header when the profile's body
'                       position is a top one, else in the footer; switches odd/even headers on
'             outsideBottom = the same, always in the footer
'             none    = (with style none) no number
' Document variable SK_Cover: "1" = page 1 is a cover and never shows a number, "0" = it is not,
' missing = not asked yet. A cover inserted by Kerangka Dokumen is known by its bookmark SK_SAMPUL instead:
' undoing the insertion takes the bookmark away too (Word's undo does not cover variables). Odd/even headers are a document-wide Word setting: when they are on
' (by the user, the generator or an "outside" mark), even pages get the mirrored position. A profile that
' itself asks for the outer side names it where it wants it, so there a fixed position stays fixed.
'
' Public entry points (actions here, the "No. Halaman" form, landscape pages):
'   SetPageNumberFrom(doc, pageNo, style, position) As Long
'       Put / replace the mark at physical page pageNo (a section break is inserted at the start
'       of that page when needed: no blank page, no text change) and renumber. Asks the cover
'       question once per document (2+ pages); with a cover a page-1 request moves to page 2.
'       Returns the page actually used, 0 when refused (a message was shown).
'   RecomputePageNumbers(doc, Optional keepUnmarked = False)
'       Rebuild the numbers of every section from the marks. A section no mark governs is
'       cleared, or left as it is with keepUnmarked = True (numbers made before marks existed).
'   PageMarks(doc) As Collection      "page|style|position" strings in document order.
'   DeletePageMarkAt(doc, pageNo) As Boolean   remove the mark of the section starting there.
'   DeletePageMarks(doc, Optional withCover = True)   remove every mark (and SK_Cover).
'   CoverState(doc) As String ("1", "0", "")  /  SetCover(doc, isCover)
' Test hooks: SK_SetPageNumberFrom, SK_PageMarks, SK_RecomputePageNumbers.

Private Function DocVar(ByVal doc As Document, ByVal nm As String) As String
    Dim v As Variable
    For Each v In doc.Variables
        If StrComp(v.Name, nm, vbTextCompare) = 0 Then DocVar = v.Value: Exit Function
    Next v
End Function

Private Sub SetDocVar(ByVal doc As Document, ByVal nm As String, ByVal value As String)
    Dim v As Variable
    For Each v In doc.Variables
        If StrComp(v.Name, nm, vbTextCompare) = 0 Then v.Value = value: Exit Sub
    Next v
    doc.Variables.Add nm, value
End Sub

Private Sub DeleteDocVar(ByVal doc As Document, ByVal nm As String)
    Dim i As Long
    For i = doc.Variables.Count To 1 Step -1
        If StrComp(doc.Variables(i).Name, nm, vbTextCompare) = 0 Then doc.Variables(i).Delete
    Next i
End Sub

Private Function IsMarkName(ByVal nm As String) As Boolean
    IsMarkName = (StrComp(Left$(nm, Len(MARK_PREFIX)), MARK_PREFIX, vbTextCompare) = 0)
End Function

' Physical page (counted from the document start) of the start of r.
Private Function PageOf(ByVal r As Range) As Long
    Dim c As Range
    Set c = r.Duplicate
    c.Collapse wdCollapseStart
    PageOf = c.Information(wdActiveEndPageNumber)
End Function

Public Function CoverState(ByVal doc As Document) As String
    If doc.Bookmarks.Exists(COVER_MARK) Then CoverState = "1" Else CoverState = DocVar(doc, COVER_VAR)
End Function

' The cover answer also decides the style of a title on page 1: with a cover it is ST_COVER (not in the
' Daftar Isi, its page shows no number), without one ST_NONCHAPTER again. The Daftar Isi follows.
Public Sub SetCover(ByVal doc As Document, ByVal isCover As Boolean)
    If Not isCover Then DeleteCoverMark doc
    SetDocVar doc, COVER_VAR, IIf(isCover, "1", "0")
    If SyncCoverTitles(doc, isCover) Then RefreshTocs doc
End Sub

' r = the text of a cover just inserted at the start of doc.
Public Sub MarkCover(ByVal doc As Document, ByVal r As Range)
    doc.Bookmarks.Add COVER_MARK, r
End Sub

Private Sub DeleteCoverMark(ByVal doc As Document)
    If doc.Bookmarks.Exists(COVER_MARK) Then doc.Bookmarks(COVER_MARK).Delete
End Sub

' A cover was inserted before the text of a document: para, the first paragraph after it, opens a section of
' its own that keeps the headers and page numbers the document had; the cover shows no number.
Public Sub SplitCoverSection(ByVal doc As Document, ByVal para As Paragraph)
    Dim marks As Collection, m As Variant, s As Long
    EnsureSectionStart doc, para
    UnlinkSection doc.Sections(2)
    ClearSectionNumbers doc.Sections(1)
    Set marks = ReadMarks(doc)
    s = doc.Sections(2).Range.Start
    For Each m In marks
        If m(2) = 1 Then doc.Bookmarks.Add m(0), doc.Range(s, s)     ' page 1's mark moves on with its page
    Next m
    If marks.Count > 0 Then RecomputePageNumbers doc, True
    SyncFootnoteNumbers doc
End Sub

' True when the document has a cover and para starts on page 1.
Public Function OnCoverPage(ByVal para As Paragraph) As Boolean
    If CoverState(para.Range.Document) <> "1" Then Exit Function
    OnCoverPage = (PageOf(para.Range) = 1)
End Function

' toCover = True: ST_NONCHAPTER paragraphs on page 1 become ST_COVER; False: ST_COVER ones on page 1
' become ST_NONCHAPTER again. Only the style changes (never the text, never a BAB heading); the scan
' stops at the first paragraph past page 1 (Range.Information, not Document.GoTo, see PageStartPos).
' True when a paragraph changed.
Public Function SyncCoverTitles(ByVal doc As Document, ByVal toCover As Boolean) As Boolean
    Dim para As Paragraph, src As String, dst As String, i As Long
    If toCover Then
        src = ST_NONCHAPTER: dst = ST_COVER
    Else
        src = ST_COVER: dst = ST_NONCHAPTER
    End If
    For Each para In doc.Paragraphs
        i = i + 1
        BusyBreathe i                                ' whole-document loop: let Word repaint
        If PageOf(para.Range) > 1 Then Exit For
        If ParaStyleName(para) = src Then
            If toCover Then EnsureCoverStyle doc
            para.Style = doc.Styles(dst)
            SyncCoverTitles = True
        End If
    Next para
End Function

' Safety pass of toc.insert, fields.update and numbering.update: with a cover, a page-1 Judul Non-Bab
' made outside SkripsiKit (Word's style gallery, pasted text) becomes the cover title. True when changed.
Public Function CoverTitlePass(ByVal doc As Document) As Boolean
    If CoverState(doc) = "1" Then CoverTitlePass = SyncCoverTitles(doc, True)
End Function

' Marks in document order; each item is Array(nm, position, section index, style, position).
Private Function ReadMarks(ByVal doc As Document) As Collection
    Dim c As New Collection, bm As Bookmark, parts() As String, pos As Long, i As Long, rec As Variant, o As Variant
    For Each bm In doc.Bookmarks
        If IsMarkName(bm.Name) And bm.StoryType = wdMainTextStory Then
            parts = Split(DocVar(doc, bm.Name), "|")
            If UBound(parts) = 1 Then
                pos = bm.Range.Start
                rec = Array(bm.Name, pos, doc.Range(pos, pos).Sections(1).Index, parts(0), parts(1))
                For i = 1 To c.Count
                    o = c(i)
                    If o(1) > pos Then Exit For
                Next i
                If i > c.Count Then c.Add rec Else c.Add rec, Before:=i
            End If
        End If
    Next bm
    Set ReadMarks = c
End Function

' Mark governing section secIndex: the last one in a section at or before it (Empty if none).
Private Function GoverningMark(ByVal marks As Collection, ByVal secIndex As Long) As Variant
    Dim k As Long, r As Variant
    GoverningMark = Empty
    For k = 1 To marks.Count
        r = marks(k)
        If r(2) > secIndex Then Exit For
        GoverningMark = r
    Next k
End Function

Private Sub DeleteMark(ByVal doc As Document, ByVal nm As String)
    If doc.Bookmarks.Exists(nm) Then doc.Bookmarks(nm).Delete
    DeleteDocVar doc, nm
End Sub

Public Function PageMarks(ByVal doc As Document) As Collection
    Dim c As New Collection, m As Collection, k As Long, r As Variant
    Set m = ReadMarks(doc)
    For k = 1 To m.Count
        r = m(k)
        c.Add PageOf(doc.Range(r(1), r(1))) & "|" & r(3) & "|" & r(4)
    Next k
    Set PageMarks = c
End Function

Public Sub DeletePageMarks(ByVal doc As Document, Optional ByVal withCover As Boolean = True)
    Dim i As Long
    For i = doc.Bookmarks.Count To 1 Step -1
        If IsMarkName(doc.Bookmarks(i).Name) Then doc.Bookmarks(i).Delete
    Next i
    For i = doc.Variables.Count To 1 Step -1
        If IsMarkName(doc.Variables(i).Name) Then doc.Variables(i).Delete
    Next i
    If withCover Then
        DeleteDocVar doc, COVER_VAR
        DeleteCoverMark doc
    End If
End Sub

Public Function DeletePageMarkAt(ByVal doc As Document, ByVal pageNo As Long) As Boolean
    Dim m As Collection, k As Long, r As Variant
    Set m = ReadMarks(doc)
    For k = m.Count To 1 Step -1
        r = m(k)
        If PageOf(doc.Sections(r(2)).Range) = pageNo Then
            DeleteMark doc, CStr(r(0))
            DeletePageMarkAt = True
        End If
    Next k
End Function

' Replace every mark of sec by one mark (style, position) at the section start.
Private Sub SetMarkAtSection(ByVal doc As Document, ByVal sec As Section, ByVal style As String, _
                             ByVal position As String)
    Dim m As Collection, k As Long, n As Long, nm As String, s As Long, r As Variant
    Set m = ReadMarks(doc)
    For k = 1 To m.Count
        r = m(k)
        If r(2) = sec.Index Then DeleteMark doc, CStr(r(0))
    Next k
    Do
        n = n + 1
        nm = MARK_PREFIX & n
    Loop While doc.Bookmarks.Exists(nm) Or Len(DocVar(doc, nm)) > 0
    s = sec.Range.Start
    doc.Bookmarks.Add nm, doc.Range(s, s)
    SetDocVar doc, nm, style & "|" & position
End Sub

' First character position of physical page pageNo: a binary search on positions. (Document.GoTo
' by page is not used: in a hidden Word it leaves the next header / footer edit hanging.)
Public Function PageStartPos(ByVal doc As Document, ByVal pageNo As Long) As Long
    Dim lo As Long, hi As Long, md As Long
    lo = 0
    hi = doc.Content.End - 1
    Do While lo < hi
        md = (lo + hi) \ 2
        If doc.Range(md, md).Information(wdActiveEndPageNumber) >= pageNo Then hi = md Else lo = md + 1
    Loop
    PageStartPos = lo
End Function

' Paragraph holding the first character of physical page pageNo. Blank / Ctrl+Enter paragraphs at
' the top of the page are skipped when text follows on the same page (EnsureSectionStart then
' replaces them by the section break). Nothing (with a message unless quiet) when the page starts in a
' table.
Private Function PageStartPara(ByVal doc As Document, ByVal pageNo As Long, _
                               Optional ByVal quiet As Boolean = False) As Paragraph
    Dim para As Paragraph, q As Paragraph, pos As Long
    pos = PageStartPos(doc, pageNo)
    Set para = doc.Range(pos, pos).Paragraphs(1)
    Set q = para
    Do While IsBreakFiller(q)
        Set q = q.Next
        If q Is Nothing Then Exit Do
        If PageOf(q.Range) <> pageNo Then Exit Do
        If Not IsBreakFiller(q) Then Set para = q
    Loop
    If para.Range.Information(wdWithInTable) Then
        If Not quiet Then Notify T("msg.page.startsWithTable", pageNo)
        Exit Function
    End If
    Set PageStartPara = para
End Function

Public Function SetPageNumberFrom(ByVal doc As Document, ByVal pageNo As Long, ByVal style As String, _
                                  ByVal position As String) As Long
    Dim total As Long, para As Paragraph, anchor As Range
    doc.Repaginate
    total = doc.ComputeStatistics(wdStatisticPages)
    If pageNo < 1 Or pageNo > total Then
        Notify T("msg.page.noSuchPage", pageNo, total)
        Exit Function
    End If
    If total >= 2 And CoverState(doc) = "" Then
        SetCover doc, Ask(T("msg.page.coverAsk"))
    End If
    If pageNo = 1 And CoverState(doc) = "1" Then
        If total < 2 Then
            Notify T("msg.page.coverOnly")
            Exit Function
        End If
        pageNo = 2
    End If
    Set para = PageStartPara(doc, pageNo)
    If para Is Nothing Then Exit Function
    ' the paragraph's own mark: whatever EnsureSectionStart inserts or deletes before it, it stays in
    ' the first paragraph of the new section
    Set anchor = doc.Range(para.Range.End - 1, para.Range.End - 1)
    If pageNo > 1 Then EnsureSectionStart doc, para       ' page 1 is the document start: no break
    SetMarkAtSection doc, anchor.Sections(1), style, position
    If position = "chapter" Then SplitChaptersInMarkRange doc, anchor.Sections(1).Range.Start
    RecomputePageNumbers doc, True
    SyncFootnoteNumbers doc                            ' sections made here: footnote starts (modFootnotes)
    SetPageNumberFrom = pageNo
End Function

' Pattern "chapter": every BAB between the mark at markStart and the next mark gets its own section,
' so its first page takes the chapter-first-page position. BABs already start a page, so the layout
' and the text do not change.
Private Sub SplitChaptersInMarkRange(ByVal doc As Document, ByVal markStart As Long)
    Dim m As Collection, k As Long, r As Variant, stopPos As Long, all As Collection
    Dim c As New Collection, i As Long, st As Long
    Set m = ReadMarks(doc)
    stopPos = doc.Content.End
    For k = 1 To m.Count
        r = m(k)
        If r(1) > markStart Then stopPos = r(1): Exit For
    Next k
    Set all = ChapterParagraphs(doc)
    For i = 1 To all.Count
        st = all(i).Range.Start
        If st >= markStart And st < stopPos Then c.Add all(i)
    Next i
    EnsureStarts doc, c
End Sub

Private Function OutsidePosition(ByVal p As Object) As String
    If BodyPosition(p) = "outside" Or Left$(BodyPosition(p), 3) = "top" Then
        OutsidePosition = "outside"
    Else
        OutsidePosition = "outsideBottom"
    End If
End Function

' True when a mark at position numbers the outer side: by itself, or "chapter" with such a body position.
Private Function MarkIsOutside(ByVal position As String, ByVal p As Object) As Boolean
    If position = "chapter" Then position = BodyPosition(p)
    MarkIsOutside = IsOutside(position)
End Function

' Numbers of one section under a mark. A landscape section (modLandscape) gets plain fields here
' too; RecomputePageNumbers ends with LandscapeNumbers, which turns them into its number boxes.
Private Sub ApplyMark(ByVal doc As Document, ByVal sec As Section, ByVal style As String, _
                      ByVal position As String, ByVal restart As Boolean, ByVal p As Object)
    Dim bodyPos As String, firstPos As String, first As Boolean
    ClearSectionNumbers sec
    If position = "chapter" And style <> "none" Then
        bodyPos = BodyPosition(p)
        firstPos = PStr(p, "pageNumbers.body.chapterFirstPage", "bottomCenter")
        If firstPos <> bodyPos Then first = OpensWithTitle(doc, sec)
    End If
    If CBool(sec.PageSetup.DifferentFirstPageHeaderFooter) <> first Then     ' an equal value costs a new layout too
        If first Then CopyPrimaryTo sec, HF_FIRST
        sec.PageSetup.DifferentFirstPageHeaderFooter = first
    End If
    If style = "none" Then
        SetNumbering sec, "arabic", False
        Exit Sub
    End If
    Select Case position
        Case "chapter"
            If first Then PutPageNumber sec, HF_FIRST, firstPos
            PutPageNumber sec, HF_PRIMARY, bodyPos
        Case "outside"
            PutPageNumber sec, HF_PRIMARY, OutsidePosition(p)
        Case Else
            PutPageNumber sec, HF_PRIMARY, position
    End Select
    SetNumbering sec, style, restart
End Sub

Private Function SectionHasNumber(ByVal sec As Section) As Boolean
    Dim i As Long
    If SectionHasBox(sec) Then SectionHasNumber = True: Exit Function
    For i = 1 To 3
        If HasPageField(sec.Headers(i).Range) Or HasPageField(sec.Footers(i).Range) Then
            SectionHasNumber = True
            Exit Function
        End If
    Next i
End Function

' A mark starts again at 1 only where the number style changes: the first numbered mark, or one whose
' style differs from the last numbered mark before it. Marks of the same style continue the count, so
' a row per BAB (first page bottom centre, next page bottom right, ...) keeps 1, 2, 3 across chapters.
' Marks without numbers are skipped: unnumbered pages still count, as Word counts them.
Private Function MarkRestarts(ByVal marks As Collection, ByVal gov As Variant) As Boolean
    Dim k As Long, r As Variant, prevStyle As String
    If gov(3) = "none" Then Exit Function
    For k = 1 To marks.Count
        r = marks(k)
        If r(0) = gov(0) Then Exit For
        If r(3) <> "none" Then prevStyle = CStr(r(3))
    Next k
    MarkRestarts = (prevStyle <> CStr(gov(3)))
End Function

Public Sub RecomputePageNumbers(ByVal doc As Document, Optional ByVal keepUnmarked As Boolean = False)
    Dim m As Collection, sec As Section, gov As Variant, p As Object, k As Long
    Dim oddEven As Boolean, marked() As Boolean, wasOddEven As Boolean, outer() As Boolean, pos As String
    Set m = ReadMarks(doc)
    Set p = GetDocProfile(doc)
    ReDim marked(1 To doc.Sections.Count)
    ReDim outer(1 To doc.Sections.Count)
    oddEven = doc.Sections(1).PageSetup.OddAndEvenPagesHeaderFooter
    wasOddEven = oddEven
    For k = doc.Sections.Count To 1 Step -1             ' last to first: see LAST_TO_FIRST
        Set sec = doc.Sections(k)
        BusyBreathe k                                ' every section renumbered: let Word repaint
        gov = GoverningMark(m, sec.Index)
        If Not IsEmpty(gov) Then
            marked(sec.Index) = True
            ApplyMark doc, sec, CStr(gov(3)), CStr(gov(4)), (gov(2) = sec.Index) And MarkRestarts(m, gov), p
            If gov(3) <> "none" Then outer(sec.Index) = MarkIsOutside(CStr(gov(4)), p)
            If outer(sec.Index) Then oddEven = True
        ElseIf Not keepUnmarked Then
            ClearSectionNumbers sec
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
            SetNumbering sec, "arabic", False
        End If
    Next k
    If oddEven Then
        EvenHeadersOn doc, Not wasOddEven                ' even pages keep header / footer text
        For k = doc.Sections.Count To 1 Step -1
            Set sec = doc.Sections(k)
            BusyBreathe k                                ' let Word repaint
            pos = StoryPosition(sec, HF_PRIMARY)
            If pos <> "none" Then
                ' a section kept as it was gets an even-page number only when it has none
                If marked(sec.Index) Or Not (HasPageField(sec.Headers(HF_EVEN).Range) Or _
                                             HasPageField(sec.Footers(HF_EVEN).Range)) Then
                    UnlinkSection sec
                    If outer(sec.Index) Or Not IsOutside(BodyPosition(p)) Then pos = MirrorPosition(pos)
                    PutPageNumber sec, HF_EVEN, pos
                End If
            End If
        Next k
    End If
    ' the cover never shows a number: hide it on the first page of section 1 only
    If CoverState(doc) = "1" Then
        Set sec = doc.Sections(1)
        If SectionHasNumber(sec) Then
            If Not sec.PageSetup.DifferentFirstPageHeaderFooter Then CopyPrimaryTo sec, HF_FIRST
            sec.PageSetup.DifferentFirstPageHeaderFooter = True
            RemovePageFields sec.Headers(HF_FIRST).Range
            RemovePageFields sec.Footers(HF_FIRST).Range
            RemoveBoxes sec, HF_FIRST
        End If
    End If
    LandscapeNumbers doc                     ' landscape pages: numbers in their boxes
End Sub

Public Function StyleLabel(ByVal style As String) As String
    Select Case style
        Case "lowerRoman": StyleLabel = T("msg.page.style.lowerRoman")
        Case "upperRoman": StyleLabel = T("msg.page.style.upperRoman")
        Case Else: StyleLabel = T("msg.page.style.arabic")
    End Select
End Function

Public Function PositionLabel(ByVal position As String, ByVal p As Object) As String
    Select Case position
        Case "topLeft": PositionLabel = T("msg.page.pos.topLeft")
        Case "topCenter": PositionLabel = T("msg.page.pos.topCenter")
        Case "topRight": PositionLabel = T("msg.page.pos.topRight")
        Case "bottomLeft": PositionLabel = T("msg.page.pos.bottomLeft")
        Case "bottomCenter": PositionLabel = T("msg.page.pos.bottomCenter")
        Case "bottomRight": PositionLabel = T("msg.page.pos.bottomRight")
        Case "chapter"
            PositionLabel = T("msg.page.pos.chapter", _
                PositionLabel(PStr(p, "pageNumbers.body.chapterFirstPage", "bottomCenter"), p), _
                PositionLabel(BodyPosition(p), p))
        Case "outside"
            PositionLabel = T("msg.page.pos.outside")
            If Not p Is Nothing Then
                If OutsidePosition(p) = "outsideBottom" Then PositionLabel = T("msg.page.pos.outsideBottom")
            End If
        Case "outsideBottom": PositionLabel = T("msg.page.pos.outsideBottom")
        Case Else: PositionLabel = position
    End Select
End Function

Private Function MarkMessage(ByVal doc As Document, ByVal pageNo As Long, ByVal style As String, _
                             ByVal position As String) As String
    If style = "none" Then
        MarkMessage = T("msg.page.markNone", pageNo)
    Else
        MarkMessage = T("msg.page.mark", StyleLabel(style), PositionLabel(position, GetDocProfile(doc)), pageNo)
    End If
End Function

Public Function SK_SetPageNumberFrom(ByVal pageNo As Long, ByVal style As String, ByVal position As String) As Long
    SK_SetPageNumberFrom = SetPageNumberFrom(ActiveDocument, pageNo, style, position)
End Function

' "page|style|position;page|style|position" for the active document.
Public Function SK_PageMarks() As String
    Dim c As Collection, k As Long, out As String
    Set c = PageMarks(ActiveDocument)
    For k = 1 To c.Count
        If k > 1 Then out = out & ";"
        out = out & c(k)
    Next k
    SK_PageMarks = out
End Function

Public Sub SK_RecomputePageNumbers()
    RecomputePageNumbers ActiveDocument
End Sub

' ---------- "No. Halaman" form (frmPageNum) ----------

' "cover;page|style|position;..." the form shows: the document's marks and cover answer, or defaults
' (Roman from page 2 when the document has one, Arabic "chapter" pattern from the page of the first BAB).
Public Function SK_PageNumFormState() As String
    Dim doc As Document, c As Collection, k As Long, out As String, cv As String
    Dim p As Object, pos As String, chapters As Collection, pg As Long
    Set doc = ActiveDocument
    cv = CoverState(doc)
    If cv = "" Then cv = "1"
    out = cv
    Set c = PageMarks(doc)
    If c.Count > 0 Then
        For k = 1 To c.Count
            out = out & ";" & c(k)
        Next k
    Else
        Set p = GetDocProfile(doc)
        pos = FrontPosition(p)
        Select Case pos
            Case "topLeft", "topCenter", "topRight", "bottomLeft", "bottomCenter", "bottomRight", "outside", "outsideBottom"
            Case Else: pos = "bottomCenter"
        End Select
        doc.Repaginate
        If doc.ComputeStatistics(wdStatisticPages) >= 2 Then out = out & ";2|lowerRoman|" & pos
        Set chapters = ChapterParagraphs(doc)
        If chapters.Count > 0 Then
            pg = PageOf(chapters(1).Range)
            If pg > 2 Then out = out & ";" & pg & "|arabic|chapter"
        End If
    End If
    SK_PageNumFormState = out
End Function

Private Function ValidStyle(ByVal s As String) As Boolean
    ValidStyle = (s = "arabic" Or s = "lowerRoman" Or s = "upperRoman" Or s = "none")
End Function

Private Function ValidPosition(ByVal s As String) As Boolean
    Select Case s
        Case "topLeft", "topCenter", "topRight", "bottomLeft", "bottomCenter", "bottomRight", "chapter", _
             "outside", "outsideBottom", "none"
            ValidPosition = True
    End Select
End Function

' rows = "2|lowerRoman|bottomCenter;4|arabic|chapter". Checks every row; returns "" when valid, else the
' Indonesian message (rows are left untouched either way).
Private Function PageNumRowsError(ByVal doc As Document, ByVal cover As Boolean, ByVal rows As String) As String
    Dim items() As String, f() As String, i As Long, pg As Long, last As Long, total As Long
    If Len(Trim$(rows)) = 0 Then PageNumRowsError = T("msg.pagenum.noRow"): Exit Function
    doc.Repaginate
    total = doc.ComputeStatistics(wdStatisticPages)
    items = Split(rows, ";")
    For i = 0 To UBound(items)
        f = Split(items(i), "|")
        If UBound(f) <> 2 Then PageNumRowsError = T("msg.pagenum.incomplete", i + 1): Exit Function
        If Not IsNumeric(f(0)) Then PageNumRowsError = T("msg.pagenum.notNumber", i + 1): Exit Function
        If InStr(f(0), ".") > 0 Or InStr(f(0), ",") > 0 Then PageNumRowsError = T("msg.pagenum.notWhole", i + 1): Exit Function
        pg = CLng(f(0))
        If pg < 1 Or pg > total Then
            PageNumRowsError = T("msg.pagenum.noPage", i + 1, pg, total)
            Exit Function
        End If
        If pg <= last Then PageNumRowsError = T("msg.pagenum.order", i + 1): Exit Function
        If cover And pg = 1 Then PageNumRowsError = T("msg.pagenum.coverRow"): Exit Function
        If Not ValidStyle(f(1)) Then PageNumRowsError = T("msg.pagenum.pickStyle", i + 1): Exit Function
        If Not ValidPosition(f(2)) Then PageNumRowsError = T("msg.pagenum.pickPos", i + 1): Exit Function
        ' SetPageNumberFrom would refuse this row only after the later rows were applied (final review #1)
        If PageStartPara(doc, pg, True) Is Nothing Then PageNumRowsError = T("msg.page.startsWithTable", pg): Exit Function
        last = pg
    Next i
End Function

' Apply the form's table: cover answer, marks not in the table removed, rows set last to first, one undo
' record. False (with a message, nothing changed) on invalid input.
Public Function SK_PageNumApply(ByVal cover As Boolean, ByVal rows As String) As Boolean
    Dim doc As Document, msg As String, items() As String, f() As String, i As Long, k As Long
    Dim marks As Collection, keep As String, undoOpen As Boolean, codesHidden As Boolean
    Dim screenWas As Boolean, deleted As Boolean, lErrNum As Long, sErrDesc As String, ok As Boolean
    Dim parked As Range
    On Error GoTo Fail
    Set doc = ActiveDocument
    msg = PageNumRowsError(doc, cover, rows)
    If Len(msg) > 0 Then Notify msg: Exit Function
    codesHidden = HideFieldCodes()
    Set parked = ParkSelection()                     ' no page setup while the cursor is in a note
    screenWas = Application.ScreenUpdating
    Application.ScreenUpdating = False
    undoOpen = BeginUndo("pagenum.apply")
    SetCover doc, cover
    items = Split(rows, ";")
    keep = ";"
    For i = 0 To UBound(items)
        keep = keep & CLng(Split(items(i), "|")(0)) & ";"
    Next i
    Set marks = PageMarks(doc)
    For k = marks.Count To 1 Step -1
        If InStr(keep, ";" & Split(marks(k), "|")(0) & ";") = 0 Then
            If DeletePageMarkAt(doc, CLng(Split(marks(k), "|")(0))) Then deleted = True
        End If
    Next k
    ok = True
    For i = UBound(items) To 0 Step -1
        f = Split(items(i), "|")
        If SetPageNumberFrom(doc, CLng(f(0)), f(1), f(2)) = 0 Then ok = False: Exit For
    Next i
    RecomputePageNumbers doc, Not deleted
    SK_PageNumApply = ok
Done:
    On Error Resume Next
    If undoOpen Then EndUndo
    Application.ScreenUpdating = screenWas
    RestoreFieldCodes codesHidden
    UnparkSelection parked
    Exit Function
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR action=pagenum.apply word=" & Application.Version & " err=" & lErrNum & " " & sErrDesc
    Notify T("msg.err.pagenum", sErrDesc, SK_HomeDir()), True
    SK_PageNumApply = False
    Resume Done
End Function

' ---------- generator ----------

' Position of the plain PAGE field of header / footer hf ("none" if there is none).
Public Function HfPosition(ByVal sec As Section, ByVal hf As Long) As String
    Dim para As Paragraph
    Set para = FieldPara(sec.Headers(hf).Range)
    If Not para Is Nothing Then
        Select Case para.Alignment            ' not para.Format: Word crashed in the header edits after it (2026-12-22)
            Case wdAlignParagraphLeft: HfPosition = "topLeft"
            Case wdAlignParagraphCenter: HfPosition = "topCenter"
            Case Else: HfPosition = "topRight"
        End Select
        Exit Function
    End If
    Set para = FieldPara(sec.Footers(hf).Range)
    If Not para Is Nothing Then
        Select Case para.Alignment
            Case wdAlignParagraphLeft: HfPosition = "bottomLeft"
            Case wdAlignParagraphRight: HfPosition = "bottomRight"
            Case Else: HfPosition = "bottomCenter"
        End Select
        Exit Function
    End If
    HfPosition = "none"
End Function

' Position of the number of header / footer hf: the plain field, else a landscape page's number box.
Private Function StoryPosition(ByVal sec As Section, ByVal hf As Long) As String
    Dim box As String
    StoryPosition = HfPosition(sec, hf)
    If StoryPosition = "none" Then
        box = BoxPosition(sec, hf)
        If Len(box) > 0 Then StoryPosition = box
    End If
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

' The paragraph that opens the page of title para: para itself, or on an approval page with a letterhead above
' its title (modCover) the line that has the page break.
Private Function PageOpener(ByVal para As Paragraph) As Paragraph
    Dim q As Paragraph, i As Long
    Set PageOpener = para
    If para.Format.PageBreakBefore Then Exit Function
    Set q = para.Previous
    Do While Not q Is Nothing And i < 4
        If ParaStyleName(q) <> ST_BODY_PREFIX & 1 Then Exit Function
        If q.Format.PageBreakBefore Then Set PageOpener = q: Exit Function
        Set q = q.Previous
        i = i + 1
    Loop
End Function

' Returns True when the layout was generated, False when the request was rejected (a message was shown).
' oddEven: every number is mirrored on even pages. Without it odd/even headers still go on when a position
' of the profile is an outer one; the other positions then stay the same on both sides.
Public Function PageGen(ByVal startIndex As Long, ByVal layout As String, ByVal biblioBottom As Boolean, _
                        ByVal oddEven As Boolean) As Boolean
    Dim doc As Document, p As Object, spec As Object
    Dim titles As Collection, chapters As Collection, startPara As Paragraph, biblioPara As Paragraph
    Dim romanIdx As Long, chapIdx As Long, biblioIdx As Long, sec As Section, firstPos As String, i As Long
    Dim pos() As String, twoSided As Boolean, wasOddEven As Boolean
    Set doc = ActiveDocument

    ' validate first: a rejected request must not change the saved layout
    Set chapters = ChapterParagraphs(doc)
    If chapters.Count = 0 Then
        Notify T("msg.pagegen.noChapter")
        Exit Function
    End If
    Set titles = TitleParagraphs(doc)
    If startIndex < 1 Or startIndex > titles.Count Then
        Notify T("msg.pagegen.pickStart")
        Exit Function
    End If
    Set startPara = titles(startIndex)
    If startPara.Range.Start > chapters(1).Range.Start Then
        Notify T("msg.pagegen.afterChapter", ChapterLabel(chapters(1)), chapters(1).Range.Information(wdActiveEndAdjustedPageNumber))
        Exit Function
    End If
    If startPara.Range.Start = chapters(1).Range.Start Then
        ' the chosen title is itself the first BAB (e.g. KATA PENGANTAR given Ctrl+1)
        If chapters.Count < 2 Then
            Notify T("msg.pagegen.noOtherChapter")
            Exit Function
        End If
        If Not Ask(T("msg.pagegen.convertAsk", ChapterLabel(startPara))) Then Exit Function
        ApplyNonChapterTitle startPara, False   ' keeps the title-list index (the cover is not a title)
        Set chapters = ChapterParagraphs(doc)
        Set titles = TitleParagraphs(doc)       ' same index: the converted paragraph stays in document order
        Set startPara = titles(startIndex)
    End If

    DeletePageMarks doc, True          ' the generator owns the whole layout: no "from this page" marks left
    Set spec = GetDocSpec(doc)
    If Len(layout) = 0 Then
        If spec("presets").Exists("pagenum") Then spec("presets").Remove "pagenum"      ' follow the profile
    Else
        spec("presets")("pagenum") = layout
    End If
    SetDocSpec doc, spec
    Set p = GetDocProfile(doc)

    ' section starts, applied from the end of the document to the start
    If biblioBottom Then
        Set biblioPara = FindBiblioPara(doc)
        If Not biblioPara Is Nothing Then EnsureSectionStart doc, biblioPara
    End If
    EnsureStarts doc, chapters
    EnsureSectionStart doc, PageOpener(startPara)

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
    ReDim pos(1 To doc.Sections.Count)               ' position of each numbered section's ordinary pages
    twoSided = oddEven
    wasOddEven = doc.Sections(1).PageSetup.OddAndEvenPagesHeaderFooter

    For i = doc.Sections.Count To 1 Step -1             ' last to first: see LAST_TO_FIRST
        Set sec = doc.Sections(i)
        BusyBreathe i                                ' every section rewritten: let Word repaint
        If sec.Index < romanIdx Then
            ClearSectionNumbers sec
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
            SetNumbering sec, "arabic", False
        ElseIf sec.Index < chapIdx Then
            ClearSectionNumbers sec
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
            pos(i) = FrontPosition(p)
            PutPageNumber sec, HF_PRIMARY, pos(i)
            SetNumbering sec, "lowerRoman", (sec.Index = romanIdx)
        ElseIf biblioIdx > 0 And sec.Index >= biblioIdx Then    ' Daftar Pustaka and every section after it (M12)
            ClearSectionNumbers sec
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
            ' "no number on a chapter's first page" (UII, UNAIR, UNDIP) is about BAB pages: the
            ' bibliography and appendices still carry numbers, at the body position
            If firstPos = "none" Then pos(i) = BodyPosition(p) Else pos(i) = firstPos
            PutPageNumber sec, HF_PRIMARY, pos(i)
            SetNumbering sec, "arabic", False
        ElseIf OpensWithTitle(doc, sec) Then
            pos(i) = BodyPosition(p)
            FormatBodySection sec, p, (sec.Index = chapIdx)
        Else
            pos(i) = BodyPosition(p)
            FormatContinuationSection sec, p
        End If
        If IsOutside(pos(i)) Then twoSided = True
        If oddEven Then pos(i) = MirrorPosition(pos(i))      ' even pages from here on; an outer position stays itself
    Next i

    If twoSided Then
        SetEvenPages doc, pos, Not (oddEven Or wasOddEven)
    Else
        For i = doc.Sections.Count To 1 Step -1
            BusyBreathe i                                ' let Word repaint
            doc.Sections(i).PageSetup.OddAndEvenPagesHeaderFooter = False
        Next i
    End If
    LandscapeNumbers doc
    SyncFootnoteNumbers doc                            ' sections made here: footnote starts (modFootnotes)
    PageGen = True
End Function

Public Function SK_PageGen(ByVal startIndex As Long, ByVal layout As String, ByVal biblioBottom As Boolean, _
                           ByVal oddEven As Boolean) As Boolean
    Dim undoOpen As Boolean, screenWas As Boolean, codesHidden As Boolean
    Dim lErrNum As Long, sErrDesc As String, parked As Range
    On Error GoTo Fail
    BusyStart "msg.busy.pagegen"                     ' walks every section of the document
    codesHidden = HideFieldCodes()
    Set parked = ParkSelection()                     ' no page setup while the cursor is in a note
    screenWas = Application.ScreenUpdating
    Application.ScreenUpdating = False
    undoOpen = BeginUndo("pagegen")
    SK_PageGen = PageGen(startIndex, layout, biblioBottom, oddEven)
Done:
    On Error Resume Next
    If undoOpen Then EndUndo
    Application.ScreenUpdating = screenWas
    RestoreFieldCodes codesHidden
    UnparkSelection parked
    BusyEnd
    Exit Function
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR action=pagegen word=" & Application.Version & " err=" & lErrNum & " " & sErrDesc
    Notify T("msg.err.pagegen", sErrDesc, SK_HomeDir()), True
    Resume Done
End Function

Public Sub PageReset(ByVal doc As Document)
    Dim sec As Section, i As Long
    DeletePageMarks doc, True
    For i = doc.Sections.Count To 1 Step -1             ' last to first: see LAST_TO_FIRST
        Set sec = doc.Sections(i)
        BusyBreathe i                                ' every section cleared: let Word repaint
        ClearSectionNumbers sec
        sec.PageSetup.DifferentFirstPageHeaderFooter = False
        sec.PageSetup.OddAndEvenPagesHeaderFooter = False
        SetNumbering sec, "arabic", False
    Next i
End Sub

Public Sub SK_PageReset()
    Dim codesHidden As Boolean, ok As Boolean, parked As Range
    On Error GoTo Fail
    codesHidden = HideFieldCodes()
    Set parked = ParkSelection()                     ' no page setup while the cursor is in a note
    FailPoint "pagereset"
    PageReset ActiveDocument
    ok = True
Done:
    RestoreFieldCodes codesHidden
    UnparkSelection parked
    If ok Then Notify T("msg.page.resetDone")
    Exit Sub
Fail:
    WriteLog "ERROR SK_PageReset err=" & Err.Number & " " & Err.Description
    Notify T("msg.err.pagereset", Err.Description), True
    Resume Done
End Sub
