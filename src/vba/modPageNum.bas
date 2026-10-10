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

Private Sub RemovePageFields(ByVal r As Range)
    Dim i As Long
    For i = r.Fields.Count To 1 Step -1
        If r.Fields(i).Type = wdFieldPage Then r.Fields(i).Delete
    Next i
    If Len(Trim$(Replace(r.Text, vbCr, ""))) = 0 Then r.Text = ""
End Sub

Public Sub ClearSectionNumbers(ByVal sec As Section)
    Dim i As Long
    UnlinkSection sec
    For i = 1 To 3
        RemovePageFields sec.Headers(i).Range
        RemovePageFields sec.Footers(i).Range
    Next i
End Sub

Public Sub PutPageNumber(ByVal sec As Section, ByVal hf As Long, ByVal position As String)
    Dim r As Range
    RemovePageFields sec.Headers(hf).Range
    RemovePageFields sec.Footers(hf).Range
    If position = "none" Then Exit Sub
    If Left$(position, 3) = "top" Then Set r = sec.Headers(hf).Range Else Set r = sec.Footers(hf).Range
    Select Case position
        Case "topRight", "bottomRight": r.ParagraphFormat.Alignment = wdAlignParagraphRight
        Case "topLeft", "bottomLeft": r.ParagraphFormat.Alignment = wdAlignParagraphLeft
        Case Else: r.ParagraphFormat.Alignment = wdAlignParagraphCenter
    End Select
    r.ParagraphFormat.FirstLineIndent = 0
    r.ParagraphFormat.LeftIndent = 0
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
        If nm = h1 Or nm = ST_NONCHAPTER Then c.Add para
    Next para
    Set TitleParagraphs = c
End Function

Public Function SK_TitleListText() As String
    Dim c As Collection, i As Long, para As Paragraph, kind As String, t As String, out As String
    Dim src As Document, tmp As Document
    Set src = ActiveDocument
    Set c = TitleParagraphs(src)
    ' Heading styles may be AllCaps, which makes Range.Text read back in capitals; read the
    ' real text from a hidden scratch copy with AllCaps switched off.
    On Error Resume Next
    Set tmp = Documents.Add(Visible:=False)
    If Not tmp Is Nothing Then
        tmp.Content.Font.AllCaps = False
        src.Activate
    End If
    On Error GoTo 0
    For i = 1 To c.Count
        Set para = c(i)
        If ParaStyleName(para) = ST_NONCHAPTER Then kind = "NONBAB" Else kind = "BAB"
        t = para.Range.Text
        If Not tmp Is Nothing Then
            On Error Resume Next
            tmp.Content.FormattedText = para.Range.FormattedText
            tmp.Content.Font.AllCaps = False
            t = tmp.Content.Text
            On Error GoTo 0
        End If
        t = Replace(Replace(t, Chr$(11), " "), vbCr, "")
        t = Trim$(Left$(t, 60))
        If Len(out) > 0 Then out = out & vbLf
        out = out & i & "|" & kind & "|" & t
    Next i
    If Not tmp Is Nothing Then
        On Error Resume Next
        tmp.Close wdDoNotSaveChanges
        src.Activate
        On Error GoTo 0
    End If
    SK_TitleListText = out
End Function

' Put para at the start of a section without splitting it: the break goes just before the
' previous paragraph's mark and the then-empty paragraph mark is removed, so paragraph and
' chapter counts do not change and no empty numbered heading appears.
Private Sub EnsureSectionStart(ByVal doc As Document, ByVal para As Paragraph)
    Dim start As Long, prev As Paragraph, r As Range, e As Paragraph
    start = para.Range.Start
    If para.Range.Sections(1).Range.Start = start Then Exit Sub
    Set prev = para.Previous
    If Not prev Is Nothing Then
        If Not prev.Range.Information(wdWithInTable) Then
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

Public Sub AutoChapter(ByVal doc As Document, Optional ByVal p As Object = Nothing)
    Dim n As Long, i As Long, para As Paragraph, sec As Section
    Dim bodyPos As String, firstPos As String
    If p Is Nothing Then Set p = GetDocProfile(doc)
    n = ChapterParagraphs(doc).Count
    If n = 0 Then
        Notify "Belum ada BAB di dokumen ini. Tandai judul bab dulu (shortcut BAB), lalu ulangi."
        Exit Sub
    End If
    For i = 1 To n
        EnsureSectionStart doc, ChapterParagraphs(doc)(i)
        Set para = ChapterParagraphs(doc)(i)
        para.PageBreakBefore = False
    Next i
    bodyPos = PStr(p, "pageNumbers.body.position", "topRight")
    firstPos = PStr(p, "pageNumbers.body.chapterFirstPage", "bottomCenter")
    For i = 1 To n
        Set sec = ChapterParagraphs(doc)(i).Range.Sections(1)
        UnlinkSection sec
        If firstPos <> bodyPos Then
            sec.PageSetup.DifferentFirstPageHeaderFooter = True
            PutPageNumber sec, HF_FIRST, firstPos
        Else
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
        End If
        PutPageNumber sec, HF_PRIMARY, bodyPos
        SetNumbering sec, "arabic", (i = 1)
    Next i
End Sub

' ---------- generator ----------

Private Function PrimaryPosition(ByVal sec As Section) As String
    If HasPageField(sec.Headers(HF_PRIMARY).Range) Then
        PrimaryPosition = "topRight"
    ElseIf HasPageField(sec.Footers(HF_PRIMARY).Range) Then
        If sec.Footers(HF_PRIMARY).Range.ParagraphFormat.Alignment = wdAlignParagraphRight Then
            PrimaryPosition = "bottomRight"
        Else
            PrimaryPosition = "bottomCenter"
        End If
    Else
        PrimaryPosition = "none"
    End If
End Function

Private Function MirrorPosition(ByVal pos As String) As String
    Select Case pos
        Case "topRight": MirrorPosition = "topLeft"
        Case "bottomRight": MirrorPosition = "bottomLeft"
        Case Else: MirrorPosition = pos
    End Select
End Function

Public Sub PageGen(ByVal startIndex As Long, ByVal layout As String, ByVal biblioBottom As Boolean, _
                   ByVal oddEven As Boolean)
    Dim doc As Document, p As Object, spec As Object, presets As Object
    Dim titles As Collection, chapters As Collection, startPara As Paragraph, para As Variant
    Dim romanIdx As Long, chapIdx As Long, biblioPara As Paragraph, sec As Section, lastChapStart As Long
    Set doc = ActiveDocument

    Set spec = GetDocSpec(doc)
    spec("presets")("pagenum") = layout
    SetDocSpec doc, spec
    Set p = GetDocProfile(doc)

    Set titles = TitleParagraphs(doc)
    Set chapters = ChapterParagraphs(doc)
    If chapters.Count = 0 Then
        Notify "Belum ada BAB di dokumen ini. Tandai judul bab dulu, lalu jalankan generator lagi."
        Exit Sub
    End If
    If startIndex < 1 Or startIndex > titles.Count Then
        Notify "Pilih judul tempat nomor Romawi dimulai."
        Exit Sub
    End If
    Set startPara = titles(startIndex)
    If startPara.Range.Start >= chapters(1).Range.Start Then
        Notify "Judul awal nomor Romawi harus berada sebelum BAB pertama."
        Exit Sub
    End If

    EnsureSectionStart doc, startPara
    lastChapStart = ChapterParagraphs(doc)(chapters.Count).Range.Start
    If biblioBottom Then
        For Each para In TitleParagraphs(doc)
            If ParaStyleName(para) = ST_NONCHAPTER And para.Range.Start > lastChapStart Then
                EnsureSectionStart doc, para
                Exit For
            End If
        Next para
    End If

    AutoChapter doc, p

    Set titles = TitleParagraphs(doc)
    romanIdx = titles(startIndex).Range.Sections(1).Index
    chapIdx = ChapterParagraphs(doc)(1).Range.Sections(1).Index
    For Each sec In doc.Sections
        If sec.Index < romanIdx Then
            ClearSectionNumbers sec
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
        ElseIf sec.Index < chapIdx Then
            UnlinkSection sec
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
            ClearSectionNumbers sec
            PutPageNumber sec, HF_PRIMARY, PStr(p, "pageNumbers.front.position", "bottomCenter")
            SetNumbering sec, "lowerRoman", (sec.Index = romanIdx)
        End If
    Next sec

    If biblioBottom Then
        lastChapStart = ChapterParagraphs(doc)(chapters.Count).Range.Start
        For Each para In TitleParagraphs(doc)
            If ParaStyleName(para) = ST_NONCHAPTER And para.Range.Start > lastChapStart Then
                Set sec = para.Range.Sections(1)
                UnlinkSection sec
                sec.PageSetup.DifferentFirstPageHeaderFooter = False
                ClearSectionNumbers sec
                PutPageNumber sec, HF_PRIMARY, "bottomCenter"
                SetNumbering sec, "arabic", False
                Exit For
            End If
        Next para
    End If

    For Each sec In doc.Sections
        sec.PageSetup.OddAndEvenPagesHeaderFooter = oddEven
        If oddEven And sec.Index >= romanIdx Then
            PutPageNumber sec, HF_EVEN, MirrorPosition(PrimaryPosition(sec))
        End If
    Next sec
End Sub

Public Sub SK_PageGen(ByVal startIndex As Long, ByVal layout As String, ByVal biblioBottom As Boolean, _
                      ByVal oddEven As Boolean)
    PageGen startIndex, layout, biblioBottom, oddEven
End Sub

Public Sub PageReset(ByVal doc As Document)
    Dim sec As Section
    For Each sec In doc.Sections
        ClearSectionNumbers sec
        sec.PageSetup.DifferentFirstPageHeaderFooter = False
        sec.PageSetup.OddAndEvenPagesHeaderFooter = False
    Next sec
End Sub

Public Sub SK_PageReset()
    PageReset ActiveDocument
End Sub
