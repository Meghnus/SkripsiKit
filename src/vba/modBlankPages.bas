Attribute VB_Name = "modBlankPages"
Option Explicit

' "Hapus Halaman Kosong" (action page.removeBlank): pages that show nothing, mostly left by Ctrl+Enter or by
' Enter pressed too often. A student sees an empty page, types on it, and the text jumps to the next page.
' BlankPages looks at the pages Word really shows. One question about a page costs Word 0.06 s on a big thesis,
' a minute for all of them, so only the pages where something can leave one empty are asked about. Pages Word
' adds by itself for two-sided printing hold no text position, so they are never found.
' Safety contract: only blanks, empty paragraphs and manual page breaks are deleted. A section break, a
' picture, a field, a visible bookmark, a comment or an empty numbered line keeps its page.

Private Const MAX_CHARS As Long = 500            ' a longer page is not empty: its text is not even read
Private Const MAX_SHOWN As Long = 5              ' page numbers named in the question
Private Const MANY_ENTERS As String = "^p^p^p^p^p^p^p^p"

Public Sub DoRemoveBlankPages()
    Dim doc As Document, pages As Collection, rest As Long, n As Long, msg As String, again As Object, i As Long
    Set doc = ActiveDocument
    gStep = "blank.find"
    BusyStart "msg.busy.blank"
    Set pages = BlankPages(doc, Nothing)
    BusyEnd
    n = pages.Count
    If n = 0 Then
        Notify T("msg.blank.none")
        Exit Sub
    End If
    If n = 1 Then msg = T("msg.blank.askOne", pages(1)(0)) Else msg = T("msg.blank.ask", PageNames(pages), n)
    If Not Ask(msg) Then Exit Sub
    gStep = "blank.remove"
    BusyStart "msg.busy.blank"
    RemovePages doc, pages
    Set again = CreateObject("Scripting.Dictionary")
    For i = 1 To n
        again(CLng(pages(i)(0) - i + 1)) = True   ' what follows the page moved up to here
    Next i
    rest = BlankPages(doc, again).Count
    BusyEnd
    If rest > 0 Then
        Notify T("msg.blank.left", rest)
        Exit Sub
    End If
    msg = T("msg.blank.done", n)                 ' no second box: the pages are visibly gone
    NoteMessage msg
    If Not SK_IsQuiet() Then Application.StatusBar = msg
End Sub

' "8", "8 dan 12", "8, 12, dan 15", "8, 12, 15, 18, 21, dan 9 lainnya"
Private Function PageNames(ByVal pages As Collection) As String
    Dim i As Long, s As String
    If pages.Count = 2 Then
        PageNames = T("msg.blank.two", pages(1)(0), pages(2)(0))
        Exit Function
    End If
    For i = 1 To pages.Count
        If i > MAX_SHOWN Then Exit For
        If i = pages.Count Then
            PageNames = T("msg.blank.last", s, pages(i)(0))
            Exit Function
        End If
        If Len(s) > 0 Then s = s & ", "
        s = s & pages(i)(0)
    Next i
    PageNames = T("msg.blank.more", s, pages.Count - MAX_SHOWN)
End Function

' ---------- finding (reads only) ----------

' The empty pages in document order: Array(page as counted at the bottom left of Word, start, end). asked = the
' page numbers to look at, Nothing = every likely one.
Private Function BlankPages(ByVal doc As Document, ByVal asked As Object) As Collection
    Dim out As New Collection, n As Long, i As Long, s As Long, e As Long
    Set BlankPages = out
    n = doc.Range(0, 0).Information(wdNumberOfPagesInDocument)
    If n < 2 Then Exit Function
    If asked Is Nothing Then Set asked = LikelyPages(doc)
    For i = 1 To n
        If asked.Exists(i) Then
            s = doc.GoTo(wdGoToPage, wdGoToAbsolute, i).Start
            If i < n Then e = doc.GoTo(wdGoToPage, wdGoToAbsolute, i + 1).Start Else e = doc.Content.End
            If e > s And e - s <= MAX_CHARS Then
                If ShowsNothing(doc.Range(s, e)) Then out.Add Array(i, s, e)
            End If
        End If
    Next i
    If out.Count = n Then Set BlankPages = New Collection      ' a document without any content
End Function

' Numbers of the pages that may be empty: one that ends with a break on a line of its own, one before a title
' that opens its page, one within many empty lines, the last one.
Private Function LikelyPages(ByVal doc As Document) As Object
    Dim d As Object, r As Range, p As Long, last As Long
    Set d = CreateObject("Scripting.Dictionary")
    Set LikelyPages = d
    AskAbout doc, d, doc.Content.End - 1
    last = 0
    Set r = doc.Content
    Do While NextHit(r, "^12", last)                           ' page breaks and section breaks
        AskAbout doc, d, r.Start
    Loop
    last = 0
    Set r = doc.Content
    r.Find.ParagraphFormat.PageBreakBefore = True
    Do While NextHit(r, "", last)
        If r.Start > 0 Then AskAbout doc, d, r.Start - 1
    Loop
    last = 0
    Set r = doc.Content
    Do While NextHit(r, MANY_ENTERS, last)
        For p = doc.Range(r.Start, r.Start).Information(wdActiveEndPageNumber) To _
                doc.Range(r.End, r.End).Information(wdActiveEndPageNumber)
            d(p) = True
        Next p
    Loop
End Function

' The next hit; r is the hit then. last = end of the hit before (0 at first): a hit that ends no further is the
' same one again (Word finds the last paragraph of a document over and over).
Private Function NextHit(ByVal r As Range, ByVal what As String, ByRef last As Long) As Boolean
    If last > 0 Then r.Collapse wdCollapseEnd
    With r.Find
        .Text = what
        .Forward = True
        .Wrap = wdFindStop
        .Format = (Len(what) = 0)
        .MatchWildcards = False
        NextHit = .Execute
    End With
    If NextHit Then NextHit = (r.End > last)
    last = r.End
End Function

' The page of position pos, when nothing stands before pos in its paragraph.
Private Sub AskAbout(ByVal doc As Document, ByVal d As Object, ByVal pos As Long)
    Dim s As Long
    s = doc.Range(pos, pos).Paragraphs(1).Range.Start
    If pos - s > MAX_CHARS Then Exit Sub
    If pos > s Then
        If Not OnlyBlanks(doc.Range(s, pos).Text) Then Exit Sub
    End If
    d(CLng(doc.Range(pos, pos).Information(wdActiveEndPageNumber))) = True
End Sub

Public Function OnlyBlanks(ByVal s As String) As Boolean
    Dim v As Variant
    For Each v In Array(vbCr, Chr$(12), Chr$(11), vbTab, " ", Chr$(160))
        s = Replace(s, v, "")
    Next v
    OnlyBlanks = (Len(s) = 0)
End Function

Public Function ShowsNothing(ByVal r As Range) As Boolean
    Dim n As Long, o As Object
    r.TextRetrievalMode.IncludeHiddenText = True               ' hidden text is content too
    If Not OnlyBlanks(r.Text) Then Exit Function
    If r.Information(wdWithInTable) Then Exit Function
    If r.Sections.Count > 1 Then Exit Function                 ' a continuous section break inside
    If r.Fields.Count + r.InlineShapes.Count + r.Bookmarks.Count + r.Comments.Count > 0 Then Exit Function
    If r.Revisions.Count > 0 Then Exit Function
    If r.ListParagraphs.Count > 0 Then Exit Function           ' an empty numbered line shows its number
    n = 1
    On Error Resume Next
    Set o = r
    n = o.ContentControls.Count                                ' late-bound: not in every Word
    If n = 0 Then n = 1: n = r.ShapeRange.Count
    On Error GoTo 0
    ShowsNothing = (n = 0)
End Function

' ---------- removing ----------

' Last page first, so the earlier positions stay valid. What ends the page before stays: the text that follows
' then starts on the page that was empty.
Private Sub RemovePages(ByVal doc As Document, ByVal pages As Collection)
    Dim i As Long
    For i = pages.Count To 1 Step -1
        RemovePage doc, doc.Range(pages(i)(1), pages(i)(2))
    Next i
End Sub

Private Sub RemovePage(ByVal doc As Document, ByVal r As Range)
    Dim atEnd As Boolean, opens As Boolean
    If r.End >= doc.Content.End Then
        atEnd = True                                           ' the last paragraph mark cannot go
    ElseIf r.End = r.Sections(1).Range.End Then
        atEnd = True                                           ' a section break: it carries margins and page numbers
    Else
        opens = (doc.Range(r.End, r.End).Paragraphs(1).PageBreakBefore <> 0)
    End If
    If atEnd Then r.MoveEnd wdCharacter, -1
    If atEnd Or opens Then ExtendBack doc, r                   ' what follows opens its own page
    If r.End > r.Start Then r.Delete
    If atEnd Then PullUp doc, r.Start
End Sub

' r also takes the page breaks and empty lines right before it, never past the start of its section.
Private Sub ExtendBack(ByVal doc As Document, ByVal r As Range)
    Dim first As Long, ch As String, para As Paragraph
    first = r.Sections(1).Range.Start
    Do While r.Start > first
        ch = doc.Range(r.Start - 1, r.Start).Text
        If ch = Chr$(12) Then
            r.Start = r.Start - 1
        ElseIf ch = vbCr Then
            Set para = doc.Range(r.Start - 1, r.Start - 1).Paragraphs(1)
            If para.Range.Start >= first And IsBreakFiller(para) And para.Range.ListFormat.ListType = wdListNoNumbering Then
                r.Start = para.Range.Start
            Else
                Do While Right$(para.Range.Text, 2) = Chr$(12) & vbCr And Len(para.Range.Text) > 2   ' "text<break>"
                    doc.Range(r.Start - 2, r.Start - 1).Delete
                Loop
                Exit Do
            End If
        Else
            Exit Do
        End If
    Loop
End Sub

' The mark that had to stay (section break, last paragraph mark) can still stand alone on a page when the text
' before it fills its page to the last line. It then closes that text's own paragraph, whose format it takes.
Private Sub PullUp(ByVal doc As Document, ByVal pos As Long)
    Dim tail As Paragraph, prev As Paragraph
    Set tail = doc.Range(pos, pos).Paragraphs(1)
    If Len(tail.Range.Text) > 1 Or tail.Range.Start < 1 Then Exit Sub
    If tail.Range.Start = tail.Range.Sections(1).Range.Start Then Exit Sub
    Set prev = tail.Previous
    If prev.Range.Information(wdWithInTable) Then Exit Sub
    If tail.Range.Information(wdActiveEndPageNumber) = _
       doc.Range(prev.Range.End - 1, prev.Range.End - 1).Information(wdActiveEndPageNumber) Then Exit Sub
    tail.Style = prev.Style
    tail.Format = prev.Format
    doc.Range(prev.Range.End - 1, prev.Range.End).Delete
End Sub
