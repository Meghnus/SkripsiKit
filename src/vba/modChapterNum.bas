Attribute VB_Name = "modChapterNum"
Option Explicit

' "Format nomor sub-bab di BAB ini" (owner 2026-12-25, 2026-12-26): one chapter numbers its subheadings
' A. / 1) / (a)... per level while every other chapter follows the guide. The choice is a bookmark over the
' chapter title, SK_NB_<code>_<n>: it moves and goes with the title. <code> has one character per level 2-9:
' "0" not chosen, "1"-"9" a form of FormOf, "d" decimal. The subheadings of that chapter sit in a list of
' their own, because one list has one format per level. Word renames and copies list templates as it likes,
' so the list is known by the text of its unused level 1, which is the bookmark's name. SyncChapterNumbers
' brings the document in line with the bookmarks: a subheading that is new in, or was moved out of, such a
' chapter follows.
'
' Also here: ReleaseTitles. Every title is kept with the next paragraph, so sentences numbered with title
' shortcuts, one after the other, are one block to Word and jump to the next page together.

Private Const NB_PREFIX As String = "SK_NB_"
Private Const NB_LEVEL As String = "[0-9d]"
Private Const NO_CHOICE As String = "00000000"
Private Const SENTENCE_LEN As Long = 60

Private mCode As String                      ' CaretCode of mCodeKey, looked up at mCodeAt
Private mCodeKey As String
Private mCodeAt As Double

' ---------- right-click menu (contextMenus14.xml) ----------

Public Sub SK_NumCtxGetLabel(ByVal control As Object, ByRef label)
    On Error Resume Next
    label = ""
    If control.Tag = "chapnum" And CaretLevel() > 2 Then
        label = T("ctx.chapnum.level", CaretLevel())
    Else
        label = T("ctx." & control.Tag)
    End If
End Sub

Public Sub SK_NumCtxGetVisible(ByVal control As Object, ByRef visible)
    On Error Resume Next
    visible = False
    visible = NumCtxVisible()
End Sub

Public Sub SK_NumCtxGetPressed(ByVal control As Object, ByRef pressed)
    On Error Resume Next
    pressed = False
    pressed = (control.Tag = "chapnum." & Mid$(CaretCode(), CaretLevel() - 1, 1))
End Sub

Public Sub SK_NumCtxOnAction(ByVal control As Object, ByVal pressed As Boolean)
    On Error Resume Next
    SK_Run control.Tag
End Sub

' On a title of a document SkripsiKit numbers. Cheap: the Selection only, no scan.
Public Function NumCtxVisible() As Boolean
    Dim doc As Document
    If Documents.Count = 0 Then Exit Function
    If gEydBusy Or gRemapBusy Or gSkBusy Then Exit Function
    Set doc = ActiveDocument
    If Not IsStyled(doc) Then Exit Function
    If doc.ProtectionType <> wdNoProtection Then Exit Function
    If Selection.StoryType <> wdMainTextStory Then Exit Function
    If TitleLevel(doc, Selection.Range.Paragraphs(1)) = 0 Then Exit Function
    NumCtxVisible = NumbersTitles(doc)
End Function

Private Function NumbersTitles(ByVal doc As Document) As Boolean
    If OwnNumbering(doc) Then Exit Function
    NumbersTitles = (PStr(GetDocProfile(doc), "numbering.preset", "desimal") <> "tanpa-nomor")
End Function

Private Function TitleLevel(ByVal doc As Document, ByVal para As Paragraph) As Long
    Dim nm As String, k As Long
    nm = ParaStyleName(para)
    For k = 1 To 9
        If nm = doc.Styles(-1 - k).NameLocal Then TitleLevel = k: Exit Function
    Next k
End Function

' Every item of the menu asks at once: one look at the document serves them all.
Private Function CaretCode() As String
    Dim title As Paragraph, nm As String, key As String
    key = ActiveDocument.FullName & "|" & Selection.Start
    If key = mCodeKey And Abs(Timer - mCodeAt) < 1 Then
        CaretCode = mCode
        Exit Function
    End If
    CaretCode = NO_CHOICE
    If HasMarks(ActiveDocument) Then
        Set title = ChapterTitleAt(ActiveDocument, Selection.Start)
        If Not title Is Nothing Then nm = MarkOf(title)
        If Len(nm) > 0 Then CaretCode = CodeOf(nm)
    End If
    mCode = CaretCode
    mCodeKey = key
    mCodeAt = Timer
End Function

' The level a choice is for: the title at the caret, level 2 from the BAB title itself.
Private Function CaretLevel() As Long
    CaretLevel = TitleLevel(ActiveDocument, Selection.Range.Paragraphs(1))
    If CaretLevel < 2 Then CaretLevel = 2
End Function

Private Function CodeOf(ByVal nm As String) As String
    CodeOf = Split(nm, "_")(2)
End Function

' ---------- the action (chapnum.1 - chapnum.9, chapnum.d; chapnum.0 = the guide again) ----------

Public Sub DoChapterNumbers(ByVal form As String)
    Dim doc As Document, title As Paragraph, nm As String, n As Long, msg As String, code As String, level As Long
    Set doc = ActiveDocument
    If Not NumbersTitles(doc) Then
        Notify T("msg.chapnum.noNumbers")
        Exit Sub
    End If
    Set title = ChapterTitleAt(doc, Selection.Start)
    If title Is Nothing Then
        Notify T("msg.chapnum.noChapter")
        Exit Sub
    End If
    level = CaretLevel()
    mCodeKey = ""
    code = NO_CHOICE
    nm = MarkOf(title)
    If Len(nm) > 0 Then
        code = CodeOf(nm)
        n = CLng(Split(nm, "_")(3))
        doc.Bookmarks(nm).Delete
    Else
        n = NextMarkNumber(doc)
    End If
    Mid$(code, level - 1, 1) = form
    If code <> NO_CHOICE Then doc.Bookmarks.Add NB_PREFIX & code & "_" & n, title.Range
    TidyTitles doc
    If form = "0" Then                           ' no box: the numbers visibly changed
        msg = T("msg.chapnum.guide", level)
    Else
        msg = T("msg.chapnum.done", level, T("ctx.chapnum." & form))
    End If
    NoteMessage msg
    If Not SK_IsQuiet() Then Application.StatusBar = msg
End Sub

' The BAB title at or above pos; Nothing before the first one and under a title without a chapter number.
Private Function ChapterTitleAt(ByVal doc As Document, ByVal pos As Long) As Paragraph
    Dim title As Paragraph, other As Paragraph
    Set title = LastOfStyle(doc, doc.Styles(wdStyleHeading1), pos)
    If title Is Nothing Then Exit Function
    Set other = LastOfStyle(doc, doc.Styles(ST_NONCHAPTER), pos)
    If Not other Is Nothing Then If other.Range.Start > title.Range.Start Then Exit Function
    Set ChapterTitleAt = title
End Function

' The last paragraph of the style at or above pos: one Find backwards, no walk (the right-click menu asks).
Private Function LastOfStyle(ByVal doc As Document, ByVal st As Style, ByVal pos As Long) As Paragraph
    Dim r As Range, keep As Variant, hit As Boolean, para As Paragraph
    Set para = doc.Range(pos, pos).Paragraphs(1)
    If ParaStyleName(para) = st.NameLocal Then
        Set LastOfStyle = para
        Exit Function
    End If
    Set r = doc.Range(para.Range.Start, para.Range.Start)      ' a point: Find skips a hit that is the whole range
    keep = SaveFind(r)
    On Error Resume Next
    With r.Find
        .ClearFormatting
        .Text = ""
        .Replacement.Text = ""
        .Style = st
        .Format = True
        .Forward = False
        .Wrap = wdFindStop
        .MatchWildcards = False
        .NoProofing = wdUndefined
        hit = .Execute
    End With
    If hit Then Set LastOfStyle = r.Paragraphs(r.Paragraphs.Count)
    RestoreStyleFind r, keep
End Function

Private Function HasMarks(ByVal doc As Document) As Boolean
    Dim bm As Bookmark
    For Each bm In doc.Bookmarks
        If IsMark(bm.Name) Then HasMarks = True: Exit Function
    Next bm
End Function

Private Function IsMark(ByVal nm As String) As Boolean
    If Left$(nm, Len(NB_PREFIX)) <> NB_PREFIX Then Exit Function
    IsMark = (nm Like NB_PREFIX & Replace(NO_CHOICE, "0", NB_LEVEL) & "_#*")
End Function

Private Function MarkOf(ByVal title As Paragraph) As String
    Dim bm As Bookmark, own As Paragraph
    For Each bm In title.Range.Bookmarks
        If IsMark(bm.Name) Then
            Set own = TitleOfMark(bm)
            If Not own Is Nothing Then
                If own.Range.Start = title.Range.Start Then MarkOf = bm.Name: Exit Function
            End If
        End If
    Next bm
End Function

' The first BAB title in the mark. Text typed at either end of a title (a page for the Daftar Isi before it)
' stretches the mark over more paragraphs. Nothing: the title is gone or body text now.
Private Function TitleOfMark(ByVal bm As Bookmark) As Paragraph
    Dim para As Paragraph, h1 As String
    h1 = bm.Range.Document.Styles(wdStyleHeading1).NameLocal
    For Each para In bm.Range.Paragraphs
        If ParaStyleName(para) = h1 Then Set TitleOfMark = para: Exit Function
    Next para
End Function

' A number no mark and no list of the document has used.
Private Function NextMarkNumber(ByVal doc As Document) As Long
    Dim bm As Bookmark, lt As ListTemplate, n As Long
    For Each bm In doc.Bookmarks
        n = MaxNumber(n, bm.Name)
    Next bm
    For Each lt In doc.ListTemplates
        n = MaxNumber(n, lt.ListLevels(1).NumberFormat)
    Next lt
    NextMarkNumber = n + 1
End Function

Private Function MaxNumber(ByVal n As Long, ByVal nm As String) As Long
    MaxNumber = n
    If Not IsMark(nm) Then Exit Function
    If CLng(Split(nm, "_")(3)) > n Then MaxNumber = CLng(Split(nm, "_")(3))
End Function

' ---------- the document follows the marks ----------

' Every title in document order: Array(level, paragraph), level 0 for a title without a chapter number.
' One walk over the paragraphs: StyleParagraphs walks them all for each style in a document with hidden
' text, and every chapter title holds some. points: the numbered points met on the way.
Private Function TitleList(ByVal doc As Document, ByRef points As Collection) As Collection
    Dim c As New Collection, names As Object, k As Long, i As Long, para As Paragraph, nm As String
    Set points = New Collection
    Set names = CreateObject("Scripting.Dictionary")
    names(ST_NONCHAPTER) = 0
    For k = 1 To 9
        names(doc.Styles(-1 - k).NameLocal) = k
    Next k
    For Each para In doc.Paragraphs
        i = i + 1
        BusyBreathe i
        nm = ParaStyleName(para)
        If names.Exists(nm) Then
            c.Add Array(names(nm), para)
        ElseIf Left$(nm, Len(ST_LIST_PREFIX)) = ST_LIST_PREFIX Then
            points.Add para
        End If
    Next para
    Set TitleList = c
End Function

' The rules for titles and points for the whole document.
Public Sub TidyTitles(ByVal doc As Document, Optional ByVal restyle As Boolean = False)
    Dim titles As Collection, points As Collection, it As Variant, para As Paragraph
    Set titles = TitleList(doc, points)
    SyncChapterNumbers doc, restyle, titles
    ReleaseTitles titles
    For Each it In titles
        If it(0) > 1 Then
            Set para = it(1)
            FitNumber para
        End If
    Next it
    For Each it In points
        Set para = it
        FitNumber para
    Next it
End Sub

' One title that just took its style (a shortcut): no walk.
Public Sub SyncTitle(ByVal doc As Document, ByVal para As Paragraph, ByVal level As Long)
    Dim title As Paragraph, nm As String, lt As ListTemplate
    If HasMarks(doc) Then
        Set title = ChapterTitleAt(doc, para.Range.Start)
        If Not title Is Nothing Then nm = MarkOf(title)
        If Len(nm) > 0 Then
            Set lt = ChapterList(doc, nm)
            If lt Is Nothing Then SyncChapterNumbers doc Else JoinList para, lt, level
        End If
    End If
    FitNumber para
End Sub

' Costs two short loops in a document without a chosen chapter. restyle: the look of the titles changed, so
' the chapter lists take the new positions and fonts.
Public Sub SyncChapterNumbers(ByVal doc As Document, Optional ByVal restyle As Boolean = False, _
                              Optional ByVal titles As Collection = Nothing)
    Dim bm As Bookmark, lt As ListTemplate, used As Boolean, starts As Object, i As Long
    Dim it As Variant, para As Paragraph, want As String, have As String, points As Collection
    Dim shape As Boolean, chap As String
    For Each lt In doc.ListTemplates
        If IsChapterList(lt) Then used = True: Exit For
    Next lt
    Set starts = CreateObject("Scripting.Dictionary")
    For i = doc.Bookmarks.Count To 1 Step -1
        Set bm = doc.Bookmarks(i)
        If IsMark(bm.Name) Then
            Set para = TitleOfMark(bm)
            If para Is Nothing Then
                bm.Delete
            ElseIf starts.Exists(CStr(para.Range.Start)) Then
                bm.Delete                                  ' two chapters became one
            Else
                want = bm.Name
                starts(CStr(para.Range.Start)) = want
                If bm.Start <> para.Range.Start Or bm.End <> para.Range.End Then doc.Bookmarks.Add want, para.Range
            End If
        End If
    Next i
    want = ""
    If starts.Count = 0 And Not used Then Exit Sub
    If Not NumbersTitles(doc) Then Exit Sub
    If titles Is Nothing Then Set titles = TitleList(doc, points)
    For Each it In titles
        Set para = it(1)
        If it(0) < 2 Then                                  ' a new chapter: its list, "" = the guide's numbers
            want = ""
            If starts.Exists(CStr(para.Range.Start)) Then
                want = CStr(starts(CStr(para.Range.Start)))
                shape = restyle
                If ChapterList(doc, want) Is Nothing Then
                    doc.ListTemplates.Add(OutlineNumbered:=True).ListLevels(1).NumberFormat = want
                    shape = True
                End If
                chap = ChapterNumber(para)
                For Each lt In doc.ListTemplates           ' Word keeps a copy; which one is in use cannot be told
                    If lt.ListLevels(1).NumberFormat = want Then
                        If shape Then ShapeList doc, lt
                        SetForms doc, lt, CodeOf(want), chap
                    End If
                Next lt
            End If
        Else
            Set lt = para.Range.ListFormat.ListTemplate
            have = ""
            If IsChapterList(lt) Then have = lt.ListLevels(1).NumberFormat
            If want <> have Then
                If Len(want) > 0 Then
                    JoinList para, ChapterList(doc, want), CLng(it(0))
                Else
                    ResetKeepingLook para                  ' the number of the Heading style shows again
                End If
            End If
        End If
    Next it
End Sub

' A title sits in SK_Bab through its style. Word applies a list template to that whole list, so every other
' title lost its number or took the new one: the title leaves the list first. The first title of a list
' then lands on level 1 whatever ApplyLevel says.
Private Sub JoinList(ByVal para As Paragraph, ByVal lt As ListTemplate, ByVal level As Long)
    With para.Range.ListFormat
        .RemoveNumbers
        .ApplyListTemplateWithLevel ListTemplate:=lt, ContinuePreviousList:=True, _
            ApplyTo:=wdListApplyToSelection, DefaultListBehavior:=wdWord10ListBehavior, ApplyLevel:=level
        If .ListLevelNumber <> level Then .ListLevelNumber = level
    End With
End Sub

Public Function IsChapterList(ByVal lt As ListTemplate) As Boolean
    If lt Is Nothing Then Exit Function
    IsChapterList = IsMark(lt.ListLevels(1).NumberFormat)
End Function

Private Function ChapterList(ByVal doc As Document, ByVal nm As String) As ListTemplate
    Dim lt As ListTemplate
    For Each lt In doc.ListTemplates
        If lt.ListLevels(1).NumberFormat = nm Then Set ChapterList = lt: Exit Function
    Next lt
End Function

' The number forms of the levels. A level without a choice follows the guide while every level above it
' does; below a chosen level it takes the next form of the usual ladder (A. 1. a. 1) a) (1) (a) i.).
' The list does not hold the BAB title, so a decimal number has the chapter's number typed into its form
' (chap); every pass sets it again, for chapters that moved.
Private Sub SetForms(ByVal doc As Document, ByVal lt As ListTemplate, ByVal code As String, ByVal chap As String)
    Dim i As Long, j As Long, form As String, above As String, fmt As String, sty As Long
    For i = 2 To 9
        form = Mid$(code, i - 1, 1)
        If form = "0" And Len(above) > 0 Then form = FormBelow(above, i)
        If form = "0" Then
            With doc.Styles(-1 - i).ListTemplate.ListLevels(i)
                fmt = Replace(.NumberFormat, "%1.", chap)
                sty = .NumberStyle
            End With
            If sty = wdListNumberStyleLegal Then sty = wdListNumberStyleArabic
        ElseIf form = "d" Then
            fmt = chap & "%2"
            For j = 3 To i
                fmt = fmt & ".%" & j
            Next j
            sty = wdListNumberStyleArabic
        Else
            FormOf form, i, fmt, sty
        End If
        If form <> "0" Then above = form
        With lt.ListLevels(i)
            If .NumberFormat <> fmt Then .NumberFormat = fmt
            If .NumberStyle <> sty Then .NumberStyle = sty
        End With
    Next i
End Sub

Private Function FormBelow(ByVal above As String, ByVal level As Long) As String
    Select Case above
        Case "d": If level <= 4 Then FormBelow = "d" Else FormBelow = "4"
        Case "8": FormBelow = "8"
        Case "9": FormBelow = "1"
        Case Else: FormBelow = CStr(CLng(above) + 1)
    End Select
End Function

Private Sub FormOf(ByVal form As String, ByVal level As Long, ByRef fmt As String, ByRef sty As Long)
    Select Case form
        Case "1", "2", "3", "8", "9": fmt = "%" & level & "."
        Case "4", "5": fmt = "%" & level & ")"
        Case Else: fmt = "(%" & level & ")"
    End Select
    Select Case form
        Case "1": sty = wdListNumberStyleUppercaseLetter
        Case "3", "5", "7": sty = wdListNumberStyleLowercaseLetter
        Case "8": sty = wdListNumberStyleLowercaseRoman
        Case "9": sty = wdListNumberStyleUppercaseRoman
        Case Else: sty = wdListNumberStyleArabic
    End Select
End Sub

' "3." for the third BAB; from a typed "BAB 12" its digits; "" when there is no number to show.
Private Function ChapterNumber(ByVal title As Paragraph) As String
    Dim s As String, i As Long
    With title.Range.ListFormat
        If .ListType <> wdListNoNumbering Then ChapterNumber = .ListValue & ".": Exit Function
    End With
    s = Left$(title.Range.Text, 12)
    For i = 1 To Len(s)
        If Mid$(s, i, 1) Like "#" Then
            ChapterNumber = Val(Mid$(s, i)) & "."
            Exit Function
        End If
    Next i
End Function

' Positions and letters of the list the other titles are in, with whatever the user changed there.
Private Sub ShapeList(ByVal doc As Document, ByVal lt As ListTemplate)
    Dim i As Long, src As ListLevel
    For i = 2 To 9
        Set src = doc.Styles(-1 - i).ListTemplate.ListLevels(i)
        With lt.ListLevels(i)
            .StartAt = 1
            .ResetOnHigher = i - 1
            .Alignment = src.Alignment
            .TrailingCharacter = src.TrailingCharacter
            .NumberPosition = src.NumberPosition
            .TextPosition = src.TextPosition
            .TabPosition = src.TabPosition
            If Len(src.Font.Name) > 0 Then .Font.Name = src.Font.Name      ' unset: as the title's letters
            If src.Font.Size <> wdUndefined Then .Font.Size = src.Font.Size
            If src.Font.Bold <> wdUndefined Then .Font.Bold = src.Font.Bold
            If src.Font.Italic <> wdUndefined Then .Font.Italic = src.Font.Italic
        End With
    Next i
End Sub

' ---------- sentences numbered as titles ----------

' A title that is a sentence and has another title of its own or a higher level right below it has nothing
' to be kept with. Short titles are left alone, also when their text is still to be written.
Private Sub ReleaseTitles(ByVal titles As Collection)
    Dim it As Variant, para As Paragraph, nx As Paragraph, level As Long, nl As Long
    For Each it In titles
        Set nx = it(1)
        If level > 1 Then
            nl = 0
            If nx.Range.Start = para.Range.End Then nl = CLng(it(0))
            ReleaseTitle para, level, nl
        End If
        Set para = nx
        level = CLng(it(0))
    Next it
    If level > 1 Then ReleaseTitle para, level, 0
End Sub

' The same for one title that was just made and the one above it.
Public Sub ReleaseTitlesAt(ByVal doc As Document, ByVal para As Paragraph)
    Dim nx As Paragraph, pv As Paragraph, lv As Long, nl As Long
    lv = TitleLevel(doc, para)
    Set nx = para.Next
    If Not nx Is Nothing Then nl = TitleLevel(doc, nx)
    If lv > 1 Then ReleaseTitle para, lv, nl
    Set pv = para.Previous
    If pv Is Nothing Then Exit Sub
    nl = lv
    lv = TitleLevel(doc, pv)
    If lv > 1 Then ReleaseTitle pv, lv, nl
End Sub

Private Sub ReleaseTitle(ByVal para As Paragraph, ByVal level As Long, ByVal nextLevel As Long)
    Dim keep As Boolean
    If Not IsSentence(para.Range.Text) Then Exit Sub
    keep = (nextLevel = 0 Or nextLevel > level)
    If CBool(para.Format.KeepWithNext) <> keep Then para.Format.KeepWithNext = keep
End Sub

Private Function IsSentence(ByVal s As String) As Boolean
    s = Trim$(Replace(s, vbCr, ""))
    If Len(s) = 0 Then Exit Function
    IsSentence = (Len(s) > SENTENCE_LEN Or InStr(".!?;:", Right$(s, 1)) > 0)
End Function

' ---------- test hooks ----------

' "<visible>|<pressed form>|<menu label>" through the real callbacks (a stand-in control).
Public Function SK_NumCtxProbe() As String
    Dim c As New clsRibbonCtl, vis As Variant, pr As Variant, form As Variant, s As String, lb As Variant
    vis = True
    SK_NumCtxGetVisible c, vis
    c.Tag = "chapnum"
    SK_NumCtxGetLabel c, lb
    For Each form In Array("0", "1", "2", "3", "4", "5", "6", "7", "8", "9", "d")
        c.Tag = "chapnum." & form
        pr = False
        SK_NumCtxGetPressed c, pr
        If CBool(pr) Then s = s & form
    Next form
    SK_NumCtxProbe = IIf(CBool(vis), "1", "0") & "|" & s & "|" & lb
End Function
