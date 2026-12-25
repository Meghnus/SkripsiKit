Attribute VB_Name = "modChapterNum"
Option Explicit

' "Format nomor sub-bab di BAB ini" (owner 2026-12-25): one chapter numbers its subheadings A, B, C or
' 1, 2, 3 while every other chapter follows the guide. The choice is a bookmark over the chapter title
' (SK_NB_<kind>_<n>): it moves and goes with the title. The subheadings of that chapter sit in a list of
' their own, because one list has one format per level. Word renames and copies list templates as it likes,
' so the list is known by the text of its unused level 1, which is the bookmark's name. SyncChapterNumbers
' brings the document in line with the bookmarks: a subheading that is new in, or was moved out of, such a
' chapter follows.
'
' Also here: ReleaseTitles. Every title is kept with the next paragraph, so sentences numbered with title
' shortcuts, one after the other, are one block to Word and jump to the next page together.

Private Const NB_PREFIX As String = "SK_NB_"
Private Const SENTENCE_LEN As Long = 60

' ---------- right-click menu (contextMenus14.xml) ----------

Public Sub SK_NumCtxGetLabel(ByVal control As Object, ByRef label)
    On Error Resume Next
    label = ""
    label = T("ctx." & control.Tag)
End Sub

Public Sub SK_NumCtxGetVisible(ByVal control As Object, ByRef visible)
    On Error Resume Next
    visible = False
    visible = NumCtxVisible()
End Sub

Public Sub SK_NumCtxGetPressed(ByVal control As Object, ByRef pressed)
    On Error Resume Next
    pressed = False
    pressed = (control.Tag = "chapnum." & CaretKind())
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

Private Function CaretKind() As String
    Dim title As Paragraph, nm As String
    CaretKind = "default"
    If Not HasMarks(ActiveDocument) Then Exit Function
    Set title = ChapterTitleAt(ActiveDocument, Selection.Start)
    If title Is Nothing Then Exit Function
    nm = MarkOf(title)
    If Len(nm) > 0 Then CaretKind = Split(nm, "_")(2)
End Function

' ---------- the action (chapnum.huruf / .angka / .default) ----------

Public Sub DoChapterNumbers(ByVal kind As String)
    Dim doc As Document, title As Paragraph, nm As String, n As Long, msg As String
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
    nm = MarkOf(title)
    If Len(nm) > 0 Then
        n = CLng(Split(nm, "_")(3))
        doc.Bookmarks(nm).Delete
    Else
        n = NextMarkNumber(doc)
    End If
    If kind <> "default" Then doc.Bookmarks.Add NB_PREFIX & kind & "_" & n, title.Range
    SyncChapterNumbers doc
    msg = T("msg.chapnum." & kind)               ' no box: the numbers visibly changed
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
    IsMark = (nm Like NB_PREFIX & "huruf_#*" Or nm Like NB_PREFIX & "angka_#*")
End Function

Private Function MarkOf(ByVal title As Paragraph) As String
    Dim bm As Bookmark
    For Each bm In title.Range.Bookmarks
        If IsMark(bm.Name) Then
            If bm.Start >= title.Range.Start Then MarkOf = bm.Name: Exit Function
        End If
    Next bm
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
' text, and every chapter title holds some.
Private Function TitleList(ByVal doc As Document) As Collection
    Dim c As New Collection, names As Object, k As Long, i As Long, para As Paragraph, nm As String
    Set names = CreateObject("Scripting.Dictionary")
    names(ST_NONCHAPTER) = 0
    For k = 1 To 9
        names(doc.Styles(-1 - k).NameLocal) = k
    Next k
    For Each para In doc.Paragraphs
        i = i + 1
        BusyBreathe i
        nm = ParaStyleName(para)
        If names.Exists(nm) Then c.Add Array(names(nm), para)
    Next para
    Set TitleList = c
End Function

' Both rules of this module for the whole document.
Public Sub TidyTitles(ByVal doc As Document, Optional ByVal restyle As Boolean = False)
    Dim titles As Collection
    Set titles = TitleList(doc)
    SyncChapterNumbers doc, restyle, titles
    ReleaseTitles titles
End Sub

' One title that just took its style (a shortcut): no walk.
Public Sub SyncTitle(ByVal doc As Document, ByVal para As Paragraph, ByVal level As Long)
    Dim title As Paragraph, nm As String, lt As ListTemplate
    If Not HasMarks(doc) Then Exit Sub
    Set title = ChapterTitleAt(doc, para.Range.Start)
    If title Is Nothing Then Exit Sub
    nm = MarkOf(title)
    If Len(nm) = 0 Then Exit Sub
    Set lt = ChapterList(doc, nm)
    If lt Is Nothing Then SyncChapterNumbers doc Else JoinList para, lt, level
End Sub

' Costs two short loops in a document without a chosen chapter. restyle: the look of the titles changed, so
' the chapter lists take the new positions and fonts.
Public Sub SyncChapterNumbers(ByVal doc As Document, Optional ByVal restyle As Boolean = False, _
                              Optional ByVal titles As Collection = Nothing)
    Dim bm As Bookmark, lt As ListTemplate, used As Boolean, starts As Object, i As Long
    Dim it As Variant, para As Paragraph, want As String, have As String, p As Object
    For Each lt In doc.ListTemplates
        If IsChapterList(lt) Then used = True: Exit For
    Next lt
    Set starts = CreateObject("Scripting.Dictionary")
    For i = doc.Bookmarks.Count To 1 Step -1
        Set bm = doc.Bookmarks(i)
        If IsMark(bm.Name) Then
            Set para = bm.Range.Paragraphs(1)
            If TitleLevel(doc, para) = 1 And Not starts.Exists(CStr(para.Range.Start)) Then
                starts(CStr(para.Range.Start)) = bm.Name
            Else
                bm.Delete                                  ' its title is body text now
            End If
        End If
    Next i
    If starts.Count = 0 And Not used Then Exit Sub
    If Not NumbersTitles(doc) Then Exit Sub
    Set p = GetDocProfile(doc)
    If titles Is Nothing Then Set titles = TitleList(doc)
    For Each it In titles
        Set para = it(1)
        If it(0) < 2 Then                                  ' a new chapter: its list, "" = the guide's numbers
            want = ""
            If starts.Exists(CStr(para.Range.Start)) Then
                want = CStr(starts(CStr(para.Range.Start)))
                Set lt = ChapterList(doc, want)
                If lt Is Nothing Then
                    Set lt = doc.ListTemplates.Add(OutlineNumbered:=True)
                    lt.ListLevels(1).NumberFormat = want
                    ShapeList doc, lt, p, Split(want, "_")(2)
                ElseIf restyle Then
                    ShapeList doc, lt, p, Split(want, "_")(2)
                End If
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

' Number forms of the kind; positions and letters of the list the other titles are in, with whatever the
' user changed there.
Private Sub ShapeList(ByVal doc As Document, ByVal lt As ListTemplate, ByVal p As Object, ByVal kind As String)
    Dim i As Long, fmt As String, sty As Long, src As ListLevel
    For i = 2 To 9
        HeadingDefaultFormat p, kind, i, fmt, sty
        Set src = doc.Styles(-1 - i).ListTemplate.ListLevels(i)
        With lt.ListLevels(i)
            If .NumberFormat <> fmt Then .NumberFormat = fmt
            If .NumberStyle <> sty Then .NumberStyle = sty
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

' "<visible>|<pressed kind>" through the real callbacks (a stand-in control).
Public Function SK_NumCtxProbe() As String
    Dim c As New clsRibbonCtl, vis As Variant, pr As Variant, kind As Variant, s As String
    vis = True
    SK_NumCtxGetVisible c, vis
    For Each kind In Array("huruf", "angka", "default")
        c.Tag = "chapnum." & kind
        pr = False
        SK_NumCtxGetPressed c, pr
        If CBool(pr) Then s = s & kind
    Next kind
    SK_NumCtxProbe = IIf(CBool(vis), "1", "0") & "|" & s
End Function
