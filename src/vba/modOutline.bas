Attribute VB_Name = "modOutline"
Option Explicit

' Kerangka Dokumen (mode Tugas, owner round 4): inserts the usual sections of a skripsi, proposal
' skripsi, makalah, proposal kegiatan, PKM or hibah proposal at the caret. Every title already has its
' SkripsiKit style (so it is numbered and listed in the Daftar Isi) and body text holds [placeholders].
' Outlines: profiles/outlines/*.json; their sections come from docs/research/mode-tugas.md.
' An item is [kind, text, option]: coverTitle, cover, title (non-chapter), h1..h9, body, biblio, toc;
' option "newpage" starts a title on a new page where its style does not (short proposals).
' The user ticks the parts to insert (owner round 4: "pilih bagian kerangka"): a part starts at the
' cover, a non-chapter title or a heading and holds the body items after it; leaving a chapter out
' leaves out its subheadings too.

Private Function OutlineOf(ByVal id As String) As Object
    Set OutlineOf = LoadJsonResource("outlines/" & id)
End Function

' Outline ids in their "order".
Public Function OutlineIds() As Collection
    Dim keys() As String, ids() As String, n As Long, i As Long, j As Long, tmp As String
    Dim c As New Collection
    keys = Split(SK_EmbeddedKeys(), "|")
    ReDim ids(0 To UBound(keys) + 1)
    For i = 0 To UBound(keys)
        If Left$(keys(i), 9) = "outlines/" Then
            ids(n) = Mid$(keys(i), 10)
            n = n + 1
        End If
    Next i
    For i = 1 To n - 1
        tmp = ids(i)
        j = i - 1
        Do While j >= 0
            If OutlineOrder(ids(j)) <= OutlineOrder(tmp) Then Exit Do
            ids(j + 1) = ids(j)
            j = j - 1
        Loop
        ids(j + 1) = tmp
    Next i
    For i = 0 To n - 1
        c.Add ids(i)
    Next i
    Set OutlineIds = c
End Function

Private Function OutlineOrder(ByVal id As String) As Double
    OutlineOrder = PNum(OutlineOf(id), "order", 99)
End Function

Public Function OutlineName(ByVal id As String) As String
    Dim o As Object
    Set o = OutlineOf(id)
    If SK_UiLanguage() = "en" Then OutlineName = PStr(o, "nameEn", "")
    If Len(OutlineName) = 0 Then OutlineName = PStr(o, "name", id)
End Function

' Level of the part an item starts: 1 cover, non-chapter title or chapter; 2.. subheadings;
' 0 = the item belongs to the part before it (body, biblio, toc, further cover lines).
Private Function PartLevel(ByVal kind As String) As Long
    Select Case kind
        Case "coverTitle", "title", "h1": PartLevel = 1
        Case "h2", "h3", "h4", "h5", "h6", "h7", "h8", "h9": PartLevel = CLng(Mid$(kind, 2))
    End Select
End Function

' The outline's parts, one "level|label" line each (vbLf separated); the cover part is "Sampul".
Public Function OutlineParts(ByVal id As String) As String
    Dim it As Variant, kind As String, lvl As Long, label As String
    If Len(id) = 0 Then Exit Function
    For Each it In OutlineOf(id)("items")
        kind = CStr(it(1))
        lvl = PartLevel(kind)
        If lvl > 0 Then
            If kind = "coverTitle" Then label = T("form.frmOutline.cover") Else label = CStr(it(2))
            If Len(OutlineParts) > 0 Then OutlineParts = OutlineParts & vbLf
            OutlineParts = OutlineParts & lvl & "|" & label
        End If
    Next it
End Function

Public Function SK_OutlineParts(ByVal id As String) As String
    SK_OutlineParts = OutlineParts(id)
End Function

' The outline the form starts on: the one for the document's own profile, else the first of its type.
Public Function DefaultOutline(ByVal doc As Document) As String
    Dim ids As Collection, i As Long, kind As String, base As String, o As Object
    base = CStr(GetDocSpec(doc)("base"))
    kind = ProfileDocType(base)
    Set ids = OutlineIds()
    For i = 1 To ids.Count
        Set o = OutlineOf(CStr(ids(i)))
        If PStr(o, "docType", "skripsi") = kind Then
            If Len(DefaultOutline) = 0 Then DefaultOutline = CStr(ids(i))
            If PStr(o, "profile", "") = base Then DefaultOutline = CStr(ids(i)): Exit Function
        End If
    Next i
    If Len(DefaultOutline) = 0 And ids.Count > 0 Then DefaultOutline = CStr(ids(1))
End Function

Public Function SK_OutlineList() As String
    Dim ids As Collection, i As Long
    Set ids = OutlineIds()
    For i = 1 To ids.Count
        SK_OutlineList = SK_OutlineList & IIf(i > 1, "|", "") & ids(i)
    Next i
End Function

Public Function SK_DefaultOutline() As String
    SK_DefaultOutline = DefaultOutline(ActiveDocument)
End Function

' The format profile an outline needs: its own ("tugas-makalah"), or for a skripsi outline the
' default profile when that is a skripsi one, else "umum".
Private Function OutlineProfile(ByVal id As String) As String
    Dim o As Object, dflt As String
    Set o = OutlineOf(id)
    OutlineProfile = PStr(o, "profile", "")
    If Len(OutlineProfile) > 0 Then Exit Function
    dflt = CStr(SK_GetSetting("formatProfile"))
    If ProfileDocType(dflt) = PStr(o, "docType", "skripsi") Then OutlineProfile = dflt Else OutlineProfile = "umum"
End Function

' A makalah outline in a document formatted as a skripsi (or the reverse) switches the document to
' the outline's format: silently when SkripsiKit never styled it, after a question when it did.
' A document in "own numbering" keeps its format. False = the user cancelled.
Public Function OutlineFormatOk(ByVal doc As Document, ByVal id As String) As Boolean
    Dim spec As Object, target As String, cur As String
    OutlineFormatOk = True
    If OwnNumbering(doc) Then Exit Function
    Set spec = GetDocSpec(doc)
    cur = CStr(spec("base"))
    If ProfileDocType(cur) = PStr(OutlineOf(id), "docType", "skripsi") Then Exit Function
    target = OutlineProfile(id)
    If Len(SK_StyleStamp()) > 0 Then
        If Not Ask(T("msg.outline.switchFormat", ProfileName(cur), ProfileName(target))) Then Exit Function
    End If
    spec("base") = target
    Set spec("presets") = CreateObject("Scripting.Dictionary")
    Set spec("overrides") = CreateObject("Scripting.Dictionary")
    SetDocSpec doc, spec
End Function

Private Sub SetParaText(ByVal para As Paragraph, ByVal txt As String)
    Dim r As Range
    Set r = para.Range
    r.MoveEnd wdCharacter, -1
    r.Text = txt
End Sub

' parts: one "1"/"0" per part (OutlineParts order); a missing digit counts as "1".
Public Sub InsertOutline(ByVal doc As Document, ByVal id As String, ByVal parts As String)
    Dim o As Object, it As Variant, kind As String, txt As String, opt As String
    Dim para As Paragraph, p As Object, first As Boolean, hasCover As Boolean
    Dim nextBody As String, tocPos As Long, startPos As Long, level As Long, f As Field
    Dim part As Long, plvl As Long, inc As Boolean, skipBelow As Long
    Set o = OutlineOf(id)
    If o Is Nothing Then Err.Raise 5, "InsertOutline", "outline " & id
    Set p = GetDocProfile(doc)
    Set para = Selection.Paragraphs(1)
    If Not IsBlankPara(para) Then Set para = NewParaAfter(para)
    startPos = para.Range.Start
    tocPos = -1
    first = True
    inc = True
    nextBody = ST_BODY_PREFIX & 1
    For Each it In o("items")
        kind = CStr(it(1))
        txt = ""
        opt = ""
        If it.Count >= 2 Then txt = CStr(it(2))
        If it.Count >= 3 Then opt = CStr(it(3))
        plvl = PartLevel(kind)
        If plvl > 0 Then                                   ' a new part: ticked, and its chapter too?
            part = part + 1
            inc = (Mid$(parts & String$(part, "1"), part, 1) <> "0")
            If skipBelow > 0 And plvl > skipBelow Then inc = False Else skipBelow = 0
            If Not inc And skipBelow = 0 Then skipBelow = plvl
        End If
        If Not inc Then GoTo NextItem
        If Not first Then Set para = NewParaAfter(para)
        first = False
        para.Range.ListFormat.RemoveNumbers
        Select Case kind
            Case "coverTitle", "cover"
                SetParaText para, txt
                If kind = "coverTitle" Then
                    EnsureCoverStyle doc
                    para.Style = doc.Styles(ST_COVER)
                Else
                    para.Style = doc.Styles(ST_SUBTITLE)
                End If
                para.Reset
                hasCover = True
            Case "title"
                SetParaText para, txt
                ApplyNonChapterTitle para, False
                nextBody = doc.Styles(ST_NONCHAPTER).NextParagraphStyle.NameLocal
            Case "h1", "h2", "h3", "h4", "h5", "h6", "h7", "h8", "h9"
                level = CLng(Mid$(kind, 2))
                SetParaText para, txt
                ApplyHeading para, level, p
                If opt = "newpage" Then para.Format.PageBreakBefore = True
                nextBody = doc.Styles(-1 - level).NextParagraphStyle.NameLocal
            Case "body", "biblio"
                SetParaText para, txt
                If kind = "body" Then para.Style = doc.Styles(nextBody) Else para.Style = doc.Styles(ST_BIBLIO)
                para.Reset
            Case "toc"
                para.Style = doc.Styles(wdStyleNormal)
                para.Reset
                tocPos = para.Range.Start
        End Select
NextItem:
    Next it
    If hasCover Then SetCover doc, True
    If tocPos >= 0 Then
        Set f = doc.Fields.Add(doc.Range(tocPos, tocPos), wdFieldEmpty, TocCode(PNum(p, "toc.depth", 3)), False)
        f.Update
        FixTocBreaks doc
    End If
    doc.Range(startPos, startPos).Select
End Sub

' Test hook: the whole outline, with or without its cover.
Public Function SK_InsertOutline(ByVal id As String, ByVal withCover As Boolean) As Boolean
    Dim parts As String
    If Not withCover Then
        If CStr(OutlineOf(id)("items")(1)(1)) = "coverTitle" Then parts = "0"    ' the cover is part 1
    End If
    SK_InsertOutline = SK_InsertOutlineParts(id, parts)
End Function

' Form action and test hook: same order as SK_Run (styles first, then one undo record).
Public Function SK_InsertOutlineParts(ByVal id As String, ByVal parts As String) As Boolean
    Dim doc As Document, undoOpen As Boolean, codesHidden As Boolean, lErrNum As Long, sErrDesc As String
    On Error GoTo Fail
    Set doc = ActiveDocument
    If Selection.StoryType <> wdMainTextStory Then
        Notify T("msg.doc.notBody")
        Exit Function
    End If
    If DocHasContent(doc) Then
        If Not Ask(T("msg.outline.hasContent")) Then Exit Function
    End If
    codesHidden = HideFieldCodes()
    If Not OutlineFormatOk(doc, id) Then GoTo Done
    EnsureStyles doc
    undoOpen = BeginUndo("outline.insert")
    InsertOutline doc, id, parts
    SK_InsertOutlineParts = True
Done:
    On Error Resume Next
    If undoOpen Then EndUndo
    RestoreFieldCodes codesHidden
    Exit Function
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR action=outline.insert id=" & id & " err=" & lErrNum & " " & sErrDesc & " step=" & gStep
    Notify T("msg.err.outline", sErrDesc, SK_HomeDir()), True
    Resume Done
End Function
