Attribute VB_Name = "modOutline"
Option Explicit

' Kerangka Dokumen (mode Tugas, owner round 4): inserts the usual sections of a skripsi, proposal
' skripsi, makalah, proposal kegiatan, PKM or hibah proposal at the caret. Every title already has its
' SkripsiKit style (so it is numbered and listed in the Daftar Isi) and body text holds [placeholders].
' Outlines: profiles/outlines/*.json; their sections come from docs/research/mode-tugas.md.
' An item is [kind, text, option]: coverTitle, cover, title (non-chapter), h1..h9, body, biblio, toc;
' option "newpage" starts a title on a new page where its style does not (short proposals).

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

Public Function OutlineHasCover(ByVal id As String) As Boolean
    Dim it As Variant
    If Len(id) = 0 Then Exit Function
    For Each it In OutlineOf(id)("items")
        If Left$(CStr(it(1)), 5) = "cover" Then OutlineHasCover = True: Exit Function
    Next it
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

Public Sub InsertOutline(ByVal doc As Document, ByVal id As String, ByVal withCover As Boolean)
    Dim o As Object, it As Variant, kind As String, txt As String, opt As String
    Dim para As Paragraph, p As Object, first As Boolean, hasCover As Boolean
    Dim nextBody As String, tocPos As Long, startPos As Long, level As Long, f As Field
    Set o = OutlineOf(id)
    If o Is Nothing Then Err.Raise 5, "InsertOutline", "outline " & id
    Set p = GetDocProfile(doc)
    Set para = Selection.Paragraphs(1)
    If Not IsBlankPara(para) Then Set para = NewParaAfter(para)
    startPos = para.Range.Start
    tocPos = -1
    first = True
    nextBody = ST_BODY_PREFIX & 1
    For Each it In o("items")
        kind = CStr(it(1))
        txt = ""
        opt = ""
        If it.Count >= 2 Then txt = CStr(it(2))
        If it.Count >= 3 Then opt = CStr(it(3))
        If Left$(kind, 5) = "cover" And Not withCover Then GoTo NextItem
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

' Test hook and form action: same order as SK_Run (styles first, then one undo record).
Public Function SK_InsertOutline(ByVal id As String, ByVal withCover As Boolean) As Boolean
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
    InsertOutline doc, id, withCover
    SK_InsertOutline = True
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
