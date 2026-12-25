Attribute VB_Name = "modOutline"
Option Explicit

' Kerangka Dokumen (mode Tugas, owner round 4): inserts the usual sections of a skripsi, proposal
' skripsi, makalah, proposal kegiatan, PKM or hibah proposal at the caret. Every title already has its
' SkripsiKit style (so it is numbered and listed in the Daftar Isi) and body text holds [placeholders].
' Outlines: profiles/outlines/*.json; their sections come from docs/research/mode-tugas.md.
' An item is [kind, text, option]: coverTitle, cover, logo (its placeholder, modLogo), approval (title of the lembar pengesahan), title
' (non-chapter), h1..h9, body, biblio, toc;
' option "newpage" starts a title on a new page where its style does not (short proposals).
' The user ticks the parts to insert (owner round 4: "pilih bagian kerangka"): a part starts at the
' cover, a non-chapter title or a heading and holds the body items after it; leaving a chapter out
' leaves out its subheadings too.
' In the skripsi outlines the cover and the approval page are those of the campus guideline where
' profiles/covers has them (modCover).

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
        Case "coverTitle", "approval", "title", "h1": PartLevel = 1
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
            label = CStr(it(2))
            If kind = "coverTitle" Then label = T("form.frmOutline.cover")
            If kind = "approval" Then
                If Not CampusPage(OutlineCampus(ActiveDocument, id), "approval") Is Nothing Then label = T("form.frmOutline.approval")
            End If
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

' The campus profile whose cover and approval page outline id takes in doc: the profile the document has, or
' the one OutlineFormatOk gives it.
Private Function OutlineCampus(ByVal doc As Document, ByVal id As String) As String
    OutlineCampus = CStr(GetDocSpec(doc)("base"))
    If ProfileDocType(OutlineCampus) <> PStr(OutlineOf(id), "docType", "skripsi") Then OutlineCampus = OutlineProfile(id)
End Function

' An empty paragraph at the very start of doc, before what is there.
Private Function NewFirstPara(ByVal doc As Document) As Paragraph
    If doc.Range(0, 0).Information(wdWithInTable) Then
        doc.Range(0, 0).Select
        Selection.SplitTable                               ' in the first row: a paragraph above the table
    Else
        doc.Range(0, 0).InsertBefore vbCr
    End If
    Set NewFirstPara = doc.Range(0, 0).Paragraphs(1)
    NewFirstPara.Range.ListFormat.RemoveNumbers
    NewFirstPara.Style = doc.Styles(wdStyleNormal)
    NewFirstPara.Reset
    NewFirstPara.Range.Font.Reset
End Function

' First paragraph with text from para on; Nothing at the document end or when a manual break comes first.
Private Function NextContent(ByVal para As Paragraph) As Paragraph
    Do While Not para Is Nothing
        If Not IsBlankPara(para) Then Set NextContent = para: Exit Function
        If InStr(para.Range.Text, Chr$(12)) > 0 Then Exit Function
        Set para = para.Next
    Loop
End Function

' parts: one "1"/"0" per part (OutlineParts order); a missing digit counts as "1". hasContent: the document
' has text already; a skripsi cover then goes to its start (the rest to the caret) and what follows a cover
' or an approval page starts a new page.
' logoPath: the campus logo for the pages that show one, "" = their placeholder.
' Returns the parts inserted of "cover" and "approval", each with ":campus" when it is the campus's own, and
' "badLogo" when Word could not read the logo.
Public Function InsertOutline(ByVal doc As Document, ByVal id As String, ByVal parts As String, _
                              ByVal hasContent As Boolean, ByVal logoPath As String) As String
    Dim o As Object, it As Variant, kind As String, txt As String, opt As String
    Dim para As Paragraph, p As Object, first As Boolean, isThesis As Boolean, ownPage As Object
    Dim nextBody As String, tocPos As Long, level As Long, f As Field, caret As Range, top As Range
    Dim part As Long, plvl As Long, inc As Boolean, skipBelow As Long, campus As String, atStart As Boolean
    Dim cover As Range, endsPage As Boolean, nxt As Paragraph, pageStart As Long, badLogo As Boolean
    Set o = OutlineOf(id)
    If o Is Nothing Then Err.Raise 5, "InsertOutline", "outline " & id
    isThesis = (PStr(o, "docType", "skripsi") = "skripsi")
    Set p = GetDocProfile(doc)
    campus = OutlineCampus(doc, id)
    Set caret = Selection.Paragraphs(1).Range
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
            Set ownPage = Nothing
            If inc Then
                If atStart Then Set para = Nothing: first = True: atStart = False     ' on to the caret
                If kind = "coverTitle" And isThesis Then Set ownPage = CampusPage(campus, "cover")
                If kind = "approval" Then Set ownPage = CampusPage(campus, "approval")
                atStart = (kind = "coverTitle" And isThesis And hasContent)
                endsPage = (kind = "coverTitle" And isThesis) Or kind = "approval"
                If endsPage Then InsertOutline = InsertOutline & IIf(kind = "approval", "|approval", "|cover") & _
                                                 IIf(ownPage Is Nothing, "", ":campus")
            End If
        ElseIf Not ownPage Is Nothing Then
            GoTo NextItem                                  ' the general lines the campus page replaces
        End If
        If Not inc Then GoTo NextItem
        If para Is Nothing Then
            If atStart Then
                Set para = NewFirstPara(doc)
            Else
                Set para = caret.Paragraphs(caret.Paragraphs.Count)
                If Not IsBlankPara(para) Then Set para = NewParaAfter(para)
            End If
        ElseIf Not first Then
            Set para = NewParaAfter(para)
        End If
        first = False
        para.Range.ListFormat.RemoveNumbers
        If top Is Nothing Then Set top = doc.Range(para.Range.Start, para.Range.Start)
        If Not ownPage Is Nothing Then
            pageStart = para.Range.Start
            If Not InsertCampusPage(doc, para, ownPage, PBool(o, "proposal", False), (kind = "approval"), logoPath) Then badLogo = True
            If kind = "coverTitle" Then Set cover = doc.Range(pageStart, para.Range.Start - 1)
            first = True                                   ' para is still empty: the next item takes it
            GoTo NextItem
        End If
        Select Case kind
            Case "coverTitle", "cover", "logo"
                SetParaText para, txt
                If kind = "coverTitle" Then
                    EnsureCoverStyle doc
                    para.Style = doc.Styles(ST_COVER)
                    Set cover = doc.Range(para.Range.Start, para.Range.End - 1)
                Else
                    para.Style = doc.Styles(ST_SUBTITLE)
                    cover.End = para.Range.End - 1
                End If
                para.Reset
                If kind = "logo" Then
                    If Not PutLogo(doc, doc.Range(para.Range.Start, para.Range.End - 1), logoPath, Nothing) Then badLogo = True
                End If
            Case "title", "approval"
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
    If top Is Nothing Then Exit Function                   ' nothing ticked
    SyncChapterNumbers doc                                 ' titles put into a chapter with its own numbers
    If hasContent And endsPage And Not atStart Then
        Set nxt = NextContent(para.Next)
        If Not nxt Is Nothing Then nxt.Range.ParagraphFormat.PageBreakBefore = True
    End If
    If first Then DropPara doc, para
    If Not cover Is Nothing Then
        If hasContent And isThesis Then
            Set nxt = NextContent(cover.Paragraphs(cover.Paragraphs.Count).Next)
            If Not nxt Is Nothing Then SplitCoverSection doc, nxt
        End If
        MarkCover doc, cover
    End If
    If tocPos >= 0 Then
        Set f = doc.Fields.Add(doc.Range(tocPos, tocPos), wdFieldEmpty, TocCode(PNum(p, "toc.depth", 3)), False)
        f.Update
        FixTocBreaks doc
    End If
    top.Select
    If badLogo Then InsertOutline = InsertOutline & "|badLogo"
End Function

' The logo placeholder on the ticked pages of outline id for doc, "" when they show none.
Public Function OutlineLogo(ByVal doc As Document, ByVal id As String, Optional ByVal parts As String = "") As String
    Dim it As Variant, part As Long, pg As Object
    If Len(id) = 0 Then Exit Function                      ' the form while its list fills
    For Each it In OutlineOf(id)("items")
        If PartLevel(CStr(it(1))) > 0 Then part = part + 1
        If Mid$(parts & String$(part, "1"), part, 1) <> "0" Then
            Set pg = Nothing
            If it(1) = "coverTitle" Then Set pg = CampusPage(OutlineCampus(doc, id), "cover")
            If it(1) = "approval" Then Set pg = CampusPage(OutlineCampus(doc, id), "approval")
            If Not pg Is Nothing Then OutlineLogo = PageLogo(pg)
            If it(1) = "logo" Then OutlineLogo = it(2)      ' the general cover (same text as a campus's own)
            If Len(OutlineLogo) > 0 Then Exit Function
        End If
    Next it
End Function

' Key of the logo those pages take (modLogo).
Public Function OutlineLogoKey(ByVal doc As Document, ByVal id As String, ByVal placeholder As String) As String
    OutlineLogoKey = LogoKey(OutlineCampus(doc, id), placeholder)
End Function

' Test hooks: choose a logo for the active document's campus as the form does, the remembered file, forget it.
Public Function SK_UseLogo(ByVal path As String) As Long
    SK_UseLogo = UseLogo(ActiveDocument, SK_LogoKey(), OutlineLogo(ActiveDocument, "skripsi"), path)
End Function

Public Function SK_LogoKey() As String
    SK_LogoKey = OutlineLogoKey(ActiveDocument, "skripsi", OutlineLogo(ActiveDocument, "skripsi"))
End Function

Public Function SK_LogoFile() As String
    SK_LogoFile = LogoFile(SK_LogoKey())
End Function

Public Sub SK_ForgetLogo()
    ForgetLogo SK_LogoKey()
End Sub

' The unused empty paragraph after a campus page; it stays where Word needs it (document end).
Private Sub DropPara(ByVal doc As Document, ByVal para As Paragraph)
    If para.Range.End < doc.Content.End Then para.Range.Delete
End Sub

' What the user is told about the cover and the approval page: from the campus guideline or the general ones.
Private Function PagesNote(ByVal doc As Document, ByVal id As String, ByVal done As String) As String
    Dim own As String, general As String, part As Variant, nm As String, badLogo As Boolean
    For Each part In Split(Mid$(done, 2), "|")
        If part = "badLogo" Then badLogo = True: GoTo NextPart
        nm = T("form.frmOutline." & Split(part, ":")(0))
        If InStr(part, ":") > 0 Then
            own = own & IIf(Len(own) > 0, T("msg.outline.and"), "") & nm
        Else
            general = general & IIf(Len(general) > 0, T("msg.outline.and"), "") & nm
        End If
NextPart:
    Next part
    If Len(own) > 0 Then PagesNote = vbCr & vbCr & T("msg.outline.ownPages", own, ProfileName(OutlineCampus(doc, id)))
    If Len(general) > 0 Then PagesNote = PagesNote & vbCr & vbCr & T("msg.outline.generalPages", general)
    If badLogo Then PagesNote = PagesNote & vbCr & vbCr & T("msg.logo.bad")
End Function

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
    Dim hasContent As Boolean, screenWas As Boolean, busyOn As Boolean, done As String
    Dim logo As String, logoPath As String
    screenWas = Application.ScreenUpdating
    On Error GoTo Fail
    Set doc = ActiveDocument
    If Selection.StoryType <> wdMainTextStory Then
        Notify T("msg.doc.notBody")
        Exit Function
    End If
    hasContent = DocHasContent(doc)
    If hasContent Then
        If Not Ask(T("msg.outline.hasContent")) Then Exit Function
    End If
    codesHidden = HideFieldCodes()
    If Not OutlineFormatOk(doc, id) Then GoTo Done
    logo = OutlineLogo(doc, id, parts)
    If Len(logo) > 0 Then
        OfferLogo OutlineLogoKey(doc, id, logo)
        logoPath = LogoFile(OutlineLogoKey(doc, id, logo))
    End If
    BusyStart "msg.busy.outline"
    busyOn = True
    EnsureStyles doc
    Application.ScreenUpdating = False
    undoOpen = BeginUndo("outline.insert")
    done = InsertOutline(doc, id, parts, hasContent, logoPath)
    If InStr(done, "|badLogo") > 0 Then ForgetLogo OutlineLogoKey(doc, id, logo)      ' ask again next time
    SK_InsertOutlineParts = True
Done:
    On Error Resume Next
    If undoOpen Then EndUndo
    Application.ScreenUpdating = screenWas
    RestoreFieldCodes codesHidden
    If busyOn Then BusyEnd
    If SK_InsertOutlineParts Then Notify T("msg.outline.done", OutlineName(id)) & PagesNote(doc, id, done)
    Exit Function
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR action=outline.insert id=" & id & " err=" & lErrNum & " " & sErrDesc & " step=" & gStep
    Notify T("msg.err.outline", sErrDesc, SK_HomeDir()), True
    Resume Done
End Function
