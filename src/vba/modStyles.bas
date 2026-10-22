Attribute VB_Name = "modStyles"
Option Explicit

Public Const ST_NONCHAPTER As String = "SK Judul Non-Bab"
Public Const ST_SUBTITLE As String = "SK Subjudul"
Public Const ST_BODY_PREFIX As String = "SK Isi "
Public Const ST_LIST_PREFIX As String = "SK Poin "
Public Const ST_QUOTE As String = "SK Kutipan"
Public Const ST_BIBLIO As String = "SK Daftar Pustaka"
Public Const ST_ABSTRACT As String = "SK Abstrak"
Public Const ST_SOURCE As String = "SK Sumber"
Public Const ST_TABLE As String = "SK Isi Tabel"
Private Const DOCVAR_STAMP As String = "SkripsiKit.Applied"
' Bump whenever style-producing code changes (styles, list templates, page setup).
Private Const STYLE_SCHEMA As String = "7"
Private Const WD_COLOR_AUTO As Long = -16777216

' Returns "" when the setup dialog inputs are acceptable, otherwise a user-facing message (Indonesian).
Public Function SetupInputError(ByVal bodySizeText As String, ByVal headSizeText As String, _
                                ByVal chapterLabel As String) As String
    Dim v As Double
    If Not NumInRange(bodySizeText, 8, 20, v) Then
        SetupInputError = "Ukuran isi harus berupa angka 8 sampai 20 pt."
    ElseIf Not NumInRange(headSizeText, 8, 36, v) Then
        SetupInputError = "Ukuran judul BAB harus berupa angka 8 sampai 36 pt."
    Else
        SetupInputError = ChapterLabelError(chapterLabel)
    End If
End Function

' "" when the chapter label is acceptable, else a user-facing message (shared by Setup and chapter.format).
Public Function ChapterLabelError(ByVal chapterLabel As String) As String
    Dim i As Long, c As Long
    chapterLabel = Trim$(chapterLabel)
    If Len(chapterLabel) > 20 Then
        ChapterLabelError = "Label bab terlalu panjang (maksimal 20 huruf)."
        Exit Function
    End If
    For i = 1 To Len(chapterLabel)
        c = AscW(Mid$(chapterLabel, i, 1))
        If c < 0 Then c = c + 65536            ' AscW is negative from U+8000
        If c < 32 Or c = 37 Or c = 34 Or c = 39 Or c = 96 Then
            ChapterLabelError = "Label bab tidak boleh memuat tanda % atau tanda kutip."
            Exit Function
        End If
    Next i
End Function

Public Function SK_ChapterLabelError(ByVal chapterLabel As String) As String
    SK_ChapterLabelError = ChapterLabelError(chapterLabel)
End Function

Private Function NumInRange(ByVal text As String, ByVal lo As Double, ByVal hi As Double, ByRef v As Double) As Boolean
    On Error GoTo Bad
    text = Trim$(text)
    If Len(text) = 0 Then Exit Function
    If Not IsNumeric(text) Then Exit Function
    v = CDbl(text)
    NumInRange = (v >= lo And v <= hi)
    Exit Function
Bad:
    NumInRange = False
End Function

Public Function SK_SetupInputError(ByVal bodySizeText As String, ByVal headSizeText As String, _
                                   ByVal chapterLabel As String) As String
    SK_SetupInputError = SetupInputError(bodySizeText, headSizeText, chapterLabel)
End Function

Public Sub SK_ApplySetup(ByVal specJson As String)
    Dim spec As Object
    SK_InvalidateCaches
    Set spec = ParseJsonObject(specJson)
    If spec Is Nothing Then Err.Raise 5, "SK_ApplySetup", "spec JSON tidak valid"
    SetDocSpec ActiveDocument, spec
    EnsureStyles ActiveDocument, True
    ApplyPageSetup ActiveDocument, GetDocProfile(ActiveDocument)
End Sub

Public Sub SK_EnsureStylesActive()
    EnsureStyles ActiveDocument, False
End Sub

Public Sub EnsureStyles(ByVal doc As Document, Optional ByVal force As Boolean = False)
    Dim p As Object, stamp As String
    Set p = GetDocProfile(doc)
    stamp = STYLE_SCHEMA & "|" & DocProfileHash(doc)
    If Not force Then
        If DocVar(doc, DOCVAR_STAMP) = stamp Then
            If CanaryOk(doc, p) Then Exit Sub
        End If
    End If
    PersistDocSpec doc                      ' Ruling R27: the document keeps the profile it was styled with
    ApplyBodyStyle doc, p
    ApplyAuxStyles doc, p
    ApplyHeadingStyles doc, p
    ApplyListTemplates doc, p
    doc.AutoHyphenation = PBool(p, "body.hyphenation", False)
    SetDocVar doc, DOCVAR_STAMP, stamp
End Sub

' Cheap check that the stamped styles are really there (stamp survives style deletion/Normal swaps).
Private Function CanaryOk(ByVal doc As Document, ByVal p As Object) As Boolean
    Dim st As Style
    On Error Resume Next
    Set st = doc.Styles(ST_NONCHAPTER)
    If st Is Nothing Then Exit Function
    CanaryOk = (doc.Styles(wdStyleFootnoteText).Font.Size = PNum(p, "footnote.size", 10))
End Function

' Ruling R25: before the first styling of a document that already has content (no stamp yet), ask once.
' False = the user said No: nothing was changed. Test mode answers via Ask (SK_SetTestAnswer, default
' Yes); a hidden Word outside test mode (another program automating Word) gets Yes, as R25 says.
Public Function StyleConsent(ByVal doc As Document) As Boolean
    StyleConsent = True
    If Len(DocVar(doc, DOCVAR_STAMP)) > 0 Then Exit Function
    If Not DocHasContent(doc) Then Exit Function
    If SK_IsQuiet() And Not SK_IsTestMode() Then Exit Function
    If Ask("Terapkan format skripsi (profil " & PStr(GetDocProfile(doc), "name", "Umum") & _
           ") ke seluruh dokumen ini?" & vbCr & vbCr & _
           "Gaya teks biasa, judul, caption, catatan kaki, dan daftar isi di seluruh dokumen akan diatur. " & _
           "Pengaturan ini terpisah dari perintah Anda: satu Ctrl+Z hanya membatalkan perintahnya." & vbCr & _
           "Pilih No bila tidak ingin dokumen ini diubah.") Then Exit Function
    StyleConsent = False
    Notify "Dibatalkan. Dokumen tidak diubah."
End Function

Public Function SK_StyleStamp() As String
    SK_StyleStamp = DocVar(ActiveDocument, DOCVAR_STAMP)
End Function

Private Function DocHasContent(ByVal doc As Document) As Boolean
    Dim t As String
    If doc.Tables.Count > 0 Or doc.InlineShapes.Count > 0 Or doc.Shapes.Count > 0 Then DocHasContent = True: Exit Function
    t = doc.Content.Text
    t = Replace(t, vbCr, "")
    t = Replace(t, vbTab, "")
    t = Replace(t, " ", "")
    t = Replace(t, Chr$(160), "")
    t = Replace(t, Chr$(11), "")
    t = Replace(t, Chr$(12), "")
    DocHasContent = (Len(t) > 0)
End Function

' ---------- helpers ----------

Public Function GetOrAddStyle(ByVal doc As Document, ByVal styleNm As String) As Style
    Dim st As Style
    On Error Resume Next
    Set st = doc.Styles(styleNm)
    On Error GoTo 0
    If st Is Nothing Then Set st = doc.Styles.Add(styleNm, wdStyleTypeParagraph)
    Set GetOrAddStyle = st
End Function

Private Function AlignOf(ByVal s As String) As Long
    Select Case LCase$(s)
        Case "center": AlignOf = wdAlignParagraphCenter
        Case "right": AlignOf = wdAlignParagraphRight
        Case "justify": AlignOf = wdAlignParagraphJustify
        Case Else: AlignOf = wdAlignParagraphLeft
    End Select
End Function

Public Sub SetLineSpacing(ByVal pf As ParagraphFormat, ByVal lines As Double)
    If Abs(lines - 1) < 0.01 Then
        pf.LineSpacingRule = wdLineSpaceSingle
    ElseIf Abs(lines - 1.5) < 0.01 Then
        pf.LineSpacingRule = wdLineSpace1pt5
    ElseIf Abs(lines - 2) < 0.01 Then
        pf.LineSpacingRule = wdLineSpaceDouble
    Else
        pf.LineSpacingRule = wdLineSpaceMultiple
        pf.LineSpacing = LinesToPoints(lines)
    End If
End Sub

Private Function LangId(ByVal tag As String) As Long
    If LCase$(tag) = "en-us" Then LangId = 1033 Else LangId = 1057
End Function

Private Sub BaseFont(ByVal st As Style, ByVal p As Object, ByVal size As Double)
    st.Font.Name = PStr(p, "body.font", "Times New Roman")
    st.Font.Size = size
    st.Font.Color = WD_COLOR_AUTO
    st.LanguageID = LangId(PStr(p, "body.language", "id-ID"))
End Sub

Public Function StyleName(ByVal doc As Document, ByVal which As String) As String
    Select Case LCase$(which)
        Case "nonchapter": StyleName = ST_NONCHAPTER
        Case "subtitle": StyleName = ST_SUBTITLE
        Case "quote": StyleName = ST_QUOTE
        Case "biblio": StyleName = ST_BIBLIO
        Case "abstract": StyleName = ST_ABSTRACT
        Case "source": StyleName = ST_SOURCE
        Case "table": StyleName = ST_TABLE
        Case Else: Err.Raise 5, "StyleName", "Kunci gaya tidak dikenal: " & which
    End Select
End Function

' ---------- positions (cm) per numbering preset ----------

Public Function NumPos(ByVal preset As String, ByVal level As Long) As Double
    If preset = "huruf" Then
        If level <= 1 Then NumPos = 0 Else NumPos = 0.63 * (level - 2)
    ElseIf preset = "tanpa-nomor" Then
        NumPos = 0
    Else
        Select Case level
            Case Is <= 4: NumPos = 0
            Case Else: NumPos = 1.5 + 0.63 * (level - 5)
        End Select
    End If
End Function

Public Function TextPos(ByVal preset As String, ByVal level As Long) As Double
    If level <= 1 Then TextPos = 0: Exit Function
    If preset = "huruf" Then
        TextPos = NumPos(preset, level) + 0.63
    ElseIf preset = "tanpa-nomor" Then
        TextPos = 0
    Else
        Select Case level
            Case 2: TextPos = 1#
            Case 3: TextPos = 1.25
            Case 4: TextPos = 1.5
            Case Else: TextPos = NumPos(preset, level) + 0.63
        End Select
    End If
End Function

' ---------- styles ----------

Private Sub ApplyBodyStyle(ByVal doc As Document, ByVal p As Object)
    Dim st As Style
    Set st = doc.Styles(wdStyleNormal)
    BaseFont st, p, PNum(p, "body.size", 12)
    With st.ParagraphFormat
        SetLineSpacing st.ParagraphFormat, PNum(p, "body.lineSpacing", 1.5)
        .Alignment = AlignOf(PStr(p, "body.align", "justify"))
        .LeftIndent = 0
        .FirstLineIndent = CmToPt(PNum(p, "body.firstLineIndent", 1.27))
        .SpaceBefore = PNum(p, "body.spaceBefore", 0)
        .SpaceAfter = PNum(p, "body.spaceAfter", 0)
        .WidowControl = PBool(p, "body.widowControl", True)
    End With
End Sub

Private Sub ApplyAuxStyles(ByVal doc As Document, ByVal p As Object)
    Dim st As Style, i As Long, preset As String, bodySize As Double
    preset = PStr(p, "numbering.preset", "desimal")
    bodySize = PNum(p, "body.size", 12)

    Set st = GetOrAddStyle(doc, ST_NONCHAPTER)
    st.BaseStyle = doc.Styles(wdStyleNormal).NameLocal
    BaseFont st, p, PNum(p, "nonChapterTitle.size", 12)
    st.Font.Bold = PBool(p, "nonChapterTitle.bold", True)
    st.Font.AllCaps = False  ' titles show what is typed; guide capitals are typed by the user
    With st.ParagraphFormat
        .Alignment = AlignOf(PStr(p, "nonChapterTitle.align", "center"))
        .FirstLineIndent = 0
        .LeftIndent = 0
        .PageBreakBefore = PBool(p, "nonChapterTitle.pageBreakBefore", True)
        .KeepWithNext = True
        .OutlineLevel = wdOutlineLevel1
        .SpaceBefore = 0
        .SpaceAfter = PNum(p, "nonChapterTitle.spaceAfter", 24)
    End With
    SetLineSpacing st.ParagraphFormat, PNum(p, "nonChapterTitle.lineSpacing", 1)

    Set st = GetOrAddStyle(doc, ST_SUBTITLE)
    st.BaseStyle = doc.Styles(wdStyleNormal).NameLocal
    BaseFont st, p, PNum(p, "subtitle.size", 12)
    st.Font.Bold = PBool(p, "subtitle.bold", True)
    st.Font.AllCaps = False
    With st.ParagraphFormat
        .Alignment = AlignOf(PStr(p, "subtitle.align", "center"))
        .FirstLineIndent = 0
        .PageBreakBefore = PBool(p, "subtitle.pageBreakBefore", False)
        .SpaceAfter = PNum(p, "subtitle.spaceAfter", 12)
        .OutlineLevel = wdOutlineLevelBodyText
    End With
    SetLineSpacing st.ParagraphFormat, PNum(p, "subtitle.lineSpacing", 1)

    For i = 1 To 9
        Set st = GetOrAddStyle(doc, ST_BODY_PREFIX & i)
        st.BaseStyle = doc.Styles(wdStyleNormal).NameLocal
        st.ParagraphFormat.LeftIndent = CmToPt(TextPos(preset, i))
    Next i

    ' Enter after a title continues in body text, not in another title (and not on a new page, B5)
    doc.Styles(ST_NONCHAPTER).NextParagraphStyle = doc.Styles(ST_BODY_PREFIX & 1).NameLocal
    doc.Styles(ST_SUBTITLE).NextParagraphStyle = doc.Styles(ST_BODY_PREFIX & 1).NameLocal

    For i = 1 To 6
        Set st = GetOrAddStyle(doc, ST_LIST_PREFIX & i)
        st.BaseStyle = doc.Styles(wdStyleNormal).NameLocal
        st.ParagraphFormat.FirstLineIndent = 0
    Next i

    Set st = GetOrAddStyle(doc, ST_QUOTE)
    st.BaseStyle = doc.Styles(wdStyleNormal).NameLocal
    With st.ParagraphFormat
        .LeftIndent = CmToPt(PNum(p, "blockQuote.leftIndent", 1.27))
        .FirstLineIndent = 0
        .SpaceBefore = PNum(p, "blockQuote.spaceBefore", 12)
        .SpaceAfter = PNum(p, "blockQuote.spaceAfter", 12)
    End With
    SetLineSpacing st.ParagraphFormat, PNum(p, "blockQuote.lineSpacing", 1)

    Set st = GetOrAddStyle(doc, ST_BIBLIO)
    st.BaseStyle = doc.Styles(wdStyleNormal).NameLocal
    With st.ParagraphFormat
        .LeftIndent = CmToPt(PNum(p, "bibliography.hanging", 1.27))
        .FirstLineIndent = -CmToPt(PNum(p, "bibliography.hanging", 1.27))
        .SpaceAfter = PNum(p, "bibliography.spaceAfter", 12)
        .Alignment = wdAlignParagraphLeft
    End With
    SetLineSpacing st.ParagraphFormat, PNum(p, "bibliography.lineSpacing", 1)

    Set st = GetOrAddStyle(doc, ST_ABSTRACT)
    st.BaseStyle = doc.Styles(wdStyleNormal).NameLocal
    SetLineSpacing st.ParagraphFormat, PNum(p, "abstract.lineSpacing", 1)

    Set st = GetOrAddStyle(doc, ST_SOURCE)
    st.BaseStyle = doc.Styles(wdStyleNormal).NameLocal
    st.Font.Size = PNum(p, "captions.sourceSize", 10)
    With st.ParagraphFormat
        .FirstLineIndent = 0
        .Alignment = wdAlignParagraphLeft
        .SpaceAfter = 12
    End With
    SetLineSpacing st.ParagraphFormat, 1

    Set st = GetOrAddStyle(doc, ST_TABLE)
    st.BaseStyle = doc.Styles(wdStyleNormal).NameLocal
    st.Font.Size = PNum(p, "table.size", bodySize)
    With st.ParagraphFormat
        .FirstLineIndent = 0
        .Alignment = wdAlignParagraphLeft
    End With
    SetLineSpacing st.ParagraphFormat, PNum(p, "table.lineSpacing", 1)

    Set st = doc.Styles(wdStyleCaption)
    BaseFont st, p, bodySize
    st.Font.Bold = False
    st.Font.Italic = False
    With st.ParagraphFormat
        .Alignment = AlignOf(PStr(p, "captions.align", "center"))
        .FirstLineIndent = 0
        .LeftIndent = 0
        .SpaceBefore = 6
        .SpaceAfter = PNum(p, "captions.figureSpaceAfter", 12)
    End With
    SetLineSpacing st.ParagraphFormat, PNum(p, "captions.lineSpacing", 1)

    Set st = doc.Styles(wdStyleFootnoteText)
    BaseFont st, p, PNum(p, "footnote.size", 10)
    st.ParagraphFormat.FirstLineIndent = 0
    SetLineSpacing st.ParagraphFormat, PNum(p, "footnote.lineSpacing", 1)

    For i = 1 To 9
        Set st = doc.Styles(-19 - i)          ' TOC 1..9
        BaseFont st, p, bodySize
        st.ParagraphFormat.FirstLineIndent = 0
        SetLineSpacing st.ParagraphFormat, 1
    Next i
    Set st = doc.Styles(wdStyleTableOfFigures)
    BaseFont st, p, bodySize
    st.ParagraphFormat.FirstLineIndent = 0
    SetLineSpacing st.ParagraphFormat, 1
End Sub

Private Sub ApplyHeadingStyles(ByVal doc As Document, ByVal p As Object)
    Dim i As Long, st As Style, k As String, preset As String
    preset = PStr(p, "numbering.preset", "desimal")
    For i = 1 To 9
        k = "headings." & i & "."
        Set st = doc.Styles(-1 - i)
        BaseFont st, p, PNum(p, k & "size", 12)
        st.Font.Bold = PBool(p, k & "bold", True)
        st.Font.Italic = PBool(p, k & "italic", False)
        st.Font.AllCaps = False
        With st.ParagraphFormat
            .Alignment = AlignOf(PStr(p, k & "align", "left"))
            .SpaceBefore = PNum(p, k & "spaceBefore", 0)
            .SpaceAfter = PNum(p, k & "spaceAfter", 0)
            .KeepWithNext = True
            .PageBreakBefore = PBool(p, k & "pageBreakBefore", False)
            .FirstLineIndent = 0
        End With
        SetLineSpacing st.ParagraphFormat, PNum(p, k & "lineSpacing", 1)
        ' Enter after a title: body text at the left margin (most guides) or under the title text
        ' (UIN SuKa PAI 2025); research in docs/research/pedoman/
        If PStr(p, "body.underHeading", "margin") = "headingText" Then
            st.NextParagraphStyle = doc.Styles(ST_BODY_PREFIX & i).NameLocal
        Else
            st.NextParagraphStyle = doc.Styles(ST_BODY_PREFIX & 1).NameLocal
        End If
    Next i
End Sub

Public Sub ApplyListTemplates(ByVal doc As Document, ByVal p As Object)
    ApplyHeadingList doc, p
    ApplyPoinList doc, p
End Sub

Public Function FindListTemplate(ByVal doc As Document, ByVal name As String) As ListTemplate
    Dim lt As ListTemplate
    For Each lt In doc.ListTemplates
        If lt.Name = name Then
            Set FindListTemplate = lt
            Exit Function
        End If
    Next lt
End Function

' fmt/sty for heading level (WdListNumberStyle: 0 arabic, 1 upper roman, 2 lower roman,
' 3 upper letter, 4 lower letter, 253 legal, 255 none)
Private Sub HeadingLevelFormat(ByVal p As Object, ByVal preset As String, ByVal level As Long, _
                               ByRef fmt As String, ByRef sty As Long)
    Dim label As String
    If preset = "tanpa-nomor" Then fmt = "": sty = 255: Exit Sub
    If level = 1 Then
        label = PStr(p, "numbering.chapterLabel", "BAB")
        If Len(label) > 0 Then fmt = label & " %1" Else fmt = "%1"
        If PStr(p, "numbering.chapterNumber", "roman") = "arabic" Then sty = 0 Else sty = 1
        Exit Sub
    End If
    If preset = "huruf" Then
        Select Case level
            Case 2: fmt = "%2.": sty = 3
            Case 3: fmt = "%3.": sty = 0
            Case 4: fmt = "%4.": sty = 4
            Case 5: fmt = "%5)": sty = 0
            Case 6: fmt = "%6)": sty = 4
            Case 7: fmt = "(%7)": sty = 0
            Case 8: fmt = "(%8)": sty = 4
            Case Else: fmt = "%9.": sty = 2
        End Select
    Else
        Select Case level
            Case 2: fmt = "%1.%2": sty = 253
            Case 3: fmt = "%1.%2.%3": sty = 253
            Case 4: fmt = "%1.%2.%3.%4": sty = 253
            Case 5: fmt = "%5)": sty = 0
            Case 6: fmt = "%6)": sty = 4
            Case 7: fmt = "(%7)": sty = 0
            Case 8: fmt = "(%8)": sty = 4
            Case Else: fmt = "%9.": sty = 2
        End Select
    End If
End Sub

Private Sub ApplyHeadingList(ByVal doc As Document, ByVal p As Object)
    Dim lt As ListTemplate, i As Long, preset As String, fmt As String, sty As Long, k As String
    Set lt = FindListTemplate(doc, "SK_Bab")
    If lt Is Nothing Then Set lt = doc.ListTemplates.Add(OutlineNumbered:=True, Name:="SK_Bab")
    preset = PStr(p, "numbering.preset", "desimal")
    For i = 1 To 9
        HeadingLevelFormat p, preset, i, fmt, sty
        k = "headings." & i & "."
        With lt.ListLevels(i)
            .NumberFormat = fmt
            .NumberStyle = sty
            .StartAt = 1
            .ResetOnHigher = i - 1
            .Alignment = wdListLevelAlignLeft
            If i = 1 Then
                If PBool(p, "numbering.chapterTitleOnNewLine", True) And preset <> "tanpa-nomor" Then
                    .TrailingCharacter = wdTrailingNone
                Else
                    .TrailingCharacter = wdTrailingSpace
                End If
                .NumberPosition = 0
                .TextPosition = 0
            Else
                .TrailingCharacter = wdTrailingTab
                .NumberPosition = CmToPt(NumPos(preset, i))
                .TextPosition = CmToPt(TextPos(preset, i))
                .TabPosition = CmToPt(TextPos(preset, i))
            End If
            .Font.Name = PStr(p, "body.font", "Times New Roman")
            .Font.Size = PNum(p, k & "size", 12)
            .Font.Bold = PBool(p, k & "bold", True)
            .Font.Italic = PBool(p, k & "italic", False)
            .LinkedStyle = doc.Styles(-1 - i).NameLocal
        End With
    Next i
    For i = 1 To 9
        With doc.Styles(-1 - i).ParagraphFormat   ' linking adds the style's current indents to the level
            .LeftIndent = 0
            .FirstLineIndent = 0
        End With
        doc.Styles(-1 - i).LinkToListTemplate lt, i
    Next i
    ' Linking a style makes Word shift the level positions; set them again afterwards.
    For i = 1 To 9
        With lt.ListLevels(i)
            If i = 1 Then
                .NumberPosition = 0
                .TextPosition = 0
            Else
                .NumberPosition = CmToPt(NumPos(preset, i))
                .TextPosition = CmToPt(TextPos(preset, i))
                .TabPosition = CmToPt(TextPos(preset, i))
            End If
        End With
    Next i
End Sub

' ---------- page setup ----------

Public Sub ApplyPageSetup(ByVal doc As Document, ByVal p As Object)
    Dim sec As Section, paper As String, landscapes As Collection
    paper = UCase$(PStr(p, "page.paper", "A4"))
    Set landscapes = LandscapeSuspend(doc)      ' landscape pages: portrait now, rotated again below
    For Each sec In doc.Sections
        With sec.PageSetup
            Select Case paper
                Case "LETTER": .PaperSize = wdPaperLetter
                Case "LEGAL": .PaperSize = wdPaperLegal
                Case Else: .PaperSize = wdPaperA4
            End Select
            If doc.Sections.Count = 1 Then      ' never flip users' landscape table sections
                If LCase$(PStr(p, "page.orientation", "portrait")) = "landscape" Then
                    .Orientation = wdOrientLandscape
                Else
                    .Orientation = wdOrientPortrait
                End If
            End If
            .MirrorMargins = PBool(p, "page.margin.mirror", False)
            .TopMargin = CmToPt(PNum(p, "page.margin.top", 4))
            .BottomMargin = CmToPt(PNum(p, "page.margin.bottom", 3))
            .LeftMargin = CmToPt(PNum(p, "page.margin.left", 4))
            .RightMargin = CmToPt(PNum(p, "page.margin.right", 3))
            .Gutter = CmToPt(PNum(p, "page.margin.gutter", 0))
            .HeaderDistance = CmToPt(PNum(p, "page.headerDistance", 1.5))
            .FooterDistance = CmToPt(PNum(p, "page.footerDistance", 1.5))
        End With
    Next sec
    LandscapeResume doc, landscapes
End Sub

Private Sub ListSpecToFormat(ByVal spec As String, ByVal level As Long, ByRef fmt As String, ByRef sty As Long)
    If InStr(spec, "1") > 0 Then
        fmt = Replace(spec, "1", "%" & level): sty = 0
    ElseIf InStr(1, spec, "a", vbBinaryCompare) > 0 Then
        fmt = Replace(spec, "a", "%" & level, , , vbBinaryCompare): sty = 4
    ElseIf InStr(1, spec, "A", vbBinaryCompare) > 0 Then
        fmt = Replace(spec, "A", "%" & level, , , vbBinaryCompare): sty = 3
    ElseIf InStr(1, spec, "i", vbBinaryCompare) > 0 Then
        fmt = Replace(spec, "i", "%" & level, , , vbBinaryCompare): sty = 2
    ElseIf InStr(1, spec, "I", vbBinaryCompare) > 0 Then
        fmt = Replace(spec, "I", "%" & level, , , vbBinaryCompare): sty = 1
    Else
        fmt = "%" & level & ".": sty = 0
    End If
End Sub

Private Sub ApplyPoinList(ByVal doc As Document, ByVal p As Object)
    Dim lt As ListTemplate, i As Long, levels As Collection, spec As String
    Dim stepCm As Double, hang As Double, fmt As String, sty As Long
    Set lt = FindListTemplate(doc, "SK_Poin")
    If lt Is Nothing Then Set lt = doc.ListTemplates.Add(OutlineNumbered:=True, Name:="SK_Poin")
    Set levels = PList(p, "lists.levels")
    stepCm = PNum(p, "lists.indentStep", 0.63)
    hang = PNum(p, "lists.hanging", 0.63)
    For i = 1 To 6
        spec = "1."
        If Not levels Is Nothing Then
            If levels.Count >= i Then spec = CStr(levels(i))
        End If
        ListSpecToFormat spec, i, fmt, sty
        With lt.ListLevels(i)
            .NumberFormat = fmt
            .NumberStyle = sty
            .TrailingCharacter = wdTrailingTab
            .NumberPosition = CmToPt(stepCm * (i - 1))
            .TextPosition = CmToPt(stepCm * (i - 1) + hang)
            .TabPosition = CmToPt(stepCm * (i - 1) + hang)
            .ResetOnHigher = i - 1
            .StartAt = 1
            .Alignment = wdListLevelAlignLeft
            .Font.Name = PStr(p, "body.font", "Times New Roman")
            .Font.Bold = False
            .Font.Italic = False
            .LinkedStyle = doc.Styles(ST_LIST_PREFIX & i).NameLocal
        End With
        With doc.Styles(ST_LIST_PREFIX & i).ParagraphFormat
            .LeftIndent = 0
            .FirstLineIndent = 0
        End With
        doc.Styles(ST_LIST_PREFIX & i).LinkToListTemplate lt, i
    Next i
    ' Linking a style makes Word shift the level positions; set them again afterwards.
    For i = 1 To 6
        With lt.ListLevels(i)
            .NumberPosition = CmToPt(stepCm * (i - 1))
            .TextPosition = CmToPt(stepCm * (i - 1) + hang)
            .TabPosition = CmToPt(stepCm * (i - 1) + hang)
        End With
    Next i
End Sub
