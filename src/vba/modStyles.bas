Attribute VB_Name = "modStyles"
Option Explicit

Public Const ST_NONCHAPTER As String = "SK Judul Non-Bab"
' A title on the cover page (SK_Cover = "1"): looks like ST_NONCHAPTER but has body-text outline level,
' so the Daftar Isi (\o and the \t list) never lists the cover, whose page shows no number.
Public Const ST_COVER As String = "SK Judul Cover"
Public Const ST_SUBTITLE As String = "SK Subjudul"
Public Const ST_BODY_PREFIX As String = "SK Isi "
Public Const ST_LIST_PREFIX As String = "SK Poin "
Public Const ST_QUOTE As String = "SK Kutipan"
Public Const ST_BIBLIO As String = "SK Daftar Pustaka"
Public Const ST_ABSTRACT As String = "SK Abstrak"
Public Const ST_SOURCE As String = "SK Sumber"
Public Const ST_TABLE As String = "SK Isi Tabel"
Public Const ST_PICTURE As String = "SK Gambar"
Private Const DOCVAR_STAMP As String = "SkripsiKit.Applied"
' Round 3 task 8a: "own" = the user chose "Pakai tanpa nomor judul otomatis" for an old document
' (SkripsiKit never numbers its titles nor touches its lists); "auto" = it left that mode later.
Private Const DOCVAR_HEADNUM As String = "SkripsiKit.HeadingNumbers"
' "1" = the "turn automatic title numbers on?" question (OfferAutoNumbering) was answered or not needed.
Private Const DOCVAR_OWNASKED As String = "SkripsiKit.NumbersAsked"
' Bump whenever style-producing code changes (styles, list templates, page setup).
Private Const STYLE_SCHEMA As String = "13"
Private Const WD_COLOR_AUTO As Long = -16777216

Private mTestChoice As String       ' quiet-mode answer of the old-document dialog ("" = via Ask)
Private mRemapChosen As Boolean     ' choice (a) is running: applying its preview is the consent
Private mChoiceAsks As Long         ' how often the old-document dialog was shown (test hook)

' Returns "" when the setup dialog inputs are acceptable, otherwise a user-facing message (Indonesian).
Public Function SetupInputError(ByVal bodySizeText As String, ByVal headSizeText As String, _
                                ByVal chapterLabel As String) As String
    Dim v As Double
    If Not NumInRange(bodySizeText, 8, 20, v) Then
        SetupInputError = T("msg.styles.bodySize")
    ElseIf Not NumInRange(headSizeText, 8, 36, v) Then
        SetupInputError = T("msg.styles.headSize")
    Else
        SetupInputError = ChapterLabelError(chapterLabel)
    End If
End Function

' "" when the chapter label is acceptable, else a user-facing message (shared by Setup and chapter.format).
Public Function ChapterLabelError(ByVal chapterLabel As String) As String
    Dim i As Long, c As Long
    chapterLabel = Trim$(chapterLabel)
    If Len(chapterLabel) > 20 Then
        ChapterLabelError = T("msg.styles.labelLong")
        Exit Function
    End If
    For i = 1 To Len(chapterLabel)
        c = AscW(Mid$(chapterLabel, i, 1))
        If c < 0 Then c = c + 65536            ' AscW is negative from U+8000
        If c < 32 Or c = 37 Or c = 34 Or c = 39 Or c = 96 Then
            ChapterLabelError = T("msg.styles.labelChars")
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
    Dim spec As Object, prevSpec As String
    SK_InvalidateCaches
    Set spec = ParseJsonObject(specJson)
    If spec Is Nothing Then Err.Raise 5, "SK_ApplySetup", "spec JSON tidak valid"
    SyncUndoneSetup ActiveDocument
    prevSpec = DocSpecText(ActiveDocument)
    SetDocSpec ActiveDocument, spec
    EnsureStyles ActiveDocument, True
    MarkSetup ActiveDocument, prevSpec
    ApplyPageSetup ActiveDocument, GetDocProfile(ActiveDocument)
    MidChapterNotice ApplyFootnoteNumbering(ActiveDocument)
    MarkSetupDone ActiveDocument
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
    ' Setup (or Ubah Format Bab) gave the "own numbering" document a numbered preset: it left that mode
    If DocVar(doc, DOCVAR_HEADNUM) = "own" And Not OwnNumbering(doc) Then SetDocVar doc, DOCVAR_HEADNUM, "auto"
    ApplyBodyStyle doc, p
    ApplyAuxStyles doc, p
    ApplyHeadingStyles doc, p
    ApplyListTemplates doc, p
    doc.AutoHyphenation = PBool(p, "body.hyphenation", False)
    MoveChapterFieldsToStart doc            ' titles made by an older version (final review #2)
    TidyTitles doc, True                    ' chapters with number forms of their own (modChapterNum)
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

' Consent for the commands that number titles outside the shortcut dispatcher (applying the remap
' preview, Ubah Format Bab). Ruling R25: the first styling of a document that already has content
' asks once; False = nothing was changed. Test mode answers via Ask (SK_SetTestAnswer, default Yes);
' a hidden Word outside test mode (another program automating Word) gets Yes, as R25 says.
' Task 8a: a document in "own numbering" mode asks before it switches to automatic title numbers;
' the preview opened by choice (a) of the old-document dialog needs no second question.
Public Function StyleConsent(ByVal doc As Document) As Boolean
    If OwnNumbering(doc) Then
        If Not Ask(T("msg.oldDoc.switchNumbered")) Then
            Notify T("msg.styles.cancelled")
            Exit Function
        End If
        UseAutoNumbering doc
        StyleConsent = True
        Exit Function
    End If
    StyleConsent = True
    If Len(DocVar(doc, DOCVAR_STAMP)) > 0 Then Exit Function
    If Not DocHasContent(doc) Then Exit Function
    If mRemapChosen Then Exit Function
    If SK_IsQuiet() And Not SK_IsTestMode() Then Exit Function
    If Ask(T("msg.styles.consent", ShownName(GetDocProfile(doc), "Umum"))) Then Exit Function
    StyleConsent = False
    Notify T("msg.styles.cancelled")
End Function

' Task 8a (owner round 3): the first command on a document that already has content and was never
' styled asks what to do with its titles, once per document:
'   (a) "remap"  open the Petakan Ulang preview; the command is not run, nothing is numbered before
'                the user applies the preview;
'   (b) "own"    style the document but never add or change numbering SkripsiKit did not make
'                (OwnNumbering); remembered in the document, the dialog does not come back;
'   (c) cancel   nothing changes (asked again on the next command).
' Returns "ok" (style and run the command), "remap" or "cancel". New/empty documents, stamped
' documents and a hidden Word outside test mode (R25) get "ok" without a question.
Public Function FirstContact(ByVal doc As Document) As String
    mRemapChosen = False
    FirstContact = "ok"
    If Len(DocVar(doc, DOCVAR_STAMP)) > 0 Then Exit Function
    If Not DocHasContent(doc) Then Exit Function
    If DocVar(doc, DOCVAR_HEADNUM) = "own" Then Exit Function
    If SK_IsQuiet() And Not SK_IsTestMode() Then Exit Function
    ' Owner round 4: a document holding only a typed cover or plain text has no titles of its own to
    ' keep, so the three-way dialog (whose "no automatic numbers" left Ctrl+1 without BAB I) is not
    ' shown; the plain consent of R25 is asked instead.
    If Not HasOldTitles(doc) Then
        If Ask(T("msg.styles.consent", ShownName(GetDocProfile(doc), "Umum"))) Then Exit Function
        FirstContact = "cancel"
        Notify T("msg.styles.cancelled")
        Exit Function
    End If
    Select Case OldDocChoice(doc)
        Case "a": FirstContact = "remap"
        Case "b": UseOwnNumbering doc
        Case "n"                                   ' quiet legacy answer Yes: numbered styling (R25)
        Case Else
            FirstContact = "cancel"
            Notify T("msg.styles.cancelled")
    End Select
End Function

' "a", "b", "c" from the dialog. Quiet (test) mode: the SK_SetTestChoice answer, or - when none is
' set - the old yes/no consent through Ask ("n" = Yes, numbered styling; "c" = No).
Private Function OldDocChoice(ByVal doc As Document) As String
    mChoiceAsks = mChoiceAsks + 1
    If SK_IsQuiet() Then
        If Len(mTestChoice) > 0 Then
            OldDocChoice = mTestChoice
        ElseIf Ask(T("msg.styles.consent", ShownName(GetDocProfile(doc), "Umum"))) Then
            OldDocChoice = "n"
        Else
            OldDocChoice = "c"
        End If
        Exit Function
    End If
    frmOldDoc.Show
    OldDocChoice = frmOldDoc.Choice
    Unload frmOldDoc
End Function

' Choice (a): the remap preview, whose apply step styles the document (numbered) without asking again.
Public Sub RemapFromChoice()
    Dim lErrNum As Long, sErrDesc As String, sErrSrc As String
    On Error GoTo Fail
    Dim c As Collection
    Set c = RemapPreview(ActiveDocument)
    If c.Count = 0 Then
        Notify T("msg.oldDoc.noTitles")
        Exit Sub
    End If
    RemapKeep ActiveDocument, c                         ' DoRemap and its form use this scan
    mRemapChosen = True
    DoRemap
    mRemapChosen = False
    Exit Sub
Fail:
    lErrNum = Err.Number: sErrDesc = Err.Description: sErrSrc = Err.Source
    mRemapChosen = False
    Err.Raise lErrNum, sErrSrc, sErrDesc
End Sub

' True when SkripsiKit must leave this document's title numbering alone (choice b, preset tanpa-nomor).
Public Function OwnNumbering(ByVal doc As Document) As Boolean
    If DocVar(doc, DOCVAR_HEADNUM) <> "own" Then Exit Function
    OwnNumbering = (PStr(GetDocProfile(doc), "numbering.preset", "desimal") = "tanpa-nomor")
End Function

Public Sub UseOwnNumbering(ByVal doc As Document)
    Dim spec As Object
    Set spec = GetDocSpec(doc)
    spec("presets")("numbering") = "tanpa-nomor"
    SetDocSpec doc, spec
    SetDocVar doc, DOCVAR_HEADNUM, "own"
    SetDocVar doc, DOCVAR_OWNASKED, "1"         ' chosen just now: OfferAutoNumbering does not ask
End Sub

' Titles or numbering of the user's own that the old-document dialog protects: a Word list (auto
' numbers such as 1.1. or a.), a paragraph with an outline level (Heading or a title style of its own),
' or a typed number the remap preview finds. A non-chapter title such as KATA PENGANTAR carries no
' number and does not count.
Private Function HasOldTitles(ByVal doc As Document) As Boolean
    Dim itm As Variant, para As Paragraph, lvl As Long, known As Boolean
    If doc.Lists.Count > 0 Then HasOldTitles = True: Exit Function
    ' one read of the whole collection: wdOutlineLevelBodyText when every paragraph is body text, the
    ' level when all share one, wdUndefined when they differ (a read per paragraph is minutes in a
    ' visible Word on a long document)
    On Error Resume Next
    lvl = doc.Paragraphs.OutlineLevel
    known = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
    If known Then
        If lvl <> wdOutlineLevelBodyText Then HasOldTitles = True: Exit Function
    Else
        For Each para In doc.Paragraphs
            If para.Format.OutlineLevel <> wdOutlineLevelBodyText Then HasOldTitles = True: Exit Function
        Next para
    End If
    For Each itm In RemapPreview(doc)
        If Split(itm & "|||", "|")(2) <> "NONBAB" Then HasOldTitles = True: Exit Function
    Next itm
End Function

' Owner round 4: a document left in "own numbering" - by an older version that showed the dialog for a
' document holding only a cover - gave Ctrl+1 a title with no BAB I and no word why. The first title
' command there asks once whether to turn automatic numbers on; Yes renumbers the titles made so far.
Public Sub OfferAutoNumbering(ByVal doc As Document)
    If Not OwnNumbering(doc) Then Exit Sub
    If DocVar(doc, DOCVAR_OWNASKED) = "1" Then Exit Sub
    SetDocVar doc, DOCVAR_OWNASKED, "1"
    If Not Ask(T("msg.oldDoc.numbersOff")) Then Exit Sub
    UseAutoNumbering doc
    RenumberTitles doc
End Sub

' After leaving "own numbering": every Heading 1-9 paragraph gets what Ctrl+1..9 gives in a numbered
' document (typed "BAB I" / "1.1" removed, chapter field, title on its own line).
Public Sub RenumberTitles(ByVal doc As Document)
    Dim para As Paragraph, k As Long, nm As String, names(1 To 9) As String, p As Object
    Set p = GetDocProfile(doc)
    For k = 1 To 9
        names(k) = doc.Styles(-1 - k).NameLocal
    Next k
    For Each para In doc.Paragraphs
        nm = ParaStyleName(para)
        For k = 1 To 9
            If nm = names(k) Then ApplyHeading para, k, p: Exit For
        Next k
    Next para
End Sub

' Leave "own numbering": the numbering preset follows the profile again (the user agreed).
Public Sub UseAutoNumbering(ByVal doc As Document)
    Dim spec As Object
    Set spec = GetDocSpec(doc)
    If spec("presets").Exists("numbering") Then
        If CStr(spec("presets")("numbering")) = "tanpa-nomor" Then spec("presets").Remove "numbering"
    End If
    SetDocSpec doc, spec
    SetDocVar doc, DOCVAR_HEADNUM, "auto"
End Sub

' Setup Dokumen: True when applying specJson may go on. Switching an "own numbering" document to a
' numbered preset asks first (the user does it knowingly).
Public Function SetupSwitchOk(ByVal doc As Document, ByVal spec As Object) As Boolean
    SetupSwitchOk = True
    If Not OwnNumbering(doc) Then Exit Function
    If PStr(ProfileFromSpec(spec), "numbering.preset", "desimal") = "tanpa-nomor" Then Exit Function
    SetupSwitchOk = Ask(T("msg.oldDoc.switchNumbered"))
End Function

' test hooks
Public Sub SK_SetTestChoice(ByVal choice As String)
    mTestChoice = LCase$(Trim$(choice))
End Sub

Public Function SK_ChoiceAskCount() As Long
    SK_ChoiceAskCount = mChoiceAsks
End Function

Public Function SK_OwnNumbering() As Boolean
    SK_OwnNumbering = OwnNumbering(ActiveDocument)
End Function

Public Function SK_StyleStamp() As String
    SK_StyleStamp = DocVar(ActiveDocument, DOCVAR_STAMP)
End Function

Public Function DocHasContent(ByVal doc As Document) As Boolean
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

' Styles.Add copies the formatting at the caret: a first styling run with the caret on a centred, bold
' cover line made every "SK Isi" style centred with a hanging indent, so Enter after a title typed
' centred text (owner round 4). Giving a style its base's own values makes Word drop them, so the
' style inherits again; run on every styling, this also repairs documents already styled that way.
Private Sub InheritFrom(ByVal st As Style, ByVal base As Style)
    st.BaseStyle = base.NameLocal
    st.ParagraphFormat = base.ParagraphFormat
    st.Font = base.Font
End Sub

Public Function AlignOf(ByVal s As String) As Long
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

' Title spacing (owner rule, 2026-11-28): a title and the gaps around it follow the body spacing
' unless the guide states a value. The profile gives a stated gap as gapBefore / gapAfter in "spasi":
' the distance from the baseline of the line above to the baseline of the line below. Word puts a
' paragraph's extra line spacing below its lines (measured in a PDF export, 2026-11-28), so the
' space added is that distance minus the line spacing of the paragraph above, never less than 0.
' One "spasi" is the single line height of the body font (Times New Roman: 1.15 x size). A point
' value (spaceBefore / spaceAfter) still wins.
Private Function BodyLines(ByVal p As Object) As Double
    BodyLines = PNum(p, "body.lineSpacing", 1.5)
End Function

Private Function TitleLines(ByVal p As Object, ByVal k As String) As Double
    TitleLines = PNum(p, k & "lineSpacing", BodyLines(p))
End Function

Private Function GapPt(ByVal p As Object, ByVal k As String, ByVal side As String, _
                       ByVal aboveLines As Double) As Double
    Dim v As Variant, lines As Double, extra As Double
    v = ProfileGet(p, k & "space" & side)
    If Not (IsEmpty(v) Or IsNull(v)) Then GapPt = CDbl(v): Exit Function
    lines = PNum(p, k & "gap" & side, BodyLines(p))
    extra = (lines - aboveLines) * 1.15 * PNum(p, "body.size", 12)
    If extra < 0 Then extra = 0
    GapPt = Round(extra * 2, 0) / 2               ' Word keeps half points
End Function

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
    If preset = "huruf" Or preset = "angka" Then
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

' firstIndent (cm, the body's first-line indent): a decimal title's text (1.1 / 1.1.1 / 1.1.1.1)
' starts where a paragraph's first line starts, as in theses that look tidy (owner, 2026-11-28; no
' guide rules it), when the number fits before it with a 0.25 cm gap (bold 12 pt: "1.1" 0.53 cm,
' "1.1.1" 0.85 cm, "1.1.1.1" 1.16 cm); otherwise the fixed 1.0 / 1.25 / 1.5 cm. Omitted: fixed.
Public Function TextPos(ByVal preset As String, ByVal level As Long, _
                        Optional ByVal firstIndent As Double = -1) As Double
    Dim need As Double
    If level <= 1 Then TextPos = 0: Exit Function
    If preset = "huruf" Or preset = "angka" Then
        TextPos = NumPos(preset, level) + 0.63
    ElseIf preset = "tanpa-nomor" Then
        TextPos = 0
    Else
        Select Case level
            Case 2: TextPos = 1#: need = 0.78
            Case 3: TextPos = 1.25: need = 1.1
            Case 4: TextPos = 1.5: need = 1.41
            Case Else: TextPos = NumPos(preset, level) + 0.63
        End Select
        If level <= 4 And firstIndent >= need Then TextPos = firstIndent
    End If
End Function

' ---------- the user's "Samakan semua" choices (profile keys written by modSame, stored in the spec) ----------
' headings.N.numberPos / textPos (cm), numberFormat, numberStyle, trailing: where a title of level N has
' its number and its text, and how the number looks. bodyIndent.<style>.left / firstLine / right (cm)
' per body style ("Normal" or "SK Isi n"). Only the keys the user's choice set exist; without them
' every value below is the default of the preset, exactly as before.

Public Function HeadNumPos(ByVal p As Object, ByVal preset As String, ByVal level As Long) As Double
    HeadNumPos = PNum(p, "headings." & level & ".numberPos", NumPos(preset, level))
End Function

Public Function HeadTextPos(ByVal p As Object, ByVal preset As String, ByVal level As Long) As Double
    HeadTextPos = PNum(p, "headings." & level & ".textPos", _
                       TextPos(preset, level, PNum(p, "body.firstLineIndent", 1.27)))
End Function

' What follows the number (WdTrailingCharacter): the preset's default, before the user's choice.
Public Function HeadDefaultTrailing(ByVal p As Object, ByVal preset As String, ByVal level As Long) As Long
    If level > 1 Then
        HeadDefaultTrailing = wdTrailingTab
    ElseIf PBool(p, "numbering.chapterTitleOnNewLine", True) And preset <> "tanpa-nomor" Then
        HeadDefaultTrailing = wdTrailingNone
    Else
        HeadDefaultTrailing = wdTrailingSpace
    End If
End Function

Public Function HeadTrailing(ByVal p As Object, ByVal preset As String, ByVal level As Long) As Long
    HeadTrailing = CLng(PNum(p, "headings." & level & ".trailing", HeadDefaultTrailing(p, preset, level)))
End Function

' Body style indents the user chose (key "Normal" or "SK Isi n"); a style without a choice is left as it is.
Private Sub ApplyBodyIndent(ByVal st As Style, ByVal p As Object, ByVal key As String)
    Dim v As Variant
    v = ProfileGet(p, "bodyIndent." & key & ".left")
    If Not (IsEmpty(v) Or IsNull(v)) Then st.ParagraphFormat.LeftIndent = CmToPt(CDbl(v))
    v = ProfileGet(p, "bodyIndent." & key & ".firstLine")
    If Not (IsEmpty(v) Or IsNull(v)) Then st.ParagraphFormat.FirstLineIndent = CmToPt(CDbl(v))
    v = ProfileGet(p, "bodyIndent." & key & ".right")
    If Not (IsEmpty(v) Or IsNull(v)) Then st.ParagraphFormat.RightIndent = CmToPt(CDbl(v))
End Sub

' "Own numbering" documents have no SK_Bab: the user's choice of positions goes into the Heading style.
Private Sub ApplyOwnHeadingIndent(ByVal st As Style, ByVal p As Object, ByVal level As Long)
    Dim vn As Variant, vt As Variant, k As String, numCm As Double, textCm As Double
    k = "headings." & level & "."
    vn = ProfileGet(p, k & "numberPos")
    vt = ProfileGet(p, k & "textPos")
    If IsEmpty(vn) And IsEmpty(vt) Then Exit Sub
    numCm = PNum(p, k & "numberPos", 0)
    textCm = PNum(p, k & "textPos", 0)
    st.ParagraphFormat.LeftIndent = CmToPt(textCm)
    st.ParagraphFormat.FirstLineIndent = CmToPt(numCm - textCm)
End Sub

' True when SkripsiKit styled this document (the stamp variable of EnsureStyles exists).
Public Function IsStyled(ByVal doc As Document) As Boolean
    IsStyled = (Len(DocVar(doc, DOCVAR_STAMP)) > 0)
End Function

' After a "Samakan semua" action changed the spec and edited the styles in place: the styles are current
' for the new spec, so the next command does not run the full EnsureStyles again.
Public Sub RestampStyles(ByVal doc As Document)
    SetDocVar doc, DOCVAR_STAMP, STYLE_SCHEMA & "|" & DocProfileHash(doc)
End Sub

' Level `level` of the SK_Bab list as the profile (with the user's choices) says: number format, style,
' what follows the number, and the two positions. Linked styles and paragraphs follow at once.
Public Sub ApplyHeadingLevel(ByVal doc As Document, ByVal p As Object, ByVal level As Long)
    Dim lt As ListTemplate, preset As String, fmt As String, sty As Long
    Set lt = FindListTemplate(doc, "SK_Bab")
    If lt Is Nothing Then Exit Sub
    preset = PStr(p, "numbering.preset", "desimal")
    HeadingLevelFormat p, preset, level, fmt, sty
    With lt.ListLevels(level)
        .NumberFormat = fmt
        .NumberStyle = sty
        .TrailingCharacter = HeadTrailing(p, preset, level)
        .NumberPosition = CmToPt(HeadNumPos(p, preset, level))
        .TextPosition = CmToPt(HeadTextPos(p, preset, level))
        .TabPosition = wdUndefined
    End With
    ' Word copies the indents of a level into the Heading style it is linked to (what a paragraph shows)
    With doc.Styles(-1 - level).ParagraphFormat
        .LeftIndent = CmToPt(HeadTextPos(p, preset, level))
        .FirstLineIndent = CmToPt(HeadNumPos(p, preset, level) - HeadTextPos(p, preset, level))
    End With
End Sub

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
    ApplyBodyIndent st, p, "Normal"
End Sub

' The cover title style: the look of ST_NONCHAPTER (based on it, so profile changes follow), but body-text
' outline level (no Daftar Isi entry) and no page break before (it stays on page 1).
Private Sub ApplyCoverStyle(ByVal doc As Document)
    Dim st As Style
    Set st = GetOrAddStyle(doc, ST_COVER)
    InheritFrom st, doc.Styles(ST_NONCHAPTER)
    With st.ParagraphFormat
        .OutlineLevel = wdOutlineLevelBodyText
        .PageBreakBefore = False
    End With
    st.NextParagraphStyle = doc.Styles(ST_BODY_PREFIX & 1).NameLocal
End Sub

' ST_COVER for a document styled before the style existed (needs ST_NONCHAPTER, which every caller has).
Public Sub EnsureCoverStyle(ByVal doc As Document)
    Dim st As Style
    On Error Resume Next
    Set st = doc.Styles(ST_COVER)
    On Error GoTo 0
    If st Is Nothing Then ApplyCoverStyle doc
End Sub

Private Sub ApplyAuxStyles(ByVal doc As Document, ByVal p As Object)
    Dim st As Style, i As Long, preset As String, bodySize As Double
    preset = PStr(p, "numbering.preset", "desimal")
    bodySize = PNum(p, "body.size", 12)

    Set st = GetOrAddStyle(doc, ST_NONCHAPTER)
    InheritFrom st, doc.Styles(wdStyleNormal)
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
        .SpaceAfter = GapPt(p, "nonChapterTitle.", "After", TitleLines(p, "nonChapterTitle."))
    End With
    SetLineSpacing st.ParagraphFormat, TitleLines(p, "nonChapterTitle.")

    Set st = GetOrAddStyle(doc, ST_SUBTITLE)
    InheritFrom st, doc.Styles(wdStyleNormal)
    BaseFont st, p, PNum(p, "subtitle.size", 12)
    st.Font.Bold = PBool(p, "subtitle.bold", True)
    st.Font.AllCaps = False
    With st.ParagraphFormat
        .Alignment = AlignOf(PStr(p, "subtitle.align", "center"))
        .FirstLineIndent = 0
        .PageBreakBefore = PBool(p, "subtitle.pageBreakBefore", False)
        .SpaceAfter = GapPt(p, "subtitle.", "After", TitleLines(p, "subtitle."))
        .OutlineLevel = wdOutlineLevelBodyText
    End With
    SetLineSpacing st.ParagraphFormat, TitleLines(p, "subtitle.")

    For i = 1 To 9
        Set st = GetOrAddStyle(doc, ST_BODY_PREFIX & i)
        InheritFrom st, doc.Styles(wdStyleNormal)
        st.ParagraphFormat.LeftIndent = CmToPt(TextPos(preset, i, PNum(p, "body.firstLineIndent", 1.27)))
        ApplyBodyIndent st, p, ST_BODY_PREFIX & i       ' "Samakan semua" choice of the user, if any
    Next i

    ' Enter after a title continues in body text, not in another title (and not on a new page, B5)
    doc.Styles(ST_NONCHAPTER).NextParagraphStyle = doc.Styles(ST_BODY_PREFIX & 1).NameLocal
    doc.Styles(ST_SUBTITLE).NextParagraphStyle = doc.Styles(ST_BODY_PREFIX & 1).NameLocal
    ApplyCoverStyle doc

    For i = 1 To 6
        Set st = GetOrAddStyle(doc, ST_LIST_PREFIX & i)
        InheritFrom st, doc.Styles(wdStyleNormal)
        st.ParagraphFormat.FirstLineIndent = 0
    Next i

    Set st = GetOrAddStyle(doc, ST_QUOTE)
    InheritFrom st, doc.Styles(wdStyleNormal)
    With st.ParagraphFormat
        .LeftIndent = CmToPt(PNum(p, "blockQuote.leftIndent", 1.27))
        .FirstLineIndent = 0
        .SpaceBefore = PNum(p, "blockQuote.spaceBefore", 12)
        .SpaceAfter = PNum(p, "blockQuote.spaceAfter", 12)
    End With
    SetLineSpacing st.ParagraphFormat, PNum(p, "blockQuote.lineSpacing", 1)

    Set st = GetOrAddStyle(doc, ST_BIBLIO)
    InheritFrom st, doc.Styles(wdStyleNormal)
    With st.ParagraphFormat
        .LeftIndent = CmToPt(PNum(p, "bibliography.hanging", 1.27))
        .FirstLineIndent = -CmToPt(PNum(p, "bibliography.hanging", 1.27))
        .SpaceAfter = PNum(p, "bibliography.spaceAfter", 12)
        .Alignment = wdAlignParagraphLeft
    End With
    SetLineSpacing st.ParagraphFormat, PNum(p, "bibliography.lineSpacing", 1)

    Set st = GetOrAddStyle(doc, ST_ABSTRACT)
    InheritFrom st, doc.Styles(wdStyleNormal)
    SetLineSpacing st.ParagraphFormat, PNum(p, "abstract.lineSpacing", 1)

    Set st = GetOrAddStyle(doc, ST_SOURCE)
    InheritFrom st, doc.Styles(wdStyleNormal)
    st.Font.Size = PNum(p, "captions.sourceSize", 10)
    With st.ParagraphFormat
        .FirstLineIndent = 0
        .Alignment = wdAlignParagraphLeft
        .SpaceAfter = 12
    End With
    SetLineSpacing st.ParagraphFormat, 1
    st.NextParagraphStyle = doc.Styles(ST_BODY_PREFIX & 1).NameLocal

    ' a picture alone in its paragraph sits centred (B12, M3); Enter after it continues in body text.
    ' A style, not direct centring: Word carries direct formatting into the paragraph Enter makes
    ' (round 3 task 8b)
    Set st = GetOrAddStyle(doc, ST_PICTURE)
    InheritFrom st, doc.Styles(wdStyleNormal)
    With st.ParagraphFormat
        .Alignment = wdAlignParagraphCenter
        .FirstLineIndent = 0
        .LeftIndent = 0
    End With
    st.NextParagraphStyle = doc.Styles(ST_BODY_PREFIX & 1).NameLocal

    Set st = GetOrAddStyle(doc, ST_TABLE)
    InheritFrom st, doc.Styles(wdStyleNormal)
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
    st.NextParagraphStyle = doc.Styles(ST_BODY_PREFIX & 1).NameLocal   ' Enter after a caption: body text (8b)

    ' note text: hanging > 0 keeps the number at the margin and the wrapped lines under the text,
    ' else a first-line indent (UNAIR FH 1,5 cm, UIN Jakarta FSH 1,27 cm); spacing between the notes
    Set st = doc.Styles(wdStyleFootnoteText)
    BaseFont st, p, PNum(p, "footnote.size", 10)
    With st.ParagraphFormat
        If PNum(p, "footnote.hanging", 0) > 0 Then
            .LeftIndent = CmToPt(PNum(p, "footnote.hanging", 0))
            .FirstLineIndent = -CmToPt(PNum(p, "footnote.hanging", 0))
        Else
            .LeftIndent = 0
            .FirstLineIndent = CmToPt(PNum(p, "footnote.firstLineIndent", 0))
        End If
        .SpaceAfter = PNum(p, "footnote.spaceAfter", 0)
    End With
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
            .PageBreakBefore = PBool(p, k & "pageBreakBefore", False)
            If .PageBreakBefore Then                    ' no line above a title that opens a page
                .SpaceBefore = PNum(p, k & "spaceBefore", 0)
            Else
                .SpaceBefore = GapPt(p, k, "Before", BodyLines(p))
            End If
            .SpaceAfter = GapPt(p, k, "After", TitleLines(p, k))
            .KeepWithNext = True
            .FirstLineIndent = 0
        End With
        If OwnNumbering(doc) Then ApplyOwnHeadingIndent st, p, i      ' "Samakan semua" choice, if any
        SetLineSpacing st.ParagraphFormat, TitleLines(p, k)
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
    If Not OwnNumbering(doc) Then ApplyHeadingList doc, p      ' choice (b): headings stay unlinked
    ApplyPoinList doc, p
End Sub

' ---------- the user's own styles built on a Heading style (task 8a) ----------
' Word shares a heading's numbering with every style based on it: a style inherits numPr (list and
' level) through BaseStyle. Linking Heading 2 to SK_Bab therefore numbered the user's "BAB/Daftar Isi"
' (based on Heading 2) as 1.1, 1.2 and Word's "TOC Heading" (based on Heading 1) as BAB I; a style with
' its own list but no own level ("SubJudul 1", list "1.1.") took the heading's level and showed
' "a.", "b.". Assigning ListLevel.LinkedStyle then re-applied Heading N to every paragraph in that
' list level, so those paragraphs ended up IN Heading N. The guard below records these styles before
' linking and keeps what the user saw: a style without a number gets "no number" (numId 0), a style
' with its own list gets its old level back, a style that showed its heading's number keeps following
' the heading. Their own list templates are not edited.

Private Function HeadingNames(ByVal doc As Document) As String()
    Dim names(1 To 9) As String, k As Long
    For k = 1 To 9
        names(k) = doc.Styles(-1 - k).NameLocal
    Next k
    HeadingNames = names
End Function

' Heading level (1-9) the style is based on, directly or through other styles; 0 when none.
Private Function HeadingBaseLevel(ByVal doc As Document, ByVal st As Style, ByRef heads() As String) As Long
    Dim nm As String, n As Long, k As Long, cur As Style
    On Error GoTo Done
    Set cur = st
    For n = 1 To 12
        nm = ""
        nm = CStr(cur.BaseStyle)
        If Len(nm) = 0 Then Exit Function
        For k = 1 To 9
            If nm = heads(k) Then HeadingBaseLevel = k: Exit Function
        Next k
        Set cur = doc.Styles(nm)
    Next n
Done:
End Function

' Number formats of a list template, to tell one list from another.
Private Function ListSig(ByVal lt As ListTemplate) As String
    Dim i As Long, s As String
    On Error Resume Next
    For i = 1 To lt.ListLevels.Count
        s = s & lt.ListLevels(i).NumberFormat & "#" & lt.ListLevels(i).NumberStyle & "|"
    Next i
    ListSig = s
End Function

Private Function StyleNumSig(ByVal st As Style) As String
    Dim lt As ListTemplate
    On Error Resume Next
    Set lt = st.ListTemplate
    If lt Is Nothing Then Exit Function
    StyleNumSig = st.ListLevelNumber & "@" & ListSig(lt)
End Function

' Items: Array(styleName, kind, level, listTemplate, numberSignature); kind 0 = no number,
' 1 = its own list, 2 = the number of the heading it is based on.
Private Function HeadingDerivedStyles(ByVal doc As Document) As Collection
    Dim c As New Collection, st As Style, heads() As String, h As Long, nm As String
    Dim lt As ListTemplate, kind As Long, sig As String, tp As Long, lvl As Long
    heads = HeadingNames(doc)
    On Error Resume Next                ' (a failing test below must not run its If body: values first)
    For Each st In doc.Styles
        nm = "": tp = -1: h = 0
        nm = st.NameLocal
        tp = st.Type
        If tp = wdStyleTypeParagraph And Len(nm) > 0 Then
            If Left$(nm, 3) <> "SK " And Not IsInList(nm, heads) Then h = HeadingBaseLevel(doc, st, heads)
        End If
        If h > 0 Then
            Set lt = Nothing: lvl = 0
            Set lt = st.ListTemplate
            lvl = st.ListLevelNumber
            sig = StyleNumSig(st)
            If Len(sig) = 0 Then
                kind = 0
            ElseIf sig = StyleNumSig(doc.Styles(-1 - h)) Then
                kind = 2                    ' same list and level as its heading: inherited
            Else
                kind = 1
            End If
            c.Add Array(nm, kind, lvl, lt, sig)
        End If
        Err.Clear
    Next st
    Set HeadingDerivedStyles = c
End Function

Private Function IsInList(ByVal nm As String, ByRef heads() As String) As Boolean
    Dim k As Long
    For k = LBound(heads) To UBound(heads)
        If heads(k) = nm Then IsInList = True: Exit Function
    Next k
End Function

Private Sub KeepUserNumbering(ByVal doc As Document, ByVal snap As Collection)
    Dim it As Variant, st As Style
    On Error Resume Next
    For Each it In snap                         ' styles that had no number: none again
        If it(1) = 0 Then
            Set st = Nothing
            Set st = doc.Styles(CStr(it(0)))
            If Not st Is Nothing Then
                If Len(StyleNumSig(st)) > 0 Then st.LinkToListTemplate Nothing     ' writes numId 0
            End If
        End If
        If Err.Number <> 0 Then WriteLog "WARN KeepUserNumbering " & it(0) & " err=" & Err.Number
        Err.Clear
    Next it
    For Each it In snap                         ' styles with their own list: their own level again
        If it(1) = 1 Then
            Set st = Nothing
            Set st = doc.Styles(CStr(it(0)))
            If Not st Is Nothing Then
                If StyleNumSig(st) <> CStr(it(4)) Then st.LinkToListTemplate it(3), CLng(it(2))
            End If
        End If
        If Err.Number <> 0 Then WriteLog "WARN KeepUserNumbering " & it(0) & " err=" & Err.Number
        Err.Clear
    Next it
End Sub

' test hook: "name:kind:level|" of the styles based on a Heading style
Public Function SK_HeadingDerivedStyles() As String
    Dim it As Variant, s As String
    For Each it In HeadingDerivedStyles(ActiveDocument)
        s = s & it(0) & ":" & it(1) & ":" & it(2) & "|"
    Next it
    SK_HeadingDerivedStyles = s
End Function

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
    Dim v As Variant, k As String
    HeadingDefaultFormat p, preset, level, fmt, sty
    k = "headings." & level & "."                       ' "Samakan semua" choice of the user, if any
    v = ProfileGet(p, k & "numberFormat")
    If Not (IsEmpty(v) Or IsNull(v)) Then fmt = CStr(v)
    v = ProfileGet(p, k & "numberStyle")
    If Not (IsEmpty(v) Or IsNull(v)) Then sty = CLng(v)
End Sub

Public Sub HeadingDefaultFormat(ByVal p As Object, ByVal preset As String, ByVal level As Long, _
                                ByRef fmt As String, ByRef sty As Long)
    Dim label As String
    If preset = "tanpa-nomor" Then fmt = "": sty = 255: Exit Sub
    If level = 1 Then
        label = PStr(p, "numbering.chapterLabel", "BAB")
        If Len(label) > 0 Then fmt = label & " %1" Else fmt = "%1"
        fmt = fmt & PStr(p, "numbering.chapterSuffix", "")      ' "I." (proposal kegiatan), "BAB 1." (PKM)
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
    ElseIf preset = "angka" Then                                ' Mode Tugas: BAB I / 1. / a. / 1) / a) (backlog B1)
        Select Case level
            Case 2: fmt = "%2.": sty = 0
            Case 3: fmt = "%3.": sty = 4
            Case 4: fmt = "%4)": sty = 0
            Case 5: fmt = "%5)": sty = 4
            Case 6: fmt = "(%6)": sty = 0
            Case 7: fmt = "(%7)": sty = 4
            Case Else: fmt = "%" & level & ".": sty = 2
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

' No list level has a tab stop of its own (TabPosition undefined, as in Word's own heading lists):
' the tab after the number goes to the hanging indent anyway. A tab stop at the text position lies
' on the ruler's hanging-indent marker and catches the mouse, so dragging the hanging indent or the
' left-indent box of a numbered title or point moved a tab instead and changed nothing (task 8d).
Private Sub ApplyHeadingList(ByVal doc As Document, ByVal p As Object)
    Dim lt As ListTemplate, i As Long, preset As String, fmt As String, sty As Long, k As String
    Dim snap As Collection
    Set snap = HeadingDerivedStyles(doc)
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
            .TrailingCharacter = HeadTrailing(p, preset, i)
            .NumberPosition = CmToPt(HeadNumPos(p, preset, i))
            .TextPosition = CmToPt(HeadTextPos(p, preset, i))
            .TabPosition = wdUndefined
            .Font.Name = PStr(p, "body.font", "Times New Roman")
            .Font.Size = PNum(p, k & "size", 12)
            .Font.Bold = PBool(p, k & "bold", True)
            .Font.Italic = PBool(p, k & "italic", False)
            ' .LinkedStyle only after KeepUserNumbering (below): assigning it moves every paragraph of
            ' that list level, also those of a style that inherits the level, into Heading i
        End With
    Next i
    For i = 1 To 9
        With doc.Styles(-1 - i).ParagraphFormat   ' linking adds the style's current indents to the level
            .LeftIndent = 0
            .FirstLineIndent = 0
        End With
        doc.Styles(-1 - i).LinkToListTemplate lt, i
    Next i
    KeepUserNumbering doc, snap             ' before .LinkedStyle (task 8a)
    ' Linking a style makes Word shift the level positions; set them again afterwards. A second
    ' LinkToListTemplate (restyling a styled document) drops the number of Heading paragraphs until
    ' the level's LinkedStyle is assigned again.
    For i = 1 To 9
        With lt.ListLevels(i)
            .LinkedStyle = doc.Styles(-1 - i).NameLocal
            .NumberPosition = CmToPt(HeadNumPos(p, preset, i))
            .TextPosition = CmToPt(HeadTextPos(p, preset, i))
            .TabPosition = wdUndefined
        End With
    Next i
End Sub

' ---------- page setup ----------

' Portrait width and height in cm of a paper name of the profiles. ISO B5 differs from Word's JIS B5.
Public Sub PaperCm(ByVal paper As String, ByRef w As Double, ByRef h As Double)
    Select Case UCase$(paper)
        Case "LETTER": w = 21.59: h = 27.94
        Case "LEGAL": w = 21.59: h = 35.56
        Case "A5": w = 14.8: h = 21
        Case "B5": w = 17.6: h = 25
        Case "KUARTO": w = 21.5: h = 28
        Case "F4": w = 21.5: h = 33
        Case Else: w = 21: h = 29.7
    End Select
End Sub

Public Sub ApplyPageSetup(ByVal doc As Document, ByVal p As Object)
    Dim sec As Section, paper As String, landscapes As Collection, w As Double, h As Double
    paper = UCase$(PStr(p, "page.paper", "A4"))
    Set landscapes = LandscapeSuspend(doc)      ' landscape pages: portrait now, rotated again below
    For Each sec In doc.Sections
        With sec.PageSetup
            Select Case paper                   ' custom sizes: width/height in portrait; Orientation below swaps them
                Case "LETTER": .PaperSize = wdPaperLetter
                Case "LEGAL": .PaperSize = wdPaperLegal
                Case "A5", "B5", "KUARTO", "F4"
                    PaperCm paper, w, h
                    SetCustomPaper sec.PageSetup, w, h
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

' Paper sizes Word has no PaperSize constant for (ISO B5 differs from Word's JIS B5): set the portrait
' size directly; when the section is landscape the long side stays the width.
Private Sub SetCustomPaper(ByVal ps As PageSetup, ByVal wCm As Double, ByVal hCm As Double)
    If ps.Orientation = wdOrientLandscape Then
        ps.PageWidth = CmToPt(hCm)
        ps.PageHeight = CmToPt(wCm)
    Else
        ps.PageWidth = CmToPt(wCm)
        ps.PageHeight = CmToPt(hCm)
    End If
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
            .TabPosition = wdUndefined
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
            .TabPosition = wdUndefined
        End With
    Next i
End Sub
