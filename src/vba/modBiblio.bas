Attribute VB_Name = "modBiblio"
Option Explicit

' "Rapikan Daftar Pustaka" (action biblio.format): the entries under every bibliography heading get the
' indent, spacing and line spacing of the document's profile (bibliography.hanging / spaceAfter /
' lineSpacing, the values of the style SK Daftar Pustaka).
' Safety contract: ONLY paragraph format is written. Text, order, fields (Zotero, Mendeley, EndNote,
' Word's own bibliography) and content controls are never edited, updated, locked or unlocked; the
' style of an entry is never replaced, so a reference manager still finds its own list.

Private Const TITLE_MAX As Long = 60        ' a typed title is not longer than this
Private Const WD_STYLE_BIBLIOGRAPHY As Long = -266
Private Const WD_FIELD_BIBLIOGRAPHY As Long = 97
Public Const NUM_NONE As Long = 0
Private Const NUM_TAB As Long = 1           ' a number, then a tab: a hanging indent can align it
Private Const NUM_OTHER As Long = 2         ' a number the profile's indent could put out of line

Private Type TidyResult
    done As Long            ' entries that now follow the profile
    kept As Long            ' ... of these, numbered ones whose own indent was left alone
    refused As Long         ' entries in a locked content control: left as they are
    managed As Boolean      ' made by a reference manager or by Word's own bibliography
    noGap As Boolean        ' the style of the entries hides the space between them
End Type

Public Sub DoTidyBiblio()
    Dim doc As Document, p As Object, zones As Collection, z As Variant, entries As Collection, res As TidyResult
    Dim hang As Double, gap As Double, lines As Double, msg As String
    Set doc = ActiveDocument
    Set p = GetDocProfile(doc)
    hang = PNum(p, "bibliography.hanging", 1.27)
    gap = PNum(p, "bibliography.spaceAfter", 12)
    lines = PNum(p, "bibliography.lineSpacing", 1)
    gStep = "biblio.find"
    Set zones = BiblioZones(doc)
    If zones.Count = 0 Then
        Notify T("msg.biblio.none")
        Exit Sub
    End If
    gStep = "biblio.format"
    For Each z In zones
        Set entries = z(3)
        If entries.Count > 0 Then TidyZone doc, entries, CmToPt(hang), gap, lines, res
    Next z
    If res.done + res.refused = 0 Then
        Notify T("msg.biblio.empty")
        Exit Sub
    End If
    msg = T("msg.biblio.done", res.done)
    If res.done > res.kept Then
        msg = msg & vbCr & T("msg.biblio.values", ShownName(p, "Umum"), NumText(hang), NumText(lines), NumText(gap))
    ElseIf res.done > 0 Then
        msg = msg & vbCr & T("msg.biblio.valuesNoIndent", ShownName(p, "Umum"), NumText(lines), NumText(gap))
    End If
    If res.kept > 0 Then msg = msg & vbCr & T("msg.biblio.numbered", res.kept)
    If res.refused > 0 Then msg = msg & vbCr & T("msg.biblio.locked", res.refused)
    If res.noGap And gap > 0 Then msg = msg & vbCr & T("msg.biblio.noGap")
    If res.managed Then msg = msg & vbCr & T("msg.biblio.managed")
    Notify msg
End Sub

Public Function NumText(ByVal v As Double) As String
    NumText = Trim$(Str$(v))                                     ' "." on any locale
    If Left$(NumText, 1) = "." Then NumText = "0" & NumText
    If SK_UiLanguage() <> "en" Then NumText = Replace(NumText, ".", ",")
End Function

' Every bibliography of the main text in document order: Array(heading start, heading end, level, entries as
' a Collection of Paragraph). Only reads the document (Cek Format uses it too).
Public Function BiblioZones(ByVal doc As Document) As Collection
    Dim out As New Collection, heads As Collection, h As Variant, openers As Object, seen As Object
    Dim names As Object, tocs As Collection
    Set BiblioZones = out
    Set names = SkippedStyles(doc)
    Set tocs = ListRanges(doc)
    Set heads = FindHeads(doc, names, tocs)
    Set openers = CreateObject("Scripting.Dictionary")
    For Each h In heads
        openers(h(0)) = h(2)
    Next h
    Set seen = CreateObject("Scripting.Dictionary")
    For Each h In heads
        out.Add Array(h(0), h(1), h(2), ZoneEntries(doc, h(1), h(2), openers, seen, names, tocs))
    Next h
End Function

' ---------- the headings ----------

' Style names that are never an entry: "toc" = a line of a table of contents or list, "other" = a caption,
' a picture, a source line, a subtitle, a cover line.
Private Function SkippedStyles(ByVal doc As Document) As Object
    Dim d As Object, i As Long
    Set d = CreateObject("Scripting.Dictionary")
    For i = 1 To 9
        d(doc.Styles(-19 - i).NameLocal) = "toc"
    Next i
    d(doc.Styles(wdStyleTableOfFigures).NameLocal) = "toc"
    d(doc.Styles(wdStyleCaption).NameLocal) = "other"
    d(ST_PICTURE) = "other"
    d(ST_SOURCE) = "other"
    d(ST_SUBTITLE) = "other"
    d(ST_COVER) = "other"
    Set SkippedStyles = d
End Function

' Start and end of every table of contents and list of figures / tables.
Public Function ListRanges(ByVal doc As Document) As Collection
    Dim c As New Collection, t As TableOfContents, f As TableOfFigures
    For Each t In doc.TablesOfContents
        c.Add Array(t.Range.Start, t.Range.End)
    Next t
    For Each f In doc.TablesOfFigures
        c.Add Array(f.Range.Start, f.Range.End)
    Next f
    Set ListRanges = c
End Function

' True when pos lies in one of the ranges Array(start, end).
Private Function InRanges(ByVal pos As Long, ByVal ranges As Collection) As Boolean
    Dim a As Variant
    For Each a In ranges
        If pos >= a(0) And pos < a(1) Then InRanges = True: Exit Function
    Next a
End Function

' The words to search for: the longest word of every variant in pustaka-judul ("daftar pustaka" ->
' "pustaka"), without those that hold another one ("kepustakaan" is found by "pustaka").
Private Function SearchWords() As Collection
    Dim c As New Collection, d As Object, k As Variant, w As Variant, best As String, o As Variant, inner As Boolean
    Set d = CreateObject("Scripting.Dictionary")
    For Each k In EydList("@pustaka-judul").Keys
        best = ""
        For Each w In Split(CStr(k), " ")
            If Len(w) > Len(best) Then best = w
        Next w
        d(best) = True
    Next k
    For Each k In d.Keys
        inner = False
        For Each o In d.Keys
            If o <> k And InStr(k, o) > 0 Then inner = True: Exit For
        Next o
        If Not inner Then c.Add CStr(k)
    Next k
    Set SearchWords = c
End Function

' Every bibliography heading of the main text in document order: Array(start, end, level). The words are looked
' for in the text: a Find that ends without a hit reads the rest of the document, 0.7 s per word in a visible
' Word on 390 pages.
Private Function FindHeads(ByVal doc As Document, ByVal names As Object, ByVal tocs As Collection) As Collection
    Dim out As New Collection
    ScanHeads doc, NewReader(doc.Content), doc.Content.Start, doc.Content.End, SearchWords(), names, tocs, out
    Set FindHeads = out
End Function

' The headings in [a, b). Where the text is as long as its positions (no field, table or hidden text) a hit
' gives its paragraph; else the part with a short line to look at is halved at a paragraph end.
Private Sub ScanHeads(ByVal doc As Document, ByVal reader As Range, ByVal a As Long, ByVal b As Long, ByVal words As Collection, _
                      ByVal names As Object, ByVal tocs As Collection, ByVal out As Collection)
    Dim t As String, at As Long, m As Long, mid As Paragraph
    BusyBreathe 100
    reader.SetRange a, b
    t = LCase$(reader.Text)
    at = ShortHit(t, 1, words)
    If at = 0 Then Exit Sub
    If Len(t) = b - a And InStr(t, Chr$(7)) = 0 Then
        Do While at > 0
            AddHead doc.Range(a + at - 1, a + at - 1).Paragraphs(1), names, tocs, out
            at = ShortHit(t, LineEnd(t, at) + 1, words)
        Loop
        Exit Sub
    End If
    m = (a + b) \ 2
    Set mid = doc.Range(m, m).Paragraphs(1)
    m = mid.Range.End
    If m >= b Then m = mid.Range.Start
    If m <= a Or m >= b Then
        AddHead mid, names, tocs, out                            ' one paragraph is left
    Else
        ScanHeads doc, reader, a, m, words, names, tocs, out
        ScanHeads doc, reader, m, b, words, names, tocs, out
    End If
End Sub

Private Sub AddHead(ByVal para As Paragraph, ByVal names As Object, ByVal tocs As Collection, ByVal out As Collection)
    Dim lvl As Long
    lvl = HeadLevel(para, names, tocs)
    If lvl > 0 Then out.Add Array(para.Range.Start, para.Range.End, lvl)
End Sub

' Position in t, from start on, of the first search word in a line short enough for a heading; 0 = none.
Private Function ShortHit(ByRef t As String, ByVal start As Long, ByVal words As Collection) As Long
    Dim w As Variant, p As Long, e As Long
    For Each w In words
        p = InStr(start, t, w)
        Do While p > 0
            If ShortHit > 0 And p >= ShortHit Then Exit Do
            e = LineEnd(t, p)
            If e - LineStart(t, p) <= 4 * TITLE_MAX Then ShortHit = p: Exit Do
            p = InStr(e, t, w)
        Loop
    Next w
End Function

' The line of t around p: between two paragraph marks or breaks (a section break ends a paragraph too).
Private Function LineEnd(ByRef t As String, ByVal p As Long) As Long
    Dim q As Long
    LineEnd = InStr(p, t, vbCr)
    If LineEnd = 0 Then LineEnd = Len(t)
    q = InStr(p, t, Chr$(12))
    If q > 0 And q < LineEnd Then LineEnd = q
End Function

Private Function LineStart(ByRef t As String, ByVal p As Long) As Long
    LineStart = InStrRev(t, vbCr, p)
    If InStrRev(t, Chr$(12), p) > LineStart Then LineStart = InStrRev(t, Chr$(12), p)
End Function

' The outline level when para is a bibliography heading, else 0: a heading style, SK Judul Non-Bab or a
' direct outline level; or a title typed by hand (then level 1).
Private Function HeadLevel(ByVal para As Paragraph, ByVal names As Object, ByVal tocs As Collection) As Long
    Dim t As String, sn As String, lvl As Long
    t = para.Range.Text
    If Len(t) > 4 * TITLE_MAX Then Exit Function                 ' running text: no more reads
    t = HeadingText(para.Range)
    If Len(t) > TITLE_MAX + 1 Then Exit Function
    If Not IsBiblioHeading(t) Then Exit Function
    sn = ParaStyleName(para)
    If names.Exists(sn) Then
        If names(sn) = "toc" Then Exit Function
    End If
    If InRanges(para.Range.Start, tocs) Then Exit Function
    If para.Range.Tables.Count > 0 Then Exit Function
    lvl = LevelOf(para, sn)
    If lvl > 0 Then
        HeadLevel = lvl
    ElseIf TypedTitle(para, CleanText(t)) Then
        If Not TocLine(NearText(para, False)) And Not TocLine(NearText(para, True)) Then HeadLevel = 1
    End If
End Function

' 1-9 for a heading, 0 for body text. Paragraph.Format: the Paragraph's own OutlineLevel is slow per call
' in a visible Word on a long document.
Private Function LevelOf(ByVal para As Paragraph, ByVal sn As String) As Long
    LevelOf = para.Format.OutlineLevel
    If LevelOf < 1 Or LevelOf > 9 Then LevelOf = 0
    If sn = ST_NONCHAPTER Then LevelOf = 1
End Function

Public Function CleanText(ByVal t As String) As String
    Dim c As Variant
    For Each c In Array(13, 7, 12, 1, 5)
        t = Replace(t, ChrW$(c), "")
    Next c
    For Each c In Array(11, 160)
        t = Replace(t, ChrW$(c), " ")
    Next c
    CleanText = Trim$(t)
    If CleanText = "/" Then CleanText = ""                       ' a picture alone in its paragraph
End Function

' A short centred or bold line without a leader, a tab or a year: a title typed by hand, not an entry.
Private Function TypedTitle(ByVal para As Paragraph, ByVal t As String) As Boolean
    Dim r As Range
    If Len(t) = 0 Or Len(t) > TITLE_MAX Then Exit Function
    If InStr(t, vbTab) > 0 Or InStr(t, "..") > 0 Then Exit Function
    If t Like "*[12][0-9][0-9][0-9]*" Then Exit Function
    If para.Format.Alignment = wdAlignParagraphCenter Then TypedTitle = True: Exit Function
    Set r = para.Range
    r.MoveEnd wdCharacter, -1                                    ' the paragraph mark is often not bold
    TypedTitle = (r.Font.Bold = True)
End Function

' The text of the nearest paragraph with text before or after para.
Private Function NearText(ByVal para As Paragraph, ByVal after As Boolean) As String
    Dim q As Paragraph, k As Long
    Set q = para
    For k = 1 To 10
        If after Then Set q = q.Next Else Set q = q.Previous
        If q Is Nothing Then Exit Function
        NearText = CleanText(q.Range.Text)
        If Len(NearText) > 0 Then Exit Function
    Next k
End Function

' A line of a table of contents typed by hand: a tab or a dot leader, then a page number at the end.
Public Function TocLine(ByVal t As String) As Boolean
    Dim i As Long
    i = Len(t)
    Do While i > 0
        If Not LCase$(Mid$(t, i, 1)) Like "[0-9ivxlc ]" Then Exit Do
        i = i - 1
    Loop
    If i = 0 Or i = Len(t) Then Exit Function
    TocLine = (Mid$(t, i, 1) = vbTab Or Right$(Left$(t, i), 2) = ".." Or AscW(Mid$(t, i, 1)) = 8230)
End Function

' ---------- the entries ----------

' The entries of the zone that starts at pos (the end of its heading): up to the next heading of the same
' or a higher level, a title typed by hand that surely starts something else, or the end of the document.
' Left out: empty paragraphs, tables, lines of a table of contents, captions, sub-headings.
Private Function ZoneEntries(ByVal doc As Document, ByVal pos As Long, ByVal level As Long, ByVal openers As Object, _
                             ByVal seen As Object, ByVal names As Object, ByVal tocs As Collection) As Collection
    Dim c As New Collection, para As Paragraph, r As Range, q As Range, raw As String, t As String, sn As String
    Dim lvl As Long, newPage As Boolean, kind As String, i As Long, st As Long
    Set ZoneEntries = c
    If pos >= doc.Content.End Then Exit Function
    Set r = doc.Range(pos, doc.Content.End)
    For Each para In r.Paragraphs
        i = i + 1
        BusyBreathe i
        Set q = para.Range
        st = q.Start
        If st < pos Then GoTo NextPara                           ' the zone starts inside a field: Word widened r
        q.TextRetrievalMode.IncludeFieldCodes = False
        q.TextRetrievalMode.IncludeHiddenText = False
        raw = q.Text
        t = CleanText(raw)
        If Left$(raw, 1) = Chr$(12) Then newPage = True
        If Len(t) = 0 Then
            If InStr(raw, Chr$(12)) > 0 Then newPage = True
            GoTo NextPara
        End If
        If openers.Exists(st) Then
            If openers(st) <= level Then Exit For
            GoTo Counted                                         ' a sub-heading that is itself an opener
        End If
        sn = ParaStyleName(para)
        kind = ""
        If names.Exists(sn) Then kind = names(sn)
        If kind = "toc" Then GoTo Counted
        If InRanges(st, tocs) Then GoTo Counted
        If para.Range.Tables.Count > 0 Then GoTo Counted
        lvl = LevelOf(para, sn)
        If lvl > 0 Then
            If lvl <= level Then Exit For
            GoTo Counted
        End If
        If IsBiblioHeading(t) Then GoTo Counted
        If KnownTitle(t) Then Exit For
        If kind = "other" Then GoTo Counted
        If TypedTitle(para, t) Then
            If newPage Or para.Format.PageBreakBefore <> 0 Then Exit For
            GoTo Counted
        End If
        If Not seen.Exists(st) Then
            seen(st) = True
            c.Add para
        End If
Counted:
        newPage = (Len(raw) > 1 And Right$(raw, 1) = Chr$(12))   ' a section break ends the paragraph
NextPara:
    Next para
End Function

' A title that ends the bibliography even when it has no format at all: LAMPIRAN (1, A, II...), BAB II,
' RIWAYAT HIDUP and the other non-chapter titles.
Public Function KnownTitle(ByVal t As String) As Boolean
    Dim w() As String, k As String
    If Len(t) <= TITLE_MAX Then
        If IsNonChapterTitle(t) Then KnownTitle = True: Exit Function
        If Split(ParseManualNumber(t), "|")(0) = "BAB" Then KnownTitle = True: Exit Function
    End If
    w = Split(UCase$(t) & " ", " ")
    Select Case Replace(Replace(w(0), ":", ""), ".", "")
        Case "LAMPIRAN", "LAMPIRAN-LAMPIRAN", "APPENDIX", "APPENDICES"
            k = Replace(Replace(Replace(w(1), ".", ""), ":", ""), ")", "")
            KnownTitle = (Len(k) <= 1 Or IsNumeric(k) Or Not (k Like "*[!IVXLC]*"))
        Case "CURRICULUM"
            KnownTitle = (Len(t) <= TITLE_MAX)
    End Select
End Function

' ---------- the format ----------

Private Sub TidyZone(ByVal doc As Document, ByVal entries As Collection, ByVal hang As Double, ByVal gap As Double, _
                     ByVal lines As Double, ByRef res As TidyResult)
    Dim it As Variant, para As Paragraph, st As Style, kind() As Long, i As Long, indentOk As Boolean
    Dim gaps As Object, bibStyle As String, numbered As Long, zone As Range, locks As Collection, autos As Boolean
    ReDim kind(1 To entries.Count)
    indentOk = True
    For Each it In entries
        i = i + 1
        Set para = it
        kind(i) = NumberKind(para, hang)
        If kind(i) <> NUM_NONE Then numbered = numbered + 1
        If kind(i) = NUM_OTHER Then indentOk = False             ' one layout for the whole list
    Next it
    Set zone = doc.Range(entries(1).Range.Start, entries(entries.Count).Range.End)
    If IsManaged(zone) Then res.managed = True
    Set locks = LockedRanges(zone)

    ' Zotero and Word's own bibliography use Word's built-in style Bibliography: the format goes into
    ' the style too, so new entries follow it (assumption: a refresh keeps the style's format)
    Set gaps = CreateObject("Scripting.Dictionary")
    bibStyle = doc.Styles(WD_STYLE_BIBLIOGRAPHY).NameLocal
    For Each it In entries
        Set para = it
        If InRanges(para.Range.Start, locks) Then GoTo NextStyle
        Set st = para.Style
        If Not gaps.Exists(st.NameLocal) Then
            gaps(st.NameLocal) = 0
            If st.NameLocal = bibStyle Then SetFormat st.ParagraphFormat, indentOk Or numbered = 0, True, hang, gap, lines
            If st.NoSpaceBetweenParagraphsOfSameStyle Then gaps(st.NameLocal) = 1
        End If
        If gaps(st.NameLocal) > 0 Then
            gaps(st.NameLocal) = gaps(st.NameLocal) + 1
            If gaps(st.NameLocal) > 2 Then res.noGap = True      ' two entries of that style
        End If
NextStyle:
    Next it

    ' "automatic" spacing (text pasted from a web page) is asked of the whole list: 12 ms per read in a visible Word
    autos = (zone.ParagraphFormat.SpaceBeforeAuto <> 0 Or zone.ParagraphFormat.SpaceAfterAuto <> 0)
    i = 0
    For Each it In entries
        i = i + 1
        BusyBreathe i
        Set para = it
        If InRanges(para.Range.Start, locks) Then
            res.refused = res.refused + 1
        Else
            SetFormat para.Format, indentOk Or kind(i) = NUM_NONE, autos, hang, gap, lines
            res.done = res.done + 1
            If kind(i) <> NUM_NONE And Not indentOk Then res.kept = res.kept + 1
        End If
    Next it
End Sub

' Writes only what differs: an entry that already follows its style gets no direct format.
' autos: some of the list may have automatic spacing.
Private Sub SetFormat(ByVal pf As ParagraphFormat, ByVal indents As Boolean, ByVal autos As Boolean, ByVal hang As Double, _
                      ByVal gap As Double, ByVal lines As Double)
    If indents Then
        If Abs(pf.LeftIndent - hang) > 0.06 Then pf.LeftIndent = hang
        If Abs(pf.FirstLineIndent + hang) > 0.06 Then pf.FirstLineIndent = -hang
    End If
    If autos Then
        If pf.SpaceBeforeAuto <> 0 Then pf.SpaceBeforeAuto = False
        If pf.SpaceAfterAuto <> 0 Then pf.SpaceAfterAuto = False
    End If
    If Abs(pf.SpaceBefore) > 0.01 Then pf.SpaceBefore = 0
    If Abs(pf.SpaceAfter - gap) > 0.01 Then pf.SpaceAfter = gap
    If Not HasLines(pf, lines) Then SetLineSpacing pf, lines
    If pf.Alignment <> wdAlignParagraphLeft Then pf.Alignment = wdAlignParagraphLeft
End Sub

Private Function HasLines(ByVal pf As ParagraphFormat, ByVal lines As Double) As Boolean
    Select Case pf.LineSpacingRule
        Case wdLineSpaceSingle, wdLineSpace1pt5, wdLineSpaceDouble, wdLineSpaceMultiple
            HasLines = (Abs(pf.LineSpacing - LinesToPoints(lines)) < 0.06)
    End Select
End Function

' How an entry is numbered. NUM_TAB: the number and its tab fit in the profile's hanging indent, so the
' text of every line starts there. NUM_OTHER: no tab, a tab stop before the indent, a number too wide.
Public Function NumberKind(ByVal para As Paragraph, ByVal hang As Double) As Long
    Dim t As String, num As String, i As Long, tb As TabStop, lf As ListFormat, lv As ListLevel, size As Single
    NumberKind = NUM_NONE
    Set lf = para.Range.ListFormat
    If lf.ListType <> wdListNoNumbering And lf.ListType <> wdListListNumOnly Then
        NumberKind = NUM_OTHER
        num = lf.ListString
        If lf.ListTemplate Is Nothing Then Exit Function
        Set lv = lf.ListTemplate.ListLevels(lf.ListLevelNumber)
        If lv.TrailingCharacter <> wdTrailingTab Or lv.Alignment <> wdListLevelAlignLeft Then Exit Function
        If lv.TabPosition <> wdUndefined And lv.TabPosition > 0 And lv.TabPosition < hang - 0.5 Then Exit Function
    Else
        t = para.Range.Text
        i = TypedNumberLen(t)
        If i = 0 Then Exit Function
        NumberKind = NUM_OTHER
        If Mid$(t, i + 1, 1) <> vbTab Or Mid$(t, i + 2, 1) = vbTab Then Exit Function
        num = Left$(t, i)
    End If
    For Each tb In para.Format.TabStops                          ' the Paragraph's own is slow in a visible Word
        If tb.CustomTab And tb.Position < hang - 0.5 Then Exit Function
    Next tb
    size = para.Range.Characters(1).Font.Size
    If size > 200 Then size = 12                                 ' wdUndefined
    If TextWidth(num, size) + 3 <= hang Then NumberKind = NUM_TAB
End Function

' Length of a typed entry number at the start of t: [1], (1), 1. or 1) with at most three digits; else 0.
Private Function TypedNumberLen(ByVal t As String) As Long
    Dim i As Long, d As Long, op As String, cl As String
    op = Left$(t, 1)
    i = 1
    If op = "[" Or op = "(" Then i = 2 Else op = ""
    Do While Mid$(t, i, 1) Like "#"
        i = i + 1
        d = d + 1
    Loop
    If d < 1 Or d > 3 Then Exit Function
    cl = Mid$(t, i, 1)
    Select Case op
        Case "[": If cl <> "]" Then Exit Function
        Case "(": If cl <> ")" Then Exit Function
        Case Else
            If cl <> "." And cl <> ")" Then Exit Function
            If Mid$(t, i + 1, 1) <> " " And Mid$(t, i + 1, 1) <> vbTab Then Exit Function
    End Select
    TypedNumberLen = i
End Function

' Width of a short text (an entry number, a label) in points, rounded up (Times New Roman: a digit is half
' the font size).
Public Function TextWidth(ByVal s As String, ByVal size As Single) As Double
    Dim i As Long
    For i = 1 To Len(s)
        If Mid$(s, i, 1) Like "[[().,: ]" Or Mid$(s, i, 1) = "]" Then TextWidth = TextWidth + 0.35 * size Else TextWidth = TextWidth + 0.57 * size
    Next i
End Function

' A list made by Zotero, Mendeley, EndNote or Word's own bibliography. Only reads. (Assumption: Mendeley
' Cite names itself in the tag of the content control that holds its list.)
Private Function IsManaged(ByVal zone As Range) As Boolean
    Dim f As Field, code As String, cc As ContentControl
    For Each f In zone.Fields
        If f.Type = WD_FIELD_BIBLIOGRAPHY Then IsManaged = True: Exit Function
        If f.Type <> wdFieldHyperlink Then
            code = UCase$(f.Code.Text)
            If InStr(code, "ZOTERO_BIBL") > 0 Or InStr(code, "CSL_BIBLIOGRAPHY") > 0 Or _
               InStr(code, "EN.REFLIST") > 0 Then IsManaged = True: Exit Function
        End If
    Next f
    Set cc = zone.Paragraphs(1).Range.ParentContentControl
    If Not cc Is Nothing Then
        If InStr(1, cc.Tag, "MENDELEY", vbTextCompare) > 0 Then IsManaged = True: Exit Function
    End If
    For Each cc In zone.ContentControls
        If InStr(1, cc.Tag, "MENDELEY", vbTextCompare) > 0 Then IsManaged = True: Exit Function
    Next cc
End Function

' Start and end of every content control locked for editing that holds entries. Word refuses to format
' their paragraphs except the last one, so trying each entry would leave the list half tidied: all of
' them are left alone.
Private Function LockedRanges(ByVal zone As Range) As Collection
    Dim c As New Collection, cc As ContentControl
    For Each cc In zone.ContentControls
        If cc.LockContents Then c.Add Array(cc.Range.Paragraphs(1).Range.Start, cc.Range.End)
    Next cc
    Set cc = zone.Paragraphs(1).Range.ParentContentControl       ' a control that starts above the entries
    Do While Not cc Is Nothing
        If cc.LockContents Then c.Add Array(cc.Range.Start, cc.Range.End)
        Set cc = cc.ParentContentControl
    Loop
    Set LockedRanges = c
End Function
