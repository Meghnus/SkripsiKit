Attribute VB_Name = "modCekBaca"
Option Explicit

' Cek Format, part 1: reads the document once and says what each paragraph is (modCekFormat compares, modCekHasil
' keeps and shows the result). Only reads: no Section.Headers / Footers (modCekSeksi), no Range.Information.
'
' Speed: in a visible Word on a long document every call into Word costs about 0.3 ms (a Paragraph's own
' properties 45 ms), so calls are saved, not text: a stretch whose text is as long as its positions is read in
' one call and cut into paragraphs here (ReadSpan); neighbouring long paragraphs are asked for their format
' together, and only a mixed answer is asked again for each half (ReadParaFormat, ReadFonts); a short line gets
' its format read only when it can be a title, a caption or a list item.

Public Const CEK_UNDEF As Long = 9999999         ' Word's answer for a mixed value
Public Const CEK_BODY_MIN As Long = 80           ' characters: a shorter one may be a label, a formula, a list line
Private Const TITLE_LEN As Long = 200
Private Const WALK_LEN As Long = 3000            ' a stretch this short that holds fields is read per paragraph
Private Const SNIP_LEN As Long = 40

Public Type CekPara
    s As Long               ' start and end in the main text
    e As Long
    t As String             ' the text as shown
    c As String             ' ... in one line, without marks (CleanText)
    cut As Long             ' number of the stretch between tables and lists it lies in
    pic As Boolean
    blank As Boolean
    skip As Boolean         ' formula, frame or deleted text
    isList As Boolean
    sn As String            ' style name
    lvl As Long             ' outline level, 0 = body text
    al As Long
    li As Single
    ri As Single
    fi As Single
    rule As Long
    ls As Single
    fn As String            ' "" = more than one font
    fz As Single            ' the font values are CEK_UNDEF when mixed
    b As Long
    it As Long
    head As Long            ' title level found for it, 0 = no title
    typed As Boolean        ' ... whose number is typed by hand
    ev As Boolean           ' ... a chapter with a number (automatic, typed, or "BAB I" on the line above)
    pure As Boolean         ' ... "BAB I" alone, the title is in the next paragraph
    non As Boolean          ' a title that is no chapter (KATA PENGANTAR, DAFTAR PUSTAKA, LAMPIRAN)
    zone As String          ' "F" front matter, "B" chapters, "X" after them, "E" bibliography entries
    cap As String           ' caption: "table" or "figure"
End Type

Public Type CekSec
    s As Long
    e As Long
    land As Boolean
    first As Boolean        ' different first page
    w As Single
    h As Single
    m(1 To 4) As Single     ' top, bottom, left, right; the gutter is added to its side
    pos(1 To 3) As String   ' where the page number is on its default, first and even pages ("none", "?" = unsure)
    fmt As String           ' number style
    noteRule As String      ' footnote numbers: continuous, eachSect or eachPage, and where they start
    noteStart As Long
End Type

Public gPara() As CekPara, gParaN As Long
Public gSec() As CekSec, gSecN As Long
Public gMirrored As Boolean, gOddEven As Boolean ' options of the whole document
Public gCekProfile As Object
Public gChapters As Collection                   ' gPara() index of every chapter
Public gBiblio As Collection                     ' BiblioZones
Public gFirstChapter As Long                     ' positions, -1 = none
Public gBack As Long                             ' the first title after the last chapter
Public gAppendix As Long

Private mRead As Range                           ' the reader: shown text only, moved with SetRange
Private tS() As Long, tE() As Long, nT As Long   ' tables of the main text
Private mSecEnd As Object                        ' where a section break ends a paragraph
Private mLists As Object                         ' start of every list paragraph
Private mHasPic As Boolean
Private mCaption As String                       ' name of the built-in caption style
Private mLabels As Object                        ' caption label -> table / figure
Private mCalls As Long

Public Sub CekRead(ByVal doc As Document)
    Dim i As Long, j As Long
    Set mRead = NewReader(doc.Content)
    mCaption = doc.Styles(wdStyleCaption).NameLocal
    mHasPic = (doc.InlineShapes.Count > 0)
    ReadLabels
    ReadSections doc
    Set mSecEnd = CreateObject("Scripting.Dictionary")
    For i = 1 To gSecN
        mSecEnd(gSec(i).e) = True
    Next i
    CekStage "text"
    ReadText doc
    MarkSkipped doc
    CekStage "biblio"
    Set gBiblio = BiblioZones(doc)
    CekStage "format"
    i = 1
    Do While i <= gParaN
        j = i
        If Len(gPara(i).c) >= CEK_BODY_MIN Then
            Do While j < gParaN
                If Len(gPara(j + 1).c) < CEK_BODY_MIN Or gPara(j + 1).cut <> gPara(i).cut Then Exit Do
                j = j + 1
            Loop
            ReadParaFormat i, j
            ReadFonts i, j
        ElseIf Not gPara(i).blank Then
            ReadShort i
        End If
        i = j + 1
    Loop
    CekStage "zones"
    FindTitles
    SetZones
    FindCaptions
End Sub

' The text of the whole document is not kept after the check.
Public Sub CekForget()
    Erase gPara
    gParaN = 0
    Set mRead = Nothing
    Set gBiblio = Nothing
    Set mLists = Nothing
End Sub

' ---------- text ----------

' The paragraphs outside tables and automatic lists.
Private Sub ReadText(ByVal doc As Document)
    Dim lp As Paragraph, tb As Table, k As Long, pos As Long, a As Variant, cuts As Collection, i As Long, last As Long
    nT = 0
    ReDim tS(1 To doc.Tables.Count + 1)
    ReDim tE(1 To UBound(tS))
    Set cuts = ListRanges(doc)
    For Each tb In doc.Tables
        nT = nT + 1
        BusyBreathe nT
        tS(nT) = tb.Range.Start
        tE(nT) = tb.Range.End
    Next tb
    Set mLists = CreateObject("Scripting.Dictionary")
    For Each lp In doc.ListParagraphs
        k = k + 1
        BusyBreathe k
        mLists(lp.Range.Start) = True
    Next lp
    gParaN = 0
    ReDim gPara(1 To 1024)
    last = doc.Content.End
    k = 0
    For i = 1 To nT + 1                              ' the stretches before, between and after the tables
        If i > nT Then SkipLists doc, pos, last, cuts, k Else SkipLists doc, pos, tS(i), cuts, k
        If i <= nT Then pos = tE(i)
    Next i
End Sub

' Reads [a, b) without the automatic lists in it (tables of contents and of figures).
Private Sub SkipLists(ByVal doc As Document, ByVal a As Long, ByVal b As Long, ByVal cuts As Collection, ByRef cut As Long)
    Dim c As Variant, e As Long, nxt As Long
    Do
        cut = cut + 1
        nxt = b
        For Each c In cuts
            If c(0) >= a And c(0) < nxt Then nxt = c(0): e = c(1)
        Next c
        ReadSpan doc, a, nxt, cut
        If nxt = b Then Exit Do
        a = e
    Loop While a < b
End Sub

' The paragraphs of [a, b). Text as long as its positions (no field, no hidden text) is cut here; else the
' stretch is halved at a paragraph end, down to WALK_LEN.
Private Sub ReadSpan(ByVal doc As Document, ByVal a As Long, ByVal b As Long, ByVal cut As Long)
    Dim t As String, m As Long, para As Paragraph, r As Range, st As Long
    If b <= a Then Exit Sub
    Breathe
    mRead.SetRange a, b
    t = mRead.Text
    If Len(t) = b - a Then
        CutText t, a, cut
        Exit Sub
    End If
    If b - a > WALK_LEN Then
        m = (a + b) \ 2
        m = doc.Range(m, m).Paragraphs(1).Range.End
        If m < b Then
            ReadSpan doc, a, m, cut
            ReadSpan doc, m, b, cut
            Exit Sub
        End If
    End If
    For Each para In doc.Range(a, b).Paragraphs
        Set r = para.Range
        st = r.Start
        If st >= b Then Exit For
        If st >= a Then                              ' Word widens a range that starts inside a field
            mRead.SetRange st, r.End
            AddPara st, r.End, mRead.Text, cut
        End If
    Next para
End Sub

Private Sub CutText(ByVal t As String, ByVal a As Long, ByVal cut As Long)
    Dim p As Long, q As Long, k As Long
    p = 1
    Do While p <= Len(t)
        q = InStr(p, t, vbCr)
        If q = 0 Then q = Len(t)
        k = InStr(p, t, Chr$(12))                    ' a section break ends its paragraph, a page break does not
        Do While k > 0 And k < q
            If mSecEnd.Exists(a + k) Then q = k: Exit Do
            k = InStr(k + 1, t, Chr$(12))
        Loop
        AddPara a + p - 1, a + q, Mid$(t, p, q - p + 1), cut
        p = q + 1
    Loop
End Sub

Private Sub AddPara(ByVal s As Long, ByVal e As Long, ByVal t As String, ByVal cut As Long)
    gParaN = gParaN + 1
    If gParaN > UBound(gPara) Then ReDim Preserve gPara(1 To UBound(gPara) * 2)
    With gPara(gParaN)
        .s = s
        .e = e
        .t = t
        .c = CleanText(t)
        .cut = cut
        If mHasPic Then                              ' Word shows an inline picture as Chr(1) or as "/"
            If InStr(t, "/") > 0 Or InStr(t, Chr$(1)) > 0 Then
                mRead.SetRange s, e
                .pic = (mRead.InlineShapes.Count > 0)
            End If
        End If
        .blank = (Len(.c) = 0 And Not .pic)
        .isList = mLists.Exists(s)
    End With
End Sub

Private Sub Breathe()
    mCalls = mCalls + 1
    BusyBreathe mCalls
End Sub

' Paragraphs with a formula, in a text frame, or deleted with Track Changes are never judged.
Private Sub MarkSkipped(ByVal doc As Document)
    Dim x As Object, r As Range
    For Each x In doc.OMaths
        Breathe
        SkipSpan x.Range.Start, x.Range.End, False
    Next x
    For Each x In doc.Frames
        SkipSpan x.Range.Start, x.Range.End, False
    Next x
    For Each x In doc.Revisions
        Breathe
        If x.Type = wdRevisionDelete Or x.Type = wdRevisionMovedFrom Then
            Set r = x.Range
            If r.StoryType = wdMainTextStory Then SkipSpan r.Start, r.End, True
        End If
    Next x
End Sub

' deleted = True: only paragraphs deleted as a whole.
Private Sub SkipSpan(ByVal s As Long, ByVal e As Long, ByVal deleted As Boolean)
    Dim i As Long
    For i = ParaAt(s) To gParaN
        If gPara(i).s >= e Then Exit For
        If gPara(i).e > s Then
            If Not deleted Then
                gPara(i).skip = True
            ElseIf s <= gPara(i).s And e >= gPara(i).e - 1 Then
                gPara(i).skip = True
                gPara(i).blank = True
                gPara(i).c = ""
            End If
        End If
    Next i
End Sub

' Index of the last paragraph that starts at or before pos (at least 1).
Private Function ParaAt(ByVal pos As Long) As Long
    Dim lo As Long, hi As Long, md As Long
    lo = 1
    hi = gParaN
    Do While lo < hi
        md = (lo + hi + 1) \ 2
        If gPara(md).s <= pos Then lo = md Else hi = md - 1
    Loop
    ParaAt = lo
End Function

' ---------- format ----------

Private Sub ReadParaFormat(ByVal i As Long, ByVal j As Long)
    Dim pf As ParagraphFormat, x As CekPara, k As Long
    Breathe
    mRead.SetRange gPara(i).s, gPara(j).e
    Set pf = mRead.ParagraphFormat
    x.lvl = pf.OutlineLevel
    x.al = pf.Alignment
    x.li = pf.LeftIndent
    x.ri = pf.RightIndent
    x.fi = pf.FirstLineIndent
    x.rule = pf.LineSpacingRule
    x.ls = pf.LineSpacing
    If i < j Then
        If x.lvl = CEK_UNDEF Or x.al = CEK_UNDEF Or x.li = CEK_UNDEF Or x.ri = CEK_UNDEF _
           Or x.fi = CEK_UNDEF Or x.rule = CEK_UNDEF Or x.ls = CEK_UNDEF Then
            ReadParaFormat i, (i + j) \ 2
            ReadParaFormat (i + j) \ 2 + 1, j
            Exit Sub
        End If
    End If
    If x.lvl < 1 Or x.lvl > 9 Then x.lvl = 0
    For k = i To j
        With gPara(k)
            .sn = StyleAt(.s, .e)
            .lvl = x.lvl
            .al = x.al
            .li = x.li
            .ri = x.ri
            .fi = x.fi
            .rule = x.rule
            .ls = x.ls
        End With
    Next k
End Sub

' Style name of the paragraph at [s, e): Paragraph.Style. The style of a Range or a ParagraphFormat costs 12 ms per
' read in a visible Word on 390 pages, the paragraph's own next to nothing (measured 2026-12-22).
Private Function StyleAt(ByVal s As Long, ByVal e As Long) As String
    Dim st As Style
    mRead.SetRange s, e
    Set st = mRead.Paragraphs(1).Style
    StyleAt = st.NameLocal
End Function

Private Sub ReadFonts(ByVal i As Long, ByVal j As Long)
    Dim f As Font, fn As String, fz As Single, b As Long, it As Long, k As Long
    Breathe
    If i = j And gPara(i).e - 1 > gPara(i).s Then
        mRead.SetRange gPara(i).s, gPara(i).e - 1    ' the paragraph mark often keeps another font
    Else
        mRead.SetRange gPara(i).s, gPara(j).e
    End If
    Set f = mRead.Font
    fn = f.Name
    fz = f.Size
    b = f.Bold
    it = f.Italic
    If i < j Then
        If Len(fn) = 0 Or fz = CEK_UNDEF Or b = CEK_UNDEF Or it = CEK_UNDEF Then
            ReadFonts i, (i + j) \ 2
            ReadFonts (i + j) \ 2 + 1, j
            Exit Sub
        End If
    End If
    For k = i To j
        gPara(k).fn = fn
        gPara(k).fz = fz
        gPara(k).b = b
        gPara(k).it = it
    Next k
End Sub

' A short line: its style and level; the rest only when it can matter.
Private Sub ReadShort(ByVal i As Long)
    Dim pf As ParagraphFormat, k As Long
    Breathe
    With gPara(i)
        mRead.SetRange .s, .e
        Set pf = mRead.ParagraphFormat
        .sn = StyleAt(.s, .e)
        .lvl = pf.OutlineLevel
        If .lvl < 1 Or .lvl > 9 Then .lvl = 0
        k = Neighbour(i, -1)
        If k > 0 Then .pure = gPara(k).pure          ' the line above is "BAB I" (settled again in FindTitles)
        If .lvl = 0 And Not .isList And Not .pure And .sn <> mCaption Then
            If ParseManualNumber(.c) = "NONE|0|0" And Not KnownTitle(.c) And Not IsBibHead(.s) And Len(CaptionKind(.c)) = 0 Then Exit Sub
        End If
        .al = pf.Alignment
        .pure = (Split(ParseManualNumber(.c), "|")(0) = "BAB" And Len(.c) < 12)
    End With
    ReadFonts i, i
End Sub

' True when every letter shows as a capital by the font option "All caps".
Public Function CekAllCaps(ByVal i As Long) As Boolean
    mRead.SetRange gPara(i).s, gPara(i).e - 1
    CekAllCaps = (mRead.Font.AllCaps <> False)
End Function

Public Function CekHasSeq(ByVal i As Long) As Boolean
    Dim f As Field
    mRead.SetRange gPara(i).s, gPara(i).e
    For Each f In mRead.Fields
        If f.Type = wdFieldSequence Then CekHasSeq = True: Exit Function
    Next f
End Function

' ---------- places ----------

' A place for the list: Array(story, start, end, first characters).
Public Function PlaceOf(ByVal i As Long) As Variant
    PlaceOf = Array("m", gPara(i).s, gPara(i).e, Left$(gPara(i).t, SNIP_LEN))
End Function

Public Function PlaceIn(ByVal r As Range, Optional ByVal story As String = "m") As Variant
    PlaceIn = Array(story, r.Start, r.End, Snippet(r))
End Function

' The paragraph at a position of the main text.
Public Function PlaceAt(ByVal pos As Long) As Variant
    mRead.SetRange pos, pos
    PlaceAt = PlaceIn(mRead.Paragraphs(1).Range)
End Function

Public Function Snippet(ByVal r As Range) As String
    Snippet = Left$(NewReader(r).Text, SNIP_LEN)
End Function

' ---------- neighbours ----------

' The nearest paragraph with content before (dirn -1) or after (1) paragraph i; 0 = none.
Public Function Neighbour(ByVal i As Long, ByVal dirn As Long) As Long
    i = i + dirn
    Do While i >= 1 And i <= gParaN
        If Not gPara(i).blank Then Neighbour = i: Exit Function
        i = i + dirn
    Loop
End Function

' True when more than one page surely lies between a and b: a page break, or more text than a page holds.
Public Function PageBetween(ByVal a As Long, ByVal b As Long) As Boolean
    If b - a > 4000 Then PageBetween = True: Exit Function
    If b <= a Then Exit Function
    mRead.SetRange a, b
    PageBetween = (InStr(mRead.Text, Chr$(12)) > 0)
End Function

Public Function TableBetween(ByVal a As Long, ByVal b As Long) As Boolean
    Dim lo As Long, hi As Long, md As Long
    If nT = 0 Then Exit Function
    lo = 1
    hi = nT
    Do While lo < hi                                 ' the first table that starts at or after a
        md = (lo + hi) \ 2
        If tS(md) >= a Then hi = md Else lo = md + 1
    Loop
    TableBetween = (tS(lo) >= a And tS(lo) < b)
End Function

' A table right before / after paragraph i, empty lines aside.
Public Function TableNext(ByVal i As Long, ByVal dirn As Long) As Boolean
    Dim j As Long, a As Long, b As Long
    j = Neighbour(i, dirn)
    If dirn > 0 Then
        a = gPara(i).e
        b = 2147483647
        If j > 0 Then b = gPara(j).s
    Else
        b = gPara(i).s
        If j > 0 Then a = gPara(j).e
    End If
    TableNext = TableBetween(a, b)
End Function

Public Function PictureNext(ByVal i As Long, ByVal dirn As Long) As Boolean
    Dim j As Long
    j = Neighbour(i, dirn)
    If j > 0 Then PictureNext = (gPara(j).pic And gPara(j).cut = gPara(i).cut)
End Function

' ---------- titles and zones ----------

Private Function Standout(ByVal i As Long) As Boolean
    Standout = (gPara(i).al = wdAlignParagraphCenter Or gPara(i).b = True)
End Function

Private Function IsBibHead(ByVal s As Long) As Boolean
    Dim z As Variant
    For Each z In gBiblio
        If z(0) = s Then IsBibHead = (z(2) = 1): Exit Function
    Next z
End Function

' Title levels: a paragraph with an outline level; and a line typed by hand with a chapter or section number,
' by the careful rules of Petakan Ulang (modRemap).
Private Sub FindTitles()
    Dim i As Long, preset As String
    preset = PStr(gCekProfile, "numbering.preset", "desimal")
    For i = 1 To gParaN
        With gPara(i)
            .pure = False
            If Not (.blank Or .pic Or .skip Or Len(.c) > TITLE_LEN) Then
                If .lvl > 0 Then StyledTitle i Else TypedLine i, preset
            End If
        End With
    Next i
End Sub

Private Function UnderPureLabel(ByVal i As Long) As Boolean
    Dim j As Long
    j = Neighbour(i, -1)
    If j > 0 Then UnderPureLabel = (gPara(j).pure And gPara(j).head = 1)
End Function

Private Sub StyledTitle(ByVal i As Long)
    Dim info() As String, rest As String, n As Long
    With gPara(i)
        info = Split(ParseManualNumber(.c), "|")
        n = CLng(info(1))
        rest = Trim$(Mid$(.c, n + 1))
        .non = (.sn = ST_NONCHAPTER)
        If .lvl = 1 And info(0) <> "BAB" Then .non = .non Or KnownTitle(.c) Or IsBibHead(.s)
        If .non Then Exit Sub
        .head = .lvl
        .pure = (.lvl = 1 And info(0) = "BAB" And Len(rest) = 0)
        If info(0) <> "NONE" Then .typed = (info(0) = "BAB" Or MarkerOk(Left$(.c, n))) And (TitleOk(rest) Or .pure)
        If .lvl = 1 Then .ev = (info(0) <> "NONE" Or Len(ListNumber(i)) > 0 Or UnderPureLabel(i))
    End With
End Sub

Private Function ListNumber(ByVal i As Long) As String
    If Not gPara(i).isList Then Exit Function
    mRead.SetRange gPara(i).s, gPara(i).e
    ListNumber = Trim$(mRead.ListFormat.ListString)
End Function

Private Sub TypedLine(ByVal i As Long, ByVal preset As String)
    Dim info() As String, m As String, rest As String, n As Long, lv As Long, auto As Boolean, j As Long
    With gPara(i)
        If TocLine(.c) Or .sn = mCaption Then Exit Sub
        m = .c
        If .isList And Standout(i) Then
            m = Trim$(ListNumber(i) & " " & .c)
            auto = (Len(m) > Len(.c))
        End If
        info = Split(ParseManualNumber(m), "|")
        n = CLng(info(1))
        rest = Trim$(Mid$(m, n + 1))
        Select Case info(0)
            Case "NONE"
                If Standout(i) And Not .isList Then
                    .non = KnownTitle(.c) Or IsBibHead(.s)
                    If Not .non And TitleOk(.c) Then If UnderPureLabel(i) Then lv = 1
                End If
            Case "BAB"
                If Not Standout(i) Then Exit Sub             ' a sentence that starts with "BAB II"
                If Len(rest) > 0 Then
                    If Not TitleOk(rest) Then Exit Sub
                Else
                    j = Neighbour(i, 1)
                    If j = 0 Then Exit Sub
                    If Not (TitleOk(gPara(j).c) And Standout(j)) Then Exit Sub
                    .pure = True
                End If
                lv = 1
            Case "DEC"
                lv = CLng(info(2))
                If lv > 4 Or Not MarkerOk(Left$(m, n)) Then lv = 0
                If .isList And .b <> True Then lv = 0        ' a numbered point 1.1
            Case Else
                If (preset = "huruf" Or preset = "angka") And .b = True Then lv = LetterLevel(info(0), preset)
        End Select
        If lv = 0 Then Exit Sub
        If info(0) <> "BAB" And info(0) <> "NONE" Then If Not TitleOk(rest) Or IsTimeUnit(rest) Then Exit Sub
        .head = lv
        .ev = (lv = 1)
        .typed = (info(0) <> "NONE" And Not auto)
    End With
End Sub

' Front matter, chapters, and what follows them. A level-1 title counts as a chapter when it carries a number;
' in a document whose chapters have none, from the title PENDAHULUAN on.
Private Sub SetZones()
    Dim i As Long, z As String, anyEv As Boolean, isChap As Boolean, started As Boolean, u As String, a As Variant, last As Long
    Set gChapters = New Collection
    gFirstChapter = -1
    gBack = -1
    gAppendix = -1
    For i = 1 To gParaN
        If gPara(i).head = 1 And gPara(i).ev Then anyEv = True: Exit For
    Next i
    z = "F"
    For i = 1 To gParaN
        If gPara(i).non Or gPara(i).head = 1 Then
            u = UCase$(gPara(i).c)
            isChap = (gPara(i).head = 1 And gPara(i).ev)
            If gPara(i).head = 1 And Not anyEv Then
                If u Like "*PENDAHULUAN*" Or u Like "*INTRODUCTION*" Then started = True
                isChap = started
            End If
            If isChap Then
                z = "B"
                gBack = -1                           ' a bibliography per chapter: the chapters go on
                gAppendix = -1
                If gFirstChapter < 0 Then gFirstChapter = gPara(i).s
                If Not UnderPureLabel(i) Then gChapters.Add i
            ElseIf z <> "F" Then                     ' also an unnumbered main title among numbered chapters
                z = "X"
                If gBack < 0 Then gBack = gPara(i).s
                If gAppendix < 0 And (u Like "LAMPIRAN*" Or u Like "APPENDI*") Then gAppendix = gPara(i).s
            End If
        End If
        gPara(i).zone = z
    Next i
    For Each a In gBiblio                            ' also a bibliography inside a chapter
        If a(3).Count > 0 Then
            last = a(3)(a(3).Count).Range.Start
            For i = ParaAt(a(1)) To gParaN
                If gPara(i).s > last Then Exit For
                If gPara(i).s >= a(1) Then gPara(i).zone = "E"
            Next i
        End If
    Next a
End Sub

' ---------- captions ----------

' Length of a caption number ("2.1", "IV-3", "12") at the start of s; 0 = none.
Private Function NumberLen(ByVal s As String) As Long
    Dim i As Long, digits As Boolean, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then
            digits = True
        ElseIf InStr(1, "IVXLC.-", ch, vbBinaryCompare) = 0 Then
            Exit For
        End If
    Next i
    If digits And Mid$(s & " ", i, 1) Like "[ :]" Then NumberLen = i - 1
End Function

' "table" / "figure" when c starts with such a label and a number, else "".
Private Function CaptionKind(ByVal c As String) As String
    Dim k As Long, w As String
    c = Replace(Left$(c, 60), vbTab, " ")
    k = InStr(c, " ")
    If k < 2 Then Exit Function
    w = LCase$(Left$(c, k - 1))
    If mLabels.Exists(w) Then If NumberLen(LTrim$(Mid$(c, k + 1))) > 0 Then CaptionKind = mLabels(w)
End Function

Private Sub ReadLabels()
    Dim w As Variant
    Set mLabels = CreateObject("Scripting.Dictionary")
    For Each w In Array("Gambar", "Figure", "Bagan", "Grafik", "Diagram", "Chart", "Skema", "Foto", "Peta", CaptionLabel(gCekProfile, "figure"))
        mLabels(LCase$(w)) = "figure"
    Next w
    For Each w In Array("Tabel", "Table", CaptionLabel(gCekProfile, "table"))
        mLabels(LCase$(w)) = "table"
    Next w
End Sub

' Captions in the chapters: the caption style, or a short line right beside a table or a picture.
Private Sub FindCaptions()
    Dim i As Long, k As String
    For i = 1 To gParaN
        With gPara(i)
            If .zone = "B" And Not .blank And .head = 0 And Not .isList Then
                k = CaptionKind(.c)
                If Len(k) = 0 Then
                    ' not a caption
                ElseIf .sn = mCaption Then
                    .cap = k
                ElseIf Len(.c) <= TITLE_LEN And (Right$(.c, 1) <> "." Or .al = wdAlignParagraphCenter) Then
                    If TableNext(i, -1) Or TableNext(i, 1) Or PictureNext(i, -1) Or PictureNext(i, 1) Then .cap = k
                End If
            End If
        End With
    Next i
End Sub
