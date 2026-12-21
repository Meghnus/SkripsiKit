Attribute VB_Name = "modLandscape"
Option Explicit

' ---------- landscape pages (round 3 task 6) ----------
'
' page.landscape turns the chosen pages (and only those) into landscape sections: a next-page section
' break at the start of the first page and after the last page (EnsureSectionStart: no blank page,
' no text change), then that section alone is rotated. Numbering continues (the breaks are not marks,
' the new sections never restart). page.portrait undoes it; the section breaks it added stay.
'
' Convention: the TOP of a landscape page faces the binding, i.e. in the bound book the landscape top
' edge lies on the portrait LEFT edge (the reader turns the book a quarter clockwise to read it).
' Portrait -> landscape page coordinates (origin top-left, x right, y down; portrait W x H):
'     landscape x = H - portrait y          landscape y = portrait x
' so portrait top edge = landscape right edge, bottom = left, left (binding) = top, right = bottom,
' and portrait "up" = landscape +x. Margins rotate the same way:
'     landscape Top = portrait Left (+ gutter), Right = portrait Top, Bottom = portrait Right,
'     Left = portrait Bottom.
'
' Page number: a plain header / footer PAGE field would print along the landscape top or bottom edge,
' i.e. on the binding side or the outer side, reading sideways. In a landscape section the number is
' therefore a text box anchored in the section's header story (primary, first-page and even header as
' the plain number would be), positioned relative to the page, holding a PAGE field, its text turned
' msoTextOrientationDownward (checked on an exported PDF: the text then runs towards the landscape
' bottom, which is portrait left -> right). The box covers exactly the portrait header / footer line
' mapped by the formula above, so the number sits at the same physical spot and reads in the same
' direction as on the portrait pages once bound. Even pages of an odd/even document carry the
' mirrored portrait position (the even header's own position), mapped the same way.
'
' Storage: a collapsed bookmark SK_LS_<n> at the start of the landscape section plus a document
' variable of the same name holding the portrait geometry "W|H|T|B|L|R|G|HD|FD" (points). A landscape
' section that holds no such bookmark but directly follows one and has exactly its rotated page setup
' (split by a later section break) belongs to it. Landscape sections made by hand (no bookmark; Word's
' own orientation switch turns the margins the other way) are left alone: plain numbers.
' The box: a text box whose AlternativeText is "SK_LPN|<portrait position>".
'
' The page-number engine (modPageNum) keeps the boxes consistent: ClearSectionNumbers / PutPageNumber
' remove them with the plain fields, and every command that places numbers ends with
' LandscapeNumbers(doc), which turns plain fields in our landscape sections into boxes and stray boxes
' outside them back into plain fields.
' Test hook: SK_Landscape(pages, toLandscape).

Private Const LS_PREFIX As String = "SK_LS_"
Private Const BOX_TAG As String = "SK_LPN|"
Private Const TEXT_DOWNWARD As Long = 3          ' msoTextOrientationDownward (see the PDF check above)
Private Const MSO_FALSE As Long = 0
Private Const ANCHOR_TOP As Long = 1              ' msoAnchorTop
Private Const ANCHOR_BOTTOM As Long = 4           ' msoAnchorBottom

' ---------- storage ----------

Private Function IsLsName(ByVal nm As String) As Boolean
    IsLsName = (StrComp(Left$(nm, Len(LS_PREFIX)), LS_PREFIX, vbTextCompare) = 0)
End Function

Private Sub DeleteVar(ByVal doc As Document, ByVal nm As String)
    Dim i As Long
    For i = doc.Variables.Count To 1 Step -1
        If StrComp(doc.Variables(i).Name, nm, vbTextCompare) = 0 Then doc.Variables(i).Delete
    Next i
End Sub

' Name of the SK_LS_ bookmark inside section sec ("" if none).
Private Function OwnKey(ByVal doc As Document, ByVal sec As Section) As String
    Dim bm As Bookmark
    For Each bm In doc.Bookmarks
        If IsLsName(bm.Name) And bm.StoryType = wdMainTextStory Then
            If doc.Range(bm.Range.Start, bm.Range.Start).Sections(1).Index = sec.Index Then
                If Len(DocVar(doc, bm.Name)) > 0 Then OwnKey = bm.Name: Exit Function
            End If
        End If
    Next bm
End Function

' keys(i) = the bookmark (geometry record) landscape section i belongs to, "" for any other section.
Private Function LsKeys(ByVal doc As Document) As String()
    Dim keys() As String, bm As Bookmark, i As Long, n As Long
    n = doc.Sections.Count
    ReDim keys(1 To n)
    For Each bm In doc.Bookmarks
        If IsLsName(bm.Name) And bm.StoryType = wdMainTextStory Then
            If Len(DocVar(doc, bm.Name)) > 0 Then
                i = doc.Range(bm.Range.Start, bm.Range.Start).Sections(1).Index
                If Len(keys(i)) = 0 Then keys(i) = bm.Name
            End If
        End If
    Next bm
    For i = 1 To n
        If doc.Sections(i).PageSetup.Orientation <> wdOrientLandscape Then
            keys(i) = ""                                 ' turned back by hand: not ours any more
        ElseIf Len(keys(i)) = 0 And i > 1 Then
            ' a piece split off a landscape section keeps its page setup; a landscape section made by
            ' hand right after ours does not (final review #7)
            If Len(keys(i - 1)) > 0 Then
                If IsRotatedOf(doc.Sections(i), DocVar(doc, keys(i - 1))) Then keys(i) = keys(i - 1)
            End If
        End If
    Next i
    LsKeys = keys
End Function

Private Function NewKey(ByVal doc As Document) As String
    Dim n As Long
    Do
        n = n + 1
    Loop While doc.Bookmarks.Exists(LS_PREFIX & n) Or Len(DocVar(doc, LS_PREFIX & n)) > 0
    NewKey = LS_PREFIX & n
End Function

' Every landscape piece gets its own bookmark (a copy of the record it inherits), so it can be turned
' back on its own.
Private Sub TagPieces(ByVal doc As Document)
    Dim keys() As String, i As Long, nm As String, s As Long
    keys = LsKeys(doc)
    For i = 1 To doc.Sections.Count
        BusyBreathe i                                ' every section checked: let Word repaint
        If Len(keys(i)) > 0 Then
            If Len(OwnKey(doc, doc.Sections(i))) = 0 Then
                nm = NewKey(doc)
                s = doc.Sections(i).Range.Start
                doc.Bookmarks.Add nm, doc.Range(s, s)
                SetDocVar doc, nm, DocVar(doc, keys(i))
            End If
        End If
    Next i
End Sub

' ---------- geometry ----------

Private Function Num(ByVal v As Single) As String
    Num = Trim$(Str$(v))                             ' locale-independent decimal point
End Function

Private Function PortraitGeometry(ByVal sec As Section) As String
    With sec.PageSetup
        PortraitGeometry = Num(.PageWidth) & "|" & Num(.PageHeight) & "|" & Num(.TopMargin) & "|" & _
            Num(.BottomMargin) & "|" & Num(.LeftMargin) & "|" & Num(.RightMargin) & "|" & _
            Num(.Gutter) & "|" & Num(.HeaderDistance) & "|" & Num(.FooterDistance)
    End With
End Function

' g(0..8) = W, H, T, B, L, R, G, HD, FD
Private Function Geo(ByVal rec As String) As Double()
    Dim parts() As String, g(0 To 8) As Double, i As Long
    parts = Split(rec, "|")
    For i = 0 To 8
        If i <= UBound(parts) Then g(i) = Val(parts(i))
    Next i
    Geo = g
End Function

Private Sub ApplyRotated(ByVal sec As Section, ByVal rec As String)
    Dim g() As Double
    g = Geo(rec)
    With sec.PageSetup
        .Orientation = wdOrientLandscape
        .PageWidth = g(1)
        .PageHeight = g(0)
        .Gutter = 0
        .TopMargin = g(4) + g(6)                     ' binding side: portrait left plus its gutter
        .RightMargin = g(2)
        .BottomMargin = g(5)
        .LeftMargin = g(3)
        .HeaderDistance = g(7)
        .FooterDistance = g(8)
    End With
End Sub

' True when sec has the page setup ApplyRotated gives portrait geometry rec.
Private Function IsRotatedOf(ByVal sec As Section, ByVal rec As String) As Boolean
    Dim g() As Double
    g = Geo(rec)
    With sec.PageSetup
        IsRotatedOf = Abs(.PageWidth - g(1)) < 1 And Abs(.PageHeight - g(0)) < 1 And _
            Abs(.TopMargin - (g(4) + g(6))) < 1 And Abs(.RightMargin - g(2)) < 1 And _
            Abs(.BottomMargin - g(5)) < 1 And Abs(.LeftMargin - g(3)) < 1 And .Gutter < 1
    End With
End Function

Private Sub ApplyPortrait(ByVal sec As Section, ByVal rec As String)
    Dim g() As Double
    g = Geo(rec)
    With sec.PageSetup
        .Orientation = wdOrientPortrait
        .PageWidth = g(0)
        .PageHeight = g(1)
        .TopMargin = g(2)
        .BottomMargin = g(3)
        .LeftMargin = g(4)
        .RightMargin = g(5)
        .Gutter = g(6)
        .HeaderDistance = g(7)
        .FooterDistance = g(8)
    End With
End Sub

' ---------- number boxes ----------

Private Function IsBox(ByVal shp As Shape) As Boolean
    On Error Resume Next
    IsBox = (Left$(shp.AlternativeText, Len(BOX_TAG)) = BOX_TAG)
End Function

' First number box anchored in header hf of sec (Nothing if none). Range.ShapeRange lists only the
' shapes of this section's header (HeaderFooter.Shapes would list those of every header).
Private Function FindBox(ByVal sec As Section, ByVal hf As Long) As Shape
    Dim sr As ShapeRange, i As Long
    On Error Resume Next
    Set sr = sec.Headers(hf).Range.ShapeRange
    If sr Is Nothing Then Exit Function
    On Error GoTo 0
    For i = 1 To sr.Count
        If IsBox(sr(i)) Then Set FindBox = sr(i): Exit Function
    Next i
End Function

' Portrait position held by the number box of header hf ("" when there is none).
Public Function BoxPosition(ByVal sec As Section, ByVal hf As Long) As String
    Dim b As Shape
    If sec.Index > 1 Then
        If sec.Headers(hf).LinkToPrevious Then Exit Function     ' the box belongs to an earlier section
    End If
    Set b = FindBox(sec, hf)
    If Not b Is Nothing Then BoxPosition = Mid$(b.AlternativeText, Len(BOX_TAG) + 1)
End Function

Public Function SectionHasBox(ByVal sec As Section) As Boolean
    Dim hf As Long
    For hf = 1 To 3
        If Len(BoxPosition(sec, hf)) > 0 Then SectionHasBox = True: Exit Function
    Next hf
End Function

' Remove the number boxes of header hf (never through a header linked to an earlier section).
Public Sub RemoveBoxes(ByVal sec As Section, ByVal hf As Long)
    Dim b As Shape, guard As Long
    If sec.Index > 1 Then
        If sec.Headers(hf).LinkToPrevious Then Exit Sub
    End If
    Do
        Set b = FindBox(sec, hf)
        If b Is Nothing Then Exit Do
        b.Delete
        guard = guard + 1
    Loop While guard < 20
End Sub

' The box for portrait position pos in header hf of landscape section sec (rec = portrait geometry).
' fontName / fontSize / styleName: those of the plain number it replaces.
Private Sub AddBox(ByVal doc As Document, ByVal sec As Section, ByVal hf As Long, ByVal pos As String, _
                   ByVal rec As String, ByVal styleName As String, ByVal fontName As String, _
                   ByVal fontSize As Single)
    Dim g() As Double, lh As Double, py As Double, px As Double, pw As Double
    Dim shp As Shape, tr As Range
    g = Geo(rec)
    If fontSize <= 0 Or fontSize > 200 Then fontSize = 12
    lh = fontSize * 1.5                                  ' one line, as thick as the header line
    px = g(4) + g(6)                                     ' portrait text column: left margin (+gutter) ...
    pw = g(0) - px - g(5)                                ' ... to the right margin
    If hf = 3 And sec.PageSetup.MirrorMargins Then
        ' even page with mirror margins: outside (R) on the left, inside (L + gutter) on the right
        ' (final review #3; the primary box of a document without odd/even headers stays on the odd column)
        px = g(5)
        pw = g(0) - px - g(4) - g(6)
    End If
    If Left$(pos, 3) = "top" Then
        py = g(7)                                        ' header line: header distance from the top edge
    Else
        py = g(1) - g(8) - lh                            ' footer line: ends footer distance above the bottom
    End If
    ' landscape x = H - portrait y, landscape y = portrait x
    Set shp = sec.Headers(hf).Shapes.AddTextbox(TEXT_DOWNWARD, g(1) - py - lh, px, lh, pw, sec.Headers(hf).Range)
    With shp
        .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
        .RelativeVerticalPosition = wdRelativeVerticalPositionPage
        .Left = g(1) - py - lh
        .Top = px
        .Width = lh
        .Height = pw
        .WrapFormat.Type = wdWrapFront
        .LockAnchor = True
        .Line.Visible = MSO_FALSE
        .Fill.Visible = MSO_FALSE
        .AlternativeText = BOX_TAG & pos
        With .TextFrame
            .MarginLeft = 0
            .MarginRight = 0
            .MarginTop = 0
            .MarginBottom = 0
            .WordWrap = True
            .AutoSize = False
            If Left$(pos, 3) = "top" Then .VerticalAnchor = ANCHOR_TOP Else .VerticalAnchor = ANCHOR_BOTTOM
        End With
    End With
    Set tr = shp.TextFrame.TextRange
    On Error Resume Next
    If Len(styleName) > 0 Then tr.Style = doc.Styles(styleName)
    On Error GoTo 0
    With tr.ParagraphFormat
        .LeftIndent = 0
        .RightIndent = 0
        .FirstLineIndent = 0
        .SpaceBefore = 0
        .SpaceAfter = 0
        .LineSpacingRule = wdLineSpaceSingle
        Select Case pos
            Case "topLeft", "bottomLeft": .Alignment = wdAlignParagraphLeft
            Case "topRight", "bottomRight": .Alignment = wdAlignParagraphRight
            Case Else: .Alignment = wdAlignParagraphCenter
        End Select
    End With
    If Len(fontName) > 0 Then tr.Font.Name = fontName
    tr.Font.Size = fontSize
    tr.Collapse wdCollapseStart
    tr.Fields.Add tr, wdFieldPage
End Sub

' Plain number of header / footer hf of landscape section sec -> box.
Private Sub PlainToBox(ByVal doc As Document, ByVal sec As Section, ByVal hf As Long, ByVal rec As String)
    Dim pos As String, fp As Paragraph, sty As String, fName As String, fSize As Single
    pos = HfPosition(sec, hf)
    If pos = "none" Then Exit Sub
    Set fp = FieldPara(sec.Headers(hf).Range)
    If fp Is Nothing Then Set fp = FieldPara(sec.Footers(hf).Range)
    sty = ParaStyleName(fp)
    fName = fp.Range.Font.Name
    fSize = fp.Range.Font.Size
    If fSize > 200 Then fSize = fp.Range.Characters(1).Font.Size
    RemovePageFields sec.Headers(hf).Range
    RemovePageFields sec.Footers(hf).Range
    RemoveBoxes sec, hf
    AddBox doc, sec, hf, pos, rec, sty, fName, fSize
End Sub

' Keep the numbers of landscape sections in boxes and every other number plain (see the top).
Public Sub LandscapeNumbers(ByVal doc As Document)
    Dim keys() As String, i As Long, hf As Long, sec As Section, pos As String
    keys = LsKeys(doc)
    For i = 1 To doc.Sections.Count
        Set sec = doc.Sections(i)
        BusyBreathe i                                ' every section reworked: let Word repaint
        If Len(keys(i)) > 0 Then
            ' unlink before the boxes go in: a linked next section would show them too
            UnlinkSection sec
            If i < doc.Sections.Count Then UnlinkSection doc.Sections(i + 1)
            For hf = 1 To 3
                PlainToBox doc, sec, hf, DocVar(doc, keys(i))
            Next hf
        Else
            For hf = 1 To 3
                pos = BoxPosition(sec, hf)
                If Len(pos) > 0 Then
                    RemoveBoxes sec, hf
                    If HfPosition(sec, hf) = "none" Then PutPageNumber sec, hf, pos
                End If
            Next hf
        End If
    Next i
End Sub

' Setup (ApplyPageSetup) rewrites paper and margins of every section from the profile. Our landscape
' sections are turned portrait first (keys returned) and rotated again afterwards with the new values.
Public Function LandscapeSuspend(ByVal doc As Document) As Collection
    Dim c As New Collection, keys() As String, i As Long
    TagPieces doc
    keys = LsKeys(doc)
    For i = 1 To doc.Sections.Count
        BusyBreathe i                                ' let Word repaint
        If Len(keys(i)) > 0 Then
            ApplyPortrait doc.Sections(i), DocVar(doc, keys(i))
            c.Add keys(i)
        End If
    Next i
    Set LandscapeSuspend = c
End Function

Public Sub LandscapeResume(ByVal doc As Document, ByVal suspended As Collection)
    Dim k As Variant, sec As Section, hf As Long, pos As String, rec As String, n As Long
    If suspended.Count = 0 Then Exit Sub
    For Each k In suspended
        n = n + 1
        BusyBreathe n                                ' let Word repaint
        If doc.Bookmarks.Exists(CStr(k)) Then
            Set sec = doc.Bookmarks(CStr(k)).Range.Sections(1)
            rec = PortraitGeometry(sec)
            SetDocVar doc, CStr(k), rec
            ApplyRotated sec, rec
            For hf = 1 To 3                              ' boxes back to plain: redrawn below at the new size
                pos = BoxPosition(sec, hf)
                If Len(pos) > 0 Then
                    RemoveBoxes sec, hf
                    If HfPosition(sec, hf) = "none" Then PutPageNumber sec, hf, pos
                End If
            Next hf
        End If
    Next k
    LandscapeNumbers doc
End Sub

' ---------- page input ----------

' "5", "5-6", "5-6, 9" (spaces optional, ascending, within 1..total) -> lo()/hi() (1-based, n items;
' touching ranges merged). Returns "" when valid, else the message.
Private Function ParsePages(ByVal s As String, ByVal total As Long, ByRef lo() As Long, ByRef hi() As Long, _
                            ByRef n As Long) As String
    Dim items() As String, parts() As String, i As Long, a As Long, b As Long, prevHi As Long
    Dim EXAMPLE As String
    EXAMPLE = T("msg.land.example")
    s = Replace(Replace(Replace(s, " ", ""), ChrW$(8211), "-"), vbTab, "")
    n = 0
    If Len(s) = 0 Then ParsePages = T("msg.land.empty") & EXAMPLE: Exit Function
    items = Split(s, ",")
    ReDim lo(1 To UBound(items) + 1)
    ReDim hi(1 To UBound(items) + 1)
    For i = 0 To UBound(items)
        parts = Split(items(i), "-")
        If UBound(parts) < 0 Or UBound(parts) > 1 Then ParsePages = T("msg.land.unknown") & EXAMPLE: Exit Function
        If Not IsPageNumber(parts(0)) Then ParsePages = T("msg.land.unknown") & EXAMPLE: Exit Function
        a = CLng(parts(0))
        b = a
        If UBound(parts) = 1 Then
            If Not IsPageNumber(parts(1)) Then ParsePages = T("msg.land.unknown") & EXAMPLE: Exit Function
            b = CLng(parts(1))
        End If
        If b < a Then ParsePages = T("msg.land.reversed", a, b): Exit Function
        If a < 1 Or b > total Then
            ParsePages = T("msg.land.noPage", IIf(a < 1, a, b), total)
            Exit Function
        End If
        If a <= prevHi Then ParsePages = T("msg.land.order"): Exit Function
        If n > 0 And a = prevHi + 1 Then
            hi(n) = b                                    ' touching ranges: one section
        Else
            n = n + 1
            lo(n) = a
            hi(n) = b
        End If
        prevHi = b
    Next i
End Function

Private Function IsPageNumber(ByVal t As String) As Boolean
    IsPageNumber = (Len(t) > 0 And Len(t) <= 5 And Not (t Like "*[!0-9]*"))
End Function

' Pages of the landscape sections holding the anchors, measured after the change: text laid out across a
' landscape page can need more pages than it had (page 14 became pages 14-15), and the message says so.
Private Function MeasuredRanges(ByVal doc As Document, ByVal anchors As Collection) As String
    Dim i As Long, sec As Section, p1 As Long, p2 As Long, out As String, seen As String
    seen = "|"
    For i = 1 To anchors.Count
        Set sec = anchors(i).Sections(1)
        If InStr(seen, "|" & sec.Index & "|") = 0 Then
            seen = seen & sec.Index & "|"
            p1 = PageOfPos(doc, sec.Range.Start)
            p2 = PageOfPos(doc, sec.Range.End - 1)
            If Len(out) > 0 Then out = out & ", "
            out = out & p1
            If p2 > p1 Then out = out & "-" & p2
        End If
    Next i
    MeasuredRanges = out
End Function

Private Function RangesText(ByRef lo() As Long, ByRef hi() As Long, ByVal n As Long) As String
    Dim i As Long, out As String
    For i = 1 To n
        If i > 1 Then out = out & ", "
        out = out & lo(i)
        If hi(i) > lo(i) Then out = out & "-" & hi(i)
    Next i
    RangesText = out
End Function

' ---------- section boundaries ----------

Private Function PageOfPos(ByVal doc As Document, ByVal pos As Long) As Long
    PageOfPos = doc.Range(pos, pos).Information(wdActiveEndPageNumber)
End Function

' The paragraph a section boundary at the start of page pageNo goes before. Start boundary
' (atStart): the paragraph holding the page's first character, so the whole page moves with it; end
' boundary: the first paragraph that starts on the page (a paragraph running on from the page before
' stays with that page). Blank / Ctrl+Enter paragraphs at the top are skipped when text follows on the
' same page. A table starting on the page: its first paragraph (the break goes before the table).
' Nothing with errMsg = "" when no paragraph starts there (document end); Nothing with errMsg set when
' the boundary would cut a table.
Private Function BoundaryPara(ByVal doc As Document, ByVal pageNo As Long, ByVal atStart As Boolean, _
                              ByRef errMsg As String) As Paragraph
    Dim pos As Long, para As Paragraph, q As Paragraph, tbl As Table, lastPg As Long
    errMsg = ""
    pos = PageStartPos(doc, pageNo)
    Set para = doc.Range(pos, pos).Paragraphs(1)
    ' Tables.Count, not Range.Information(wdWithInTable): in a visible Word Information lays out the
    ' pages on every call, minutes on a long document (owner 2026-11-27, see InTable in modRemap)
    If Not atStart And para.Range.Start < pos And para.Range.Tables.Count = 0 Then
        Set para = para.Next
        If para Is Nothing Then Exit Function
    End If
    Set q = para
    Do While IsBreakFiller(q)
        Set q = q.Next
        If q Is Nothing Then Exit Do
        If PageOfPos(doc, q.Range.Start) <> pageNo Then Exit Do
        If Not IsBreakFiller(q) Then Set para = q
    Loop
    If para.Range.Tables.Count > 0 Then               ' Tables.Count, not Information (see above)
        Set tbl = para.Range.Tables(1)
        If tbl.Range.Start < pos Then
            lastPg = PageOfPos(doc, tbl.Range.End - 1)
            If atStart Then
                errMsg = T("msg.land.tableCont", pageNo, PageOfPos(doc, tbl.Range.Start), lastPg)
            Else
                errMsg = T("msg.land.tableOver", pageNo - 1, pageNo, PageOfPos(doc, tbl.Range.Start), lastPg)
            End If
            Exit Function
        End If
        Set para = doc.Range(tbl.Range.Start, tbl.Range.Start).Paragraphs(1)
    End If
    Set BoundaryPara = para
End Function

' Every boundary of range a..b checked before anything changes ("" = fine).
Private Function RangeError(ByVal doc As Document, ByVal a As Long, ByVal b As Long, ByVal total As Long) As String
    Dim msg As String
    If b < total Then
        BoundaryPara doc, b + 1, False, msg
        If Len(msg) > 0 Then
            ' the end of the range cuts a table that runs on: name the range up to its last page
            RangeError = msg
            Exit Function
        End If
    End If
    If a > 1 Then BoundaryPara doc, a, True, msg
    RangeError = msg
End Function

' Section break before para (EnsureSectionStart). A section it creates continues the numbering and
' has no different first page unless it opens with a title (it inherits both from the section it was
' split off).
Private Sub BreakBefore(ByVal doc As Document, ByVal para As Paragraph, ByVal anchor As Range)
    Dim n As Long, sec As Section
    n = doc.Sections.Count
    EnsureSectionStart doc, para
    If doc.Sections.Count = n Then Exit Sub
    Set sec = anchor.Sections(1)
    sec.Headers(1).PageNumbers.RestartNumberingAtSection = False
    If Not OpensWithTitle(doc, sec) Then sec.PageSetup.DifferentFirstPageHeaderFooter = False
End Sub

' Pages a..b become whole sections; returns their first / last section index.
Private Sub SplitPages(ByVal doc As Document, ByVal a As Long, ByVal b As Long, ByVal total As Long, _
                       ByRef firstSec As Long, ByRef lastSec As Long)
    Dim para As Paragraph, endAnchor As Range, startAnchor As Range, msg As String
    If b < total Then
        Set para = BoundaryPara(doc, b + 1, False, msg)
        If Not para Is Nothing Then
            Set endAnchor = doc.Range(para.Range.End - 1, para.Range.End - 1)   ' stays in para
            BreakBefore doc, para, endAnchor
        End If
    End If
    If a > 1 Then
        Set para = BoundaryPara(doc, a, True, msg)
        Set startAnchor = doc.Range(para.Range.End - 1, para.Range.End - 1)
        BreakBefore doc, para, startAnchor
        firstSec = startAnchor.Sections(1).Index
    Else
        firstSec = 1
    End If
    If endAnchor Is Nothing Then
        lastSec = doc.Sections.Count
    Else
        lastSec = endAnchor.Sections(1).Index - 1
    End If
End Sub

Private Sub MakeLandscape(ByVal doc As Document, ByVal a As Long, ByVal b As Long, ByVal total As Long)
    Dim firstSec As Long, lastSec As Long, i As Long, sec As Section, nm As String, rec As String, s As Long
    SplitPages doc, a, b, total, firstSec, lastSec
    For i = firstSec To lastSec
        Set sec = doc.Sections(i)
        If sec.PageSetup.Orientation <> wdOrientLandscape Then      ' already landscape: left as it is
            rec = PortraitGeometry(sec)
            nm = NewKey(doc)
            s = sec.Range.Start
            doc.Bookmarks.Add nm, doc.Range(s, s)
            SetDocVar doc, nm, rec
            ApplyRotated sec, rec
        End If
    Next i
End Sub

Private Sub MakePortrait(ByVal doc As Document, ByVal a As Long, ByVal b As Long, ByVal total As Long)
    Dim firstSec As Long, lastSec As Long, i As Long, keys() As String, nm As String
    SplitPages doc, a, b, total, firstSec, lastSec
    TagPieces doc
    keys = LsKeys(doc)
    For i = firstSec To lastSec
        If Len(keys(i)) > 0 Then
            nm = OwnKey(doc, doc.Sections(i))
            ApplyPortrait doc.Sections(i), DocVar(doc, nm)
            If doc.Bookmarks.Exists(nm) Then doc.Bookmarks(nm).Delete
            DeleteVar doc, nm
        End If
    Next i
End Sub

' Parts of a..b that lie in our landscape sections (page.portrait touches nothing else).
Private Sub LandscapeParts(ByVal doc As Document, ByVal a As Long, ByVal b As Long, ByVal c As Collection)
    Dim keys() As String, i As Long, p1 As Long, p2 As Long, sec As Section, prev As Variant
    keys = LsKeys(doc)
    For i = 1 To doc.Sections.Count
        BusyBreathe i                                ' every section checked: let Word repaint
        If Len(keys(i)) > 0 Then
            Set sec = doc.Sections(i)
            p1 = PageOfPos(doc, sec.Range.Start)
            p2 = PageOfPos(doc, sec.Range.End - 1)
            If p1 <= b And p2 >= a Then
                If p1 < a Then p1 = a
                If p2 > b Then p2 = b
                If c.Count > 0 Then
                    prev = c(c.Count)
                    If prev(1) + 1 >= p1 Then                ' touching pieces: one range
                        c.Remove c.Count
                        p1 = prev(0)
                    End If
                End If
                c.Add Array(p1, p2)
            End If
        End If
    Next i
End Sub

' The command: pages "5" / "5-6" / "5-6, 9" to landscape (toLandscape) or back to portrait.
' Returns False (with a message, nothing changed) when the input is refused.
Public Function LandscapePages(ByVal doc As Document, ByVal pageText As String, ByVal toLandscape As Boolean) As Boolean
    Dim total As Long, lo() As Long, hi() As Long, n As Long, msg As String, i As Long
    Dim work As New Collection, r As Variant, k As Long, anchors As New Collection, pos As Long
    doc.Repaginate
    total = doc.ComputeStatistics(wdStatisticPages)
    msg = ParsePages(pageText, total, lo, hi, n)
    If Len(msg) > 0 Then Notify msg: Exit Function
    For i = 1 To n
        If toLandscape Then
            work.Add Array(lo(i), hi(i))
        Else
            LandscapeParts doc, lo(i), hi(i), work
        End If
    Next i
    If work.Count = 0 Then
        Notify T("msg.land.notOurs", RangesText(lo, hi, n))
        Exit Function
    End If
    For k = 1 To work.Count
        r = work(k)
        msg = RangeError(doc, CLng(r(0)), CLng(r(1)), total)
        If Len(msg) > 0 Then Notify T("msg.land.nothingChanged", msg): Exit Function
        If toLandscape Then
            ' a character in the middle of the range's first page: the breaks made at the page's edges
            ' (and blank paragraphs removed there) never move it out of the landscape section
            pos = PageStartPos(doc, CLng(r(0)))
            If CLng(r(0)) < total Then pos = (pos + PageStartPos(doc, CLng(r(0)) + 1)) \ 2
            anchors.Add doc.Range(pos, pos)
        End If
    Next k
    For k = work.Count To 1 Step -1                      ' last to first: earlier page numbers stay valid
        r = work(k)
        If toLandscape Then
            MakeLandscape doc, CLng(r(0)), CLng(r(1)), total
        Else
            MakePortrait doc, CLng(r(0)), CLng(r(1)), total
        End If
    Next k
    If PageMarks(doc).Count > 0 Then
        RecomputePageNumbers doc, True                   ' ends with LandscapeNumbers
    Else
        LandscapeNumbers doc
    End If
    MidChapterNotice SyncFootnoteNumbers(doc)            ' a page inside a chapter: its footnote count
    If toLandscape Then
        Notify T("msg.land.done", MeasuredRanges(doc, anchors))
    Else
        Notify T("msg.land.portrait", RangesText(lo, hi, n))
    End If
    LandscapePages = True
End Function

' Prefill of the page question: the caret page, or "first-last" of the selection. A caret in a header,
' footnote or text box: its own page (its positions are not main-text positions, final review #11).
Private Function SelectionPages() As String
    Dim r As Range, p1 As Long, p2 As Long
    If Selection.StoryType <> wdMainTextStory Then
        SelectionPages = CStr(Selection.Information(wdActiveEndPageNumber))
        Exit Function
    End If
    Set r = Selection.Range.Duplicate
    p1 = ActiveDocument.Range(r.Start, r.Start).Information(wdActiveEndPageNumber)
    p2 = p1
    If r.End > r.Start Then p2 = ActiveDocument.Range(r.End - 1, r.End - 1).Information(wdActiveEndPageNumber)
    If p2 > p1 Then SelectionPages = p1 & "-" & p2 Else SelectionPages = CStr(p1)
End Function

' page.landscape / page.portrait (quiet mode: the caret page, no question)
Public Sub DoLandscape(ByVal toLandscape As Boolean)
    Dim ans As String, prompt As String
    ans = SelectionPages()
    If Not SK_IsQuiet() Then
        If toLandscape Then
            prompt = T("msg.land.promptTo")
        Else
            prompt = T("msg.land.promptBack")
        End If
        prompt = prompt & vbCr & vbCr & T("msg.land.promptExample")
        ans = InputBox(prompt, "SkripsiKit", ans)
        If StrPtr(ans) = 0 Then Exit Sub                 ' Batal
    End If
    LandscapePages ActiveDocument, ans, toLandscape
End Sub

Public Function SK_Landscape(ByVal pageText As String, ByVal toLandscape As Boolean) As Boolean
    Dim undoOpen As Boolean, screenWas As Boolean, codesHidden As Boolean
    Dim lErrNum As Long, sErrDesc As String, parked As Range
    On Error GoTo Fail
    SK_ClearLastMessage
    codesHidden = HideFieldCodes()
    Set parked = ParkSelection()                         ' no page setup while the cursor is in a note
    screenWas = Application.ScreenUpdating
    Application.ScreenUpdating = False
    undoOpen = BeginUndo(IIf(toLandscape, "page.landscape", "page.portrait"))
    SK_Landscape = LandscapePages(ActiveDocument, pageText, toLandscape)
Done:
    On Error Resume Next
    If undoOpen Then EndUndo
    Application.ScreenUpdating = screenWas
    RestoreFieldCodes codesHidden
    UnparkSelection parked
    Exit Function
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR action=page.landscape word=" & Application.Version & " err=" & lErrNum & " " & sErrDesc
    Notify T("msg.err.landscape", sErrDesc, SK_HomeDir()), True
    SK_Landscape = False
    Resume Done
End Function
