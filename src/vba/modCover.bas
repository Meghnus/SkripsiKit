Attribute VB_Name = "modCover"
Option Explicit

' Cover and approval page (lembar pengesahan) as the document's own campus guideline shows them, for
' Kerangka Dokumen (modOutline). Data: profiles/covers/<profile id>.json, keys "cover" and "approval"; a part
' the guideline neither describes nor shows is left out there, and the outline inserts its general one.
'
' A page: optional size, bold, align ("center") and lineSpacing (1) for all of it, logo = {height, width (cm),
' source}: the room of its line "[Logo ...]" (source = page of the guideline that states the size; without it the
' size is SkripsiKit's own; modLogo), and "blocks" from top to
' bottom. The free height of the page is shared out as spacing between the blocks. A block is
'   [line, ...]     a line = text, or {text, size, bold, caps, align, height (cm: room for a picture), title
'                   (the page's Judul Non-Bab), gap}; an empty line = room to sign above the next line
'   {fields: [[label, value], ...], indent (cm)}                  "Nama : ..." lines, colons aligned
'   {table: [[cell, ...], ...], widths (%), align, border, header, rowHeight (cm), bold}
'                   a cell holds lines separated by \n, an empty one = room to sign
' Any block: gap = its share of the free height (1). What a page does not state stays with SK Subjudul
' (cover) or SK Isi 1 (approval page: sentences, so Periksa EYD reads them as text, not as titles).
' "{a/b}" in a text = a in a skripsi, b in a proposal skripsi.

Private Const SIGN_ROOM As Single = 50           ' points kept free above a name for the signature
Private Const SIGN_MIN As Single = 26            ' ... on a page that is short of room
Private Const GAP_MIN As Single = 6              ' between two blocks
Private Const APPROVAL_GAP_MAX As Single = 30    ' an approval page is not stretched to the foot of the page
Private Const FIELD_GAP As Single = 8            ' colon to value
Private Const LIST_PADDING As Single = 5         ' below each row of an examiner list
Private Const ROW_GAP As Single = 10             ' above a table row that follows signatures

' Part "cover" / "approval" of a campus profile, Nothing when its guideline does not give one.
Public Function CampusPage(ByVal profileId As String, ByVal part As String) As Object
    Dim o As Object
    Set o = LoadJsonResource("covers/" & profileId)
    If o Is Nothing Then Exit Function
    If o.Exists(part) Then Set CampusPage = o(part)
End Function

' Inserts page pg before the empty paragraph para, which stays empty right after it (Word needs one
' after a table). startsPage = the first line opens a new page (approval). logoPath = the campus logo, "" = keep
' the placeholder; False when Word could not read that file.
Public Function InsertCampusPage(ByVal doc As Document, ByVal para As Paragraph, ByVal pg As Object, _
                            ByVal isProposal As Boolean, ByVal startsPage As Boolean, _
                            ByVal logoPath As String) As Boolean
    Dim b As Object, ln As Variant, row As Variant, s As String, txt As String, n As Long, k As Long, i As Long
    Dim recs As New Collection, rec As Variant, p0 As Long, all As Range, r As Range, sign As Boolean, isTab As Boolean
    Dim firstOf() As Range, lastOf() As Range, tabs() As Boolean, weight() As Double, signs As New Collection
    Dim signRows As Long, titleSize As Single, rows As Collection, wasTab As Boolean
    Dim logos As New Collection, lg As Variant
    n = pg("blocks").Count
    ReDim firstOf(1 To n): ReDim lastOf(1 To n): ReDim tabs(1 To n): ReDim weight(1 To n)

    ' 1. all text in one go: a record per paragraph (offset, length, block, line, kind, room to sign above)
    For Each b In pg("blocks")
        k = k + 1
        weight(k) = 1
        isTab = False
        If TypeName(b) = "Collection" Then
            sign = False
            For Each ln In b
                s = PickText(LineText(ln), isProposal)
                If Len(s) = 0 Then
                    sign = True
                Else
                    If IsObject(ln) Then
                        If PBool(ln, "caps", False) Then s = UCase$(s)
                        If ln.Exists("gap") Then weight(k) = ln("gap")
                    End If
                    recs.Add Array(Len(txt), Len(s), k, ln, "line", sign)
                    txt = txt & s & vbCr
                    sign = False
                End If
            Next ln
        Else
            weight(k) = PNum(b, "gap", 1)
            i = Len(txt)
            If b.Exists("fields") Then
                For Each row In b("fields")
                    txt = txt & row(1) & vbTab & ":" & vbTab & PickText(CStr(row(2)), isProposal) & vbCr
                Next row
                recs.Add Array(i, Len(txt) - i - 1, k, b, "fields", False)
            Else
                isTab = True
                If wasTab Then                               ' Word joins two tables without a paragraph between
                    recs.Add Array(i, 0, k, b, "separator", False)
                    txt = txt & vbCr
                    i = i + 1
                End If
                Set rows = TableRows(b("table"), isProposal)
                txt = txt & Replace(String$(rows.Count, "x"), "x", String$(b("table")(1).Count - 1, vbTab) & vbCr)
                recs.Add Array(i, Len(txt) - i - 1, k, b, "table", False)
            End If
        End If
        tabs(k) = isTab
        wasTab = isTab
    Next b
    p0 = para.Range.Start
    doc.Range(p0, p0).InsertBefore txt
    Set all = doc.Range(p0, p0 + Len(txt))
    If startsPage Then FormatPage all, pg, doc.Styles(ST_BODY_PREFIX & 1) Else FormatPage all, pg, doc.Styles(ST_SUBTITLE)

    ' 2. what single lines, field lists and tables add to that (tables last: they move the offsets)
    For Each rec In recs
        Set r = doc.Range(p0 + rec(0), p0 + rec(0) + rec(1) + 1)
        k = rec(2)
        If firstOf(k) Is Nothing Then Set firstOf(k) = r
        Set lastOf(k) = r
        Select Case rec(4)
            Case "line"
                If IsObject(rec(3)) Then FormatLine doc, r, rec(3), pg, Not startsPage
                If rec(5) Then signs.Add r: signRows = signRows + 1
                If IsLogoText(r.Text) Then logos.Add r
                If titleSize = 0 And InStr(1, r.Text, "[judul", vbTextCompare) > 0 Then titleSize = r.Font.Size
            Case "fields"
                FormatFields r, rec(3)
            Case "separator"
                ThinLine r.ParagraphFormat
        End Select
    Next rec
    For Each rec In recs
        If rec(4) = "table" Then
            signRows = signRows + FillTable(lastOf(rec(2)), rec(3), TableRows(rec(3)("table"), isProposal), signs, logos)
        End If
    Next rec
    InsertCampusPage = True
    For Each lg In logos
        If Not PutLogo(doc, doc.Range(lg.Start, lg.End - 1), logoPath, pg("logo")) Then InsertCampusPage = False
    Next lg
    If startsPage Then firstOf(1).Paragraphs(1).Format.PageBreakBefore = True

    FitPage doc, para, p0, firstOf, lastOf, tabs, weight, signs, signRows, titleSize, startsPage
End Function

' The page's logo placeholder ("[Logo Universitas]", "[Logo Fakultas]"), "" when it shows no logo.
Public Function PageLogo(ByVal pg As Object) As String
    Dim b As Object, v As Variant, c As Variant
    If Not pg.Exists("logo") Then Exit Function
    For Each b In pg("blocks")
        If TypeName(b) = "Collection" Then
            For Each v In b
                If IsLogoText(LineText(v)) Then PageLogo = LineText(v): Exit Function
            Next v
        ElseIf b.Exists("table") Then
            For Each v In b("table")
                For Each c In v
                    If IsLogoText(CStr(c)) Then PageLogo = c: Exit Function
                Next c
            Next v
        End If
    Next b
End Function

Private Function LineText(ByVal ln As Variant) As String
    If IsObject(ln) Then LineText = ln("text") Else LineText = ln
End Function

' "{a/b}" -> a, or b in a proposal.
Private Function PickText(ByVal s As String, ByVal isProposal As Boolean) As String
    Dim i As Long, j As Long, m As Long
    i = InStr(s, "{")
    Do While i > 0
        j = InStr(i, s, "}")
        m = InStr(i, s, "/")
        If isProposal Then
            s = Left$(s, i - 1) & Mid$(s, m + 1, j - m - 1) & Mid$(s, j + 1)
        Else
            s = Left$(s, i - 1) & Mid$(s, i + 1, m - i - 1) & Mid$(s, j + 1)
        End If
        i = InStr(s, "{")
    Loop
    PickText = s
End Function

' Style st with what the page states for all its lines; no spacing of the style between them (FitPage).
Private Sub FormatPage(ByVal r As Range, ByVal pg As Object, ByVal st As Style)
    r.Style = st
    r.ParagraphFormat.Reset
    r.Font.Reset
    With r.ParagraphFormat
        .SpaceBefore = 0
        .SpaceAfter = 0
        .LeftIndent = 0
        .FirstLineIndent = 0
        .Alignment = AlignOf(PStr(pg, "align", "center"))
    End With
    SetLineSpacing r.ParagraphFormat, PNum(pg, "lineSpacing", 1)
    FormatFont r, pg
End Sub

' Direct size and bold, only where the data states them.
Private Sub FormatFont(ByVal r As Range, ByVal o As Object)
    If o.Exists("size") Then r.Font.Size = o("size")
    If o.Exists("bold") Then r.Font.Bold = o("bold")
End Sub

Private Sub ThinLine(ByVal pf As ParagraphFormat)
    pf.LineSpacingRule = wdLineSpaceExactly
    pf.LineSpacing = 1
End Sub

Private Sub FormatLine(ByVal doc As Document, ByVal r As Range, ByVal ln As Object, ByVal pg As Object, _
                       ByVal onCover As Boolean)
    If PBool(ln, "title", False) Then
        r.Font.Reset
        ApplyNonChapterTitle r.Paragraphs(1), False
        r.ParagraphFormat.SpaceAfter = 0
        r.ParagraphFormat.PageBreakBefore = False        ' the page's first line has the break
    ElseIf onCover And Left$(LCase$(ln("text")), 6) = "[judul" Then
        FormatPage r, pg, doc.Styles(ST_COVER)
    End If
    FormatFont r, ln
    If ln.Exists("align") Then r.ParagraphFormat.Alignment = AlignOf(ln("align"))
    If ln.Exists("height") Then
        r.ParagraphFormat.LineSpacingRule = wdLineSpaceAtLeast      ' a picture this high fits without moving
        r.ParagraphFormat.LineSpacing = CmToPt(ln("height")) + 4    ' the lines below it
    End If
End Sub

Private Sub FormatFields(ByVal r As Range, ByVal b As Object)
    Dim row As Variant, w As Single, x As Single, indent As Single
    For Each row In b("fields")
        x = TextWidth(CStr(row(1)), r.Font.Size)
        If UCase$(row(1)) = row(1) Then x = 1.3 * x
        If x + 3 > w Then w = x + 3
    Next row
    indent = CmToPt(PNum(b, "indent", 0))
    FormatFont r, b
    With r.ParagraphFormat
        .Alignment = wdAlignParagraphLeft
        .LeftIndent = indent + w + FIELD_GAP
        .FirstLineIndent = -(w + FIELD_GAP)
        .TabStops.ClearAll
        .TabStops.Add indent + w
    End With
End Sub

' The table's rows as arrays of cell texts. A row with room to sign below its headings becomes two rows, so
' the names stand side by side also when one heading is longer.
Private Function TableRows(ByVal src As Object, ByVal isProposal As Boolean) As Collection
    Dim c As New Collection, row As Variant, up() As String, lo() As String, i As Long, p As Long, s As String
    Dim split2 As Boolean
    For Each row In src
        ReDim up(1 To row.Count): ReDim lo(1 To row.Count)
        split2 = False
        For i = 1 To row.Count
            s = PickText(Replace(CStr(row(i)), vbCr, ""), isProposal)
            p = InStr(s, vbLf & vbLf)
            If p > 0 Then split2 = True
            If p = 0 And Left$(s, 1) <> vbLf Then p = Len(s) + 1
            If p = 0 Then lo(i) = s Else up(i) = Left$(s, p - 1): lo(i) = Mid$(s, p + 1)
        Next i
        If split2 Then
            c.Add up
            c.Add lo
        Else
            For i = 1 To row.Count
                up(i) = up(i) & lo(i)
            Next i
            c.Add up
        End If
    Next row
    Set TableRows = c
End Function

' Turns the tab-separated paragraphs r into the table of block b; returns the rows with room to sign and
' adds the paragraphs that need it to signs, a logo placeholder to logos.
Private Function FillTable(ByVal r As Range, ByVal b As Object, ByVal rows As Collection, ByVal signs As Collection, _
                           ByVal logos As Collection) As Long
    Dim t As Table, i As Long, c As Long, k As Long, n As Long, cols As Long, parts() As String, cellText As String
    Dim row As Variant, isSign As Boolean, rowSigns As Boolean, border As Boolean, at As Collection, v As Variant
    Dim afterSign As Boolean
    cols = UBound(rows(1))
    border = PBool(b, "border", False)
    If cols = 1 Then Err.Raise 5, "FillTable", "one column"
    Set t = r.ConvertToTable(Separator:=wdSeparateByTabs, NumRows:=rows.Count, NumColumns:=cols, AutoFit:=False)
    t.Borders.Enable = border
    If Not border Then t.LeftPadding = 0
    t.AllowAutoFit = False
    t.PreferredWidthType = wdPreferredWidthPercent
    t.PreferredWidth = 100
    t.rows.AllowBreakAcrossPages = False
    FormatFont t.Range, b
    If b.Exists("align") Then
        If Not IsObject(b("align")) Then t.Range.ParagraphFormat.Alignment = AlignOf(b("align"))
    End If
    If b.Exists("rowHeight") Then
        t.rows.HeightRule = wdRowHeightAtLeast
        t.rows.Height = CmToPt(b("rowHeight"))
        t.Range.Cells.VerticalAlignment = wdCellAlignVerticalCenter
        If Not border Then t.BottomPadding = LIST_PADDING
    End If
    For c = 1 To cols
        t.Columns(c).PreferredWidthType = wdPreferredWidthPercent
        If b.Exists("widths") Then t.Columns(c).PreferredWidth = b("widths")(c) Else t.Columns(c).PreferredWidth = 100 / cols
    Next c
    For Each row In rows
        i = i + 1
        afterSign = rowSigns
        rowSigns = False
        For c = 1 To cols
            If Len(row(c)) > 0 Then
                parts = Split(row(c), vbLf)
                cellText = ""
                isSign = False
                n = 0
                Set at = New Collection
                For k = 0 To UBound(parts)
                    If Len(parts(k)) = 0 Then
                        isSign = True
                    Else
                        n = n + 1
                        cellText = cellText & IIf(n > 1, vbCr, "") & parts(k)
                        If isSign Then at.Add n
                        isSign = False
                    End If
                Next k
                With t.Cell(i, c).Range
                    .Text = cellText
                    If IsLogoText(cellText) Then logos.Add .Paragraphs(1).Range
                    If afterSign Then .Paragraphs(1).Format.SpaceBefore = ROW_GAP
                    ' beside a cell of several lines a number or a role stands at its first line
                    If Not border And (InStr(row(c), vbLf) > 0 Or (c = 1 And InStr(Join(row, ""), vbLf) > 0)) Then
                        .Cells.VerticalAlignment = wdCellAlignVerticalTop
                    End If
                    If IsObject(ProfileGet(b, "align")) Then .ParagraphFormat.Alignment = AlignOf(b("align")(c))
                    For Each v In at
                        signs.Add .Paragraphs(v).Range
                        rowSigns = True
                    Next v
                End With
            End If
        Next c
        If rowSigns Then FillTable = FillTable + 1
    Next row
    If PBool(b, "header", False) Then
        t.rows(1).Range.Font.Bold = True
        t.rows(1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
    End If
End Function

' Shares the free height of the page out between the blocks. One measurement: where the empty paragraph
' after the page lies. Room for a longer title (two more lines) stays free.
Private Sub FitPage(ByVal doc As Document, ByVal para As Paragraph, ByVal p0 As Long, ByRef firstOf() As Range, _
                    ByRef lastOf() As Range, ByRef tabs() As Boolean, ByRef weight() As Double, _
                    ByVal signs As Collection, ByVal signRows As Long, ByVal titleSize As Single, ByVal isApproval As Boolean)
    Dim free As Single, gap As Single, room As Single, total As Double, need As Single, k As Long, r As Variant
    Dim y As Single, reserve As Single
    For Each r In signs
        r.ParagraphFormat.SpaceBefore = SIGN_ROOM
    Next r
    For k = 2 To UBound(weight)
        total = total + weight(k)
    Next k
    ThinLine para.Range.ParagraphFormat
    y = para.Range.Information(wdVerticalPositionRelativeToPage)
    With para.Range.Sections(1).PageSetup
        free = .PageHeight - .BottomMargin - y
        If para.Range.Information(wdActiveEndPageNumber) > doc.Range(p0, p0).Information(wdActiveEndPageNumber) Then
            free = .TopMargin - y
        End If
    End With
    para.Reset
    free = free - 1.2 * para.Range.ParagraphFormat.LineSpacing      ' para may have to stay on this page

    room = SIGN_ROOM
    need = GAP_MIN * total - free
    If need > 0 And signRows > 0 Then
        room = SIGN_ROOM - need / signRows
        If room < SIGN_MIN Then room = SIGN_MIN
        For Each r In signs
            r.ParagraphFormat.SpaceBefore = room
        Next r
        free = free + (SIGN_ROOM - room) * signRows
    End If
    reserve = 2 * 1.2 * titleSize
    If free - reserve > GAP_MIN * total Then free = free - reserve Else If free > GAP_MIN * total Then free = GAP_MIN * total
    If free <= 0 Or total = 0 Then Exit Sub
    gap = free / total
    If isApproval And gap > APPROVAL_GAP_MAX Then gap = APPROVAL_GAP_MAX
    For k = 2 To UBound(weight)
        If tabs(k - 1) Then
            firstOf(k).Paragraphs(1).Format.SpaceBefore = firstOf(k).Paragraphs(1).Format.SpaceBefore + gap * weight(k)
        Else
            lastOf(k - 1).Paragraphs(lastOf(k - 1).Paragraphs.Count).Format.SpaceAfter = gap * weight(k)
        End If
    Next k
End Sub
