Attribute VB_Name = "modBagan"
Option Explicit

' Bagan & Jadwal (owner request "buatkan ketiganya"): three inserts for proposals and theses.
'   chart.gantt  Tabel Jadwal: a schedule table (No | Kegiatan | Bulan ke- 1..n) with its caption
'                above, through frmGantt (SK_InsertGantt is the form action and the test hook)
'   chart.shade  Arsir Sel Jadwal: grey fill on the selected cells, again to remove it
'   chart.flow   Bagan Alur: a SmartArt Vertical Process (alur penelitian / kerangka berpikir)
'   chart.org    Struktur Organisasi: a SmartArt Organization Chart (panitia, organisasi)
' A diagram sits inline in its own "SK Gambar" paragraph with a "Bagan" caption below it
' (captions.labels.chart, default Bagan). Placeholder texts come from the language tables, in the
' document's language (DocT), like the caption labels.

Private Const SA_FLOW As String = "urn:microsoft.com/office/officeart/2005/8/layout/process2"
Private Const SA_ORG As String = "urn:microsoft.com/office/officeart/2005/8/layout/orgChart1"
' Office enums (late-bound: the project carries no Office library reference, see build.py)
Private Const NODE_CHILD As Long = 1            ' msoSmartArtNodeDefault: on a top node, a node below it
Private Const NODE_AFTER As Long = 2            ' msoSmartArtNodeAfter
Private Const NODE_DEFAULT As Long = 1          ' msoSmartArtNodeTypeDefault
Private Const NODE_ASSISTANT As Long = 2        ' msoSmartArtNodeTypeAssistant

Public Const GANTT_MAX_ROWS As Long = 50
Public Const GANTT_MAX_PERIODS As Long = 24

' ---- Tabel Jadwal -------------------------------------------------------------------------------

' "" when the form's numbers are usable, else the message to show.
Public Function GanttInputError(ByVal rowsText As String, ByVal periodsText As String) As String
    If Not WholeIn(rowsText, 1, GANTT_MAX_ROWS) Then
        GanttInputError = T("msg.gantt.badRows", GANTT_MAX_ROWS)
    ElseIf Not WholeIn(periodsText, 1, GANTT_MAX_PERIODS) Then
        GanttInputError = T("msg.gantt.badPeriods", GANTT_MAX_PERIODS)
    End If
End Function

Public Function SK_GanttInputError(ByVal rowsText As String, ByVal periodsText As String) As String
    SK_GanttInputError = GanttInputError(rowsText, periodsText)
End Function

Private Function WholeIn(ByVal s As String, ByVal lo As Long, ByVal hi As Long) As Boolean
    Dim i As Long
    s = Trim$(s)
    If Len(s) = 0 Or Len(s) > 4 Then Exit Function
    For i = 1 To Len(s)
        If Not Mid$(s, i, 1) Like "[0-9]" Then Exit Function
    Next i
    WholeIn = (CLng(s) >= lo And CLng(s) <= hi)
End Function

' Width between the margins of the section that holds the range, in points.
Private Function TextWidth(ByVal r As Range) As Single
    With r.Sections(1).PageSetup
        TextWidth = .PageWidth - .LeftMargin - .RightMargin - .Gutter
    End With
End Function

' The paragraph that receives an insert: the caret's own when it is blank, else a new one after it.
Private Function TargetPara() As Paragraph
    Dim para As Paragraph
    Set para = Selection.Paragraphs(1)
    If IsBlankPara(para) Then
        para.Range.ListFormat.RemoveNumbers
        para.Format.PageBreakBefore = False
    Else
        Set para = NewParaAfter(para)
    End If
    Set TargetPara = para
End Function

' unit: "month" or "week". The table: two header rows ("No", "Kegiatan", "Bulan ke-" over the
' period numbers; repeated on every page), then one numbered row per activity. Caption above.
Public Sub InsertGantt(ByVal doc As Document, ByVal rows As Long, ByVal unit As String, ByVal periods As Long)
    Dim para As Paragraph, tbl As Table, w As Single, wNo As Single, wAct As Single, wPer As Single
    Dim i As Long, c As Long, numSize As Single
    Set para = TargetPara()
    para.Style = doc.Styles(ST_TABLE)
    para.Reset
    Set tbl = doc.Tables.Add(para.Range, rows + 2, periods + 2)
    tbl.Range.Style = doc.Styles(ST_TABLE)
    tbl.Borders.Enable = True
    tbl.AllowAutoFit = False
    tbl.LeftPadding = CentimetersToPoints(0.1)
    tbl.RightPadding = CentimetersToPoints(0.1)
    tbl.Rows.AllowBreakAcrossPages = False
    ' widths: No 1 cm, a period at most 1.5 cm, Kegiatan at least 3.5 cm, the whole table between the margins
    w = TextWidth(tbl.Range)
    wNo = CentimetersToPoints(1)
    wAct = w - wNo - periods * CentimetersToPoints(1.5)
    If wAct < CentimetersToPoints(3.5) Then wAct = CentimetersToPoints(3.5)
    wPer = (w - wNo - wAct) / periods
    tbl.Columns(1).Width = wNo
    tbl.Columns(2).Width = wAct
    For c = 3 To periods + 2
        tbl.Columns(c).Width = wPer
    Next c
    tbl.Rows(1).HeadingFormat = True
    tbl.Rows(2).HeadingFormat = True
    tbl.Rows(1).Range.Font.Bold = True
    tbl.Rows(2).Range.Font.Bold = True
    tbl.Rows(1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
    tbl.Rows(2).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
    tbl.Rows(1).Cells.VerticalAlignment = wdCellAlignVerticalCenter
    tbl.Columns(1).Select
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    ' narrow period columns: smaller numbers, so "12" does not wrap
    numSize = doc.Styles(ST_TABLE).Font.Size
    If wPer < CentimetersToPoints(0.75) And numSize > 9 Then numSize = 9
    If wPer < CentimetersToPoints(0.55) And numSize > 8 Then numSize = 8
    For c = 1 To periods
        tbl.Cell(2, c + 2).Range.Text = CStr(c)
        tbl.Cell(2, c + 2).Range.Font.Size = numSize
    Next c
    For i = 1 To rows
        tbl.Cell(i + 2, 1).Range.Text = CStr(i)
        tbl.Cell(i + 2, 2).Range.Text = DocT(doc, "content.gantt.item", i)
    Next i
    ' merged header cells last (rows and columns cannot be addressed one by one after that)
    tbl.Cell(1, 1).Merge tbl.Cell(2, 1)
    tbl.Cell(1, 2).Merge tbl.Cell(2, 2)
    If periods > 1 Then tbl.Cell(1, 3).Merge tbl.Cell(1, periods + 2)
    tbl.Cell(1, 1).Range.Text = DocT(doc, "content.gantt.no")
    tbl.Cell(1, 2).Range.Text = DocT(doc, "content.gantt.activity")
    If unit = "week" Then
        tbl.Cell(1, 3).Range.Text = DocT(doc, "content.gantt.week")
    Else
        tbl.Cell(1, 3).Range.Text = DocT(doc, "content.gantt.month")
    End If
    tbl.Cell(1, 1).VerticalAlignment = wdCellAlignVerticalCenter
    tbl.Cell(1, 2).VerticalAlignment = wdCellAlignVerticalCenter
    ' the caption above the table, numbered like every table caption (InsertCaption splits the
    ' table at its first row, which leaves the caption paragraph right above it)
    tbl.Cell(1, 1).Range.Select
    Selection.Collapse wdCollapseStart
    InsertCaption "table"
End Sub

' Form action and test hook: same order as SK_Run (styles first, then one undo record).
Public Function SK_InsertGantt(ByVal rows As Long, ByVal unit As String, ByVal periods As Long) As Boolean
    Dim doc As Document, undoOpen As Boolean, codesHidden As Boolean, lErrNum As Long, sErrDesc As String
    On Error GoTo Fail
    Set doc = ActiveDocument
    If Not InsertPlaceOk() Then Exit Function
    If Len(GanttInputError(CStr(rows), CStr(periods))) > 0 Then Exit Function
    codesHidden = HideFieldCodes()
    EnsureStyles doc
    undoOpen = BeginUndo("chart.gantt")
    InsertGantt doc, rows, unit, periods
    SK_InsertGantt = True
Done:
    On Error Resume Next
    If undoOpen Then EndUndo
    RestoreFieldCodes codesHidden
    Exit Function
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR action=chart.gantt err=" & lErrNum & " " & sErrDesc
    Notify T("msg.err.chart", sErrDesc, SK_HomeDir()), True
    Resume Done
End Function

' Diagrams and tables go into body text, outside any table.
Private Function InsertPlaceOk() As Boolean
    If Selection.StoryType <> wdMainTextStory Then
        Notify T("msg.doc.notBody")
    ElseIf Selection.Information(wdWithInTable) Then
        Notify T("msg.chart.inTable")
    Else
        InsertPlaceOk = True
    End If
End Function

' Arsir Sel Jadwal: grey fill on the selected cells; when all of them are grey already, the fill goes.
Public Sub ToggleCellShade()
    Dim cl As Cell, allGrey As Boolean
    If Not Selection.Information(wdWithInTable) Then
        Notify T("msg.chart.notInTable")
        Exit Sub
    End If
    allGrey = True
    For Each cl In Selection.Cells
        If cl.Shading.BackgroundPatternColor <> wdColorGray25 Then allGrey = False: Exit For
    Next cl
    For Each cl In Selection.Cells
        If allGrey Then
            cl.Shading.BackgroundPatternColor = wdColorAutomatic
        Else
            cl.Shading.BackgroundPatternColor = wdColorGray25
        End If
    Next cl
End Sub

' ---- Bagan (SmartArt) --------------------------------------------------------------------------

Public Function ChartLabel(ByVal p As Object) As String
    ChartLabel = PStr(p, "captions.labels.chart", "Bagan")
End Function

' kind: "flow" or "org". Inline SmartArt in an "SK Gambar" paragraph, caption "Bagan n" below.
Public Sub InsertChart(ByVal kind As String)
    ' late-bound: SmartArt types live in the Office library, which the project does not reference
    Dim doc As Document, para As Paragraph, shp As Object, lay As Object, w As Single, app As Object, ils As Object
    If Not InsertPlaceOk() Then Exit Sub
    Set doc = ActiveDocument
    gStep = "chart.para"
    Set para = TargetPara()
    para.Style = doc.Styles(ST_PICTURE)
    para.Reset
    w = TextWidth(para.Range)
    gStep = "chart.smartart"
    Set app = Application
    If kind = "org" Then
        Set lay = app.SmartArtLayouts(SA_ORG)
    Else
        Set lay = app.SmartArtLayouts(SA_FLOW)
    End If
    Set ils = doc.InlineShapes
    Set shp = ils.AddSmartArt(lay, doc.Range(para.Range.Start, para.Range.Start))
    shp.LockAspectRatio = 0                     ' msoFalse: width and height are set separately
    If kind = "org" Then
        FillOrgChart shp.SmartArt, Split(DocT(doc, "content.chart.orgNodes"), "|")
        shp.Width = w
        shp.Height = CentimetersToPoints(8)
    Else
        FillFlowChart shp.SmartArt, Split(DocT(doc, "content.chart.flowNodes"), "|")
        shp.Width = IIf(w < CentimetersToPoints(10), w, CentimetersToPoints(10))
        shp.Height = CentimetersToPoints(11)
    End If
    SetChartFont shp.SmartArt, doc.Styles(wdStyleNormal).Font.Name
    gStep = "chart.caption"
    doc.Range(para.Range.Start, para.Range.Start).Select
    InsertCaption "custom", ChartLabel(GetDocProfile(doc))
End Sub

' A process diagram: exactly one node per step, in order.
Private Sub FillFlowChart(ByVal sa As Object, ByVal steps As Variant)
    Dim i As Long
    Do While sa.AllNodes.Count > UBound(steps) + 1
        sa.AllNodes(sa.AllNodes.Count).Delete
    Loop
    Do While sa.AllNodes.Count < UBound(steps) + 1
        sa.AllNodes.Add
    Loop
    For i = 0 To UBound(steps)
        sa.AllNodes(i + 1).TextFrame2.TextRange.Text = steps(i)
    Next i
End Sub

' Organisation chart: names(0) heads it, names(1) and names(2) are its assistants (Sekretaris,
' Bendahara), every further name is a unit below it.
Private Sub FillOrgChart(ByVal sa As Object, ByVal names As Variant)
    Dim root As Object, nd As Object, i As Long
    Do While sa.AllNodes.Count > 1
        sa.AllNodes(sa.AllNodes.Count).Delete
    Loop
    Set root = sa.AllNodes(1)
    root.TextFrame2.TextRange.Text = names(0)
    For i = 1 To UBound(names)
        If i <= 2 Then
            Set nd = root.AddNode(NODE_CHILD, NODE_ASSISTANT)
        ElseIf i = 3 Then
            Set nd = root.AddNode(NODE_CHILD, NODE_DEFAULT)
        Else
            Set nd = nd.AddNode(NODE_AFTER, NODE_DEFAULT)     ' next to the previous unit, same level
        End If
        nd.TextFrame2.TextRange.Text = names(i)
    Next i
End Sub

Private Sub SetChartFont(ByVal sa As Object, ByVal fontName As String)
    Dim i As Long
    On Error Resume Next
    For i = 1 To sa.AllNodes.Count
        sa.AllNodes(i).TextFrame2.TextRange.Font.Name = fontName
    Next i
End Sub

' Test hook: the node texts of the n-th inline SmartArt in the active document ("|" separated),
' each prefixed with its level and "a" for an assistant: "1:Ketua|2a:Sekretaris|2:Koordinator Acara".
Public Function SK_ChartNodes(ByVal n As Long) As String
    Dim sa As Object, i As Long, nd As Object, s As String, k As Long, shp As Object
    For Each shp In ActiveDocument.InlineShapes
        If shp.HasSmartArt <> 0 Then
            k = k + 1
            If k = n Then Set sa = shp.SmartArt: Exit For
        End If
    Next shp
    If sa Is Nothing Then Exit Function
    For i = 1 To sa.AllNodes.Count
        Set nd = sa.AllNodes(i)
        s = s & IIf(i > 1, "|", "") & nd.Level & IIf(nd.Type = NODE_ASSISTANT, "a", "") & ":" & _
            nd.TextFrame2.TextRange.Text
    Next i
    SK_ChartNodes = s
End Function
