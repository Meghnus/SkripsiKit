Attribute VB_Name = "modSpike2"
Option Explicit

' EYD checker, Spike 2 probe (Task 2): right-click menus from customUI14. NOT product code: the findings
' live in docs/research/eyd/spikes/spike-2-klik-kanan.md and the product modules are written later from them.
'
' The probe template carries src/ribbon/customUI.xml as the 2006/01 part (onLoad SK_RibbonOnLoad) and,
' in the full variant, probes/spike2.xml as the 2009/07 part (same ribbon, onLoad Spike2_OnLoad14, plus a
' contextMenus block). The SK_* subs below are stubs for the product ribbon callbacks: every label is
' "P:" & control id, so the ribbon of both variants can be compared item by item (UIA names) and the
' log shows which onLoad Word called (question 4).
'
' Context-menu buttons: Spike2_GetLabel returns "SK<menu> #<call count> <word at the selection>" and
' Spike2_GetVisible returns mVisible. WindowBeforeRightClick (clsSpike2Events) logs every right-click
' and, when the driver switches mInvalidate on, calls IRibbonUI.InvalidateControl for our ids (question 3).
' Every callback runs under On Error Resume Next: a run-time error in a ribbon callback would show a
' modal VBA dialog in the visible Word and block COM.

Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long

Private Const OUR_IDS As String = "skSpell1 skSpell2 skText1 skText2 skTable1 skTable2 skHeading1 skHeading2 " & _
                                  "skList1 skList2 skFootnotes1 skFootnotes2 skFootnote1 skFootnote2"

Private mLog As String
Private mPending As String            ' lines logged before Spike2_Start set the log path (onLoad)
Private mRibbon14 As Object           ' IRibbonUI of the 2009/07 part (late-bound: no Office reference)
Private mRibbon06 As Object           ' IRibbonUI of the 2006/01 part
Private mEvents As clsSpike2Events
Private mVisible As Boolean
Private mInvalidate As Boolean
Private mOnLoad14 As Long
Private mOnLoad06 As Long
Private mLabelCalls As Long
Private mVisibleCalls As Long
Private mRibbonLabels As Long
Private mRClicks As Long
Private mActions As Long

' ---- helpers ---------------------------------------------------------------------------------

Private Function Ticks() As Double
    Dim v As Long
    v = GetTickCount()
    If v < 0 Then Ticks = v + 4294967296# Else Ticks = v
End Function

Private Sub LogLine(ByVal s As String)
    Dim f As Integer
    On Error Resume Next
    s = Format$(Ticks(), "0") & " " & s
    If Len(mLog) = 0 Then
        mPending = mPending & s & vbLf
        Exit Sub
    End If
    f = FreeFile
    Open mLog For Append As #f
    Print #f, s
    Close #f
End Sub

Private Function Clean(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If AscW(ch) < 33 Or AscW(ch) > 126 Then
            If Len(out) > 0 And Right$(out, 1) <> "_" Then out = out & "_"
        Else
            out = out & ch
        End If
    Next i
    If Right$(out, 1) = "_" Then out = Left$(out, Len(out) - 1)
    Clean = out
End Function

Private Function SelWord() As String
    Dim r As Range
    On Error Resume Next
    Set r = Selection.Range.Duplicate
    If r.Start = r.End Then r.Expand 2              ' wdWord
    SelWord = Clean(r.Text)
    If Len(SelWord) = 0 Then SelWord = "-"
End Function

' ---- driver entry points ---------------------------------------------------------------------

Public Function Spike2_CompileCheck() As String
    Dim c As clsSpike2Events
    Set c = New clsSpike2Events
    Set c = Nothing
    Spike2_CompileCheck = "ok"
End Function

Public Function Spike2_Start(ByVal logPath As String) As String
    Dim f As Integer
    On Error Resume Next
    mLog = logPath
    If Len(mPending) > 0 Then
        f = FreeFile
        Open mLog For Append As #f
        Print #f, Left$(mPending, Len(mPending) - 1)
        Close #f
        mPending = vbNullString
    End If
    mVisible = True
    mInvalidate = False
    Set mEvents = New clsSpike2Events
    Set mEvents.App = Application
    LogLine "start " & Spike2_State()
    Spike2_Start = Spike2_State()
End Function

Public Sub Spike2_Stop()
    On Error Resume Next
    If Not mEvents Is Nothing Then Set mEvents.App = Nothing
    Set mEvents = Nothing
    LogLine "stop " & Spike2_State()
    Set mRibbon14 = Nothing
    Set mRibbon06 = Nothing
    mLog = vbNullString
End Sub

Public Function Spike2_State() As String
    Spike2_State = "onload14=" & mOnLoad14 & " onload06=" & mOnLoad06 & " labels=" & mLabelCalls & _
                   " visibles=" & mVisibleCalls & " ribbonlabels=" & mRibbonLabels & " rclicks=" & mRClicks & _
                   " actions=" & mActions & " visible=" & mVisible & " invalidate=" & mInvalidate
End Function

Public Function Spike2_SetMode(ByVal visible As Variant, ByVal invalidate As Variant) As String
    mVisible = CBool(visible)
    mInvalidate = CBool(invalidate)
    LogLine "mode visible=" & mVisible & " invalidate=" & mInvalidate
    Spike2_SetMode = Spike2_State()
End Function

' Selects the probe tab without input: IRibbonUI.ActivateTab (Office 2010+, late-bound).
Public Function Spike2_ActivateTab() As String
    Dim rb As Object
    On Error GoTo fail
    If Not mRibbon14 Is Nothing Then Set rb = mRibbon14 Else Set rb = mRibbon06
    If rb Is Nothing Then Spike2_ActivateTab = "no ribbon object": Exit Function
    rb.ActivateTab "skTab"
    Spike2_ActivateTab = "ok"
    Exit Function
fail:
    Spike2_ActivateTab = "error " & Err.Number & " " & Err.Description
End Function

' Screen position of the first whole-word match of w in story (1 main text, 2 footnotes; 99 = the
' reference mark of footnote 1, w ignored), after ScrollIntoView: "left top width height start intable".
Public Function Spike2_PointOf(ByVal w As String, ByVal story As Long) As String
    Dim r As Range, l As Long, t As Long, wd As Long, h As Long
    On Error GoTo fail
    If story = 99 Then
        Set r = ActiveDocument.Footnotes(1).Reference
        GoTo found
    End If
    Set r = ActiveDocument.StoryRanges(story).Duplicate
    With r.Find
        .ClearFormatting
        .Text = w
        .MatchCase = True
        .MatchWholeWord = True
        .MatchWildcards = False
        .Forward = True
        .Wrap = 0                                   ' wdFindStop
        .Format = False
    End With
    If Not r.Find.Execute Then Spike2_PointOf = "notfound": Exit Function
found:
    ActiveWindow.ScrollIntoView r, True
    DoEvents
    ActiveWindow.GetPoint l, t, wd, h, r
    Spike2_PointOf = l & " " & t & " " & wd & " " & h & " " & r.Start & " " & CLng(r.Information(12))
    Exit Function
fail:
    Spike2_PointOf = "error " & Err.Number & " " & Err.Description
End Function

' ---- events ----------------------------------------------------------------------------------

Public Sub Spike2_OnRightClick(ByVal Sel As Selection)
    Dim ids() As String, i As Long, n As Long
    On Error Resume Next
    mRClicks = mRClicks + 1
    LogLine "rclick n=" & mRClicks & " word=" & SelWord() & " story=" & Sel.StoryType & " start=" & Sel.Start
    If mInvalidate And Not mRibbon14 Is Nothing Then
        ids = Split(OUR_IDS, " ")
        For i = LBound(ids) To UBound(ids)
            Err.Clear
            mRibbon14.InvalidateControl ids(i)
            If Err.Number = 0 Then n = n + 1
        Next i
        LogLine "invalidated n=" & n
    End If
End Sub

' ---- 2009/07 part callbacks ------------------------------------------------------------------

Public Sub Spike2_OnLoad14(ByVal ribbon As Object)
    On Error Resume Next
    Set mRibbon14 = ribbon
    mOnLoad14 = mOnLoad14 + 1
    LogLine "onload14 n=" & mOnLoad14
End Sub

Public Sub Spike2_GetLabel(ByVal control As Object, ByRef label)
    Dim w As String
    On Error Resume Next
    mLabelCalls = mLabelCalls + 1
    w = SelWord()
    label = "SK" & control.Tag & " #" & mLabelCalls & " " & w
    LogLine "getlabel id=" & control.ID & " n=" & mLabelCalls & " word=" & w
End Sub

Public Sub Spike2_GetVisible(ByVal control As Object, ByRef visible)
    On Error Resume Next
    mVisibleCalls = mVisibleCalls + 1
    visible = mVisible
    LogLine "getvisible id=" & control.ID & " n=" & mVisibleCalls & " v=" & mVisible
End Sub

Public Sub Spike2_OnAction(ByVal control As Object)
    On Error Resume Next
    mActions = mActions + 1
    LogLine "action id=" & control.ID
End Sub

' ---- 2006/01 part: stubs for the product ribbon callbacks (src/ribbon/customUI.xml) ------------

Public Sub SK_RibbonOnLoad(ByVal ribbon As Object)
    On Error Resume Next
    Set mRibbon06 = ribbon
    mOnLoad06 = mOnLoad06 + 1
    LogLine "onload06 n=" & mOnLoad06
End Sub

Public Sub SK_GetLabel(ByVal control As Object, ByRef label)
    On Error Resume Next
    mRibbonLabels = mRibbonLabels + 1
    label = "P:" & control.ID
    LogLine "rlabel id=" & control.ID
End Sub

Public Sub SK_GetScreentip(ByVal control As Object, ByRef screentip)
    On Error Resume Next
    screentip = "P tip " & control.ID
End Sub

Public Sub SK_GetTitle(ByVal control As Object, ByRef title)
    On Error Resume Next
    title = "P:" & control.ID
End Sub

Public Sub SK_OnAction(ByVal control As Object)
    On Error Resume Next
    LogLine "raction id=" & control.ID
End Sub

Public Sub SK_OnToggle(ByVal control As Object, ByVal pressed As Boolean)
    On Error Resume Next
    LogLine "rtoggle id=" & control.ID
End Sub

Public Sub SK_GetEnabledPressed(ByVal control As Object, ByRef returnedVal)
    returnedVal = False
End Sub

Public Sub SK_GetKeysPressed(ByVal control As Object, ByRef returnedVal)
    returnedVal = False
End Sub

Public Sub SK_OnKeysToggle(ByVal control As Object, ByVal pressed As Boolean)
    On Error Resume Next
    LogLine "rtoggle id=" & control.ID
End Sub

Public Sub SK_OnFind(ByVal control As Object, ByVal text As String)
    On Error Resume Next
    LogLine "rfind id=" & control.ID
End Sub

Public Sub SK_GetFindText(ByVal control As Object, ByRef text)
    text = vbNullString
End Sub

Public Sub SK_GetLangPressed(ByVal control As Object, ByRef returnedVal)
    returnedVal = False
End Sub

Public Sub SK_OnLangToggle(ByVal control As Object, ByVal pressed As Boolean)
    On Error Resume Next
    LogLine "rtoggle id=" & control.ID
End Sub
