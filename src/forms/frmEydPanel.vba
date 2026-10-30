Option Explicit

' Task 31: the EYD findings panel (spec 3.2). Modeless, at the right edge of Word's window, movable;
' modEydUI opens, places, refreshes and closes it (EydOpenPanel, EydPanelChanged, EydClosePanel). It lists
' the findings of the active document's model; it never reads the document text itself.
'   lblSummary   the count per group; or a block of "Terapkan semua yang aman" (R2), the confirm text, or
'                the result of the last run in front of the counts
'   cboGroup     filter: "Semua (n)", then "<group> (n)"; hidden second column: the group key ("" = all)
'   lstFindings  quote (at most 40 chars) | suggestion (the bubble's text: "Hapus" for "") | category |
'                hidden finding id. A click selects the finding's text and shows the bubble on it.
'   row buttons  Terapkan, Abaikan, Abaikan semua, Lihat di KBBI, Kaidah EYD, Matikan aturan ini, Tambah ke
'                kamus saya: through the bubble's own actions (EydPanelAct); shown only when they apply
'   btnApplySafe "Terapkan semua yang aman (n)", hidden below Word 2010 (P13): ApplySafeAllowed (2
'                arguments; the Track Changes question is SK_EYD_ApplySafe's own), then the confirm mode:
'                the same list shows SK_EYD_SafeList, with chkTrack, btnConfirm "Terapkan (n)", btnCancel
'   chkLiveDoc   EydLiveFor (P1); a click runs eyd.toggleLiveDoc; disabled while eyd.live is off
'   lblProfile   the rules the campus profile lowered (P3); hidden when none
' MSForms raises Change / Click for changes made by code too: mFilling makes those handlers do nothing.

Private mFilling As Boolean     ' the code fills or selects: the change handlers do nothing
Private mConfirm As Boolean     ' confirm mode: the list holds SK_EYD_SafeList
Private mDocKey As String       ' the document (FullName) the confirm list belongs to
Private mNote As String         ' shown once in front of the counts (the result of the last run)
Private mGroup As String        ' the group filter ("" = all)

Private Sub UserForm_Initialize()
    ApplyFormCaptions Me
    Me.StartUpPosition = 0                              ' manual: modEydUI places it at Word's right edge
    lstFindings.ColumnCount = 4
    lstFindings.ColumnWidths = "140 pt;100 pt;64 pt;0 pt"
    cboGroup.ColumnCount = 2
    cboGroup.ColumnWidths = "200 pt;0 pt"
    btnApply.Caption = T("form.frmEydBubble.btnApply")  ' the bubble's own texts, one key each
    btnIgnore.Caption = T("form.frmEydBubble.btnIgnore")
    btnIgnoreAll.Caption = T("form.frmEydBubble.btnIgnoreAll")
    btnKbbi.Caption = EydLinkText(T("form.frmEydBubble.lblKbbi"))
    btnRule.Caption = EydLinkText(T("form.frmEydBubble.lblEyd"))
    btnConfirm.Caption = T("eyd.panel.confirm", 0)
    Refill
End Sub

' The list mode, filled from the model of the active document.
Public Sub Refill()
    Dim doc As Document, fs As Collection, f As Variant, counts As Object, groups As Collection, g As Variant
    Dim i As Long, sel As Long, n As Long, s As String, parts As String, k As String
    mFilling = True
    On Error GoTo Fail
    Set doc = EydPanelDoc()
    Set fs = EydPanelFindings(doc)
    Set counts = CreateObject("Scripting.Dictionary")
    For Each f In fs
        k = EydKelompokOf(f)
        counts(k) = counts(k) + 1
    Next f
    Set groups = EydPanelGroups(counts)
    cboGroup.Clear
    cboGroup.AddItem T("eyd.panel.all") & T("eyd.countSuffix", fs.Count)
    cboGroup.List(0, 1) = ""
    For Each g In groups
        cboGroup.AddItem EydGroupName(CStr(g)) & T("eyd.countSuffix", counts(g))
        cboGroup.List(cboGroup.ListCount - 1, 1) = CStr(g)
        If CStr(g) = mGroup Then sel = cboGroup.ListCount - 1
        If Len(parts) > 0 Then parts = parts & ", "
        parts = parts & EydGroupName(CStr(g)) & " " & counts(g)
    Next g
    If sel = 0 Then mGroup = ""
    cboGroup.ListIndex = sel
    FillRows fs
    If Not EydPanelChecked(doc) Then
        s = T("eyd.panel.notChecked")
    ElseIf fs.Count = 0 Then
        s = T("eyd.panel.none")
    Else
        s = T("eyd.panel.summary", fs.Count, parts)
    End If
    If Len(mNote) > 0 Then s = mNote & " " & s
    mNote = ""
    lblSummary.Caption = s
    n = EydSafeCount(doc)
    btnApplySafe.Caption = T("eyd.panel.applySafe", n)
    btnApplySafe.Enabled = (n > 0)
    chkLiveDoc.Value = EydLiveFor(doc)
    chkLiveDoc.Enabled = EydLiveGlobalOn()
    If chkLiveDoc.Enabled Then chkLiveDoc.ControlTipText = "" Else chkLiveDoc.ControlTipText = T("ribbon.tEydLive.screentip")
    lblProfile.Caption = EydPanelProfileText(doc)
    ShowMode False
    GoTo Done
Fail:
    WriteLog "WARN  EYD: panel fill failed (" & Err.Number & " " & Err.Description & ")"
    Resume Done
Done:
    mFilling = False
    ThemeRefit Me                                       ' the flat button faces follow (modTheme)
End Sub

' The rows of fs in the group filter (one array: fast for long lists); no row chosen.
Private Sub FillRows(ByVal fs As Collection)
    Dim f As Variant, n As Long, r As Long, a() As Variant
    For Each f In fs
        If Len(mGroup) = 0 Or EydKelompokOf(f) = mGroup Then n = n + 1
    Next f
    lstFindings.Clear
    If n > 0 Then
        ReDim a(0 To n - 1, 0 To 3)
        For Each f In fs
            If Len(mGroup) = 0 Or EydKelompokOf(f) = mGroup Then
                a(r, 0) = EydShortQuote(CStr(f("teks")))
                a(r, 1) = EydPanelSaran(f)
                a(r, 2) = EydCategoryLabel(CStr(f("kategori")))
                a(r, 3) = CStr(f("id"))
                r = r + 1
            End If
        Next f
        lstFindings.List = a
    End If
    lstFindings.ListIndex = -1
    ShowRowButtons Nothing
End Sub

' The row buttons that apply to finding f (Nothing: none).
Private Sub ShowRowButtons(ByVal f As Object)
    Dim b As Variant
    If f Is Nothing Or mConfirm Then
        For Each b In Array(btnApply, btnIgnore, btnIgnoreAll, btnKbbi, btnRule, btnDisable, btnAddDict)
            b.Visible = False
        Next b
        Exit Sub
    End If
    btnApply.Visible = (EydSaranTexts(f).Count > 0)
    btnIgnore.Visible = True
    btnIgnoreAll.Visible = True
    btnKbbi.Visible = (Len(EydFindingKbbi(f)) > 0)
    btnRule.Visible = (Len(EydFindingEydUrl(f)) > 0)
    btnDisable.Visible = True
    btnAddDict.Visible = EydIsWordRule(UCase$(CStr(f("aturan"))))   ' kamus saya: word findings only
End Sub

' List mode or confirm mode: which controls show.
Private Sub ShowMode(ByVal confirm As Boolean)
    mConfirm = confirm
    cboGroup.Visible = Not confirm
    btnApplySafe.Visible = (Not confirm) And EydWordVersion() >= 14
    btnRecheck.Visible = Not confirm
    btnClose.Visible = Not confirm
    chkLiveDoc.Visible = Not confirm
    lblProfile.Visible = (Not confirm) And Len(lblProfile.Caption) > 0
    chkTrack.Visible = confirm
    btnConfirm.Visible = confirm
    btnCancel.Visible = confirm
    If confirm Then ShowRowButtons Nothing
End Sub

Public Function InConfirm() As Boolean
    InConfirm = mConfirm
End Function

Private Function SelectedId() As String
    If lstFindings.ListIndex < 0 Then Exit Function
    SelectedId = CStr(lstFindings.List(lstFindings.ListIndex, 3))
End Function

Public Sub lstFindings_Click()
    Dim id As String
    If mFilling Then Exit Sub
    id = SelectedId()
    If Len(id) = 0 Then Exit Sub
    If Not EydPanelSelect(id) Then                      ' gone or changed: the list follows the model
        If Not mConfirm Then Refill
        Exit Sub
    End If
    If Not mConfirm Then
        ShowRowButtons EydFinding(id)
        ThemeRefit Me
    End If
End Sub

Private Sub lstFindings_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    lstFindings_Click
End Sub

Public Sub cboGroup_Change()
    If mFilling Then Exit Sub
    If cboGroup.ListIndex < 0 Then Exit Sub
    mGroup = CStr(cboGroup.List(cboGroup.ListIndex, 1))
    Refill
    On Error Resume Next
    lstFindings.SetFocus                                ' the wheel then scrolls the list (modWheel)
End Sub

' P1: the document's own "Periksa saat mengetik" (eyd.toggleLiveDoc); the box then shows EydLiveFor again.
Public Sub chkLiveDoc_Click()
    If mFilling Then Exit Sub
    SK_Run "eyd.toggleLiveDoc"
    mFilling = True
    chkLiveDoc.Value = EydLiveFor(EydPanelDoc())
    mFilling = False
End Sub

Private Sub RowAction(ByVal what As String)
    Dim id As String
    id = SelectedId()
    If Len(id) = 0 Then Exit Sub
    EydPanelAct what, id
    If what <> "kbbi" And what <> "rule" Then Refill
End Sub

Public Sub btnApply_Click()
    RowAction "apply"
End Sub

Public Sub btnIgnore_Click()
    RowAction "ignore"
End Sub

Public Sub btnIgnoreAll_Click()
    RowAction "ignoreAll"
End Sub

Public Sub btnKbbi_Click()
    RowAction "kbbi"
End Sub

Public Sub btnRule_Click()
    RowAction "rule"
End Sub

Public Sub btnDisable_Click()
    RowAction "disable"
End Sub

Public Sub btnAddDict_Click()
    RowAction "dict"
End Sub

' R2: ApplySafeAllowed before the confirm mode (2 arguments: no Track Changes question here); a block shows
' its message in lblSummary and stays in the list mode.
Public Sub btnApplySafe_Click()
    Dim doc As Document, why As String, safe As Object, s As Object, i As Long, r As Long, a() As Variant
    Set doc = EydPanelDoc()
    If doc Is Nothing Then Exit Sub
    If Not ApplySafeAllowed(doc, why) Then
        lblSummary.Caption = why
        Exit Sub
    End If
    Set safe = JsonConverter.ParseJson(SK_EYD_SafeList())
    If safe.Count = 0 Then
        lblSummary.Caption = T("eyd.panel.noSafe")
        Exit Sub
    End If
    mFilling = True
    ReDim a(0 To safe.Count - 1, 0 To 3)
    For i = safe.Count To 1 Step -1                     ' SafeList is in apply order (end to start)
        Set s = safe(i)
        a(r, 0) = EydShortQuote(CStr(s("teks")))
        a(r, 1) = EydSaranText(CStr(s("saran")))
        a(r, 2) = EydCategoryLabel("A")
        a(r, 3) = CStr(s("id"))
        r = r + 1
    Next i
    lstFindings.Clear
    lstFindings.List = a
    lstFindings.ListIndex = -1
    chkTrack.Value = False
    btnConfirm.Caption = T("eyd.panel.confirm", safe.Count)
    lblSummary.Caption = T("eyd.panel.confirmInfo", safe.Count)
    mDocKey = doc.FullName
    ShowMode True
    mFilling = False
    ThemeRefit Me
End Sub

' Terapkan (n): SK_EYD_ApplySafe on the document the list belongs to, as tracked changes when chkTrack is
' ticked; then the list mode with the result in front of the counts.
Public Sub btnConfirm_Click()
    Dim doc As Document, n As Long
    Set doc = EydPanelDoc()
    If Not doc Is Nothing Then
        If doc.FullName = mDocKey Then
            EydHideBubble
            n = SK_EYD_ApplySafe(CBool(chkTrack.Value))
            If n >= 0 Then mNote = T("eyd.panel.applied", n)
        End If
    End If
    Refill
End Sub

Public Sub btnCancel_Click()
    Refill
End Sub

Public Sub btnRecheck_Click()
    SK_Run "eyd.panel"
    Refill
End Sub

Public Sub btnClose_Click()
    EydClosePanel
End Sub

' Test hook (SK_FormProbe "eydpanel:<ops>"): runs ";"-separated operations as the user would (row=<i>,
' btn=<name>, safe, track=<0|1>, confirm, cancel, live, group=<i>), then returns what the form shows (JSON).
Public Function ProbeOps(ByVal ops As String) As String
    Dim op As Variant, k As String, v As String, p As Long
    If Len(ops) > 0 Then
        For Each op In Split(ops, ";")
            p = InStr(op, "=")
            If p > 0 Then
                k = Left$(op, p - 1)
                v = Mid$(op, p + 1)
            Else
                k = CStr(op)
                v = ""
            End If
            Select Case k
                Case "row"
                    mFilling = True
                    lstFindings.ListIndex = CLng(v)
                    mFilling = False
                    lstFindings_Click
                Case "group"
                    mFilling = True
                    cboGroup.ListIndex = CLng(v)
                    mFilling = False
                    cboGroup_Change
                Case "btn": CallByName Me, v & "_Click", VbMethod
                Case "safe": btnApplySafe_Click
                Case "track": chkTrack.Value = (v = "1")
                Case "confirm": btnConfirm_Click
                Case "cancel": btnCancel_Click
                Case "live": chkLiveDoc_Click
            End Select
        Next op
    End If
    ProbeOps = ProbeJson()
End Function

Private Function ProbeJson() As String
    Dim d As Object, rows As New Collection, ids As New Collection, groups As New Collection, r As Collection
    Dim b As Object, nm As Variant, i As Long
    Set d = CreateObject("Scripting.Dictionary")
    d("summary") = lblSummary.Caption
    For i = 0 To cboGroup.ListCount - 1
        groups.Add CStr(cboGroup.List(i, 0))
    Next i
    Set d("groups") = groups
    d("group") = cboGroup.ListIndex
    For i = 0 To lstFindings.ListCount - 1
        Set r = New Collection
        r.Add CStr(lstFindings.List(i, 0))
        r.Add CStr(lstFindings.List(i, 1))
        r.Add CStr(lstFindings.List(i, 2))
        rows.Add r
        ids.Add CStr(lstFindings.List(i, 3))
    Next i
    Set d("rows") = rows
    Set d("ids") = ids
    d("selected") = lstFindings.ListIndex
    d("confirm") = mConfirm
    d("applySafe") = Array(btnApplySafe.Visible, btnApplySafe.Enabled, btnApplySafe.Caption)
    d("live") = Array(CBool(chkLiveDoc.Value), chkLiveDoc.Enabled, chkLiveDoc.ControlTipText)
    d("profile") = Array(lblProfile.Visible, lblProfile.Caption)
    d("track") = Array(chkTrack.Visible, CBool(chkTrack.Value))
    d("confirmBtn") = Array(btnConfirm.Visible, btnConfirm.Caption)
    Set b = CreateObject("Scripting.Dictionary")
    For Each nm In Array("btnApply", "btnIgnore", "btnIgnoreAll", "btnKbbi", "btnRule", "btnDisable", "btnAddDict", _
                         "btnApplySafe", "btnRecheck", "btnClose", "btnConfirm", "btnCancel")
        b(CStr(nm)) = Me.Controls(CStr(nm)).Visible
    Next nm
    Set d("buttons") = b
    ProbeJson = JsonConverter.ConvertToJson(d)
End Function

' Mouse wheel / touchpad scrolling of the list (modWheel); every close path removes it.
Private Sub UserForm_Activate()
    ThemeActivate Me
    WheelOn Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    WheelOff Me
    EydPanelClosed                                      ' modEydUI: the open panel is gone
    If Cancel = 0 Then ThemeRelease Me                 ' drop the theme handlers (modTheme)
End Sub

Private Sub UserForm_Terminate()
    WheelOff Me
End Sub
