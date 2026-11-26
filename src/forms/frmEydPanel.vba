Option Explicit

' Task 31: the EYD findings panel (spec 3.2). Modeless, at the right edge of Word's window, movable;
' modEydUI opens, places, refreshes and closes it (EydOpenPanel, EydPanelChanged, EydClosePanel). It lists
' the findings of the active document's model; it never reads the document text itself.
'   lblSummary   the count per group; or a block of "Terapkan yang dipilih" (R2), the confirm text, or
'                a note (the result of the last run, a changed list) in front of the counts
'   cboGroup     filter: "Semua (n)", then "<group> (n)"; hidden second column: the group key ("" = all)
'   chkAll       "Pilih semua": ticks every tickable row (A and B), or unticks all
'   lstFindings  quote (at most 40 chars) | suggestion (the bubble's text: "Hapus" for "") | category |
'                hidden finding id. A click selects the finding's text and shows the bubble on it.
'                ListStyle Option + MultiSelect Multi draws a tick on every row: MSForms has no separate
'                hit area, so one click both navigates and toggles the row's tick (GuardTick unticks what
'                may never be picked); a tick is lstFindings.Selected(i).
'                Tickable (EydBulkEligible): category A or B, a first suggestion, not mixed formatting,
'                not refused by the Task 22 rule; hint rows and C rows are never tickable. After every
'                fill the A rows are ticked, the B rows are not.
'   row buttons  Terapkan, Abaikan, Abaikan semua, Lihat di KBBI, Kaidah EYD, Matikan aturan ini, Tambah ke
'                kamus saya: through the bubble's own actions (EydPanelAct); shown only when they apply
'   btnApplySafe "Terapkan yang dipilih (n)" (n = ticked rows; disabled at 0), hidden below Word 2010
'                (P13): ApplySafeAllowed (2 arguments; the Track Changes question is SK_EYD_ApplyPicked's
'                own), then the confirm mode: the same list shows SK_EYD_PickedList of the ticked ids,
'                with chkTrack, btnConfirm "Terapkan (n)", btnCancel. chkTrack starts ticked when a picked
'                finding is category B (the user can reject each change later). Terapkan applies only when
'                the picked list is still exactly the one shown (review C1).
'   lblProfile   the rules the campus profile lowered (P3); hidden when none
' Task 32: a paragraph that looks like a data quote (DataHint) shows one row "Sepertinya ini kutipan data" (its
' text in the second column) instead of its findings, in the "Semua" filter only; its one row button btnData
' "Tandai sebagai kutipan data" selects the paragraph and runs eyd.markData (EydPanelAct "data").
' The panel is resizable and remembers its size: EydPanelResizable (UserForm_Activate) gives its window a
' WS_THICKFRAME - a style change only, no hook, no subclass, no timer - and UserForm_Resize keeps the
' design size as the minimum and re-lays out (ResizeLayout). The size (points) is stored in
' eyd.panelWidth / panelHeight on close and applied before PlacePanel on the next open (RestoreSize).
' MSForms raises Change / Click for changes made by code too: mFilling makes those handlers do nothing.
' Every handler returns at once while the checker works (gEydBusy, R3; review I2): a full check calls
' DoEvents, and the modeless panel stays clickable meanwhile.

Private mFilling As Boolean     ' the code fills or selects: the change handlers do nothing
Private mConfirm As Boolean     ' confirm mode: the list holds SK_EYD_PickedList of mPickIds
Private mDocKey As String       ' the document (FullName) the confirm list belongs to
Private mNote As String         ' shown once in front of the counts (the result of the last run, ...)
Private mGroup As String        ' the group filter ("" = all)
Private mPickIds As String      ' confirm mode: the ticked ids ("|" joined) the shown list came from
Private mSizing As Boolean      ' a size change is being applied: UserForm_Resize does nothing
Private mMinW As Single         ' the design size is the smallest the form may take (points)
Private mMinH As Single
Private mDesignH As Single        ' the design inside height: the layout's reference
Private mListH As Single          ' the list's design height
Private mTops As Object           ' design Top of every control that sits under the list (name -> Top)
Private mKeepTicks() As Boolean   ' KeepTicks (test hook helper): the remembered tick state
Private mKeepN As Long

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
    btnData.Caption = T("ribbon.bEydData.label")        ' Task 32: the ribbon's and the menu's text
    CaptureDesign                                      ' the design size is the minimum and the layout base
    RestoreSize                                        ' eyd.panelWidth / panelHeight, before PlacePanel
    Refill
End Sub

' The design size and the design tops, read before any restore (UserForm_Initialize).
Private Sub CaptureDesign()
    Dim nm As Variant
    mMinW = Me.Width
    mMinH = Me.Height
    mDesignH = Me.InsideHeight
    mListH = lstFindings.Height
    Set mTops = CreateObject("Scripting.Dictionary")
    For Each nm In Array("btnApply", "btnIgnore", "btnIgnoreAll", "btnKbbi", "btnRule", "btnDisable", _
                         "btnAddDict", "btnData", "chkTrack", "lblProfile", "chkLiveDoc", "btnApplySafe", _
                         "btnRecheck", "btnClose", "btnConfirm", "btnCancel")
        mTops(CStr(nm)) = Me.Controls(CStr(nm)).Top
    Next nm
End Sub

' The remembered size (eyd.panelWidth / panelHeight, points), clamped to the minimum; without one the
' design size stays. modEydUI's PlacePanel then places the form with the restored size.
Private Sub RestoreSize()
    Dim w As Variant, h As Variant
    mSizing = True                                     ' no layout from the restore itself
    On Error Resume Next
    w = EydSetting("panelWidth")
    h = EydSetting("panelHeight")
    If IsNumeric(w) Then
        If CSng(w) >= mMinW Then Me.Width = CSng(w)
    End If
    If IsNumeric(h) Then
        If CSng(h) >= mMinH Then Me.Height = CSng(h)
    End If
    mSizing = False
    ResizeLayout
End Sub

' The user dragged the frame (EydPanelResizable): keep the minimum, then re-lay out. mSizing keeps the
' Width / Height writes below from re-entering (MSForms raises Resize for code changes too).
Private Sub UserForm_Resize()
    If mSizing Then Exit Sub
    mSizing = True
    On Error Resume Next
    If Me.Width < mMinW Then Me.Width = mMinW
    If Me.Height < mMinH Then Me.Height = mMinH
    ResizeLayout
    ThemeRefit Me                                      ' the flat button faces follow their buttons
    mSizing = False
End Sub

' Deterministic: the full-width controls and the list follow the form's inside width, the list's height
' follows its inside height, every control under the list moves down by the same distance, and the
' right-aligned buttons stay at the right edge (design gap 6 between btnRecheck and btnClose).
Private Sub ResizeLayout()
    Dim w As Single, dy As Single, r As Single, nm As Variant
    On Error Resume Next
    If mTops Is Nothing Then Exit Sub                    ' CaptureDesign has not run yet
    w = Me.InsideWidth
    If w <= 0 Or Me.InsideHeight <= 0 Then Exit Sub
    dy = Me.InsideHeight - mDesignH
    r = w - 12
    lblSummary.Width = w - 24
    lstFindings.Width = w - 24
    lblProfile.Width = w - 24
    chkLiveDoc.Width = w - 24
    chkTrack.Width = w - 24
    chkAll.Left = 216
    chkAll.Width = r - 216
    lstFindings.Height = mListH + dy
    For Each nm In mTops.Keys
        Me.Controls(CStr(nm)).Top = mTops(CStr(nm)) + dy
    Next nm
    btnIgnoreAll.Left = r - btnIgnoreAll.Width
    btnDisable.Left = r - btnDisable.Width
    btnClose.Left = r - btnClose.Width
    btnRecheck.Left = r - btnClose.Width - 6 - btnRecheck.Width
    btnCancel.Left = btnRecheck.Left
End Sub

' The size is remembered on close (one settings write, not one per drag pixel).
Private Sub SavePanelSize()
    On Error Resume Next
    SetEydSetting "panelWidth", Me.Width
    SetEydSetting "panelHeight", Me.Height
End Sub

' Test hook: set the form's size as a drag would (points); the minimum still holds.
Public Sub PanelResize(ByVal w As Single, ByVal h As Single)
    On Error Resume Next
    Me.Width = w
    Me.Height = h
    UserForm_Resize
End Sub

' The list mode, filled from the model of the active document.
Public Sub Refill()
    Dim doc As Document, fs As Collection, f As Variant, counts As Object, groups As Collection, g As Variant
    Dim sel As Long, s As String, parts As String, k As String, nf As Long, nh As Long
    mFilling = True
    EydPanelFilled                                      ' modEydUI: no refill pending any more
    On Error GoTo Fail
    Set doc = EydPanelDoc()
    Set fs = EydPanelRows(doc)                          ' findings, and one hint row per likely data quote
    Set counts = CreateObject("Scripting.Dictionary")
    For Each f In fs
        If EydIsHintRow(f) Then
            nh = nh + 1
        Else
            nf = nf + 1
            k = EydKelompokOf(f)
            counts(k) = counts(k) + 1
        End If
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
    If doc Is Nothing Then
        s = T("eyd.panel.noDoc")
    ElseIf Not EydPanelChecked(doc) Then
        s = T("eyd.panel.notChecked")
    ElseIf fs.Count = 0 Then
        s = T("eyd.panel.none")
    ElseIf nf = 0 Then
        s = T("eyd.panel.hints", nh)
    Else
        s = T("eyd.panel.summary", nf, parts)
        If nh > 0 Then s = s & " " & T("eyd.panel.hints", nh)
    End If
    If Len(mNote) > 0 Then s = mNote & " " & s
    mNote = ""
    lblSummary.Caption = s
    chkLiveDoc.Value = EydLiveFor(doc)
    chkLiveDoc.Enabled = EydLiveGlobalOn()
    If chkLiveDoc.Enabled Then chkLiveDoc.ControlTipText = "" Else chkLiveDoc.ControlTipText = T("ribbon.tEydLive.screentip")
    lblProfile.Caption = EydPanelProfileText(doc)
    GoTo Done
Fail:
    WriteLog "WARN  EYD: panel fill failed (" & Err.Number & " " & Err.Description & ")"
    Resume Done
Done:
    On Error Resume Next
    ShowMode False                                      ' also after a failed fill: never stuck in confirm mode
    mFilling = False
    ThemeRefit Me                                       ' the flat button faces follow (modTheme)
    FocusList                                           ' model-driven: only when the panel is in front
End Sub

' Review I1, fix round 2: the list takes the focus (never cboGroup, for modWheel's drop-down branch), but only
' on a user action in the panel (userAction: Show from the open action, a filter change, a panel button) or
' when the panel is already the foreground window. A refill driven by the model (a live tick, the bubble, a
' document switch) never takes the focus from the text the user is typing in.
Public Sub FocusList(Optional ByVal userAction As Boolean = False)
    If Not userAction Then
        If Not EydPanelIsForeground(Me) Then Exit Sub
    End If
    EydCount "panelFocus"
    On Error Resume Next
    If Me.Visible Then lstFindings.SetFocus
End Sub

' One list row: quote, suggestion text, category label, hidden id (the list mode and the confirm mode).
Private Sub PutRow(ByRef a() As Variant, ByVal r As Long, ByVal teks As String, ByVal saran As String, _
                   ByVal kategori As String, ByVal id As String)
    a(r, 0) = EydShortQuote(teks)
    a(r, 1) = saran
    a(r, 2) = EydCategoryLabel(kategori)
    a(r, 3) = id
End Sub

' The rows of fs in the group filter (one array: fast for long lists); no row chosen. A hint row (Task 32)
' shows in the "Semua" filter only: "Sepertinya ini kutipan data" | the paragraph's text | "" | its id.
Private Sub FillRows(ByVal fs As Collection)
    Dim f As Variant, n As Long, r As Long, a() As Variant
    For Each f In fs
        If InFilter(f) Then n = n + 1
    Next f
    lstFindings.Clear
    If n > 0 Then
        ReDim a(0 To n - 1, 0 To 3)
        For Each f In fs
            If Not InFilter(f) Then
            ElseIf EydIsHintRow(f) Then
                PutRow a, r, T("eyd.hint.title"), EydShortQuote(CStr(f("teks"))), "", CStr(f("id"))
                r = r + 1
            Else
                PutRow a, r, CStr(f("teks")), EydPanelSaran(f), CStr(f("kategori")), CStr(f("id"))
                r = r + 1
            End If
        Next f
        lstFindings.List = a
    End If
    lstFindings.ListIndex = -1
    TickDefaults                                        ' A rows ticked, B rows not, refused rows never
    ShowRowButtons Nothing
End Sub

' The default ticks after a fill: every tickable A row ticked, every B row not ticked, refused rows (C,
' "tanpa saran", mixed, hint rows) never ticked. The mFilling guard of the caller keeps the change
' handlers out; the button and chkAll follow (SyncPickTicks).
Private Sub TickDefaults()
    Dim i As Long, f As Object
    For i = 0 To lstFindings.ListCount - 1
        Set f = EydFinding(CStr(lstFindings.List(i, 3)))
        If RowTickable(f) Then
            lstFindings.Selected(i) = (f("kategori") = "A")
        Else
            lstFindings.Selected(i) = False
        End If
    Next i
    SyncPickTicks
End Sub

' True when the row's finding may be ticked for "Terapkan yang dipilih" (EydBulkEligible; a hint row's
' id resolves to no finding).
Private Function RowTickable(ByVal f As Object) As Boolean
    If f Is Nothing Then Exit Function
    RowTickable = EydBulkEligible(f)
End Function

' Counts the ticked and the tickable rows, unticks what may never be picked (a C row, a row without a
' usable suggestion, a hint row, anything in the confirm mode), then sets chkAll and the button.
Private Sub GuardTick()
    Dim i As Long, f As Object, was As Boolean
    For i = 0 To lstFindings.ListCount - 1
        Set f = EydFinding(CStr(lstFindings.List(i, 3)))
        If lstFindings.Selected(i) Then
            If mConfirm Or Not RowTickable(f) Then
                was = mFilling                           ' Refill calls this while filling: keep its guard
                mFilling = True
                lstFindings.Selected(i) = False          ' never tickable: unticked again, nothing shown
                mFilling = was
            End If
        End If
    Next i
    SyncPickTicks
End Sub

' chkAll and btnApplySafe follow the ticks: "Terapkan yang dipilih (n)", disabled at 0; chkAll ticked
' when every tickable row is ticked.
Private Sub SyncPickTicks()
    Dim i As Long, f As Object, n As Long, tickable As Long, was As Boolean
    For i = 0 To lstFindings.ListCount - 1
        Set f = EydFinding(CStr(lstFindings.List(i, 3)))
        If RowTickable(f) Then
            tickable = tickable + 1
            If lstFindings.Selected(i) Then n = n + 1
        End If
    Next i
    was = mFilling                                      ' Refill calls this while filling: keep its guard
    mFilling = True                                     ' (else chkLiveDoc.Value there runs its Click)
    chkAll.Value = (n > 0 And n = tickable)
    mFilling = was
    btnApplySafe.Caption = T("eyd.panel.applyPicked", n)
    btnApplySafe.Enabled = (n > 0)
End Sub

' The ids of the ticked rows, "|" joined in row order (the confirm list orders them itself).
Private Function TickedIds() As String
    Dim i As Long, s As String
    For i = 0 To lstFindings.ListCount - 1
        If lstFindings.Selected(i) Then
            If Len(s) > 0 Then s = s & "|"
            s = s & CStr(lstFindings.List(i, 3))
        End If
    Next i
    TickedIds = s
End Function

' Every row unticked (the confirm list carries no ticks).
Private Sub UntickRows()
    Dim i As Long
    For i = 0 To lstFindings.ListCount - 1
        lstFindings.Selected(i) = False
    Next i
End Sub

' Test hooks: the ticked ids, one row's tick, every tickable row's tick.
Public Function PanelTicks() As String
    PanelTicks = TickedIds()
End Function

Public Sub PanelTick(ByVal id As String, ByVal tickOn As Boolean)
    Dim i As Long
    For i = 0 To lstFindings.ListCount - 1
        If CStr(lstFindings.List(i, 3)) = id Then
            mFilling = True
            lstFindings.Selected(i) = tickOn And RowTickable(EydFinding(id))
            mFilling = False
        End If
    Next i
    GuardTick
End Sub

Public Sub PanelTickAll(ByVal tickOn As Boolean)
    Dim i As Long, f As Object
    mFilling = True
    For i = 0 To lstFindings.ListCount - 1
        Set f = EydFinding(CStr(lstFindings.List(i, 3)))
        lstFindings.Selected(i) = tickOn And RowTickable(f)
    Next i
    mFilling = False
    GuardTick
End Sub

' Test hook helper: KeepTicks True remembers the tick state, False restores it. Moving ListIndex in a
' MultiSelect list can mark the row selected, and a probe's row=<i> is a navigation, not a tick.
Private Sub KeepTicks(ByVal keep As Boolean)
    Dim i As Long
    If keep Then
        mKeepN = lstFindings.ListCount
        If mKeepN > 0 Then
            ReDim mKeepTicks(0 To mKeepN - 1)
            For i = 0 To mKeepN - 1
                mKeepTicks(i) = lstFindings.Selected(i)
            Next i
        End If
    Else
        For i = 0 To mKeepN - 1
            If i < lstFindings.ListCount Then lstFindings.Selected(i) = mKeepTicks(i)
        Next i
    End If
End Sub

Private Function InFilter(ByVal f As Object) As Boolean
    If Len(mGroup) = 0 Then
        InFilter = True
    ElseIf Not EydIsHintRow(f) Then
        InFilter = (EydKelompokOf(f) = mGroup)
    End If
End Function

' The row buttons that apply to finding f (Nothing: none); a hint row (Task 32) has btnData only.
Private Sub ShowRowButtons(ByVal f As Object, Optional ByVal hint As Boolean = False)
    Dim b As Variant
    If f Is Nothing Or mConfirm Or hint Then
        For Each b In Array(btnApply, btnIgnore, btnIgnoreAll, btnKbbi, btnRule, btnDisable, btnAddDict)
            b.Visible = False
        Next b
        btnData.Visible = hint And Not mConfirm
        Exit Sub
    End If
    btnData.Visible = False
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
    chkAll.Visible = btnApplySafe.Visible                 ' ticks are for "Terapkan yang dipilih" only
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

' EydPanelSync (the model changed): the list mode refills; the confirm mode keeps its list, unless the
' active document is no longer the one it belongs to (then the list mode of that document, with a note).
Public Sub SyncFromModel()
    Dim doc As Document
    If Not mConfirm Then
        Refill
        Exit Sub
    End If
    Set doc = EydPanelDoc()
    If Not doc Is Nothing Then
        If doc.FullName = mDocKey Then Exit Sub
    End If
    mNote = T("eyd.panel.otherDoc")
    Refill
End Sub

Private Function SelectedId() As String
    If lstFindings.ListIndex < 0 Then Exit Function
    SelectedId = CStr(lstFindings.List(lstFindings.ListIndex, 3))
End Function

Public Sub lstFindings_Click()
    Dim id As String
    If gEydBusy Then Exit Sub
    If mFilling Then Exit Sub
    GuardTick                                           ' the click also toggled a tick: keep only pickable
    id = SelectedId()
    If Len(id) = 0 Then Exit Sub
    If EydIsHintId(id) Then                             ' Task 32: the paragraph of a data-quote hint
        If Not EydPanelSelectHint(id) Then              ' gone, or stale (review I1): nothing selected
            mNote = T("msg.eyd.hintStale")
            If Not mConfirm Then Refill
            Exit Sub
        End If
        ShowRowButtons Nothing, True
        ThemeRefit Me
        Exit Sub
    End If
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
    If gEydBusy Then Exit Sub
    If mFilling Then Exit Sub
    If cboGroup.ListIndex < 0 Then Exit Sub
    mGroup = CStr(cboGroup.List(cboGroup.ListIndex, 1))
    Refill
    FocusList True
End Sub

' "Pilih semua": every tickable row (A and B) ticked, or every row unticked; refused rows never tick.
Public Sub chkAll_Click()
    If gEydBusy Then Exit Sub
    If mFilling Then Exit Sub
    If mConfirm Then Exit Sub
    PanelTickAll CBool(chkAll.Value)
End Sub

' P1: the document's own "Periksa saat mengetik" (eyd.toggleLiveDoc); the box then shows EydLiveFor again.
Public Sub chkLiveDoc_Click()
    If gEydBusy Then Exit Sub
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
    If EydIsHintId(id) Then                             ' Task 32: Tandai on a hint row; stale: nothing marked
        If what = "data" Then
            If Not EydPanelHintMark(id) Then mNote = T("msg.eyd.hintStale")
        End If
        Refill
        FocusList True
        Exit Sub
    End If
    EydPanelAct what, id
    If what <> "kbbi" And what <> "rule" Then
        Refill
        FocusList True
    End If
End Sub

Public Sub btnApply_Click()
    If gEydBusy Then Exit Sub
    RowAction "apply"
End Sub

Public Sub btnIgnore_Click()
    If gEydBusy Then Exit Sub
    RowAction "ignore"
End Sub

Public Sub btnIgnoreAll_Click()
    If gEydBusy Then Exit Sub
    RowAction "ignoreAll"
End Sub

Public Sub btnKbbi_Click()
    If gEydBusy Then Exit Sub
    RowAction "kbbi"
End Sub

Public Sub btnRule_Click()
    If gEydBusy Then Exit Sub
    RowAction "rule"
End Sub

Public Sub btnDisable_Click()
    If gEydBusy Then Exit Sub
    RowAction "disable"
End Sub

Public Sub btnAddDict_Click()
    If gEydBusy Then Exit Sub
    RowAction "dict"
End Sub

' Task 32: "Tandai sebagai kutipan data" on the chosen hint row.
Public Sub btnData_Click()
    If gEydBusy Then Exit Sub
    RowAction "data"
End Sub

' R2: ApplySafeAllowed before the confirm mode (2 arguments: no Track Changes question here); a block shows
' its message in lblSummary and stays in the list mode. The confirm list holds the ticked findings.
Public Sub btnApplySafe_Click()
    Dim doc As Document, why As String, ids As String
    If gEydBusy Then Exit Sub
    Set doc = EydPanelDoc()
    If doc Is Nothing Then Exit Sub
    If Not ApplySafeAllowed(doc, why) Then
        lblSummary.Caption = why
        Exit Sub
    End If
    ids = TickedIds()
    If Not ShowSafeList(doc, ids, "") Then lblSummary.Caption = T("eyd.panel.noSafe")
End Sub

' The confirm mode with the current SK_EYD_PickedList of the ticked ids, in document order (the JSON is in
' apply order, end to start); note goes in front of the confirm text. False (nothing changed) when the list
' is empty (nothing ticked, or nothing picked is still pickable).
Private Function ShowSafeList(ByVal doc As Document, ByVal idsPipe As String, ByVal note As String) As Boolean
    Dim safe As Object, s As Object, i As Long, r As Long, a() As Variant, track As Boolean
    On Error GoTo Fail
    Set safe = JsonConverter.ParseJson(SK_EYD_PickedList(idsPipe))
    If safe.Count = 0 Then Exit Function
    If mConfirm Then
        track = CBool(chkTrack.Value)                    ' a re-shown list keeps the user's choice
    Else
        track = AnyCategory(safe, "B")                   ' a B is a suggestion: rejectable change by change
    End If
    mFilling = True
    ReDim a(0 To safe.Count - 1, 0 To 3)
    For i = safe.Count To 1 Step -1
        Set s = safe(i)
        PutRow a, r, CStr(s("teks")), EydSaranText(CStr(s("saran"))), CStr(s("kategori")), CStr(s("id"))
        r = r + 1
    Next i
    lstFindings.Clear
    lstFindings.List = a
    lstFindings.ListIndex = -1
    UntickRows                                           ' the confirm rows carry no ticks
    chkTrack.Value = track
    btnConfirm.Caption = T("eyd.panel.confirm", safe.Count)
    lblSummary.Caption = Trim$(note & " " & T("eyd.panel.confirmInfo", safe.Count))
    mPickIds = idsPipe
    mDocKey = doc.FullName
    ShowMode True
    mFilling = False
    ThemeRefit Me
    FocusList True                                      ' from btnApplySafe / btnConfirm: a user action
    ShowSafeList = True
    Exit Function
Fail:
    WriteLog "WARN  EYD: panel confirm list failed (" & Err.Number & " " & Err.Description & ")"
    mFilling = False                                    ' re-review: never left set
    Refill                                              ' the list mode (it ends any half-built confirm mode)
    ShowSafeList = True                                 ' handled: the caller shows no "nothing safe" text
End Function

' True when any entry of a picked list holds kategori kat.
Private Function AnyCategory(ByVal safe As Object, ByVal kat As String) As Boolean
    Dim i As Long
    For i = 1 To safe.Count
        If safe(i)("kategori") = kat Then
            AnyCategory = True
            Exit Function
        End If
    Next i
End Function

' The ids of SK_EYD_PickedList(mPickIds) now, in document order, joined with "|" (the shown list's order).
Private Function SafeIdsNow() As String
    Dim safe As Object, i As Long, s As String
    Set safe = JsonConverter.ParseJson(SK_EYD_PickedList(mPickIds))
    For i = safe.Count To 1 Step -1
        If Len(s) > 0 Then s = s & "|"
        s = s & CStr(safe(i)("id"))
    Next i
    SafeIdsNow = s
End Function

Private Function ShownIds() As String
    Dim i As Long, s As String
    For i = 0 To lstFindings.ListCount - 1
        If i > 0 Then s = s & "|"
        s = s & CStr(lstFindings.List(i, 3))
    Next i
    ShownIds = s
End Function

' Terapkan (n), review C1: only the list the user saw. On the document it belongs to, and only while
' SK_EYD_PickedList of the shown pick is still exactly the shown ids (set and order); otherwise nothing is
' applied and the current pick is shown again with a note: the list is refilled first, so the ticks are
' read against the current model (a full re-check gives every finding a new id). Then SK_EYD_ApplyPicked,
' as tracked changes when chkTrack is ticked, and the list mode with the result.
Public Sub btnConfirm_Click()
    Dim doc As Document, n As Long
    If gEydBusy Then Exit Sub
    Set doc = EydPanelDoc()
    If doc Is Nothing Then
        Refill
        Exit Sub
    End If
    If doc.FullName <> mDocKey Then
        mNote = T("eyd.panel.otherDoc")
        Refill
        Exit Sub
    End If
    If SafeIdsNow() <> ShownIds() Then
        Refill                                          ' fresh rows; the ticks of the current model
        If Not ShowSafeList(doc, TickedIds(), T("eyd.panel.listChanged")) Then
            mNote = T("eyd.panel.listChanged")
            Refill
        End If
        Exit Sub
    End If
    EydHideBubble
    n = SK_EYD_ApplyPicked(mPickIds, CBool(chkTrack.Value))
    If n >= 0 Then mNote = T("eyd.panel.applied", n)
    Refill
    FocusList True
End Sub

Public Sub btnCancel_Click()
    If gEydBusy Then Exit Sub
    Refill
    FocusList True
End Sub

' Periksa ulang: eyd.panel refills the open panel; a form that is not the open panel (a probe) refills
' itself (review minor: one refill, not three).
Public Sub btnRecheck_Click()
    If gEydBusy Then Exit Sub
    SK_Run "eyd.panel"
    If Not EydPanelIsLoaded() Then Refill
End Sub

Public Sub btnClose_Click()
    If gEydBusy Then Exit Sub
    EydClosePanel
End Sub

' Test hook (SK_FormProbe "eydpanel:<ops>"): runs ";"-separated operations as the user would (row=<i>,
' btn=<name>, safe, track=<0|1>, confirm, cancel, live, group=<i>, tick=<id>:<0|1>, tickall=<0|1>), then
' returns what the form shows (JSON; ticks = the ticked ids, chkAll, pick = the confirm mode's ids,
' size = the form's width and height in points). size=<w>,<h> sets the size as a drag would.
' Model changes from outside while the form is open: bubble=<apply|ignore|ignoreAll>:<id> (the bubble's own
' action), add=<text> (a new paragraph, then a full check), other=<document name> (that document becomes
' active, then the sync of EydPanelChanged), sync (the sync of EydPanelChanged on its own).
Public Function ProbeOps(ByVal ops As String) As String
    Dim op As Variant, k As String, v As String, p As Long, r As Range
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
                    KeepTicks True                       ' a navigation only: the ticks stay as they were
                    mFilling = True
                    lstFindings.ListIndex = CLng(v)
                    mFilling = False
                    KeepTicks False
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
                Case "tick"
                    If InStr(v, ":") > 0 Then PanelTick Left$(v, InStr(v, ":") - 1), (Right$(v, 1) = "1")
                Case "tickall": PanelTickAll (v = "1")
                Case "size"
                    If InStr(v, ",") > 0 Then PanelResize Val(Left$(v, InStr(v, ",") - 1)), Val(Mid$(v, InStr(v, ",") + 1))
                Case "bubble"
                    EydBubbleAction Left$(v, InStr(v, ":") - 1), Mid$(v, InStr(v, ":") + 1), 0
                Case "add"
                    Set r = ActiveDocument.Content
                    r.InsertParagraphAfter
                    r.InsertAfter v
                    EydCheckDocument ActiveDocument
                Case "other"
                    Documents(v).Activate
                    SyncFromModel
                Case "sync": SyncFromModel                  ' a model-driven refill (EydPanelSync)
            End Select
        Next op
    End If
    ProbeOps = ProbeJson()
End Function

Private Function ProbeJson() As String
    Dim d As Object, rows As New Collection, ids As New Collection, groups As New Collection, r As Collection
    Dim ticks As New Collection, b As Object, nm As Variant, i As Long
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
        If lstFindings.Selected(i) Then ticks.Add CStr(lstFindings.List(i, 3))
    Next i
    Set d("rows") = rows
    Set d("ids") = ids
    d("selected") = lstFindings.ListIndex
    d("chkAll") = Array(chkAll.Visible, CBool(chkAll.Value))
    Set d("ticks") = ticks
    d("pick") = mPickIds
    d("size") = Array(CLng(Me.Width), CLng(Me.Height))
    d("confirm") = mConfirm
    d("applySafe") = Array(btnApplySafe.Visible, btnApplySafe.Enabled, btnApplySafe.Caption)
    d("live") = Array(CBool(chkLiveDoc.Value), chkLiveDoc.Enabled, chkLiveDoc.ControlTipText)
    d("profile") = Array(lblProfile.Visible, lblProfile.Caption)
    d("track") = Array(chkTrack.Visible, CBool(chkTrack.Value))
    d("confirmBtn") = Array(btnConfirm.Visible, btnConfirm.Caption)
    Set b = CreateObject("Scripting.Dictionary")
    For Each nm In Array("btnApply", "btnIgnore", "btnIgnoreAll", "btnKbbi", "btnRule", "btnDisable", "btnAddDict", _
                         "btnApplySafe", "btnRecheck", "btnClose", "btnConfirm", "btnCancel", "btnData")
        b(CStr(nm)) = Me.Controls(CStr(nm)).Visible
    Next nm
    Set d("buttons") = b
    ProbeJson = JsonConverter.ConvertToJson(d)
End Function

' Mouse wheel / touchpad scrolling of the list (modWheel); every close path removes it. The resize
' frame goes on here too (EydPanelResizable): the window exists only once the form shows.
Private Sub UserForm_Activate()
    ThemeActivate Me
    WheelOn Me
    EydPanelResizable Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    WheelOff Me
    SavePanelSize                                       ' the size is remembered across opens
    EydPanelClosed                                      ' modEydUI: the open panel is gone
    If Cancel = 0 Then ThemeRelease Me                 ' drop the theme handlers (modTheme)
End Sub

Private Sub UserForm_Terminate()
    WheelOff Me
End Sub
