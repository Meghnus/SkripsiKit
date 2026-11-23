Option Explicit

' EYD bubble (Task 28): modeless, borderless (modEydUI strips the caption), under the finding at the
' cursor. modEydUI loads it once, fills it with ShowFinding, positions and shows it, and gives the focus
' straight back to the text. Every button and link acts through modEydUI, which hides the bubble first.
'   lblTitle  "teks -> saran"        lblKind  the group label (eyd.group.<kelompok>)
'   lblMsg    the rule message (always Indonesian)
'   cboSaran  only with more than one suggestion
'   btnApply  only with a suggestion; btnIgnore; btnIgnoreAll
'   lblKbbi   word findings only;    lblEyd   the rule's EYD page
' Task 32: a finding in a paragraph that looks like a data quote (DataHint) shows the hint instead: the title
' "Sepertinya ini kutipan data", a short explanation and only btnData "Tandai sebagai kutipan data".

Private mFindingId As String
Private mTeks As String
Private mKbbi As String
Private mEyd As String
Private mSaran As Collection
Private mHint As Boolean        ' Task 32: the data-quote hint is shown

Private Sub UserForm_Initialize()
    ApplyFormCaptions Me
    Me.StartUpPosition = 0                              ' manual: modEydUI sets Left / Top
    lblKbbi.Font.Underline = True
    lblEyd.Font.Underline = True
    btnData.Caption = T("ribbon.bEydData.label")        ' the same text as the ribbon and the right-click item
    btnData.Visible = False                             ' only the data-quote hint shows it (ShowHint)
End Sub

' Fills the bubble with finding f and lays it out (rows move up over the hidden ones).
Public Sub ShowFinding(ByVal f As Object)
    Dim i As Long, has As Boolean
    mFindingId = CStr(f("id"))
    mHint = EydHintedFinding(f)
    If mHint Then
        ShowHint
        Exit Sub
    End If
    btnData.Visible = False
    btnIgnore.Visible = True
    btnIgnoreAll.Visible = True
    mTeks = CStr(f("teks"))
    mKbbi = EydFindingKbbi(f)
    mEyd = EydFindingEydUrl(f)
    Set mSaran = EydSaranTexts(f)
    has = (mSaran.Count > 0)
    cboSaran.Clear
    For i = 1 To mSaran.Count
        cboSaran.AddItem mSaran(i)
    Next i
    If has Then cboSaran.ListIndex = 0
    cboSaran.Visible = (mSaran.Count > 1)
    If has Then lblTitle.Caption = EydBubbleTitle(mTeks, mSaran(1), True) Else lblTitle.Caption = mTeks
    lblKind.Caption = EydGroupLabel(f)
    lblMsg.Caption = CStr(f("pesan"))
    btnApply.Visible = has
    lblKbbi.Visible = (Len(mKbbi) > 0)
    lblEyd.Visible = (Len(mEyd) > 0)
    Arrange
End Sub

' Task 32: the hint, not the finding (spec 10.15: a hint, not an action; the user decides).
Private Sub ShowHint()
    mTeks = ""
    mKbbi = ""
    mEyd = ""
    Set mSaran = New Collection
    cboSaran.Clear
    cboSaran.Visible = False
    lblTitle.Caption = T("eyd.hint.title")
    lblKind.Caption = ""
    lblMsg.Caption = T("eyd.hint.msg")
    btnApply.Visible = False
    btnIgnore.Visible = False
    btnIgnoreAll.Visible = False
    btnData.Visible = True
    lblKbbi.Visible = False
    lblEyd.Visible = False
    Arrange
End Sub

' Rows from the top: title + group, message (as tall as its text), suggestions, buttons, links.
Private Sub Arrange()
    Const M As Single = 12
    Const GAP As Single = 6
    Dim y As Single, x As Single, w As Single, h As Single, kindW As Single, chrome As Single
    On Error Resume Next
    w = Me.InsideWidth - 2 * M
    lblKind.AutoSize = False
    lblKind.WordWrap = False
    lblKind.AutoSize = True
    kindW = lblKind.Width
    lblKind.AutoSize = False
    If kindW > w / 2 Then kindW = w / 2
    lblKind.Width = kindW
    lblKind.Left = M + w - kindW
    lblTitle.Width = w - kindW - GAP
    lblMsg.AutoSize = False
    lblMsg.Width = w
    lblMsg.WordWrap = True
    lblMsg.AutoSize = True
    h = lblMsg.Height
    lblMsg.AutoSize = False
    lblMsg.Width = w
    If h < lblTitle.Height Then h = lblTitle.Height
    lblMsg.Height = h
    y = lblMsg.Top + h + GAP
    If cboSaran.Visible Then
        cboSaran.Top = y
        y = y + cboSaran.Height + GAP
    End If
    x = M
    PlaceButton btnApply, x, y
    PlaceButton btnIgnore, x, y
    PlaceButton btnIgnoreAll, x, y
    PlaceButton btnData, x, y
    y = y + btnIgnore.Height + GAP
    x = M
    If lblKbbi.Visible Then
        lblKbbi.Left = x
        lblKbbi.Top = y
        x = x + lblKbbi.Width + GAP
    End If
    lblEyd.Left = x
    lblEyd.Top = y
    If lblKbbi.Visible Or lblEyd.Visible Then y = y + lblEyd.Height
    chrome = Me.Height - Me.InsideHeight
    Me.Height = y + M + chrome
    ThemeRefit Me                                       ' the flat button faces follow (modTheme)
End Sub

Private Sub PlaceButton(ByVal b As Object, ByRef x As Single, ByVal y As Single)
    If Not b.Visible Then Exit Sub
    b.Left = x
    b.Top = y
    x = x + b.Width + 6
End Sub

' Test hook text (SK_FormProbe "eydbubble:<id>"): title|group|message|Terapkan|Abaikan|Abaikan semua|
' KBBI link|EYD link; a hidden control gives "". The data-quote hint (Task 32): title|btnData|message.
Public Function ProbeText() As String
    Dim s As String
    If mHint Then
        ProbeText = lblTitle.Caption & "|" & btnData.Caption & "|" & lblMsg.Caption
        Exit Function
    End If
    s = lblTitle.Caption & "|" & lblKind.Caption & "|" & lblMsg.Caption & "|"
    If btnApply.Visible Then s = s & btnApply.Caption
    s = s & "|" & btnIgnore.Caption & "|" & btnIgnoreAll.Caption & "|"
    If lblKbbi.Visible Then s = s & lblKbbi.Caption
    s = s & "|"
    If lblEyd.Visible Then s = s & lblEyd.Caption
    ProbeText = s
End Function

' Test hook text (SK_FormProbe "eydbubblesaran:<id>"): visible (1/0)|items|item;item...
Public Function SaranProbe() As String
    Dim s As String, i As Long
    For i = 0 To cboSaran.ListCount - 1
        If i > 0 Then s = s & ";"
        s = s & cboSaran.List(i)
    Next i
    If cboSaran.Visible Then SaranProbe = "1|" Else SaranProbe = "0|"
    SaranProbe = SaranProbe & cboSaran.ListCount & "|" & s
End Function

Private Function SaranIndex() As Long
    If cboSaran.ListIndex > 0 Then SaranIndex = cboSaran.ListIndex
End Function

Private Sub cboSaran_Change()
    If cboSaran.ListIndex >= 0 Then lblTitle.Caption = EydBubbleTitle(mTeks, cboSaran.Text, True)
End Sub

Public Sub btnApply_Click()
    EydBubbleAction "apply", mFindingId, SaranIndex(), True
End Sub

Public Sub btnIgnore_Click()
    EydBubbleAction "ignore", mFindingId, 0, True
End Sub

Public Sub btnIgnoreAll_Click()
    EydBubbleAction "ignoreAll", mFindingId, 0, True
End Sub

' Task 32: the hint's button marks the finding's paragraph as a data quote (eyd.markData).
Public Sub btnData_Click()
    EydBubbleAction "data", mFindingId, 0, True
End Sub

Private Sub lblKbbi_Click()
    EydBubbleLink mKbbi
End Sub

Private Sub lblEyd_Click()
    EydBubbleLink mEyd
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then                               ' Alt+F4 and the like: hide, keep it loaded
        Cancel = True
        EydHideBubble
    End If
    If Cancel = 0 Then ThemeRelease Me                 ' drop the theme handlers (modTheme)
End Sub

' The form ends without EydReleaseBubble (Word quits or unloads the form): the keyboard hook and the bubble
' state go with it, so no hook outlives the form (bex fix). A VBA project reset raises no Terminate.
Private Sub UserForm_Terminate()
    EydBubbleTerminated
End Sub

' Title bar colours and the focus ring of the form theme (modTheme), once the form is shown.
Private Sub UserForm_Activate()
    ThemeActivate Me
End Sub
