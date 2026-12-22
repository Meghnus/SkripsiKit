Option Explicit

' Kerangka Dokumen (mode Tugas): pick an outline and tick the parts to insert; SK_InsertOutlineParts
' inserts them at the caret. Leaving a chapter out leaves out its subheadings too.

Private mLevels() As Long             ' part level per lstParts row (1 = cover/title/chapter)
Private mFilling As Boolean
Private mLogo As String               ' the logo placeholder of the chosen outline's cover, "" = it has none

Private Sub UserForm_Initialize()
    Dim ids As Collection, i As Long, dflt As String
    ApplyFormCaptions Me
    lblInfo.Caption = T("form.frmOutline.lblInfo")
    lblNote.Caption = T("form.frmOutline.lblNote")
    Set ids = OutlineIds()
    dflt = DefaultOutline(ActiveDocument)
    For i = 1 To ids.Count
        AddIdItem lstOutlines, CStr(ids(i)), OutlineName(CStr(ids(i)))
        If ids(i) = dflt Then lstOutlines.ListIndex = i - 1
    Next i
    If lstOutlines.ListIndex < 0 And lstOutlines.ListCount > 0 Then lstOutlines.ListIndex = 0
    FillParts
End Sub

' One row per part, subheadings indented; every row starts ticked.
Public Sub FillParts()
    Dim lines() As String, i As Long, bits() As String, text As String
    mFilling = True
    lstParts.Clear
    text = OutlineParts(ComboChoiceId(lstOutlines))
    If Len(text) > 0 Then
        lines = Split(text, vbLf)
        ReDim mLevels(0 To UBound(lines))
        For i = 0 To UBound(lines)
            bits = Split(lines(i), "|", 2)
            mLevels(i) = CLng(bits(0))
            lstParts.AddItem Space$(6 * (mLevels(i) - 1)) & bits(1)
            lstParts.Selected(i) = True
        Next i
    End If
    mFilling = False
    mLogo = OutlineLogo(ActiveDocument, ComboChoiceId(lstOutlines))
    ShowLogo 0
End Sub

' The logo line: whether one is remembered for this campus; placed = placeholders just replaced.
Private Sub ShowLogo(ByVal placed As Long)
    Dim known As Boolean
    If Len(mLogo) > 0 Then known = (Len(LogoFile(LogoId())) > 0)
    ThemeEnable Me, btnLogo, (Len(mLogo) > 0)
    ThemeEnable Me, btnLogoForget, known
    If placed > 0 Then
        lblLogo.Caption = T("form.frmOutline.logoPlaced")
    ElseIf known Then
        lblLogo.Caption = T("form.frmOutline.logoKnown")
    ElseIf Len(mLogo) > 0 Then
        lblLogo.Caption = T("form.frmOutline.logoNone")
    Else
        lblLogo.Caption = ""
    End If
End Sub

Private Function LogoId() As String
    LogoId = OutlineLogoKey(ActiveDocument, ComboChoiceId(lstOutlines), mLogo)
End Function

' Pick or change the logo; a cover already in the document that still has the placeholder gets it at once.
Public Sub btnLogo_Click()
    Dim path As String
    path = PickLogoFile()
    If Len(path) > 0 Then ShowLogo UseLogo(ActiveDocument, LogoId(), mLogo, path)
End Sub

Public Sub btnLogoForget_Click()
    ForgetLogo LogoId()
    ShowLogo 0
End Sub

Private Sub lstOutlines_Change()
    If Not mFilling Then FillParts
End Sub

' Ticking or unticking a chapter does the same to its subheadings.
Private Sub lstParts_Change()
    Dim i As Long, j As Long
    If mFilling Then Exit Sub
    i = lstParts.ListIndex
    If i < 0 Or i > UBound(mLevels) Then Exit Sub
    mFilling = True
    j = i + 1
    Do While j <= UBound(mLevels)
        If mLevels(j) <= mLevels(i) Then Exit Do
        lstParts.Selected(j) = lstParts.Selected(i)
        j = j + 1
    Loop
    mFilling = False
End Sub

Private Sub SetAll(ByVal value As Boolean)
    Dim i As Long
    mFilling = True
    For i = 0 To lstParts.ListCount - 1
        lstParts.Selected(i) = value
    Next i
    mFilling = False
End Sub

Public Sub btnAll_Click()
    SetAll True
End Sub

Public Sub btnNone_Click()
    SetAll False
End Sub

' "1"/"0" per part, as SK_InsertOutlineParts reads it.
Public Function PartsMask() As String
    Dim i As Long
    For i = 0 To lstParts.ListCount - 1
        PartsMask = PartsMask & IIf(lstParts.Selected(i), "1", "0")
    Next i
End Function

Public Sub btnInsert_Click()
    Dim id As String, mask As String
    id = ComboChoiceId(lstOutlines)
    If Len(id) = 0 Then Exit Sub
    mask = PartsMask()
    If InStr(mask, "1") = 0 Then
        ShowMessage T("msg.outline.nothingTicked")
        Exit Sub
    End If
    Me.Hide
    SK_InsertOutlineParts id, mask                 ' says itself what was inserted
    Unload Me
End Sub

Public Sub btnCancel_Click()
    Unload Me
End Sub

' Mouse wheel / touchpad scrolling while the form is shown (modWheel); every close path removes it.
Private Sub UserForm_Activate()
    ThemeActivate Me
    WheelOn Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    WheelOff Me
    If Cancel = 0 Then ThemeRelease Me                 ' drop the theme handlers (modTheme)
End Sub

Private Sub UserForm_Terminate()
    WheelOff Me
End Sub
