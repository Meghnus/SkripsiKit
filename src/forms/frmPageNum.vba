Option Explicit

Private Const ROWS_MAX As Long = 5
Private mBeyond As String       ' ";page|kind|position..." of the marks after the last row shown

Private Sub UserForm_Initialize()
    Dim i As Long, parts() As String, f() As String
    ApplyFormCaptions Me
    For i = 1 To ROWS_MAX
        AddIdItem Me.Controls("cboKind" & i), "lowerRoman", T("form.frmPageNum.kind.lowerRoman")
        AddIdItem Me.Controls("cboKind" & i), "upperRoman", T("form.frmPageNum.kind.upperRoman")
        AddIdItem Me.Controls("cboKind" & i), "arabic", T("form.frmPageNum.kind.arabic")
        AddIdItem Me.Controls("cboKind" & i), "none", T("form.frmPageNum.kind.none")
        AddIdItem Me.Controls("cboPos" & i), "bottomCenter", T("form.frmPageNum.pos.bottomCenter")
        AddIdItem Me.Controls("cboPos" & i), "bottomRight", T("form.frmPageNum.pos.bottomRight")
        AddIdItem Me.Controls("cboPos" & i), "bottomLeft", T("form.frmPageNum.pos.bottomLeft")
        AddIdItem Me.Controls("cboPos" & i), "topRight", T("form.frmPageNum.pos.topRight")
        AddIdItem Me.Controls("cboPos" & i), "topCenter", T("form.frmPageNum.pos.topCenter")
        AddIdItem Me.Controls("cboPos" & i), "topLeft", T("form.frmPageNum.pos.topLeft")
        AddIdItem Me.Controls("cboPos" & i), "chapter", T("form.frmPageNum.pos.chapter")
        AddIdItem Me.Controls("cboPos" & i), "outside", T("form.frmPageNum.pos.outside")
        AddIdItem Me.Controls("cboPos" & i), "outsideBottom", T("form.frmPageNum.pos.outsideBottom")
        AddIdItem Me.Controls("cboPos" & i), "none", T("form.frmPageNum.pos.none")
    Next i
    ' state: "cover;page|kind|position;..." (what the document holds now, or sensible defaults)
    parts = Split(SK_PageNumFormState(), ";")
    chkCover.Value = (parts(0) = "1")
    For i = 1 To UBound(parts)
        If i > ROWS_MAX Then
            mBeyond = mBeyond & ";" & parts(i)      ' not shown: kept as they are (final review #4)
        Else
            f = Split(parts(i), "|")
            Me.Controls("txtPage" & i).Text = f(0)
            SelectId Me.Controls("cboKind" & i), f(1)
            SelectId Me.Controls("cboPos" & i), f(2)
        End If
    Next i
End Sub

Private Sub SelectId(ByVal cbo As Object, ByVal id As String)
    Dim k As Long
    For k = 0 To cbo.ListCount - 1
        If CStr(cbo.List(k, 0)) = id Then cbo.ListIndex = k: Exit Sub
    Next k
End Sub

' "page|kind|position;..." of the filled rows plus the marks the form could not show (what Terapkan
' applies, so only a mark the user cleared from a row is removed; also the SK_FormProbe hook).
Public Function RowsText() As String
    Dim i As Long, s As String
    For i = 1 To ROWS_MAX
        If Len(Trim$(Me.Controls("txtPage" & i).Text)) > 0 Then
            If Len(s) > 0 Then s = s & ";"
            s = s & Trim$(Me.Controls("txtPage" & i).Text) & "|" & _
                ComboChoiceId(Me.Controls("cboKind" & i)) & "|" & ComboChoiceId(Me.Controls("cboPos" & i))
        End If
    Next i
    If Len(s) = 0 Then RowsText = Mid$(mBeyond, 2) Else RowsText = s & mBeyond
End Function

Public Sub btnApply_Click()
    ' SK_PageNumApply supplies its own undo record and messages; the form stays open when rejected
    If SK_PageNumApply(CBool(chkCover.Value), RowsText()) Then
        Me.Hide
        Notify T("msg.pagenum.done")
        Unload Me
    End If
End Sub

Public Sub btnClose_Click()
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
