Option Explicit

Private Const ROWS_MAX As Long = 5

Private Sub UserForm_Initialize()
    Dim i As Long, parts() As String, f() As String
    For i = 1 To ROWS_MAX
        AddIdItem Me.Controls("cboKind" & i), "lowerRoman", "Romawi kecil (i, ii)"
        AddIdItem Me.Controls("cboKind" & i), "upperRoman", "Romawi besar (I, II)"
        AddIdItem Me.Controls("cboKind" & i), "arabic", "Angka (1, 2)"
        AddIdItem Me.Controls("cboKind" & i), "none", "Tanpa nomor"
        AddIdItem Me.Controls("cboPos" & i), "bottomCenter", "Bawah tengah"
        AddIdItem Me.Controls("cboPos" & i), "bottomRight", "Bawah kanan"
        AddIdItem Me.Controls("cboPos" & i), "bottomLeft", "Bawah kiri"
        AddIdItem Me.Controls("cboPos" & i), "topRight", "Atas kanan"
        AddIdItem Me.Controls("cboPos" & i), "topCenter", "Atas tengah"
        AddIdItem Me.Controls("cboPos" & i), "topLeft", "Atas kiri"
        AddIdItem Me.Controls("cboPos" & i), "chapter", "Pola BAB"
        AddIdItem Me.Controls("cboPos" & i), "outside", "Sisi luar (ganjil/genap)"
        AddIdItem Me.Controls("cboPos" & i), "none", "(tanpa nomor)"
    Next i
    ' state: "cover;page|kind|position;..." (what the document holds now, or sensible defaults)
    parts = Split(SK_PageNumFormState(), ";")
    chkCover.Value = (parts(0) = "1")
    For i = 1 To UBound(parts)
        If i > ROWS_MAX Then Exit For
        f = Split(parts(i), "|")
        Me.Controls("txtPage" & i).Text = f(0)
        SelectId Me.Controls("cboKind" & i), f(1)
        SelectId Me.Controls("cboPos" & i), f(2)
    Next i
End Sub

Private Sub SelectId(ByVal cbo As Object, ByVal id As String)
    Dim k As Long
    For k = 0 To cbo.ListCount - 1
        If CStr(cbo.List(k, 0)) = id Then cbo.ListIndex = k: Exit Sub
    Next k
End Sub

Private Sub btnApply_Click()
    Dim i As Long, rowsText As String
    For i = 1 To ROWS_MAX
        If Len(Trim$(Me.Controls("txtPage" & i).Text)) > 0 Then
            If Len(rowsText) > 0 Then rowsText = rowsText & ";"
            rowsText = rowsText & Trim$(Me.Controls("txtPage" & i).Text) & "|" & _
                       ComboChoiceId(Me.Controls("cboKind" & i)) & "|" & ComboChoiceId(Me.Controls("cboPos" & i))
        End If
    Next i
    ' SK_PageNumApply supplies its own undo record and messages; the form stays open when rejected
    If SK_PageNumApply(CBool(chkCover.Value), rowsText) Then
        Me.Hide
        Notify "Nomor halaman sudah diatur. Periksa dengan Print Preview."
        Unload Me
    End If
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
