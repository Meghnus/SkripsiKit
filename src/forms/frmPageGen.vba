Option Explicit

Private Sub UserForm_Initialize()
    Dim lines() As String, i As Long, parts() As String, text As String
    text = SK_TitleListText()
    If Len(text) > 0 Then
        lines = Split(text, vbLf)
        For i = 0 To UBound(lines)
            parts = Split(lines(i), "|", 3)
            If parts(1) = "BAB" Then
                lstTitles.AddItem parts(2) & "  (BAB)"
            Else
                lstTitles.AddItem parts(2)
            End If
        Next i
    End If
    cboLayout.AddItem "kananAtas - kanan atas; halaman pertama tiap BAB di bawah tengah"
    cboLayout.AddItem "bawahTengah - bawah tengah di semua halaman"
    cboLayout.AddItem "kananBawah - kanan bawah di semua halaman"
    cboLayout.ListIndex = 0
    chkBiblio.Value = True
    lblNote.Caption = "Jalankan generator ini paling akhir, setelah semua judul BAB dan judul non-bab sudah rapi."
End Sub

Private Sub btnRun_Click()
    Dim startIdx As Long
    If lstTitles.ListIndex < 0 Then
        MsgBox "Pilih judul tempat nomor Romawi dimulai (biasanya Lembar Pengesahan atau Kata Pengantar).", _
               vbInformation, "SkripsiKit"
        Exit Sub
    End If
    startIdx = lstTitles.ListIndex + 1
    Me.Hide
    ' SK_PageGen supplies its own undo record and error report
    SK_PageGen startIdx, Trim$(Split(cboLayout.Text, " - ")(0)), CBool(chkBiblio.Value), CBool(chkOddEven.Value)
    Notify "Nomor halaman sudah dibuat. Periksa dengan Print Preview."
    Unload Me
End Sub

Private Sub btnReset_Click()
    If Ask("Hapus semua nomor halaman di dokumen ini?") Then PageReset ActiveDocument
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
