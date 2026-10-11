Option Explicit

Private Sub UserForm_Initialize()
    Dim lines() As String, i As Long, parts() As String, text As String
    text = SK_TitleListText()
    If Len(text) > 0 Then
        lines = Split(text, vbLf)
        For i = 0 To UBound(lines)
            parts = Split(lines(i), "|", 3)
            lstTitles.AddItem parts(2)           ' BAB rows already start with their number (B11)
        Next i
    End If
    AddIdItem cboLayout, "kananAtas", "Kanan atas; halaman pertama tiap BAB di bawah tengah"
    AddIdItem cboLayout, "bawahTengah", "Bawah tengah di semua halaman"
    AddIdItem cboLayout, "kananBawah", "Kanan bawah di semua halaman"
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
    ' SK_PageGen supplies its own undo record and error report; the form stays open (selection kept)
    ' when the request is rejected or fails
    If SK_PageGen(startIdx, ComboChoiceId(cboLayout), CBool(chkBiblio.Value), _
                  CBool(chkOddEven.Value)) Then
        Me.Hide
        Notify "Nomor halaman sudah dibuat. Periksa dengan Print Preview."
        Unload Me
    End If
End Sub

Private Sub btnReset_Click()
    Dim undoOpen As Boolean, lErrNum As Long, sErrDesc As String
    If Not Ask("Hapus semua nomor halaman di dokumen ini?") Then Exit Sub
    On Error GoTo Fail
    undoOpen = BeginUndo("pagegen.reset")
    PageReset ActiveDocument
Done:
    On Error Resume Next
    If undoOpen Then EndUndo
    Exit Sub
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR frmPageGen.reset err=" & lErrNum & " " & sErrDesc
    Notify "Maaf, nomor halaman gagal dihapus." & vbCr & "Rincian: " & sErrDesc, True
    Resume Done
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
