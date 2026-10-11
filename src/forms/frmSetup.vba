Option Explicit

Private mLoading As Boolean

Private Sub FillCombo(ByVal cbo As Object, ByVal items As Variant, ByVal current As String)
    Dim i As Long
    cbo.Clear
    For i = 0 To UBound(items)
        cbo.AddItem items(i)
        If Len(current) > 0 And Split(items(i), " - ")(0) = current Then cbo.ListIndex = i
    Next i
    If cbo.ListIndex < 0 Then cbo.ListIndex = 0
End Sub

Private Function ComboId(ByVal cbo As Object) As String
    ComboId = Trim$(Split(cbo.Text, " - ")(0))
End Function

Private Function PresetOf(ByVal spec As Object, ByVal group As String) As String
    If Not spec.Exists("presets") Then Exit Function
    If spec("presets").Exists(group) Then PresetOf = CStr(spec("presets")(group))
End Function

Private Sub UpdateSource()
    Dim prof As Object, id As String
    id = cboProfile.Text
    If Len(id) = 0 Then Exit Sub
    Set prof = ResolveFormatProfile(id)
    lblSource.Caption = "Sumber: " & PStr(prof, "source", "-")
    If id <> "umum" Then lblSource.Caption = lblSource.Caption & vbCr & _
        "Pedoman sering berbeda antarfakultas. Cocokkan dengan pedoman fakultas Anda."
End Sub

Private Sub UserForm_Initialize()
    Dim spec As Object, ids As Collection, i As Long, p As Object
    mLoading = True
    Set spec = GetDocSpec(ActiveDocument)
    Set p = GetDocProfile(ActiveDocument)
    Set ids = ListFormatProfiles()
    For i = 1 To ids.Count
        cboProfile.AddItem ids(i)
        If ids(i) = CStr(spec("base")) Then cboProfile.ListIndex = i - 1
    Next i
    If cboProfile.ListIndex < 0 And cboProfile.ListCount > 0 Then cboProfile.ListIndex = 0
    FillCombo cboNumbering, Array("desimal - BAB I / 1.1 / 1.1.1", "huruf - BAB I / A. / 1. / a.", _
        "bab-arab - BAB 1 / 1.1 / 1.1.1", "ipb - I JUDUL dalam satu baris", "tanpa-nomor - judul tanpa nomor", _
        "chapter - CHAPTER I (skripsi berbahasa Inggris)"), PresetOf(spec, "numbering")
    FillCombo cboSpacing, Array("1.5 - spasi 1,5", "2 - spasi 2", "1 - spasi 1"), PresetOf(spec, "spacing")
    FillCombo cboMargin, Array("4-3-4-3 - atas 4, bawah 3, kiri 4, kanan 3 cm", _
        "3-3-4-3 - atas 3, bawah 3, kiri 4, kanan 3 cm", "3-3-3-3 - semua 3 cm", _
        "cermin - cetak bolak-balik (dalam 3, luar 2,5 cm)"), PresetOf(spec, "margin")
    FillCombo cboCaption, Array("perChapter - Gambar 4.1", "sequential - Gambar 1, 2, 3", _
        "romanChapter - Gambar IV.1", "apa - gaya APA (label tebal, judul miring)"), PresetOf(spec, "caption")
    FillCombo cboPage, Array("kananAtas - kanan atas, awal BAB bawah tengah", "bawahTengah - bawah tengah semua", _
        "kananBawah - kanan bawah semua"), PresetOf(spec, "pagenum")
    FillCombo cboPaper, Array("A4 - 21 x 29,7 cm", "Letter - 21,6 x 27,9 cm", "Legal - 21,6 x 35,6 cm"), _
        PStr(p, "page.paper", "A4")
    txtFont.Text = PStr(p, "body.font", "Times New Roman")
    txtSize.Text = CStr(PNum(p, "body.size", 12))
    txtHeadSize.Text = CStr(PNum(p, "headings.1.size", 12))
    txtChapterLabel.Text = PStr(p, "numbering.chapterLabel", "BAB")
    mLoading = False
    UpdateSource
End Sub

Private Sub cboProfile_Change()
    If Not mLoading Then UpdateSource
End Sub

Private Sub cboNumbering_Change()
    If mLoading Then Exit Sub
    Select Case ComboId(cboNumbering)
        Case "chapter": txtChapterLabel.Text = "CHAPTER"
        Case "ipb", "tanpa-nomor": txtChapterLabel.Text = ""
        Case Else: txtChapterLabel.Text = "BAB"
    End Select
End Sub

Private Function BuildSpecJson() As String
    Dim spec As Object, presets As Object, ov As Object, d As Object, h As Object
    Set spec = CreateObject("Scripting.Dictionary")
    Set presets = CreateObject("Scripting.Dictionary")
    Set ov = CreateObject("Scripting.Dictionary")
    spec("base") = cboProfile.Text
    presets("numbering") = ComboId(cboNumbering)
    presets("spacing") = ComboId(cboSpacing)
    presets("margin") = ComboId(cboMargin)
    presets("caption") = ComboId(cboCaption)
    presets("pagenum") = ComboId(cboPage)
    Set d = CreateObject("Scripting.Dictionary")
    If Len(Trim$(txtFont.Text)) > 0 Then d("font") = Trim$(txtFont.Text)
    If IsNumeric(txtSize.Text) Then d("size") = CDbl(txtSize.Text)
    Set ov("body") = d
    If IsNumeric(txtHeadSize.Text) Then
        Set h = CreateObject("Scripting.Dictionary")
        Set d = CreateObject("Scripting.Dictionary")
        d("size") = CDbl(txtHeadSize.Text)
        Set h("1") = d
        Set ov("headings") = h
    End If
    Set d = CreateObject("Scripting.Dictionary")
    d("paper") = ComboId(cboPaper)
    Set ov("page") = d
    Set d = CreateObject("Scripting.Dictionary")
    d("chapterLabel") = Trim$(txtChapterLabel.Text)
    Set ov("numbering") = d
    Set spec("presets") = presets
    Set spec("overrides") = ov
    BuildSpecJson = JsonConverter.ConvertToJson(spec)
End Function

Private Sub btnApply_Click()
    Dim specText As String, problem As String
    Dim lErrNum As Long, sErrDesc As String
    On Error GoTo Fail
    ' validate before anything is built or saved; the form stays open on invalid input
    problem = SetupInputError(txtSize.Text, txtHeadSize.Text, txtChapterLabel.Text)
    If Len(problem) > 0 Then
        MsgBox problem, vbInformation, "SkripsiKit"
        Exit Sub
    End If
    specText = BuildSpecJson()
    ' SK_ApplySetupSafe: style setup first, then one undo record, errors reported via Notify
    If SK_ApplySetupSafe(specText) Then
        Me.Hide
        Notify "Format dokumen sudah diterapkan."
        Unload Me
    End If
    Exit Sub
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR frmSetup.apply err=" & lErrNum & " " & sErrDesc
    Notify "Maaf, format dokumen gagal diterapkan." & vbCr & "Rincian: " & sErrDesc, True
End Sub

Private Sub btnSaveProfile_Click()
    Dim profName As String, id As String, problem As String
    On Error GoTo Fail
    problem = SetupInputError(txtSize.Text, txtHeadSize.Text, txtChapterLabel.Text)
    If Len(problem) > 0 Then
        MsgBox problem, vbInformation, "SkripsiKit"
        Exit Sub
    End If
    profName = Trim$(InputBox("Nama profil Anda (mis. FEB Kampus Saya):", "SkripsiKit"))
    If Len(profName) = 0 Then Exit Sub
    id = SaveCustomProfile(profName, BuildSpecJson())
    cboProfile.AddItem id
    cboProfile.ListIndex = cboProfile.ListCount - 1
    Notify "Profil tersimpan: " & id
    Exit Sub
Fail:
    Notify "Maaf, profil gagal disimpan." & vbCr & "Rincian: " & Err.Description, True
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
