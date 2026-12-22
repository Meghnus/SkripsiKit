Option Explicit

' Ruling R24: every preset combo starts with the "follow profile" item (writes no preset); the text
' boxes follow the chosen profile; BuildSetupSpec (modSettings) writes an override only for a value
' that differs from the profile. The same functions back the SK_SetupSpecFor test hook.

Private mLoading As Boolean

Private Sub FillCombo(ByVal cbo As Object, ByVal items As Variant, ByVal current As String, _
                      ByVal withFollow As Boolean)
    Dim i As Long, id As String
    cbo.Clear
    If withFollow Then AddIdItem cbo, "", T("form.frmSetup.follow")
    For i = 0 To UBound(items)
        id = LabelId(CStr(items(i)))                                 ' "id - text": the combo shows only the text (B14)
        AddIdItem cbo, id, Mid$(CStr(items(i)), Len(id) + 4)
        If Len(current) > 0 And LCase$(id) = LCase$(current) Then cbo.ListIndex = cbo.ListCount - 1
    Next i
    If cbo.ListIndex < 0 Then cbo.ListIndex = 0
    FitListRows cbo
End Sub

Private Function ComboId(ByVal cbo As Object) As String
    ComboId = ComboChoiceId(cbo)
End Function

Private Function PresetOf(ByVal spec As Object, ByVal group As String) As String
    If Not spec.Exists("presets") Then Exit Function
    If TypeName(spec("presets")) <> "Dictionary" Then Exit Function
    If spec("presets").Exists(group) Then PresetOf = CStr(spec("presets")(group))
End Function

Private Sub AddPreset(ByVal d As Object, ByVal group As String, ByVal cbo As Object)
    If cbo.ListIndex < 0 Then Exit Sub
    If Len(ComboId(cbo)) > 0 Then d(group) = ComboId(cbo)       ' "" = ikuti profil
End Sub

Private Function ChosenPresets() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    AddPreset d, "numbering", cboNumbering
    AddPreset d, "spacing", cboSpacing
    AddPreset d, "margin", cboMargin
    AddPreset d, "caption", cboCaption
    AddPreset d, "pagenum", cboPage
    AddPreset d, "underHeading", cboUnder
    Set ChosenPresets = d
End Function

Private Function FieldValues() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("font") = txtFont.Text
    d("size") = txtSize.Text
    d("headSize") = txtHeadSize.Text
    d("label") = txtChapterLabel.Text
    d("paper") = ComboId(cboPaper)
    d("headBold") = ComboId(cboHeadBold)
    d("footnote") = ComboId(cboFootnote)
    Set FieldValues = d
End Function

' Reload the text boxes from the selected profile + presets. allFields=False reloads only what the
' numbering preset changes (chapter label, chapter title size).
Private Sub LoadFields(ByVal allFields As Boolean)
    Dim f As Object, wasLoading As Boolean
    If Len(ComboId(cboProfile)) = 0 Then Exit Sub
    wasLoading = mLoading
    mLoading = True
    Set f = SetupFieldValues(ComboId(cboProfile), ChosenPresets(), ChosenPractice())
    If allFields Then
        txtFont.Text = f("font")
        txtSize.Text = f("size")
        FillCombo cboPaper, PaperItems(), CStr(f("paper")), False
    End If
    txtHeadSize.Text = f("headSize")
    txtChapterLabel.Text = f("label")
    mLoading = wasLoading
End Sub

Private Function PaperItems() As Variant
    PaperItems = Array("A4 - " & T("form.frmSetup.paper.A4"), "Letter - " & T("form.frmSetup.paper.Letter"), _
                       "Legal - " & T("form.frmSetup.paper.Legal"), "F4 - " & T("form.frmSetup.paper.F4"), _
                       "Kuarto - " & T("form.frmSetup.paper.Kuarto"), "B5 - " & T("form.frmSetup.paper.B5"), _
                       "A5 - " & T("form.frmSetup.paper.A5"))
End Function

Private Sub UpdateSource()
    Dim prof As Object, id As String, practice As String, note As String
    id = ComboId(cboProfile)
    If Len(id) = 0 Then Exit Sub
    Set prof = ResolveFormatProfile(id)
    practice = PracticeLine(prof)
    If id <> "umum" Then note = T("form.frmSetup.sourceNote")
    If Len(practice) > 0 And Len(note) > 0 Then practice = practice & " "      ' both fit on one line
    note = practice & note
    If Len(note) > 0 Then note = vbCr & note
    lblSource.Caption = T("form.frmSetup.source", ShownSource(prof, "-")) & note
    UpdateRepoPractice prof
End Sub

' "Ikuti praktik repositori": shown only for a profile with measured repository values (repoPractice);
' the rows below move up when it is hidden, so the form has no empty band. The design layout holds the
' checkbox, so the theme chooses compact spacing for the tallest state and the form only gets shorter.
Private Sub UpdateRepoPractice(ByVal prof As Object)
    Dim wasLoading As Boolean, y As Single, moved As Single
    wasLoading = mLoading
    mLoading = True
    If RepoPracticeValues(prof) Is Nothing Then
        chkRepoPractice.Value = False
        chkRepoPractice.Visible = False
        lblRepoHint.Visible = False
        y = chkRepoPractice.Top
    Else
        chkRepoPractice.Caption = RepoPracticeCaption(prof)
        chkRepoPractice.Visible = True
        lblRepoHint.AutoSize = False
        lblRepoHint.Width = lblSource.Left + lblSource.Width - lblRepoHint.Left
        lblRepoHint.Caption = RepoPracticeHint(prof)
        lblRepoHint.AutoSize = True                        ' word-wrapped: grows downwards to fit
        lblRepoHint.Visible = True
        y = lblRepoHint.Top + lblRepoHint.Height + 3
    End If
    mLoading = wasLoading
    moved = btnSaveProfile.Top
    lblSource.Top = y
    btnSaveProfile.Top = lblSource.Top + lblSource.Height + 8
    btnApply.Top = btnSaveProfile.Top
    btnCancel.Top = btnSaveProfile.Top
    ThemeResize Me, btnSaveProfile.Top - moved             ' height, scroll bar, button faces and bar (modTheme)
End Sub

Private Function ChosenPractice() As Boolean
    ChosenPractice = chkRepoPractice.Visible And chkRepoPractice.Value
End Function

Private Sub chkRepoPractice_Click()
    If mLoading Then Exit Sub
    LoadFields True
End Sub

' Mode Tugas (owner round 4): the "Pedoman" list shows the profiles of the chosen document type only.
' B4: the search box narrows that list further; every typed word must appear in the name or the id.
Private Sub FillProfiles(ByVal kind As String, ByVal current As String)
    Dim ids As Collection, i As Long, id As String, q As String
    cboProfile.Clear
    q = txtProfileSearch.Text
    Set ids = ListFormatProfiles()
    For i = 1 To ids.Count
        id = CStr(ids(i))
        If ProfileDocType(id) = kind Then
            If ProfileMatches(id, ProfileName(id), q, ProfileKeywords(id)) Then
                AddIdItem cboProfile, id, ProfileName(id)
                If id = current Then cboProfile.ListIndex = cboProfile.ListCount - 1
            End If
        End If
    Next i
    If cboProfile.ListIndex < 0 And cboProfile.ListCount > 0 Then cboProfile.ListIndex = 0
    FitListRows cboProfile
End Sub

' The dimmed text inside the empty search box; a click on it is a click into the box.
Private Sub lblProfileSearch_Click()
    txtProfileSearch.SetFocus
End Sub

Private Sub txtProfileSearch_Change()
    Dim current As String
    lblProfileSearch.Visible = (Len(txtProfileSearch.Text) = 0)
    If mLoading Then Exit Sub
    mLoading = True
    current = ComboId(cboProfile)
    FillProfiles ComboId(cboKind), current
    mLoading = False
    If Len(ComboId(cboProfile)) > 0 And ComboId(cboProfile) <> current Then LoadFields True
    UpdateSource
End Sub

Private Sub UserForm_Initialize()
    Dim spec As Object, i As Long, p As Object, kinds As Variant, kind As String
    ApplyFormCaptions Me
    mLoading = True
    SyncUndoneSetup ActiveDocument                  ' a Setup undone with Ctrl+Z: show the setup in force
    Set spec = GetDocSpec(ActiveDocument)
    Set p = GetDocProfile(ActiveDocument)
    kind = ProfileDocType(CStr(spec("base")))
    kinds = DocTypes()
    For i = 0 To UBound(kinds)
        AddIdItem cboKind, CStr(kinds(i)), T("form.frmSetup.kind." & kinds(i))
        If kinds(i) = kind Then cboKind.ListIndex = i
    Next i
    If cboKind.ListIndex < 0 Then cboKind.ListIndex = 0
    FitListRows cboKind
    FillProfiles ComboId(cboKind), CStr(spec("base"))
    FillCombo cboNumbering, Array("desimal - " & T("form.frmSetup.numbering.desimal"), _
        "huruf - " & T("form.frmSetup.numbering.huruf"), _
        "angka - " & T("form.frmSetup.numbering.angka"), _
        "bab-arab - " & T("form.frmSetup.numbering.bab-arab"), _
        "ipb - " & T("form.frmSetup.numbering.ipb"), _
        "romawi-huruf - " & T("form.frmSetup.numbering.romawi-huruf"), _
        "pkm - " & T("form.frmSetup.numbering.pkm"), _
        "tanpa-nomor - " & T("form.frmSetup.numbering.tanpa-nomor"), _
        "chapter - " & T("form.frmSetup.numbering.chapter")), PresetOf(spec, "numbering"), True
    FillCombo cboSpacing, Array("1.5 - " & T("form.frmSetup.spacing.1.5"), _
        "2 - " & T("form.frmSetup.spacing.2"), _
        "1 - " & T("form.frmSetup.spacing.1")), PresetOf(spec, "spacing"), True
    FillCombo cboMargin, Array("4-3-4-3 - " & T("form.frmSetup.margin.4-3-4-3"), _
        "3-3-4-3 - " & T("form.frmSetup.margin.3-3-4-3"), _
        "3-3-3-3 - " & T("form.frmSetup.margin.3-3-3-3"), _
        "cermin - " & T("form.frmSetup.margin.cermin")), PresetOf(spec, "margin"), True
    FillCombo cboCaption, Array("perChapter - " & T("form.frmSetup.caption.perChapter"), _
        "sequential - " & T("form.frmSetup.caption.sequential"), _
        "romanChapter - " & T("form.frmSetup.caption.romanChapter"), _
        "apa - " & T("form.frmSetup.caption.apa")), PresetOf(spec, "caption"), True
    FillCombo cboPage, Array("kananAtas - " & T("form.frmSetup.pagenum.kananAtas"), _
        "bawahTengah - " & T("form.frmSetup.pagenum.bawahTengah"), _
        "kananBawah - " & T("form.frmSetup.pagenum.kananBawah"), _
        "kananBawahBab - " & T("form.frmSetup.pagenum.kananBawahBab")), PresetOf(spec, "pagenum"), True
    FillCombo cboUnder, Array("margin - " & T("form.frmSetup.underHeading.margin"), _
        "headingText - " & T("form.frmSetup.underHeading.headingText")), PresetOf(spec, "underHeading"), True
    FillCombo cboHeadBold, Array("ya - " & T("form.frmSetup.headBold.ya"), _
        "tidak - " & T("form.frmSetup.headBold.tidak")), SetupHeadBoldChoice(spec), True
    FillCombo cboFootnote, Array("continuous - " & T("form.frmSetup.footnote.continuous"), _
        "perChapter - " & T("form.frmSetup.footnote.perChapter")), SetupFootnoteChoice(spec), True
    FillCombo cboPaper, PaperItems(), PStr(p, "page.paper", "A4"), False
    ' current document values (its own overrides included); unchanged values write no override
    txtFont.Text = PStr(p, "body.font", "Times New Roman")
    txtSize.Text = CStr(PNum(p, "body.size", 12))
    txtHeadSize.Text = CStr(PNum(p, "headings.1.size", 12))
    txtChapterLabel.Text = PStr(p, "numbering.chapterLabel", "BAB")
    mLoading = False
    UpdateSource
    mLoading = True
    chkRepoPractice.Value = chkRepoPractice.Visible And SpecRepoPractice(spec)   ' the setup in force
    mLoading = False
End Sub

Private Sub cboKind_Change()
    If mLoading Then Exit Sub
    mLoading = True
    FillProfiles ComboId(cboKind), ""
    mLoading = False
    UpdateSource
    LoadFields True
End Sub

Private Sub cboProfile_Change()
    If mLoading Then Exit Sub
    UpdateSource
    LoadFields True
End Sub

Private Sub cboNumbering_Change()
    If mLoading Then Exit Sub
    LoadFields False
End Sub

Private Function BuildSpecJson() As String
    BuildSpecJson = JsonConverter.ConvertToJson( _
        BuildSetupSpec(ActiveDocument, ComboId(cboProfile), ChosenPresets(), FieldValues(), ChosenPractice()))
End Function

Public Sub btnApply_Click()
    Dim specText As String, problem As String
    Dim lErrNum As Long, sErrDesc As String
    On Error GoTo Fail
    ' B4: a search with no match leaves the combo empty; refuse before anything is built or saved
    If Len(ComboId(cboProfile)) = 0 Then
        ShowMessage T("msg.setup.noProfile")
        Exit Sub
    End If
    ' validate before anything is built or saved; the form stays open on invalid input
    problem = SetupInputError(txtSize.Text, txtHeadSize.Text, txtChapterLabel.Text)
    If Len(problem) > 0 Then
        ShowMessage problem
        Exit Sub
    End If
    specText = BuildSpecJson()
    ' SK_ApplySetupSafe: style setup first, then one undo record, errors reported via Notify
    If SK_ApplySetupSafe(specText) Then
        Me.Hide
        Notify T("msg.setup.done")
        Unload Me
    End If
    Exit Sub
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR frmSetup.apply err=" & lErrNum & " " & sErrDesc
    Notify T("msg.err.setupForm", sErrDesc), True
End Sub

Public Sub btnSaveProfile_Click()
    Dim profName As String, id As String, problem As String, i As Long
    On Error GoTo Fail
    If Len(ComboId(cboProfile)) = 0 Then
        ShowMessage T("msg.setup.noProfile")
        Exit Sub
    End If
    problem = SetupInputError(txtSize.Text, txtHeadSize.Text, txtChapterLabel.Text)
    If Len(problem) > 0 Then
        ShowMessage problem
        Exit Sub
    End If
    profName = Trim$(InputBox(T("msg.setup.profileName"), "SkripsiKit"))
    If Len(profName) = 0 Then Exit Sub
    id = SaveCustomProfile(profName, BuildSpecJson())
    If Len(id) = 0 Then Exit Sub                       ' the user kept an existing profile of that name
    mLoading = True
    For i = cboProfile.ListCount - 1 To 0 Step -1
        If CStr(cboProfile.List(i, 0)) = id Then cboProfile.RemoveItem i
    Next i
    AddIdItem cboProfile, id, ProfileName(id)
    cboProfile.ListIndex = cboProfile.ListCount - 1
    ' the new profile already holds every choice: presets back to "ikuti profil"
    cboNumbering.ListIndex = 0
    cboSpacing.ListIndex = 0
    cboMargin.ListIndex = 0
    cboCaption.ListIndex = 0
    cboPage.ListIndex = 0
    cboUnder.ListIndex = 0
    cboHeadBold.ListIndex = 0
    cboFootnote.ListIndex = 0
    mLoading = False
    UpdateSource
    LoadFields True
    Notify T("msg.setup.profileSaved", id)
    Exit Sub
Fail:
    mLoading = False
    Notify T("msg.err.profileSave", Err.Description), True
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
