Attribute VB_Name = "modDispatch"
Option Explicit

' Per-session answers keyed by document FullName: "No" to converting an old .doc (M3) and the
' Track Changes question (M7) are asked once per document, not on every shortcut.
Private mOldFormatNo As Object
Private mTrackAnswer As Object

Public Sub SK_Run(ByVal actionId As String)
    Dim undoOpen As Boolean, trackDoc As Document, codesHidden As Boolean
    Dim lErrNum As Long, sErrDesc As String, sErrSrc As String
    On Error GoTo Fail
    EnsureStarted
    SK_ClearLastMessage
    gStep = "precheck"
    If Not PreCheck(actionId) Then Exit Sub
    gStep = "prepare"
    If NeedsDocument(actionId) Then codesHidden = HideFieldCodes()      ' R36
    If NeedsDocument(actionId) Then
        If PauseTracking(ActiveDocument) Then Set trackDoc = ActiveDocument
    End If
    If NeedsStyles(actionId) Then
        If Not StyleConsent(ActiveDocument) Then GoTo Done     ' Ruling R25
        EnsureStyles ActiveDocument
    End If
    ' dialog openers (and remap, whose preview may be cancelled) hold no undo record here; their
    ' apply step styles the document first and then opens its own record (Ruling R9 order)
    Select Case actionId
        Case "setup.open", "pagegen.open", "pagenum.open", "remap.headings"
        Case Else: undoOpen = BeginUndo(actionId)
    End Select
    gStep = "route"
    Route actionId
Done:
    If undoOpen Then EndUndo
    If Not trackDoc Is Nothing Then ResumeTracking trackDoc
    RestoreFieldCodes codesHidden
    Exit Sub
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    sErrSrc = Err.Source
    WriteLog "ERROR action=" & actionId & " word=" & Application.Version & " err=" & lErrNum & _
             " " & sErrDesc & " src=" & sErrSrc & " step=" & gStep
    Notify "Maaf, perintah '" & actionId & "' gagal dijalankan." & vbCr & _
           "Rincian: " & sErrDesc & vbCr & _
           "Catatan lengkap: " & SK_HomeDir() & "\log.txt", True
    Resume Done
End Sub

Private Sub Route(ByVal actionId As String)
    Select Case actionId
        Case "sk.ping", "sk.bodyping": Notify "pong"
        Case "sk.fail": Err.Raise 5, "sk.fail", "uji kegagalan"
        Case "heading.1", "heading.2", "heading.3", "heading.4", "heading.5", _
             "heading.6", "heading.7", "heading.8", "heading.9"
            DoHeading CLng(Mid$(actionId, 9))
        Case "title.nonchapter": DoNonChapter
        Case "title.subtitle": DoSubtitle
        Case "style.normal": DoNormal
        Case "body.1", "body.2", "body.3", "body.4", "body.5", "body.6", "body.7", "body.8", "body.9"
            DoBody CLng(Mid$(actionId, 6))
        Case "list.1", "list.2", "list.3": DoListItem CLng(Mid$(actionId, 6))
        Case "spacing.1": DoSpacing 1
        Case "spacing.15": DoSpacing 1.5
        Case "spacing.2": DoSpacing 2
        Case "caption.figure": InsertCaption "figure"
        Case "caption.table": InsertCaption "table"
        Case "caption.appendix": InsertCaption "appendix"
        Case "caption.custom": InsertCaption "custom", ChooseCustomLabel(GetDocProfile(ActiveDocument))
        Case "list.figures": InsertCaptionList "figure"
        Case "list.tables": InsertCaptionList "table"
        Case "list.appendices": InsertCaptionList "appendix"
        Case "list.custom": InsertCaptionList "custom", ChooseCustomLabel(GetDocProfile(ActiveDocument))
        Case "toc.insert": InsertToc
        Case "fields.update": UpdateAllFields ActiveDocument
        Case "numbering.update"
            EnsureStyles ActiveDocument, True
            RepairChapterFields ActiveDocument
        Case "section.break": DoSectionBreak
        Case "page.roman": DoPageMark "lowerRoman", "front"
        Case "page.romanUpper": DoPageMark "upperRoman", "front"
        Case "page.arabicBottom": DoPageMark "arabic", "bottomCenter"
        Case "page.arabicTopRight": DoPageMark "arabic", "topRight"
        Case "page.arabicTopLeft": DoPageMark "arabic", "topLeft"
        Case "page.arabicTopCenter": DoPageMark "arabic", "topCenter"
        Case "page.arabicBottomLeft": DoPageMark "arabic", "bottomLeft"
        Case "page.arabicBottomRight": DoPageMark "arabic", "bottomRight"
        Case "page.arabicChapter": DoPageMark "arabic", "chapter"
        Case "page.arabicOutside": DoPageMark "arabic", "outside"
        Case "page.togglePosition": DoTogglePosition
        Case "page.autoChapter": AutoChapter ActiveDocument
        Case "page.clear": DoPageMark "none", "none"
        Case "page.continue": DoPageContinue False
        Case "page.restart": DoPageContinue True
        Case "page.landscape": DoLandscape True
        Case "page.portrait": DoLandscape False
        Case "remap.headings": DoRemap
        Case "addin.toggle": ToggleAddin
        Case "settings.keysCtrl": SwitchKeysProfile "ctrl"
        Case "settings.keysAlt": SwitchKeysProfile "alt"
        Case "settings.langId": SetUiLanguage "id"
        Case "settings.langEn": SetUiLanguage "en"
        Case "help.shortcuts": ShowShortcuts
        Case "setup.open"
            If SK_IsQuiet() Then Notify "Setup Dokumen dibuka lewat tab SkripsiKit." Else frmSetup.Show
        Case "pagegen.open"
            If SK_IsQuiet() Then Notify "Generator nomor halaman dibuka lewat tab SkripsiKit." Else frmPageGen.Show
        Case "pagenum.open"
            If SK_IsQuiet() Then Notify "Form No. Halaman dibuka lewat tab SkripsiKit." Else frmPageNum.Show
        Case "export.pdf": ExportPdf
        Case "proofing.language": SetProofingLanguage
        Case "chapter.format": DoChapterFormat
        Case "format.copy": Selection.CopyFormat
        Case "format.paste": Selection.PasteFormat
        Case "settings.reset": ResetSettings
        Case "help.tutorial": ShowTutorial
        Case Else
            Notify "Perintah '" & actionId & "' tidak dikenal.", True
    End Select
End Sub

Private Function NeedsDocument(ByVal actionId As String) As Boolean
    Select Case actionId
        Case "addin.toggle", "settings.reset", "settings.keysCtrl", "settings.keysAlt", _
             "settings.langId", "settings.langEn", "help.shortcuts", "help.tutorial"
            NeedsDocument = False
        Case Else
            NeedsDocument = True
    End Select
End Function

Private Function NeedsStyles(ByVal actionId As String) As Boolean
    Select Case Split(actionId, ".")(0)
        Case "heading", "title", "style", "body", "list", "caption", "toc", "numbering"
            NeedsStyles = True            ' remap styles only when the user applies the preview (RemapCommit)
    End Select
End Function

Private Function NeedsBodyStory(ByVal actionId As String) As Boolean
    Select Case Split(actionId, ".")(0)
        Case "heading", "title", "style", "body", "list", "caption", "toc", "remap"
            NeedsBodyStory = True
        Case Else
            NeedsBodyStory = (actionId = "sk.bodyping" Or actionId = "section.break")   ' M15
    End Select
End Function

Private Function PreCheck(ByVal actionId As String) As Boolean
    If Not NeedsDocument(actionId) Then PreCheck = True: Exit Function
    If Not HasUserDocument() Then
        Notify "Buka atau buat dokumen dulu, lalu ulangi perintah ini."
        Exit Function
    End If
    Dim doc As Document
    Set doc = ActiveDocument
    If doc.ProtectionType <> wdNoProtection Then
        Notify "Dokumen ini terkunci (dilindungi). Buka kuncinya dulu: Review > Restrict Editing."
        Exit Function
    End If
    If doc.ReadOnly Then
        Notify "Dokumen ini hanya-baca (read-only). Simpan sebagai salinan baru dulu (File > Save As)."
        Exit Function
    End If
    If Not CheckOldFormat(doc) Then Exit Function
    If NeedsBodyStory(actionId) Then
        If Selection.StoryType <> wdMainTextStory Then
            Notify "Letakkan kursor di isi dokumen (bukan di header, footer, atau catatan kaki), lalu ulangi."
            Exit Function
        End If
    End If
    PreCheck = True
End Function

' Word may briefly hold the add-in template itself as an internal document after a key rebind (see
' modKeys ReleaseTemplateDocument); that one is never a document to work on.
Private Function HasUserDocument() As Boolean
    On Error Resume Next
    If Documents.Count = 0 Then Exit Function
    HasUserDocument = (StrComp(ActiveDocument.FullName, ThisDocument.FullName, vbTextCompare) <> 0)
End Function

Private Function CheckOldFormat(ByVal doc As Document) As Boolean
    Dim d As Object, mode As Long
    On Error Resume Next
    CheckOldFormat = True
    Set d = doc
    mode = 15
    mode = d.CompatibilityMode
    If mode <= 12 Then
        If mOldFormatNo Is Nothing Then Set mOldFormatNo = CreateObject("Scripting.Dictionary")
        If mOldFormatNo.Exists(doc.FullName) Then Exit Function
        If Ask("Dokumen ini memakai format Word lama (.doc / mode kompatibilitas)." & vbCr & _
               "Beberapa fitur SkripsiKit butuh format baru. Ubah ke format baru sekarang?") Then
            Err.Clear
            d.Convert
            If Err.Number <> 0 Then
                Notify "Dokumen lama tidak bisa diubah otomatis ke format baru. Simpan sebagai .docx lewat File > Save As, lalu ulangi.", True
                CheckOldFormat = False
            End If
        Else
            mOldFormatNo(doc.FullName) = True
        End If
    End If
End Function

' M7: with Track Changes on, every style, field and section change would become a revision and
' flood a supervisor-reviewed draft. Ask once per document whether to pause tracking while
' SkripsiKit works. True = tracking was switched off and must be resumed.
Private Function PauseTracking(ByVal doc As Document) As Boolean
    Dim key As String
    On Error GoTo PauseDone
    If Not doc.TrackRevisions Then Exit Function
    key = doc.FullName
    If mTrackAnswer Is Nothing Then Set mTrackAnswer = CreateObject("Scripting.Dictionary")
    If Not mTrackAnswer.Exists(key) Then
        mTrackAnswer(key) = Ask("Lacak Perubahan (Track Changes) sedang aktif di dokumen ini, jadi setiap perubahan " & _
            "format oleh SkripsiKit akan tercatat sebagai revisi." & vbCr & _
            "Matikan sementara selama perintah SkripsiKit berjalan? Lacak Perubahan dinyalakan lagi sesudahnya.")
    End If
    If mTrackAnswer(key) Then
        doc.TrackRevisions = False
        PauseTracking = True
    End If
PauseDone:
End Function

Private Sub ResumeTracking(ByVal doc As Document)
    On Error Resume Next
    doc.TrackRevisions = True
End Sub

' Used by frmSetup: same ordering as SK_Run (styles first, then one undo record), errors reported via Notify.
Public Function SK_ApplySetupSafe(ByVal specJson As String) As Boolean
    Dim undoOpen As Boolean, lErrNum As Long, sErrDesc As String, codesHidden As Boolean
    Dim spec As Object
    On Error GoTo Fail
    codesHidden = HideFieldCodes()
    Set spec = ParseJsonObject(specJson)
    If spec Is Nothing Then Err.Raise 5, "SK_ApplySetup", "spec JSON tidak valid"
    SetDocSpec ActiveDocument, spec
    EnsureStyles ActiveDocument, True
    undoOpen = BeginUndo("setup.open")
    ApplyPageSetup ActiveDocument, GetDocProfile(ActiveDocument)
    SK_ApplySetupSafe = True
Done:
    On Error Resume Next
    If undoOpen Then EndUndo
    RestoreFieldCodes codesHidden
    Exit Function
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR action=setup.open word=" & Application.Version & " err=" & lErrNum & " " & sErrDesc
    Notify "Maaf, setup dokumen gagal diterapkan." & vbCr & "Rincian: " & sErrDesc & vbCr & _
           "Catatan lengkap: " & SK_HomeDir() & "\log.txt", True
    Resume Done
End Function

Public Function BeginUndo(ByVal actionId As String) As Boolean
    If Val(Application.Version) < 14 Then Exit Function
    If Documents.Count = 0 Then Exit Function
    On Error Resume Next
    Dim app As Object
    Set app = Application
    app.UndoRecord.StartCustomRecord "SkripsiKit: " & actionId
    BeginUndo = (Err.Number = 0)
End Function

Public Sub EndUndo()
    On Error Resume Next
    Dim app As Object
    Set app = Application
    app.UndoRecord.EndCustomRecord
End Sub
