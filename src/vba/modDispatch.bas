Attribute VB_Name = "modDispatch"
Option Explicit

' Per-session answers keyed by document FullName: "No" to converting an old .doc (M3) and the
' Track Changes question (M7) are asked once per document, not on every shortcut.
Private mOldFormatNo As Object
Private mTrackAnswer As Object

Public Sub SK_Run(ByVal actionId As String)
    Dim undoOpen As Boolean, trackDoc As Document, codesHidden As Boolean, parked As Range
    Dim lErrNum As Long, sErrDesc As String, sErrSrc As String, busyKey As String, busyOn As Boolean
    On Error GoTo Fail
    EnsureStarted
    SK_ClearLastMessage
    gStep = "precheck"
    If NeedsDocument(actionId) And gEydBusy Then            ' M11, R3: the EYD checker is working (DoEvents)
        Notify T("msg.eyd.busy")
        Exit Sub
    End If
    If NeedsDocument(actionId) And gRemapBusy Then          ' a remap scan is working (its DoEvents)
        Notify T("msg.remap.busy")
        Exit Sub
    End If
    If NeedsDocument(actionId) And gSkBusy Then             ' a busy-wrapped action is working (its DoEvents)
        Notify T("msg.busy.wait")
        Exit Sub
    End If
    If Not PreCheck(actionId) Then Exit Sub
    ' a Setup undone with Ctrl+Z (Cek Format writes nothing: ProfileInForce)
    If NeedsDocument(actionId) And actionId <> "format.check" Then SyncUndoneSetup ActiveDocument
    gStep = "prepare"
    ' the EYD checker respects Track Changes and the field-code view and opens its own undo records; Cek
    ' Format only reads
    If NeedsDocument(actionId) And Not OwnsItsState(actionId) Then codesHidden = HideFieldCodes()   ' R36
    ' whole-document commands may make sections or page numbers, which Word refuses while the cursor
    ' is in a footnote (the paragraph commands are kept to the main text by PreCheck)
    If NeedsDocument(actionId) And Not OwnsItsState(actionId) And Not AtCursor(actionId) Then Set parked = ParkSelection()
    If NeedsDocument(actionId) And Not OwnsItsState(actionId) Then
        If PauseTracking(ActiveDocument) Then Set trackDoc = ActiveDocument
    End If
    If NeedsStyles(actionId) Then
        Select Case FirstContact(ActiveDocument)            ' Ruling R25, task 8a: old documents
            Case "remap"
                gStep = "remap"
                RemapFromChoice                             ' the command itself is not run
                GoTo Done
            Case "cancel"
                GoTo Done
        End Select
        If Left$(actionId, 8) = "heading." Then OfferAutoNumbering ActiveDocument
        EnsureStyles ActiveDocument
    End If
    ' dialog openers (and remap, whose preview may be cancelled) hold no undo record here; their
    ' apply step styles the document first and then opens its own record (Ruling R9 order); the
    ' shortcut list runs the row the user picks through SK_Run, which opens that action's own record
    Select Case actionId
        Case "setup.open", "pagegen.open", "pagenum.open", "remap.headings", "outline.insert", "chart.gantt", _
             "help.shortcuts", "help.tutorial", "help.tutorialPdf", "help.support", "help.report", "help.update"
        Case Else: If Not OwnsItsState(actionId) Then undoOpen = BeginUndo(actionId)
    End Select
    gStep = "route"
    busyKey = BusyMessageKey(actionId)                     ' long actions: no "Not Responding" look
    If Len(busyKey) > 0 Then
        BusyStart busyKey
        busyOn = True
    End If
    Route actionId
Done:
    If busyOn Then BusyEnd                                  ' normal and Fail paths (Resume Done) both end here
    If undoOpen Then EndUndo
    If Not trackDoc Is Nothing Then ResumeTracking trackDoc
    RestoreFieldCodes codesHidden
    UnparkSelection parked
    Exit Sub
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    sErrSrc = Err.Source
    WriteLog "ERROR action=" & actionId & " word=" & Application.Version & " err=" & lErrNum & _
             " " & sErrDesc & " src=" & sErrSrc & " step=" & gStep
    Notify T("msg.err.command", actionId, sErrDesc, SK_HomeDir()), True
    Resume Done
End Sub

Private Sub Route(ByVal actionId As String)
    Select Case actionId
        Case "sk.ping", "sk.bodyping": Notify T("msg.dispatch.pong")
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
        Case "biblio.format": DoTidyBiblio
        Case "format.check": DoCekFormat
        Case "toc.insert": InsertToc
        Case "fields.update": UpdateAllFields ActiveDocument
        Case "numbering.update"
            EnsureStyles ActiveDocument, True
            RepairChapterFields ActiveDocument
            MidChapterNotice ApplyFootnoteNumbering(ActiveDocument)   ' chapter sections, footnote starts
            If CoverTitlePass(ActiveDocument) Then RefreshTocs ActiveDocument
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
        Case "page.romanBottomCenter": DoPageMark "lowerRoman", "bottomCenter"
        Case "page.romanBottomLeft": DoPageMark "lowerRoman", "bottomLeft"
        Case "page.romanBottomRight": DoPageMark "lowerRoman", "bottomRight"
        Case "page.romanTopLeft": DoPageMark "lowerRoman", "topLeft"
        Case "page.romanTopCenter": DoPageMark "lowerRoman", "topCenter"
        Case "page.romanTopRight": DoPageMark "lowerRoman", "topRight"
        Case "page.romanOutside": DoPageMark "lowerRoman", "outside"
        Case "page.romanUpperBottomCenter": DoPageMark "upperRoman", "bottomCenter"
        Case "page.romanUpperBottomLeft": DoPageMark "upperRoman", "bottomLeft"
        Case "page.romanUpperBottomRight": DoPageMark "upperRoman", "bottomRight"
        Case "page.romanUpperTopLeft": DoPageMark "upperRoman", "topLeft"
        Case "page.romanUpperTopCenter": DoPageMark "upperRoman", "topCenter"
        Case "page.romanUpperTopRight": DoPageMark "upperRoman", "topRight"
        Case "page.romanUpperOutside": DoPageMark "upperRoman", "outside"
        Case "page.togglePosition": DoTogglePosition
        Case "page.autoChapter": AutoChapter ActiveDocument
        Case "page.clear": DoPageMark "none", "none"
        Case "page.continue": DoPageContinue False
        Case "page.restart": DoPageContinue True
        Case "page.landscape": DoLandscape True
        Case "page.portrait": DoLandscape False
        Case "page.removeBlank": DoRemoveBlankPages
        Case "remap.headings": DoRemap
        Case "addin.toggle": ToggleAddin
        Case "settings.keysCtrl": SwitchKeysProfile "ctrl"
        Case "settings.keysAlt": SwitchKeysProfile "alt"
        Case "settings.langId": SetUiLanguage "id"
        Case "settings.langEn": SetUiLanguage "en"
        Case "help.shortcuts": ShowShortcuts
        Case "setup.open"
            If SK_IsQuiet() Then Notify T("msg.dispatch.setupOpen") Else frmSetup.Show
        Case "outline.insert"
            If SK_IsQuiet() Then Notify T("msg.dispatch.outlineOpen") Else frmOutline.Show
        Case "pagegen.open"
            If SK_IsQuiet() Then Notify T("msg.dispatch.pagegenOpen") Else frmPageGen.Show
        Case "pagenum.open"
            If SK_IsQuiet() Then Notify T("msg.dispatch.pagenumOpen") Else frmPageNum.Show
        Case "chart.gantt"
            If SK_IsQuiet() Then Notify T("msg.dispatch.ganttOpen") Else frmGantt.Show
        Case "chart.shade": ToggleCellShade
        Case "chart.flow": InsertChart "flow"
        Case "chart.org": InsertChart "org"
        Case "export.pdf": ExportPdf
        Case "proofing.language": SetProofingLanguage
        Case "chapter.format": DoChapterFormat
        Case "format.copy": Selection.CopyFormat
        Case "format.paste": Selection.PasteFormat
        Case "layout.same": DoSame
        Case "chapnum.0", "chapnum.1", "chapnum.2", "chapnum.3", "chapnum.4", "chapnum.5", "chapnum.6", _
             "chapnum.7", "chapnum.8", "chapnum.9", "chapnum.d"
            DoChapterNumbers Mid$(actionId, 9)
        Case "settings.reset": ResetSettings
        Case "settings.resetAnswers": ResetRememberedAnswers
        Case "help.tutorial": ShowTutorial
        Case "help.tutorialPdf": ShowTutorialPdf
        Case "help.support": OpenWebPage URL_SUPPORT
        Case "help.update": OpenWebPage URL_UPDATE
        Case "help.report": OpenWebPage URL_REPORT
        Case "eyd.check", "eyd.panel", "eyd.toggleLive", "eyd.toggleLiveDoc", "eyd.toggleAdvanced", "eyd.toggleSkipItalic", "eyd.skipMark", "eyd.markData", "eyd.clearMarks", "eyd.lexToggle", "eyd.enableRules", "eyd.shortcut": EydRunAction actionId
        Case Else
            Notify T("msg.dispatch.unknown", actionId), True
    End Select
End Sub

' The long document actions (owner 2026-11-27: a 350-page book, "Not Responding" in a visible Word):
' SK_Run wraps these in BusyStart / BusyEnd, one status-bar message each. The page-number generator
' runs from its form and wraps itself (SK_PageGen in modPageNum).
Private Function BusyMessageKey(ByVal actionId As String) As String
    Select Case actionId
        Case "toc.insert": BusyMessageKey = "msg.busy.toc"
        Case "fields.update": BusyMessageKey = "msg.busy.fields"
        Case "layout.same": BusyMessageKey = "msg.busy.same"
        Case "chapnum.0", "chapnum.1", "chapnum.2", "chapnum.3", "chapnum.4", "chapnum.5", "chapnum.6", _
             "chapnum.7", "chapnum.8", "chapnum.9", "chapnum.d"
            BusyMessageKey = "msg.busy.numbering"
        Case "page.autoChapter": BusyMessageKey = "msg.busy.autoChapter"
        Case "export.pdf": BusyMessageKey = "msg.busy.pdf"
        Case "list.figures", "list.tables", "list.appendices", "list.custom": BusyMessageKey = "msg.busy.lists"
        Case "biblio.format": BusyMessageKey = "msg.busy.biblio"
        Case "format.check": BusyMessageKey = "msg.busy.format"
        Case "numbering.update": BusyMessageKey = "msg.busy.numbering"
        Case "page.roman", "page.romanUpper", "page.arabicBottom", "page.arabicTopRight", "page.arabicTopLeft", _
             "page.arabicTopCenter", "page.arabicBottomLeft", "page.arabicBottomRight", "page.arabicChapter", _
             "page.arabicOutside", "page.romanBottomCenter", "page.romanBottomLeft", "page.romanBottomRight", _
             "page.romanTopLeft", "page.romanTopCenter", "page.romanTopRight", "page.romanOutside", _
             "page.romanUpperBottomCenter", "page.romanUpperBottomLeft", "page.romanUpperBottomRight", _
             "page.romanUpperTopLeft", "page.romanUpperTopCenter", "page.romanUpperTopRight", _
             "page.romanUpperOutside", "page.togglePosition", "page.clear", "page.continue", "page.restart"
            BusyMessageKey = "msg.busy.pagemark"
        Case "page.landscape", "page.portrait": BusyMessageKey = "msg.busy.landscape"
    End Select
End Function

Private Function NeedsDocument(ByVal actionId As String) As Boolean
    Select Case actionId
        Case "addin.toggle", "settings.reset", "settings.resetAnswers", "settings.keysCtrl", "settings.keysAlt", _
             "settings.langId", "settings.langEn", "help.shortcuts", "help.tutorial", "help.tutorialPdf", _
             "help.support", "help.report", "help.update"
            NeedsDocument = False
        Case "eyd.toggleLive", "eyd.toggleAdvanced", "eyd.toggleSkipItalic", "eyd.lexToggle", "eyd.enableRules", _
             "eyd.shortcut"
            NeedsDocument = False
        Case Else
            NeedsDocument = True
    End Select
End Function

Private Function NeedsStyles(ByVal actionId As String) As Boolean
    Select Case Split(actionId, ".")(0)
        Case "heading", "title", "style", "body", "list", "caption", "toc", "numbering", "chapnum"
            NeedsStyles = True            ' remap styles only when the user applies the preview (RemapCommit)
        Case "chart"
            NeedsStyles = (actionId <> "chart.shade")   ' shading a cell needs no SkripsiKit styles
    End Select
End Function

Private Function NeedsBodyStory(ByVal actionId As String) As Boolean
    Select Case Split(actionId, ".")(0)
        Case "heading", "title", "style", "body", "list", "caption", "toc", "remap", "outline", "layout", "chapnum"
            NeedsBodyStory = True
        Case "chart"
            NeedsBodyStory = (actionId <> "chart.shade")
        Case Else
            NeedsBodyStory = (actionId = "sk.bodyping" Or actionId = "section.break")   ' M15
    End Select
End Function

Private Function PreCheck(ByVal actionId As String) As Boolean
    If Not NeedsDocument(actionId) Then PreCheck = True: Exit Function
    If Not HasUserDocument() Then
        Notify T("msg.doc.none")
        Exit Function
    End If
    Dim doc As Document
    Set doc = ActiveDocument
    If ReadsOnly(actionId) Then PreCheck = True: Exit Function      ' F41: protection and format do not matter
    If doc.ProtectionType <> wdNoProtection Then
        If IsMarkAction(actionId) Then Notify T("msg.eyd.markProtected") Else Notify T("msg.doc.locked")   ' F41
        Exit Function
    End If
    If doc.ReadOnly Then
        Notify T("msg.doc.readonly")
        Exit Function
    End If
    If Not CheckOldFormat(doc) Then Exit Function
    If NeedsBodyStory(actionId) Then
        If Selection.StoryType <> wdMainTextStory Then
            Notify T("msg.doc.notBody")
            Exit Function
        End If
    End If
    PreCheck = True
End Function

' Commands that work where the cursor is, also in a note (shading a table cell, copying a format, a
' caption): the cursor stays in the note.
Private Function AtCursor(ByVal actionId As String) As Boolean
    AtCursor = False
    Select Case Split(actionId, ".")(0)
        Case "caption", "chart", "format": AtCursor = True
    End Select
End Function

' The EYD checker's own actions (routed to EydRunAction): no paused tracking, no hidden field codes, no
' generic undo record (it opens its own). The same for Cek Format, which only reads the document.
Private Function OwnsItsState(ByVal actionId As String) As Boolean
    OwnsItsState = (Left$(actionId, 4) = "eyd." Or actionId = "format.check")
End Function

' F41 (Task 25): the EYD mark actions explain a protected document in their own words.
Private Function IsMarkAction(ByVal actionId As String) As Boolean
    Select Case actionId
        Case "eyd.skipMark", "eyd.clearMarks", "eyd.markData": IsMarkAction = True
    End Select
End Function

' F41: checking only reads text (spec 3.2), so a protected, read-only or old-format document is checked too.
Private Function ReadsOnly(ByVal actionId As String) As Boolean
    Select Case actionId
        Case "eyd.check", "eyd.panel", "format.check": ReadsOnly = True
    End Select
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
        If Ask(T("msg.doc.oldFormat")) Then
            Err.Clear
            d.Convert
            If Err.Number <> 0 Then
                Notify T("msg.doc.oldFormatFail"), True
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
        mTrackAnswer(key) = AskRemember("trackPause", T("msg.doc.track"))   ' "do not ask again" box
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
    Dim spec As Object, wasOwn As Boolean, busyOn As Boolean, parked As Range, prevSpec As String
    On Error GoTo Fail
    codesHidden = HideFieldCodes()
    Set parked = ParkSelection()                              ' Setup makes chapter sections (footnotes)
    BusyStart "msg.busy.setup"                                ' hourglass and status text: the styles of the whole document change
    busyOn = True
    Set spec = ParseJsonObject(specJson)
    If spec Is Nothing Then Err.Raise 5, "SK_ApplySetup", "spec JSON tidak valid"
    If Not SetupSwitchOk(ActiveDocument, spec) Then GoTo Done      ' task 8a: numbered titles knowingly
    SyncUndoneSetup ActiveDocument                                 ' the backup belongs to the setup in force
    prevSpec = DocSpecText(ActiveDocument)
    wasOwn = OwnNumbering(ActiveDocument)
    SetDocSpec ActiveDocument, spec
    EnsureStyles ActiveDocument, True
    If wasOwn And Not OwnNumbering(ActiveDocument) Then RenumberTitles ActiveDocument   ' no "BAB I BAB I"
    undoOpen = BeginUndo("setup.open")
    MarkSetup ActiveDocument, prevSpec                             ' Ctrl+Z brings the previous setup back
    ApplyPageSetup ActiveDocument, GetDocProfile(ActiveDocument)
    MidChapterNotice ApplyFootnoteNumbering(ActiveDocument)  ' footnote.restart (modFootnotes)
    MarkSetupDone ActiveDocument
    SK_ApplySetupSafe = True
Done:
    On Error Resume Next
    If undoOpen Then EndUndo
    If busyOn Then BusyEnd
    RestoreFieldCodes codesHidden
    UnparkSelection parked
    Exit Function
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    WriteLog "ERROR action=setup.open word=" & Application.Version & " err=" & lErrNum & " " & sErrDesc
    Notify T("msg.err.setup", sErrDesc, SK_HomeDir()), True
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
