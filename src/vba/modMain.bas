Attribute VB_Name = "modMain"
Option Explicit

Public Const APP_VERSION As String = "1.1.0"
Private mStarted As Boolean
Private mDeferTries As Long
Private mDeferPending As Boolean    ' an OnTime for SK_DeferredStartup is scheduled (EYD arms no tick meanwhile)

Public Function SK_Version() As String
    SK_Version = APP_VERSION
End Function

Public Sub AutoExec()
    SK_Startup
End Sub

' Word runs AutoExit when it quits or unloads the add-in: no mouse hook may outlive the code it calls, and no
' EYD tick stays scheduled (Task 27).
Public Sub AutoExit()
    On Error Resume Next
    EydShutdown
    WheelOff
End Sub

' Word runs AutoExec only when it starts itself (Start menu, desktop icon). Opened by a document
' double-click it starts as a COM server (-Embedding), or with /x, and AutoExec never runs: no key was
' bound and Ctrl+1 stayed Word's own line spacing (owner report 2026-10-22). The ribbon load then
' starts SkripsiKit once Word is idle; an invisible Word (automation, tests) is left to its caller.
' Task 27 (Spike 1): Word has one OnTime slot, so no EYD tick is armed while this is pending; its last line
' arms the first one (through EydInit, which arms only when no tick is pending).
Public Sub SK_DeferredStartup()
    mDeferPending = False
    If Not mStarted Then
        If Not Application.Visible Then
            mDeferTries = mDeferTries + 1
            If mDeferTries < 30 Then ScheduleStartup 2
            Exit Sub
        End If
        SK_Startup
    End If
    On Error Resume Next
    If CBool(SK_GetSetting("enabled")) Then EydInit
End Sub

Public Sub ScheduleStartup(ByVal seconds As Long)
    On Error Resume Next
    Application.OnTime When:=Now + TimeSerial(0, 0, seconds), Name:="SK_DeferredStartup"
    If Err.Number <> 0 Then
        WriteLog "WARN startup schedule err=" & Err.Number & " " & Err.Description
    Else
        mDeferPending = True
        EydForgetTick                                   ' Word's one OnTime slot: a pending EYD tick is gone
    End If
End Sub

' Task 27: True while SK_DeferredStartup is scheduled and has not run.
Public Function SK_DeferredPending() As Boolean
    SK_DeferredPending = mDeferPending
End Function

' Test hook (SK_EYD_SetFakeDeferredPending): pretend SK_DeferredStartup is (not) pending.
Public Sub SK_SetDeferPending(ByVal v As Boolean)
    mDeferPending = v
End Sub

' A ribbon click can come before the deferred start (SK_Run).
Public Sub EnsureStarted()
    If Not mStarted Then SK_Startup
End Sub

Public Function SK_Started() As Boolean
    SK_Started = mStarted
End Function

Public Sub SK_Startup()
    Dim conflicts As String
    If mStarted Then Exit Sub
    mStarted = True
    On Error GoTo Fail
    LoadSettings
    EydRestoreUserName                                  ' Task 24: always, also with the add-in switched off
    If CBool(SK_GetSetting("enabled")) Then
        BindProfile CStr(SK_GetSetting("keysProfile")), False
        EydInit                                         ' Task 27: the live check (never when disabled, F20)
    Else
        BindToggleOnly False
    End If
    WriteLog "INFO started enabled=" & SK_GetSetting("enabled") & " keys=" & SK_GetSetting("keysProfile")
    If Not SK_IsQuiet() Then
        If Not CBool(SK_GetSetting("welcomed")) Then
            On Error Resume Next
            Application.Run "SK_ShowWelcome"
            On Error GoTo Fail
        End If
        conflicts = NormalConflicts(CStr(SK_GetSetting("keysProfile")))
        If ConflictNoticeDue(conflicts) Then           ' once per distinct conflict set (M2)
            Notify T("msg.start.conflicts", conflicts)
        End If
    End If
    Exit Sub
Fail:
    WriteLog "ERROR startup " & Err.Number & " " & Err.Description
End Sub

Public Sub SK_ShowWelcome()
    If SK_IsQuiet() Then Exit Sub
    frmWelcome.Show
End Sub

Public Function SK_FormSmokeTest() As String
    EydReleaseBubble                                ' review M2: modEydUI must not keep a stale bubble state
    Load frmShortcuts: Unload frmShortcuts
    Load frmCaptionLabel: Unload frmCaptionLabel
    Load frmRemap: Unload frmRemap
    Load frmPageGen: Unload frmPageGen
    Load frmPageNum: Unload frmPageNum
    Load frmSetup: Unload frmSetup
    Load frmWelcome: Unload frmWelcome
    Load frmOldDoc: Unload frmOldDoc
    Load frmOutline: Unload frmOutline
    Load frmGantt: Unload frmGantt
    Load frmEydBubble: Unload frmEydBubble
    Load frmEydKey: Unload frmEydKey
    Load frmEydQuote: Unload frmEydQuote
    EydUnloadPanel                                  ' Task 31: an open panel first (the shared form instance)
    Load frmEydPanel: Unload frmEydPanel
    CekClosePanel
    Load frmCekFormat: Unload frmCekFormat
    SK_FormSmokeTest = "ok"
End Function

' Test hook: what the forms show to the user ("|" separated). Loads and unloads the form.
Public Function SK_FormProbe(ByVal which As String) As String
    Dim s As String, i As Long
    If which = "setuprows" Then                     ' drop-down heights and the paper label
        Load frmSetup
        s = frmSetup.cboKind.ListRows & "|" & frmSetup.cboProfile.ListCount & "|" & frmSetup.cboProfile.ListRows & _
            "|" & frmSetup.cboPaper.Text
        Unload frmSetup
        SK_FormProbe = s
        Exit Function
    End If
    If Left$(which, 15) = "shortcutsearch:" Then    ' Daftar Shortcut with text in its search box
        Load frmShortcuts
        frmShortcuts.txtSearch.Text = Mid$(which, 16)
        s = CStr(frmShortcuts.lstKeys.ListCount)
        For i = 0 To frmShortcuts.lstKeys.ListCount - 1
            s = s & "|" & frmShortcuts.lstKeys.List(i, 0) & vbTab & frmShortcuts.lstKeys.List(i, 1)
        Next i
        Unload frmShortcuts
        SK_FormProbe = s
        Exit Function
    End If
    If Left$(which, 12) = "shortcutrun:" Then       ' Daftar Shortcut: search, pick the first row, run it
        Load frmShortcuts
        frmShortcuts.txtSearch.Text = Mid$(which, 13)
        If frmShortcuts.lstKeys.ListCount > 0 Then
            frmShortcuts.lstKeys.ListIndex = 0
            s = frmShortcuts.lstKeys.List(0, 2)
            frmShortcuts.RunSelected                  ' what double-click and Enter do; unloads the form
        Else
            Unload frmShortcuts
        End If
        RunShortcutChoice                             ' what ShowShortcuts does once the form is gone
        SK_FormProbe = s
        Exit Function
    End If
    If Left$(which, 8) = "outline:" Then          ' Kerangka: outline:<id>:<row to untick or -1>
        Dim bits() As String
        bits = Split(which, ":")
        Load frmOutline
        For i = 0 To frmOutline.lstOutlines.ListCount - 1
            If frmOutline.lstOutlines.List(i, 0) = bits(1) Then frmOutline.lstOutlines.ListIndex = i
        Next i
        If CLng(bits(2)) >= 0 Then
            frmOutline.lstParts.ListIndex = CLng(bits(2))
            frmOutline.lstParts.Selected(CLng(bits(2))) = False
        End If
        s = ComboChoiceId(frmOutline.lstOutlines) & "|" & frmOutline.lstParts.ListCount & "|" & _
            frmOutline.PartsMask() & "|" & frmOutline.btnInsert.Top & "|" & frmOutline.Height
        Unload frmOutline
        SK_FormProbe = s
        Exit Function
    End If
    If Left$(which, 10) = "eydbubble:" Or Left$(which, 15) = "eydbubblesaran:" Then
        ' EYD bubble filled with model finding <id> (Task 28): its texts, or its suggestion list
        Dim fnd As Object
        Set fnd = EydFinding(Mid$(which, InStr(which, ":") + 1))
        EydReleaseBubble                            ' review M2: the shared form instance is loaded here
        If Not fnd Is Nothing Then
            Load frmEydBubble
            frmEydBubble.ShowFinding fnd
            If Left$(which, 15) = "eydbubblesaran:" Then s = frmEydBubble.SaranProbe() Else s = frmEydBubble.ProbeText()
            Unload frmEydBubble
        End If
        SK_FormProbe = s
        Exit Function
    End If
    If Left$(which, 8) = "eydpanel" Then            ' Task 31: the findings panel of the active document (JSON),
        Dim uf As Object                            ' after the operations of "eydpanel:<ops>" (frmEydPanel.ProbeOps);
        EydUnloadPanel                              ' "eydpanelconfirm" = after "Terapkan semua yang aman"
        For Each uf In VBA.UserForms                ' a probe that failed half-way leaves no stale instance
            If uf.Name = "frmEydPanel" Then Unload uf
        Next uf
        Load frmEydPanel
        If which = "eydpanelconfirm" Then
            s = frmEydPanel.ProbeOps("safe")
        ElseIf Left$(which, 9) = "eydpanel:" Then
            s = frmEydPanel.ProbeOps(Mid$(which, 10))
        Else
            s = frmEydPanel.ProbeOps("")
        End If
        Unload frmEydPanel
        SK_FormProbe = s
        Exit Function
    End If
    If Left$(which, 10) = "cekformat:" Then         ' Cek Format's list after "cekformat:<ops>" (JSON)
        CekClosePanel
        Load frmCekFormat
        SK_FormProbe = frmCekFormat.ProbeOps(Mid$(which, 11))
        Unload frmCekFormat
        Exit Function
    End If
    If which = "eydquote" Then                      ' Task 32: caption|lblInfo|Miringkan 0/1|petik 0/1|Tandai|Batal
        Load frmEydQuote
        s = frmEydQuote.Caption & "|" & frmEydQuote.lblInfo.Caption & "|" & frmEydQuote.chkItalic.Caption & "=" & _
            IIf(CBool(frmEydQuote.chkItalic.Value), "1", "0") & "|" & frmEydQuote.chkQuotes.Caption & "=" & _
            IIf(CBool(frmEydQuote.chkQuotes.Value), "1", "0") & "|" & frmEydQuote.btnMark.Caption & "|" & _
            frmEydQuote.btnCancel.Caption
        Unload frmEydQuote
        SK_FormProbe = s
        Exit Function
    End If
    If Left$(which, 13) = "eydquotemark:" Then     ' Task 32: ticks <italic 0/1><quotes 0/1>, then Tandai (or
        Load frmEydQuote                            ' "eydquotemark:cancel": Batal); "1" when it marked
        If Mid$(which, 14) = "cancel" Then
            frmEydQuote.btnCancel_Click
            SK_FormProbe = "0"
            Exit Function
        End If
        frmEydQuote.chkItalic.Value = (Mid$(which, 14, 1) = "1")
        frmEydQuote.chkQuotes.Value = (Mid$(which, 15, 1) = "1")
        frmEydQuote.btnMark_Click                   ' marks and unloads the form
        If EydQuoteResult() Then SK_FormProbe = "1" Else SK_FormProbe = "0"
        Exit Function
    End If
    If which = "eydkey" Then                        ' Task 29: selected row|every row (shown text)
        Load frmEydKey
        If frmEydKey.lstKeys.ListIndex >= 0 Then s = frmEydKey.lstKeys.List(frmEydKey.lstKeys.ListIndex, 0)
        For i = 0 To frmEydKey.lstKeys.ListCount - 1
            s = s & "|" & frmEydKey.lstKeys.List(i, 0)
        Next i
        Unload frmEydKey
        SK_FormProbe = s
        Exit Function
    End If
    If Left$(which, 11) = "eydkeysave:" Then        ' Task 29: pick row <i>, Simpan; the bound key after it
        Load frmEydKey
        frmEydKey.lstKeys.ListIndex = CLng(Mid$(which, 12))
        frmEydKey.btnSave_Click                     ' stores, binds and unloads the form
        SK_FormProbe = EydBoundKey()
        Exit Function
    End If
    If Left$(which, 10) = "setupkind:" Then         ' Setup: kind shown, then the profiles of a chosen kind
        Load frmSetup
        s = ComboChoiceId(frmSetup.cboKind) & "|" & ComboChoiceId(frmSetup.cboProfile)
        For i = 0 To frmSetup.cboKind.ListCount - 1
            If frmSetup.cboKind.List(i, 0) = Mid$(which, 11) Then frmSetup.cboKind.ListIndex = i
        Next i
        s = s & "|" & frmSetup.cboKind.Text
        For i = 0 To frmSetup.cboProfile.ListCount - 1
            s = s & "|" & frmSetup.cboProfile.List(i, 0)
        Next i
        s = s & "|" & frmSetup.btnApply.Top & "|" & frmSetup.Height
        Unload frmSetup
        SK_FormProbe = s
        Exit Function
    End If
    Select Case which
        Case "gantt"                                ' Tabel Jadwal: unit shown|unit id|rows|periods|button top|height
            Load frmGantt
            s = frmGantt.cboUnit.Text & "|" & ComboChoiceId(frmGantt.cboUnit) & "|" & frmGantt.txtRows.Text & _
                "|" & frmGantt.txtPeriods.Text & "|" & frmGantt.btnInsert.Top & "|" & frmGantt.Height
            Unload frmGantt
        Case "setup"
            Load frmSetup
            s = frmSetup.cboProfile.Text & "|" & ComboChoiceId(frmSetup.cboProfile) & "|" & _
                frmSetup.cboNumbering.Text & "|" & ComboChoiceId(frmSetup.cboNumbering) & "|" & _
                frmSetup.cboMargin.Text & "|" & ComboChoiceId(frmSetup.cboMargin) & "|" & _
                frmSetup.cboPage.Text & "|" & Trim$(Str$(frmSetup.btnApply.Top)) & "|" & _
                Trim$(Str$(frmSetup.lblSource.Top)) & "|" & Trim$(Str$(frmSetup.lblSource.Height)) & "|" & _
                CStr(Abs(frmSetup.chkRepoPractice.Visible)) & "|" & CStr(Abs(CBool(frmSetup.chkRepoPractice.Value))) & _
                "|" & Trim$(Str$(frmSetup.lblRepoHint.Top + frmSetup.lblRepoHint.Height)) & "|" & _
                Trim$(Str$(frmSetup.Height))                  ' "." on any locale
            Unload frmSetup
        Case "welcome"
            Load frmWelcome
            s = frmWelcome.cboProfile.Text & "|" & ComboChoiceId(frmWelcome.cboProfile) & "|" & _
                (frmWelcome.lblIntro.Top + frmWelcome.lblIntro.Height) & "|" & frmWelcome.optCtrl.Top & "|" & _
                frmWelcome.btnOk.Top & "|" & frmWelcome.Height
            Unload frmWelcome
        Case "remap"
            Dim ticked As Long, sel As Long
            Load frmRemap
            frmRemap.FitLayout                                ' what UserForm_Activate does when shown
            For i = 0 To frmRemap.lstItems.ListCount - 1
                If Left$(frmRemap.lstItems.List(i), 3) = "[x]" Then ticked = ticked + 1
                If frmRemap.lstItems.Selected(i) Then sel = sel + 1
            Next i
            s = frmRemap.lstItems.ListCount & "|" & ticked & "|" & sel & "|" & frmRemap.lstItems.Top & "|" & _
                frmRemap.lstItems.Height & "|" & frmRemap.btnApply.Top & "|" & frmRemap.Height
            Unload frmRemap
        Case "pagegen"
            Load frmPageGen
            s = frmPageGen.cboLayout.Text & "|" & ComboChoiceId(frmPageGen.cboLayout)
            For i = 0 To frmPageGen.lstTitles.ListCount - 1
                s = s & "|" & frmPageGen.lstTitles.List(i)
            Next i
            Unload frmPageGen
        Case "pagegenodd"                                ' "tick|enabled" following the profile, then with a layout
            Load frmPageGen
            frmPageGen.cboLayout.ListIndex = 0
            s = CStr(CInt(frmPageGen.chkOddEven.Value)) & "|" & CStr(CInt(frmPageGen.chkOddEven.Enabled))
            frmPageGen.cboLayout.ListIndex = 1
            s = s & "|" & CStr(CInt(frmPageGen.chkOddEven.Value)) & "|" & CStr(CInt(frmPageGen.chkOddEven.Enabled))
            Unload frmPageGen
        Case "pagenum"
            Load frmPageNum
            s = IIf(frmPageNum.chkCover.Value, "1", "0")
            For i = 1 To 5
                s = s & "|" & frmPageNum.Controls("txtPage" & i).Text & "," & _
                    ComboChoiceId(frmPageNum.Controls("cboKind" & i)) & "," & _
                    ComboChoiceId(frmPageNum.Controls("cboPos" & i))
            Next i
            Unload frmPageNum
        Case "pagenumrows"
            Load frmPageNum
            s = frmPageNum.RowsText()
            Unload frmPageNum
        Case "pagenumtext"
            Load frmPageNum
            s = frmPageNum.Caption & "|" & frmPageNum.lblIntro.Caption & "|"
            For i = 0 To frmPageNum.cboKind1.ListCount - 1
                s = s & IIf(i > 0, ";", "") & frmPageNum.cboKind1.List(i, 1)
            Next i
            s = s & "|"
            For i = 0 To frmPageNum.cboPos1.ListCount - 1
                s = s & IIf(i > 0, ";", "") & frmPageNum.cboPos1.List(i, 1)
            Next i
            Unload frmPageNum
        Case "olddoc"
            Load frmOldDoc
            s = frmOldDoc.Caption & "|" & frmOldDoc.btnRemap.Caption & "|" & frmOldDoc.btnOwn.Caption & "|" & _
                frmOldDoc.btnCancel.Caption & "|" & frmOldDoc.Choice
            Unload frmOldDoc
        Case "shortcuts"
            Load frmShortcuts
            For i = 0 To frmShortcuts.lstKeys.ListCount - 1
                s = s & frmShortcuts.lstKeys.List(i, 0) & "=" & frmShortcuts.lstKeys.List(i, 1) & vbLf
            Next i
            s = s & frmShortcuts.lblNote.Caption
            Unload frmShortcuts
    End Select
    SK_FormProbe = s
End Function

Public Sub SK_ResetStartedFlag()
    mStarted = False
End Sub
