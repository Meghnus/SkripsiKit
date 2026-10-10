Attribute VB_Name = "modDispatch"
Option Explicit

Public Sub SK_Run(ByVal actionId As String)
    Dim undoOpen As Boolean
    Dim lErrNum As Long, sErrDesc As String, sErrSrc As String
    On Error GoTo Fail
    SK_ClearLastMessage
    If Not PreCheck(actionId) Then Exit Sub
    If NeedsStyles(actionId) Then EnsureStyles ActiveDocument
    undoOpen = BeginUndo(actionId)
    Route actionId
Done:
    If undoOpen Then EndUndo
    Exit Sub
Fail:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    sErrSrc = Err.Source
    WriteLog "ERROR action=" & actionId & " word=" & Application.Version & " err=" & lErrNum & _
             " " & sErrDesc & " src=" & sErrSrc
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
        Case Else
            Notify "Perintah '" & actionId & "' tidak dikenal.", True
    End Select
End Sub

Private Function NeedsDocument(ByVal actionId As String) As Boolean
    Select Case actionId
        Case "addin.toggle", "settings.reset", "settings.keysCtrl", "settings.keysAlt", _
             "help.shortcuts", "help.tutorial"
            NeedsDocument = False
        Case Else
            NeedsDocument = True
    End Select
End Function

Private Function NeedsStyles(ByVal actionId As String) As Boolean
    Select Case Split(actionId, ".")(0)
        Case "heading", "title", "style", "body", "list", "caption", "toc", "remap", "numbering"
            NeedsStyles = True
    End Select
End Function

Private Function NeedsBodyStory(ByVal actionId As String) As Boolean
    Select Case Split(actionId, ".")(0)
        Case "heading", "title", "style", "body", "list", "caption", "toc", "remap"
            NeedsBodyStory = True
        Case Else
            NeedsBodyStory = (actionId = "sk.bodyping")
    End Select
End Function

Private Function PreCheck(ByVal actionId As String) As Boolean
    If Not NeedsDocument(actionId) Then PreCheck = True: Exit Function
    If Documents.Count = 0 Then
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

Private Function CheckOldFormat(ByVal doc As Document) As Boolean
    Dim d As Object, mode As Long
    On Error Resume Next
    CheckOldFormat = True
    Set d = doc
    mode = 15
    mode = d.CompatibilityMode
    If mode <= 12 Then
        If Ask("Dokumen ini memakai format Word lama (.doc / mode kompatibilitas)." & vbCr & _
               "Beberapa fitur SkripsiKit butuh format baru. Ubah ke format baru sekarang?") Then
            Err.Clear
            d.Convert
            If Err.Number <> 0 Then
                Notify "Dokumen lama tidak bisa diubah otomatis ke format baru. Simpan sebagai .docx lewat File > Save As, lalu ulangi.", True
                CheckOldFormat = False
            End If
        End If
    End If
End Function

Private Function BeginUndo(ByVal actionId As String) As Boolean
    If Val(Application.Version) < 14 Then Exit Function
    If Documents.Count = 0 Then Exit Function
    On Error Resume Next
    Dim app As Object
    Set app = Application
    app.UndoRecord.StartCustomRecord "SkripsiKit: " & actionId
    BeginUndo = (Err.Number = 0)
End Function

Private Sub EndUndo()
    On Error Resume Next
    Dim app As Object
    Set app = Application
    app.UndoRecord.EndCustomRecord
End Sub
