Attribute VB_Name = "modUtil"
Option Explicit

Private mHome As String
Private mFailAt As String
Public gStep As String           ' last step reached by the running action (logged on failure)
Private mCodesWin As Object      ' window whose field-code view HideFieldCodes switched off

' R36: Range.Text, Find/Replace and TOC updates behave badly (and Word can spin forever) while the
' window shows field codes (the owner's Alt+F9). An action switches the view to results. R43: it is
' left on results afterwards: a user who sees "{ SEQ SKBab \h }" under "BAB I" after Ctrl+1 reads it
' as a broken heading (owner report, twice), and Alt+F9 brings the codes back. Returns True when
' this call switched it off; that caller (and only that caller) must pass the value to
' RestoreFieldCodes, also on its error path, to release the guard.
Public Function HideFieldCodes() As Boolean
    Dim w As Object
    On Error Resume Next
    If Not mCodesWin Is Nothing Then
        ' self-heal a stale holder: its window is gone or its view is back on field codes
        Dim stale As Boolean
        stale = True
        stale = Not (mCodesWin.View.ShowFieldCodes = False)
        If Err.Number <> 0 Then stale = True: Err.Clear
        If Not stale Then Exit Function                     ' an outer caller really holds it
        Set mCodesWin = Nothing
    End If
    If Documents.Count = 0 Then Exit Function
    Set w = ActiveDocument.ActiveWindow
    If Err.Number <> 0 Then Exit Function
    If w.View.ShowFieldCodes Then
        w.View.ShowFieldCodes = False
        If Err.Number = 0 Then
            Set mCodesWin = w
            HideFieldCodes = True
        End If
    End If
End Function

Public Sub RestoreFieldCodes(ByVal wasHidden As Boolean)
    If Not wasHidden Then Exit Sub
    Set mCodesWin = Nothing                         ' R43: the view stays on results
End Sub

' Word refuses section and page-number work (Section.PageSetup: error 4605 "the object refers to a
' footnote, endnote or comment") while the cursor is in a note or a comment, as it is right after the
' writer typed a footnote. The commands that may make sections or page numbers move the cursor to the
' main text first, behind the note's reference, and give it back afterwards (UnparkSelection).
' Returns where the cursor was, or Nothing when it already is in the main text.
Public Function ParkSelection() As Range
    Dim r As Range
    Set ParkSelection = Nothing
    On Error GoTo Done
    If Documents.Count = 0 Then Exit Function
    Select Case Selection.StoryType
        Case wdFootnotesStory: Set r = Selection.Footnotes(1).Reference.Duplicate
        Case wdEndnotesStory: Set r = Selection.Endnotes(1).Reference.Duplicate
        Case wdCommentsStory: Set r = Selection.Comments(1).Scope.Duplicate
        Case Else: Exit Function
    End Select
    Set ParkSelection = Selection.Range.Duplicate
    r.Collapse wdCollapseEnd
    r.Select
Done:
End Function

Public Sub UnparkSelection(ByVal parked As Range)
    If parked Is Nothing Then Exit Sub
    On Error Resume Next                            ' the note may be gone (Undo): the cursor stays put
    parked.Select
End Sub

' test hook: make FailPoint(name) raise once, to prove the guarded procedures restore the view
Public Sub SK_SetFailPoint(ByVal pointName As String)
    mFailAt = pointName
End Sub

Public Sub FailPoint(ByVal pointName As String)
    If Len(mFailAt) > 0 Then
        If mFailAt = pointName Then
            mFailAt = ""
            Err.Raise 5, "FailPoint", "uji kegagalan di " & pointName
        End If
    End If
End Sub

' test hook: does a fresh caller get the guard? ("1|<view codes on during>|<view codes on after>")
Public Function SK_ProbeGuard() As String
    Dim h As Boolean, during As Boolean
    h = HideFieldCodes()
    On Error Resume Next
    during = ActiveDocument.ActiveWindow.View.ShowFieldCodes
    RestoreFieldCodes h
    SK_ProbeGuard = IIf(h, "1", "0") & "|" & IIf(during, "1", "0") & "|" & _
                    IIf(ActiveDocument.ActiveWindow.View.ShowFieldCodes, "1", "0")
End Function

' test hook: True while an action holds the view guard
Public Function SK_CodesGuardHeld() As Boolean
    SK_CodesGuardHeld = Not (mCodesWin Is Nothing)
End Function

Public Sub SK_SetHome(ByVal path As String)
    mHome = path
    SK_InvalidateCaches
End Sub

Public Function SK_HomeDir() As String
    If Len(mHome) = 0 Then mHome = Environ$("APPDATA") & "\SkripsiKit"
    SK_HomeDir = mHome
End Function

Public Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = (Len(Dir$(path, vbNormal)) > 0)
End Function

Public Sub EnsureFolder(ByVal path As String)
    Dim parts() As String, acc As String, i As Long
    parts = Split(path, "\")
    acc = parts(0)
    For i = 1 To UBound(parts)
        If Len(parts(i)) > 0 Then
            acc = acc & "\" & parts(i)
            If Len(Dir$(acc, vbDirectory Or vbHidden Or vbSystem)) = 0 Then MkDir acc
        End If
    Next i
End Sub

Public Function ReadTextUtf8(ByVal path As String) As String
    Dim st As Object, v As Variant, s As String
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    v = st.ReadText(-1)
    st.Close
    If IsNull(v) Then Exit Function
    s = CStr(v)
    If Len(s) > 0 Then
        If AscW(Left$(s, 1)) = &HFEFF Then s = Mid$(s, 2)
    End If
    ReadTextUtf8 = s
End Function

Public Sub WriteTextUtf8(ByVal path As String, ByVal text As String)
    Dim st As Object, bin As Object
    Set bin = CreateObject("ADODB.Stream")
    bin.Type = 1
    bin.Open
    If Len(text) > 0 Then
        Set st = CreateObject("ADODB.Stream")
        st.Type = 2
        st.Charset = "utf-8"
        st.Open
        st.WriteText text
        st.Position = 0
        st.Type = 1                 ' switch to binary to copy raw bytes
        st.Position = 3             ' skip the UTF-8 BOM ADODB writes
        st.CopyTo bin
        st.Close
    End If
    bin.SaveToFile path, 2          ' adSaveCreateOverWrite
    bin.Close
End Sub

Public Function CmToPt(ByVal cm As Double) As Single
    CmToPt = CSng(cm * 28.3464567)
End Function

' Merge overlay into base in place. Nested Dictionaries merge; anything else replaces.
Public Sub DeepMerge(ByVal base As Object, ByVal overlay As Object)
    Dim k As Variant
    For Each k In overlay.Keys
        If IsObject(overlay(k)) Then
            If TypeName(overlay(k)) = "Dictionary" And base.Exists(k) Then
                If IsObject(base(k)) Then
                    If TypeName(base(k)) = "Dictionary" Then
                        DeepMerge base(k), overlay(k)
                        GoTo NextKey
                    End If
                End If
            End If
            Set base(k) = overlay(k)
        Else
            base(k) = overlay(k)
        End If
NextKey:
    Next k
End Sub

Public Function DocVar(ByVal doc As Document, ByVal name As String) As String
    On Error Resume Next
    DocVar = doc.Variables(name).Value
End Function

Public Sub SetDocVar(ByVal doc As Document, ByVal name As String, ByVal value As String)
    On Error Resume Next
    doc.Variables(name).Value = value
    If Err.Number <> 0 Then
        Err.Clear
        doc.Variables.Add name, value
        If Err.Number <> 0 Then
            Err.Clear
            Notify T("msg.util.docvar"), True
        End If
    End If
End Sub

' Set d("a")("b")("c") = value for path "a.b.c", creating the nested Dictionaries on the way.
Public Sub SetPath(ByVal d As Object, ByVal path As String, ByVal value As Variant)
    Dim parts() As String, i As Long, cur As Object
    parts = Split(path, ".")
    Set cur = d
    For i = 0 To UBound(parts) - 1
        If Not cur.Exists(parts(i)) Then
            Set cur(parts(i)) = CreateObject("Scripting.Dictionary")
        ElseIf Not IsObject(cur(parts(i))) Then
            Set cur(parts(i)) = CreateObject("Scripting.Dictionary")
        End If
        Set cur = cur(parts(i))
    Next i
    cur(parts(UBound(parts))) = value
End Sub

' Remove the leaf at path "a.b.c" and every parent Dictionary that becomes empty.
Public Sub RemovePath(ByVal d As Object, ByVal path As String)
    Dim parts() As String
    parts = Split(path, ".")
    RemovePathAt d, parts, 0
End Sub

Private Sub RemovePathAt(ByVal d As Object, ByRef parts() As String, ByVal i As Long)
    If TypeName(d) <> "Dictionary" Then Exit Sub
    If Not d.Exists(parts(i)) Then Exit Sub
    If i = UBound(parts) Then d.Remove parts(i): Exit Sub
    If Not IsObject(d(parts(i))) Then Exit Sub
    RemovePathAt d(parts(i)), parts, i + 1
    If TypeName(d(parts(i))) = "Dictionary" Then
        If d(parts(i)).Count = 0 Then d.Remove parts(i)
    End If
End Sub
