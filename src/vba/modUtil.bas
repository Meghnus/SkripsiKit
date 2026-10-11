Attribute VB_Name = "modUtil"
Option Explicit

Private mHome As String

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
            Notify "Pengaturan SkripsiKit tidak bisa disimpan di dokumen ini (mungkin dokumen dilindungi atau hanya-baca).", True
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
