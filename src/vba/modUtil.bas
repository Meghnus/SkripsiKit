Attribute VB_Name = "modUtil"
Option Explicit

Private mHome As String

Public Sub SK_SetHome(ByVal path As String)
    mHome = path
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
            If Len(Dir$(acc, vbDirectory)) = 0 Then MkDir acc
        End If
    Next i
End Sub

Public Function ReadTextUtf8(ByVal path As String) As String
    Dim st As Object, s As String
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    s = st.ReadText(-1)
    st.Close
    If Len(s) > 0 Then
        If AscW(Left$(s, 1)) = &HFEFF Then s = Mid$(s, 2)
    End If
    ReadTextUtf8 = s
End Function

Public Sub WriteTextUtf8(ByVal path As String, ByVal text As String)
    Dim st As Object, bin As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.Position = 3                 ' skip the UTF-8 BOM ADODB writes
    Set bin = CreateObject("ADODB.Stream")
    bin.Type = 1
    bin.Open
    st.CopyTo bin
    bin.SaveToFile path, 2          ' adSaveCreateOverWrite
    bin.Close
    st.Close
End Sub

Public Function CmToPt(ByVal cm As Double) As Single
    CmToPt = CSng(cm * 28.3464567)
End Function
