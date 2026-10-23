Attribute VB_Name = "modLog"
Option Explicit

Private mTestMode As Boolean
Private mTestAnswer As Boolean
Private mLastMessage As String

Public Sub SK_SetTestMode(ByVal enabled As Boolean)
    mTestMode = enabled
    mTestAnswer = True
    SK_SetTestChoice ""
End Sub

Public Sub SK_SetTestAnswer(ByVal answer As Boolean)
    mTestAnswer = answer
End Sub

Public Function SK_IsTestMode() As Boolean
    SK_IsTestMode = mTestMode
End Function

Public Function SK_IsQuiet() As Boolean
    SK_IsQuiet = mTestMode Or Not Application.Visible
End Function

Public Function SK_LastMessage() As String
    SK_LastMessage = mLastMessage
End Function

Public Sub SK_ClearLastMessage()
    mLastMessage = ""
End Sub

Public Sub Notify(ByVal msg As String, Optional ByVal isError As Boolean = False)
    mLastMessage = msg
    WriteLog IIf(isError, "ERROR ", "INFO  ") & Replace(msg, vbCr, " | ")
    If SK_IsQuiet() Then Exit Sub
    MsgBox msg, IIf(isError, vbExclamation, vbInformation), "SkripsiKit"
End Sub

Public Function Ask(ByVal msg As String) As Boolean
    WriteLog "ASK   " & Replace(msg, vbCr, " | ")
    If SK_IsQuiet() Then
        Ask = mTestAnswer
    Else
        Ask = (MsgBox(msg, vbQuestion + vbYesNo, "SkripsiKit") = vbYes)
    End If
End Function

Public Sub WriteLog(ByVal line As String)
    On Error Resume Next
    Dim path As String, f As Integer
    EnsureFolder SK_HomeDir()
    path = SK_HomeDir() & "\log.txt"
    If FileExists(path) Then
        If FileLen(path) > 1048576 Then
            If FileExists(path & ".1") Then Kill path & ".1"
            Name path As path & ".1"
        End If
    End If
    f = FreeFile
    Open path For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " " & line
    Close #f
End Sub
