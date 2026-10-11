Attribute VB_Name = "modNumberText"
Option Explicit

Public Function SK_ParseManualNumber(ByVal s As String) As String
    SK_ParseManualNumber = ParseManualNumber(s)
End Function

Private Function IsSep(ByVal c As String) As Boolean
    IsSep = (c = "" Or c = " " Or c = vbTab Or c = Chr$(11) Or c = vbCr Or c = Chr$(160))
End Function

Private Function SkipSep(ByVal t As String, ByVal i As Long) As Long
    Dim c As String
    Do While i <= Len(t)
        c = Mid$(t, i, 1)
        If c = " " Or c = vbTab Or c = Chr$(11) Or c = Chr$(160) Then i = i + 1 Else Exit Do
    Loop
    SkipSep = i
End Function

Private Function IsDigitChar(ByVal c As String) As Boolean
    IsDigitChar = (Len(c) = 1 And c Like "#")
End Function

Private Function IsUpperChar(ByVal c As String) As Boolean
    IsUpperChar = (Len(c) = 1 And c Like "[A-Z]")
End Function

Private Function IsLowerChar(ByVal c As String) As Boolean
    IsLowerChar = (Len(c) = 1 And c Like "[a-z]")
End Function

Private Function Result(ByVal kind As String, ByVal length As Long, ByVal depth As Long) As String
    Result = kind & "|" & length & "|" & depth
End Function

Private Function RomanOf(ByVal n As Long) As String
    Dim vals As Variant, syms As Variant, k As Long, s As String
    vals = Array(50, 40, 10, 9, 5, 4, 1)
    syms = Array("L", "XL", "X", "IX", "V", "IV", "I")
    For k = 0 To 6
        Do While n >= vals(k)
            s = s & syms(k)
            n = n - vals(k)
        Loop
    Next k
    RomanOf = s
End Function

' A chapter number after BAB/CHAPTER: digits, or a canonical Roman numeral up to L ("BAB CIVIL" is a word).
Private Function ChapterToken(ByVal tok As String) As Boolean
    Dim k As Long
    If Len(tok) = 0 Then Exit Function
    If Not (tok Like "*[!0-9]*") Then ChapterToken = True: Exit Function
    For k = 1 To 50
        If RomanOf(k) = tok Then ChapterToken = True: Exit Function
    Next k
End Function

' Detect a manually typed heading/list number at the start of t.
Public Function ParseManualNumber(ByVal t As String) As String
    Dim i As Long, n As Long, depth As Long, j As Long, lb As String, labels As Variant
    labels = Array("BAB", "CHAPTER")
    For j = 0 To 1
        lb = labels(j)
        If UCase$(Left$(t, Len(lb) + 1)) = lb & " " Or UCase$(Left$(t, Len(lb) + 1)) = lb & Chr$(160) Then
            i = Len(lb) + 2
            Do While Mid$(t, i, 1) = " " Or Mid$(t, i, 1) = Chr$(160)
                i = i + 1
            Loop
            n = i
            Do While i <= Len(t) And InStr(1, "IVXLC0123456789", Mid$(t, i, 1), vbBinaryCompare) > 0
                i = i + 1
            Loop
            If i > n And ChapterToken(Mid$(t, n, i - n)) Then
                If Mid$(t, i, 1) = "." Then i = i + 1
                If IsSep(Mid$(t, i, 1)) Then
                    ParseManualNumber = Result("BAB", SkipSep(t, i) - 1, 1)
                    Exit Function
                End If
            End If
        End If
    Next j

    If Left$(t, 1) = "(" Then
        i = 2
        Do While IsDigitChar(Mid$(t, i, 1))
            i = i + 1
        Loop
        If i > 2 And Mid$(t, i, 1) = ")" And IsSep(Mid$(t, i + 1, 1)) Then
            ParseManualNumber = Result("PNUM", SkipSep(t, i + 1) - 1, 1)
            Exit Function
        End If
        If IsLowerChar(Mid$(t, 2, 1)) And Mid$(t, 3, 1) = ")" And IsSep(Mid$(t, 4, 1)) Then
            ParseManualNumber = Result("PLET", SkipSep(t, 4) - 1, 1)
            Exit Function
        End If
    End If

    If IsDigitChar(Left$(t, 1)) Then
        i = 1
        Do
            n = i
            Do While IsDigitChar(Mid$(t, i, 1))
                i = i + 1
            Loop
            If i = n Then Exit Do
            depth = depth + 1
            If Mid$(t, i, 1) = "." And IsDigitChar(Mid$(t, i + 1, 1)) Then
                i = i + 1
            Else
                Exit Do
            End If
        Loop
        If depth >= 2 Then
            If Mid$(t, i, 1) = "." Then i = i + 1
            If IsSep(Mid$(t, i, 1)) Then
                ParseManualNumber = Result("DEC", SkipSep(t, i) - 1, depth)
                Exit Function
            End If
        ElseIf depth = 1 Then
            If Mid$(t, i, 1) = "." And IsSep(Mid$(t, i + 1, 1)) Then
                ParseManualNumber = Result("NUMDOT", SkipSep(t, i + 1) - 1, 1)
                Exit Function
            End If
            If Mid$(t, i, 1) = ")" And IsSep(Mid$(t, i + 1, 1)) Then
                ParseManualNumber = Result("NUMPAREN", SkipSep(t, i + 1) - 1, 1)
                Exit Function
            End If
        End If
    End If

    If Len(t) >= 2 Then
        If IsUpperChar(Left$(t, 1)) And Mid$(t, 2, 1) = "." And IsSep(Mid$(t, 3, 1)) Then
            ParseManualNumber = Result("UPLETTER", SkipSep(t, 3) - 1, 1)
            Exit Function
        End If
        If IsLowerChar(Left$(t, 1)) And Mid$(t, 2, 1) = "." And IsSep(Mid$(t, 3, 1)) Then
            ParseManualNumber = Result("LOWLETTER", SkipSep(t, 3) - 1, 1)
            Exit Function
        End If
        If IsLowerChar(Left$(t, 1)) And Mid$(t, 2, 1) = ")" And IsSep(Mid$(t, 3, 1)) Then
            ParseManualNumber = Result("LETPAREN", SkipSep(t, 3) - 1, 1)
            Exit Function
        End If
    End If
    ' Roman numeral (2+ letters; a single letter is handled as UPLETTER above) followed by ". "
    i = 1
    Do While i <= Len(t)
        If InStr(1, "IVXLC", Mid$(t, i, 1), vbBinaryCompare) > 0 Then i = i + 1 Else Exit Do
    Loop
    If i > 2 Then
        If Mid$(t, i, 1) = "." And IsSep(Mid$(t, i + 1, 1)) And Mid$(t, i + 1, 1) <> "" Then
            ParseManualNumber = Result("ROMAN", SkipSep(t, i + 1) - 1, 1)
            Exit Function
        End If
    End If
    ParseManualNumber = "NONE|0|0"
End Function

Public Sub StripManualNumber(ByVal para As Paragraph)
    Dim info() As String, n As Long, r As Range
    info = Split(ParseManualNumber(para.Range.Text), "|")
    n = CLng(info(1))
    If n > 0 Then
        Set r = para.Range.Duplicate
        r.SetRange para.Range.Start, para.Range.Start + n
        r.Delete
    End If
End Sub
