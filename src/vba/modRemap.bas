Attribute VB_Name = "modRemap"
Option Explicit

Private Const MAX_LEN As Long = 200

Private Function IsNonChapterTitle(ByVal t As String) As Boolean
    Dim x As Variant
    t = UCase$(Trim$(t))
    If Right$(t, 1) = ":" Then t = Trim$(Left$(t, Len(t) - 1))
    For Each x In Array("KATA PENGANTAR", "PRAKATA", "ABSTRAK", "ABSTRACT", "INTISARI", "DAFTAR ISI", _
                        "DAFTAR TABEL", "DAFTAR GAMBAR", "DAFTAR LAMPIRAN", "DAFTAR SINGKATAN", _
                        "DAFTAR ISTILAH", "DAFTAR SIMBOL", "DAFTAR PUSTAKA", "REFERENSI", "LAMPIRAN", _
                        "LEMBAR PENGESAHAN", "HALAMAN PENGESAHAN", "LEMBAR PERSETUJUAN", _
                        "HALAMAN PERSETUJUAN", "PERNYATAAN", "PERNYATAAN KEASLIAN", "MOTTO", _
                        "PERSEMBAHAN", "RIWAYAT HIDUP", "DAFTAR RIWAYAT HIDUP", "HALAMAN JUDUL")
        If t = x Then IsNonChapterTitle = True: Exit Function
    Next x
End Function

Private Function ShouldSkip(ByVal doc As Document, ByVal para As Paragraph) As Boolean
    Dim nm As String, i As Long
    If para.OutlineLevel <> wdOutlineLevelBodyText Then ShouldSkip = True: Exit Function
    nm = ParaStyleName(para)
    If nm = ST_NONCHAPTER Or nm = doc.Styles(wdStyleCaption).NameLocal Then ShouldSkip = True: Exit Function
    For i = 1 To 9
        If nm = doc.Styles(-19 - i).NameLocal Then ShouldSkip = True: Exit Function
    Next i
    If para.Range.Information(wdWithInTable) Then ShouldSkip = True
End Function

Private Function LetterLevel(ByVal kind As String) As Long
    Select Case kind
        Case "UPLETTER": LetterLevel = 2
        Case "NUMDOT": LetterLevel = 3
        Case "LOWLETTER": LetterLevel = 4
        Case "NUMPAREN": LetterLevel = 5
        Case "LETPAREN": LetterLevel = 6
    End Select
End Function

Public Function RemapPreview(ByVal doc As Document) As Collection
    Dim c As New Collection, para As Paragraph, i As Long, t As String, info() As String
    Dim preset As String, depth As Long, rest As String
    preset = PStr(GetDocProfile(doc), "numbering.preset", "desimal")
    For Each para In doc.Paragraphs
        i = i + 1
        If ShouldSkip(doc, para) Then GoTo NextPara
        t = Replace(Replace(para.Range.Text, vbCr, ""), Chr$(11), " ")
        If Len(Trim$(t)) = 0 Or Len(t) >= MAX_LEN Then GoTo NextPara
        info = Split(ParseManualNumber(t), "|")
        Select Case info(0)
            Case "BAB"
                rest = Trim$(Mid$(t, CLng(info(1)) + 1))
                If Len(rest) = 0 Then
                    c.Add i & "|1|BABMERGE|" & Trim$(t)
                Else
                    c.Add i & "|1|BAB|" & Trim$(t)
                End If
            Case "DEC"
                depth = CLng(info(2))
                If depth >= 2 And depth <= 4 Then c.Add i & "|" & depth & "|DEC|" & Trim$(t)
            Case "UPLETTER", "NUMDOT", "LOWLETTER", "NUMPAREN", "LETPAREN"
                If preset = "huruf" Then c.Add i & "|" & LetterLevel(info(0)) & "|LETTER|" & Trim$(t)
            Case "NONE"
                If IsNonChapterTitle(t) Then c.Add i & "|0|NONBAB|" & Trim$(t)
        End Select
NextPara:
    Next para
    Set RemapPreview = c
End Function

Public Sub RemapApply(ByVal doc As Document, ByVal items As Collection)
    Dim k As Long, parts() As String, idx As Long, level As Long, p As Object, para As Paragraph
    Set p = GetDocProfile(doc)
    For k = items.Count To 1 Step -1
        parts = Split(items(k), "|")
        idx = CLng(parts(0))
        level = CLng(parts(1))
        Set para = doc.Paragraphs(idx)
        Select Case parts(2)
            Case "BABMERGE"
                If idx < doc.Paragraphs.Count Then
                    If Len(Trim$(Replace(doc.Paragraphs(idx + 1).Range.Text, vbCr, ""))) > 0 Then
                        para.Range.Delete
                        Set para = doc.Paragraphs(idx)
                    End If
                End If
                ApplyHeading para, 1, p
            Case "NONBAB"
                ApplyNonChapterTitle para
            Case Else
                ApplyHeading para, level, p
        End Select
    Next k
End Sub

Public Function SK_RemapPreviewText() As String
    Dim c As Collection, i As Long, out As String
    Set c = RemapPreview(ActiveDocument)
    For i = 1 To c.Count
        If i > 1 Then out = out & vbLf
        out = out & c(i)
    Next i
    SK_RemapPreviewText = out
End Function

Public Sub SK_RemapApplyAll()
    RemapApply ActiveDocument, RemapPreview(ActiveDocument)
End Sub

Public Sub DoRemap()
    Dim c As Collection
    Set c = RemapPreview(ActiveDocument)
    If c.Count = 0 Then
        Notify "Tidak ditemukan judul bertulisan manual (BAB I, 1.1, A., dst.) yang bisa dipetakan."
        Exit Sub
    End If
    If Ask("Ditemukan " & c.Count & " judul yang bisa dirapikan otomatis. Terapkan sekarang?") Then
        RemapApply ActiveDocument, c
        Notify c.Count & " judul sudah dirapikan. Periksa sekilas hasilnya; Ctrl+Z membatalkan."
    End If
End Sub
