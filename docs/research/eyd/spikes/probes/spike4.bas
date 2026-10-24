Attribute VB_Name = "modSpike4"
' Spike 4 probe (EYD checker, Task 4): text extraction and offset mapping. Findings only, never shipped.
' Driven by spike4.py through Application.Run in a private hidden Word.
'
' Reading strategy probed here ("segment walk"):
'   1. Per story (main, footnotes, endnotes only; the other stories are left out by StoryType) collect the
'      special spans ONCE: fields (code + result, nested fields merged), content controls (with their two
'      invisible marker positions), OMath zones, inline shapes, deleted / moved-from revisions, table spans and
'      the note ranges.
'   2. Per paragraph read the text of the plain pieces between those spans through one Range whose
'      TextRetrievalMode excludes hidden text. A piece whose text is as long as its positions maps 1:1; a shorter
'      one is bisected by text length, and single positions with no text (hidden text, invisible wrappers such
'      as the one around a CITATION field) become gaps. Longer text than positions: paragraph skipped ("peta").
'   3. Placeholder spans (field, content control, OMath, shape) become ONE U+FFFC; gap spans (hidden, deleted)
'      are removed. Note reference marks Chr(2), comment marks Chr(5) and shape chars Chr(1) inside a piece are
'      replaced in place by U+FFFC (1:1, the map stays exact).
'   4. Italic runs: Font.Italic per paragraph (only when the story holds italic text), bisection for mixed
'      paragraphs, with a per-position check of white space (Word ignores white space in a range's font).
' FindRuns (Find with Font formatting) is kept only to time it against the bisection (Spike4_Perf).
' Speller APIs are never called (Spike 3 lesson).
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef c As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef f As Currency) As Long
#Else
Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef c As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef f As Currency) As Long
#End If

Private Const WD_FIELD_HYPERLINK As Long = 88
Private Const WD_REV_DELETE As Long = 2
Private Const WD_REV_MOVED_FROM As Long = 14
Private Const WD_WITHIN_TABLE As Long = 12

' current story: special spans (sorted, merged); kinds F field, C content control, M OMath, S inline shape
' (placeholders) and D deleted, K hyperlink field code in hyperlink-text mode (gaps). Hidden text is not a span:
' ReadPiece finds it by text length.
Private spS() As Long, spE() As Long, spK() As String, spN As Long
Private italS() As Long, italE() As Long, italN As Long ' italic runs from FindRuns (Spike4_Perf timing only)
Private tS() As Long, tE() As Long, tN As Long          ' top-level table spans
Private nS() As Long, nE() As Long, nN As Long          ' note ranges of a footnote / endnote story
Private mHL As Long                                     ' 1 = HYPERLINK display text is read as text

' last extraction, for Spike4_MapSpan
Private rSegs() As String, rPh() As String, rN As Long
Private cntHidden As Long, cntItal As Long, cntSkip As Long, cntFields As Long, cntMarkers As Long, cntReads As Long
Private tStoryFont As Double
' paragraph-local spans, segments and runs
Private lS() As Long, lE() As Long, lK() As String, lN As Long
Private segT() As Long, segD() As Long, segL() As Long, segN As Long
Private runS() As Long, runE() As Long, runN As Long

' ------------------------------------------------------------------ timing
Private Function Ms() As Double
    Static f As Currency
    Dim c As Currency
    If f = 0 Then QueryPerformanceFrequency f
    QueryPerformanceCounter c
    Ms = CDbl(c) * 1000# / CDbl(f)
End Function

' ------------------------------------------------------------------ span lists
Private Sub AddSpan(ByVal s As Long, ByVal e As Long, ByVal k As String)
    If e <= s Then Exit Sub
    spN = spN + 1
    If spN > UBound(spS) Then
        ReDim Preserve spS(1 To spN * 2): ReDim Preserve spE(1 To spN * 2): ReDim Preserve spK(1 To spN * 2)
    End If
    spS(spN) = s: spE(spN) = e: spK(spN) = k
End Sub

Private Function IsGap(ByVal k As String) As Boolean
    IsGap = (k = "H" Or k = "D" Or k = "K")
End Function

Private Sub SortMerge()
    Dim i As Long, j As Long, s As Long, e As Long, k As String, n As Long
    For i = 2 To spN                                     ' insertion sort by start (lists are short)
        s = spS(i): e = spE(i): k = spK(i): j = i - 1
        Do While j >= 1
            If spS(j) <= s Then Exit Do
            spS(j + 1) = spS(j): spE(j + 1) = spE(j): spK(j + 1) = spK(j): j = j - 1
        Loop
        spS(j + 1) = s: spE(j + 1) = e: spK(j + 1) = k
    Next
    If spN < 2 Then Exit Sub
    n = 1
    For i = 2 To spN
        If spS(i) < spE(n) Then                           ' overlap: union
            If IsGap(spK(n)) And IsGap(spK(i)) Then
                ' stays a gap
            ElseIf IsGap(spK(n)) And spE(i) <= spE(n) Then
                ' a gap that contains a placeholder (hidden field) stays a gap
            ElseIf Not IsGap(spK(n)) And spE(i) <= spE(n) Then
                ' a placeholder that contains anything stays a placeholder
            ElseIf IsGap(spK(n)) Then
                spK(n) = spK(i)                           ' partial overlap: the placeholder wins
            End If
            If spE(i) > spE(n) Then spE(n) = spE(i)
        Else
            n = n + 1
            spS(n) = spS(i): spE(n) = spE(i): spK(n) = spK(i)
        End If
    Next
    spN = n
End Sub

Private Sub FindRuns(ByVal sr As Range, ByVal what As String)
    Dim r As Range, lastEnd As Long, guard As Long
    Set r = sr.Duplicate
    With r.Find
        .ClearFormatting
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = True
        .MatchWildcards = False
        If what = "H" Then .Font.Hidden = True Else .Font.Italic = True
    End With
    lastEnd = -1
    Do While r.Find.Execute
        If r.End <= lastEnd Or r.Start >= sr.End Then Exit Do
        If what = "H" Then
            AddSpan r.Start, r.End, "H": cntHidden = cntHidden + 1
        Else
            italN = italN + 1
            If italN > UBound(italS) Then ReDim Preserve italS(1 To italN * 2): ReDim Preserve italE(1 To italN * 2)
            italS(italN) = r.Start: italE(italN) = r.End: cntItal = cntItal + 1
        End If
        lastEnd = r.End
        If r.End >= sr.End Then Exit Do
        r.Collapse wdCollapseEnd
        guard = guard + 1
        If guard > 100000 Then Exit Do
    Loop
    r.Find.ClearFormatting
End Sub

Private Sub CollectStory(ByVal sr As Range, ByVal doc As Document)
    Dim f As Field, cc As ContentControl, om As OMath, sh As InlineShape, rv As Revision, t As Table
    Dim fs As Long, fe As Long, i As Long
    spN = 0: italN = 0: tN = 0: nN = 0
    ReDim spS(1 To 16): ReDim spE(1 To 16): ReDim spK(1 To 16)
    ReDim italS(1 To 16): ReDim italE(1 To 16)
    If sr.Fields.Count > 0 Then
        For Each f In sr.Fields
            cntFields = cntFields + 1
            fs = f.Code.Start - 1
            ' a field with a result has a separator: it ends after Result.End; without a result it ends
            ' after Code.End (Word drops the separator of an empty result: probed)
            If f.Result.End > f.Result.Start Then fe = f.Result.End + 1 Else fe = f.Code.End + 1
            If mHL = 1 And f.Type = WD_FIELD_HYPERLINK And f.Result.End > f.Result.Start Then
                AddSpan fs, f.Result.Start, "K"
                AddSpan f.Result.End, fe, "K"
            Else
                AddSpan fs, fe, "F"
            End If
        Next
    End If
    If sr.ContentControls.Count > 0 Then
        For Each cc In sr.ContentControls
            AddSpan cc.Range.Start - 1, cc.Range.End + 1, "C"   ' one invisible marker position each side
        Next
    End If
    If sr.OMaths.Count > 0 Then
        For Each om In sr.OMaths
            AddSpan om.Range.Start, om.Range.End, "M"
        Next
    End If
    If sr.InlineShapes.Count > 0 Then
        For Each sh In sr.InlineShapes
            AddSpan sh.Range.Start, sh.Range.End, "S"
        Next
    End If
    If sr.Revisions.Count > 0 Then
        For Each rv In sr.Revisions
            If rv.Type = WD_REV_DELETE Or rv.Type = WD_REV_MOVED_FROM Then AddSpan rv.Range.Start, rv.Range.End, "D"
        Next
    End If
    SortMerge
    If sr.Tables.Count > 0 Then
        ReDim tS(1 To sr.Tables.Count): ReDim tE(1 To sr.Tables.Count)
        For Each t In sr.Tables
            tN = tN + 1: tS(tN) = t.Range.Start: tE(tN) = t.Range.End
        Next
    End If
    If sr.StoryType = wdFootnotesStory Then
        nN = doc.Footnotes.Count
        ReDim nS(1 To nN + 1): ReDim nE(1 To nN + 1)
        For i = 1 To nN
            nS(i) = doc.Footnotes(i).Range.Start: nE(i) = doc.Footnotes(i).Range.End
        Next
    ElseIf sr.StoryType = wdEndnotesStory Then
        nN = doc.Endnotes.Count
        ReDim nS(1 To nN + 1): ReDim nE(1 To nN + 1)
        For i = 1 To nN
            nS(i) = doc.Endnotes(i).Range.Start: nE(i) = doc.Endnotes(i).Range.End
        Next
    End If
End Sub

' ------------------------------------------------------------------ the walk
Private Function Inplace(ByVal t As String) As String
    If InStr(t, Chr$(1)) > 0 Then t = Replace(t, Chr$(1), ChrW$(&HFFFC))
    If InStr(t, Chr$(2)) > 0 Then t = Replace(t, Chr$(2), ChrW$(&HFFFC))
    If InStr(t, Chr$(5)) > 0 Then t = Replace(t, Chr$(5), ChrW$(&HFFFC))
    Inplace = t
End Function

Private Sub LAdd(ByVal s As Long, ByVal e As Long, ByVal k As String)
    If e <= s Then Exit Sub
    lN = lN + 1
    If lN > UBound(lS) Then
        ReDim Preserve lS(1 To lN * 2): ReDim Preserve lE(1 To lN * 2): ReDim Preserve lK(1 To lN * 2)
    End If
    lS(lN) = s: lE(lN) = e: lK(lN) = k
End Sub

' the same sort and union as SortMerge, on the paragraph-local list
Private Sub LSortMerge()
    Dim i As Long, j As Long, s As Long, e As Long, k As String, n As Long
    For i = 2 To lN
        s = lS(i): e = lE(i): k = lK(i): j = i - 1
        Do While j >= 1
            If lS(j) <= s Then Exit Do
            lS(j + 1) = lS(j): lE(j + 1) = lE(j): lK(j + 1) = lK(j): j = j - 1
        Loop
        lS(j + 1) = s: lE(j + 1) = e: lK(j + 1) = k
    Next
    If lN < 2 Then Exit Sub
    n = 1
    For i = 2 To lN
        If lS(i) < lE(n) Then
            If IsGap(lK(n)) And IsGap(lK(i)) Then
            ElseIf IsGap(lK(n)) And lE(i) <= lE(n) Then
            ElseIf Not IsGap(lK(n)) And lE(i) <= lE(n) Then
            ElseIf IsGap(lK(n)) Then
                lK(n) = lK(i)
            End If
            If lE(i) > lE(n) Then lE(n) = lE(i)
        Else
            n = n + 1
            lS(n) = lS(i): lE(n) = lE(i): lK(n) = lK(i)
        End If
    Next
    lN = n
End Sub

' Runs of italic ("I") text inside [a, b) (the walk uses only "I"; "H" was the Font.Hidden variant of run 2):
' bisection on Font.Italic, which returns wdUndefined (9999999) for a mixed range. About 2 * log2(length)
' reads per run boundary.
Private Sub SplitRuns(ByVal q As Range, ByVal a As Long, ByVal b As Long, ByVal what As String)
    Dim v As Long, m As Long
    If b <= a Then Exit Sub
    q.SetRange a, b
    If what = "H" Then v = q.Font.Hidden Else v = q.Font.Italic
    cntReads = cntReads + 1
    If v = 0 Then Exit Sub
    If v = -1 And b - a > 1 Then
        ' Word ignores white space when it reports the font of a range (probed: " i" with only "i" italic gives
        ' True), so a uniform answer for a range that holds white space is checked per white-space position.
        Dim t As String, i As Long, c As String, runStart As Long, w As Long
        t = q.Text
        If Len(t) <> b - a Then
            m = (a + b) \ 2                             ' markers inside: positions and text differ, just bisect
            SplitRuns q, a, m, what
            SplitRuns q, m, b, what
            Exit Sub
        End If
        If t Like "*[ " & Chr$(9) & Chr$(11) & ChrW$(160) & "]*" Then
            runStart = a
            For i = 1 To Len(t)
                c = Mid$(t, i, 1)
                If c = " " Or c = Chr$(9) Or c = Chr$(11) Or c = ChrW$(160) Then
                    q.SetRange a + i - 1, a + i
                    If what = "H" Then w = q.Font.Hidden Else w = q.Font.Italic
                    cntReads = cntReads + 1
                    If w <> -1 Then
                        AddRun runStart, a + i - 1, what
                        runStart = a + i
                    End If
                End If
            Next
            AddRun runStart, b, what
            Exit Sub
        End If
    End If
    If v = -1 Then
        AddRun a, b, what
        Exit Sub
    End If
    If b - a = 1 Then Exit Sub                          ' an undefined single position (field char, marker)
    m = (a + b) \ 2
    SplitRuns q, a, m, what
    SplitRuns q, m, b, what
End Sub

Private Sub AddRun(ByVal a As Long, ByVal b As Long, ByVal what As String)
    If b <= a Then Exit Sub
    If what = "H" Then
        cntHidden = cntHidden + 1
        If lN > 0 Then
            If lK(lN) = "H" And lE(lN) = a Then lE(lN) = b: Exit Sub
        End If
        LAdd a, b, "H"
    Else
        If runN > 0 Then
            If runE(runN) = a Then runE(runN) = b: Exit Sub
        End If
        runN = runN + 1
        If runN > UBound(runS) Then ReDim Preserve runS(1 To runN * 2): ReDim Preserve runE(1 To runN * 2)
        runS(runN) = a: runE(runN) = b
    End If
End Sub

Private Sub AppendSeg(ByVal tpos As Long, ByVal dpos As Long, ByVal n As Long)
    If n <= 0 Then Exit Sub
    If segN > 0 Then
        If segT(segN) + segL(segN) = tpos And segD(segN) + segL(segN) = dpos Then segL(segN) = segL(segN) + n: Exit Sub
    End If
    segN = segN + 1
    If segN > UBound(segT) Then
        ReDim Preserve segT(1 To segN * 2): ReDim Preserve segD(1 To segN * 2): ReDim Preserve segL(1 To segN * 2)
    End If
    segT(segN) = tpos: segD(segN) = dpos: segL(segN) = n
End Sub

' Plain piece [a, b) (no field, control, OMath, shape or deleted text inside). When its text is shorter than its
' positions (hidden text, which q does not return, or an invisible marker such as the wrapper of a CITATION
' field), bisect by text length: a single position whose text is empty is absent (gap). Text longer than its
' positions cannot be mapped (the paragraph is skipped as "peta").
Private Sub ReadPiece(ByVal q As Range, ByVal a As Long, ByVal b As Long, ByRef txt As String, ByRef bad As Boolean, _
                      ByVal known As Boolean, ByVal knownText As String)
    Dim t As String, m As Long
    If b <= a Then Exit Sub
    If known Then
        t = knownText
    Else
        q.SetRange a, b
        t = q.Text
    End If
    If Len(t) = b - a Then
        AppendSeg Len(txt), a, b - a
        txt = txt & Inplace(t)
    ElseIf Len(t) < b - a Then
        If b - a = 1 Then
            cntMarkers = cntMarkers + 1                 ' Len(t) = 0: invisible position
        Else
            m = (a + b) \ 2
            ReadPiece q, a, m, txt, bad, False, ""
            ReadPiece q, m, b, txt, bad, False, ""
        End If
    Else
        bad = True
    End If
End Sub

' Returns the records; each record: key, story paragraph index, start, end, inTable, skip, segs, ph, ital, text
Private Function WalkStory(ByVal sr As Range, ByVal doc As Document, ByVal prefix As String, _
                           ByVal keep As Boolean, ByRef paras As Long) As String
    Dim p As Paragraph, r As Range, q As Range
    Dim ps As Long, pe As Long, be As Long, k As Long, j As Long, a As Long, b As Long, cur As Long
    Dim tk As Long, nk As Long, idx As Long, inTab As Long, v As Long, x As Long, y As Long
    Dim txt As String, segs As String, ph As String, ital As String, piece As String, skipWhy As String
    Dim out() As String, outN As Long, key As String, bad As Boolean, italStory As Boolean
    Dim t0 As Double
    ReDim out(1 To 256)
    ReDim lS(1 To 16): ReDim lE(1 To 16): ReDim lK(1 To 16)
    ReDim segT(1 To 16): ReDim segD(1 To 16): ReDim segL(1 To 16)
    ReDim runS(1 To 16): ReDim runE(1 To 16)
    t0 = Ms()
    italStory = (sr.Font.Italic <> 0)                   ' one read per story; per paragraph only when needed
    tStoryFont = tStoryFont + Ms() - t0
    ' Hidden text is found by text length, not by Font.Hidden (Word ignores white space when it reports a range's
    ' font, and a hidden trailing space read alone gave False: probed). With IncludeHiddenText = False a piece
    ' that holds hidden text is shorter than its positions, and ReadPiece's bisection removes those positions.
    Set q = sr.Duplicate
    q.TextRetrievalMode.IncludeHiddenText = False
    q.TextRetrievalMode.IncludeFieldCodes = False
    k = 1: tk = 1: nk = 1
    For Each p In sr.Paragraphs
        idx = idx + 1
        Set r = p.Range
        ps = r.Start: pe = r.End: be = pe - 1           ' be: body end (the paragraph / cell mark is one position)
        Do While k <= spN
            If spE(k) > ps Then Exit Do
            k = k + 1
        Loop
        lN = 0: segN = 0: runN = 0
        j = k
        Do While j <= spN
            If spS(j) >= be Then Exit Do
            a = spS(j): If a < ps Then a = ps
            b = spE(j): If b > be Then b = be
            LAdd a, b, spK(j)
            j = j + 1
        Loop
        If lN > 1 Then LSortMerge
        txt = "": ph = "": ital = "": skipWhy = "": bad = False
        cur = ps
        For j = 1 To lN
            a = lS(j): b = lE(j)
            If a > cur Then ReadPiece q, cur, a, txt, bad, False, ""
            If Not IsGap(lK(j)) Then
                ph = ph & Len(txt) & ":" & a & ":" & b & ":" & lK(j) & ";"
                txt = txt & ChrW$(&HFFFC)
            End If
            If b > cur Then cur = b
        Next
        If cur < be Then
            ReadPiece q, cur, be, txt, bad, False, ""  ' the common case: one read for the whole body
        End If
        If bad Then skipWhy = "peta": cntSkip = cntSkip + 1
        segs = ""
        For j = 1 To segN
            segs = segs & segT(j) & ":" & segD(j) & ":" & segL(j) & ";"
        Next
        ' table flag from the pre-computed spans
        Do While tk <= tN
            If tE(tk) > ps Then Exit Do
            tk = tk + 1
        Loop
        inTab = 0
        If tk <= tN Then
            If tS(tk) <= ps Then inTab = 1
        End If
        ' italic runs, in text coordinates
        If italStory And segN > 0 Then
            v = r.Font.Italic
            cntReads = cntReads + 1
            If v <> 0 Then SplitRuns q, ps, be, "I"
            For x = 1 To runN
                cntItal = cntItal + 1
                For y = 1 To segN
                    a = runS(x): If a < segD(y) Then a = segD(y)
                    b = runE(x): If b > segD(y) + segL(y) Then b = segD(y) + segL(y)
                    If b > a Then ital = ital & (segT(y) + a - segD(y)) & ":" & (b - a) & ";"
                Next
            Next
        End If
        ' story key
        key = prefix
        If nN > 0 Then
            Do While nk < nN
                If ps < nE(nk) Then Exit Do
                nk = nk + 1
            Loop
            key = prefix & nk
        End If
        If txt <> "" Then
            paras = paras + 1
            If keep Then
                rN = rN + 1
                If rN > UBound(rSegs) Then ReDim Preserve rSegs(1 To rN * 2): ReDim Preserve rPh(1 To rN * 2)
                rSegs(rN) = segs: rPh(rN) = ph
                outN = outN + 1
                If outN > UBound(out) Then ReDim Preserve out(1 To outN * 2)
                out(outN) = key & ChrW$(&HE001) & idx & ChrW$(&HE001) & ps & ChrW$(&HE001) & pe & ChrW$(&HE001) & _
                            inTab & ChrW$(&HE001) & skipWhy & ChrW$(&HE001) & segs & ChrW$(&HE001) & ph & _
                            ChrW$(&HE001) & ital & ChrW$(&HE001) & txt
            End If
        End If
    Next
    If outN > 0 Then
        ReDim Preserve out(1 To outN)
        WalkStory = Join(out, ChrW$(&HE000))
    End If
End Function

Private Function Extract(ByVal doc As Document, ByVal keep As Boolean, ByRef info As String) As String
    Dim sr As Range, nx As Range, res As String, part As String, paras As Long, skipped As String
    Dim t0 As Double, tCollect As Double, tWalk As Double, t1 As Double, prefix As String
    rN = 0: ReDim rSegs(1 To 256): ReDim rPh(1 To 256)
    cntHidden = 0: cntItal = 0: cntSkip = 0: cntFields = 0: cntMarkers = 0: cntReads = 0: tStoryFont = 0
    t0 = Ms()
    For Each sr In doc.StoryRanges
        Select Case sr.StoryType
            Case wdMainTextStory, wdFootnotesStory, wdEndnotesStory
                prefix = Choose(sr.StoryType, "m", "f", "e")
                t1 = Ms()
                CollectStory sr, doc
                tCollect = tCollect + Ms() - t1
                t1 = Ms()
                part = WalkStory(sr, doc, prefix, keep, paras)
                tWalk = tWalk + Ms() - t1
                If part <> "" Then
                    If res <> "" Then res = res & ChrW$(&HE000)
                    res = res & part
                End If
            Case Else
                ' left out without reading its paragraphs (R1); the chain is only counted for the note
                Set nx = sr
                Do While Not nx Is Nothing
                    skipped = skipped & nx.StoryType & ","
                    Set nx = nx.NextStoryRange
                Loop
        End Select
    Next
    info = "ms=" & Format$(Ms() - t0, "0.0") & ";collect=" & Format$(tCollect, "0.0") & ";walk=" & _
           Format$(tWalk, "0.0") & ";paras=" & paras & ";skipped=" & cntSkip & _
           ";italicRuns=" & cntItal & ";fields=" & cntFields & ";absentPositions=" & cntMarkers & _
           ";fontReads=" & cntReads & ";storyFontMs=" & Format$(tStoryFont, "0.0") & ";storiesLeftOut=" & skipped
    Extract = res
End Function

' ------------------------------------------------------------------ entry points (Application.Run)
Public Function Spike4_Ping() As String
    Spike4_Ping = "ok " & Application.Version
End Function

' hl = 1: HYPERLINK display text is read as text (codes become gaps); 0: every field is one placeholder
Public Function Spike4_Extract(ByVal hl As Long) As String
    Dim info As String, res As String
    mHL = hl
    res = Extract(ActiveDocument, True, info)
    Spike4_Extract = info & ChrW$(&HE000) & res
End Function

Private Function MapPos(ByVal rec As Long, ByVal off As Long, ByVal wantEnd As Boolean) As Long
    Dim sg() As String, f() As String, i As Long, s0 As Long, d0 As Long, l0 As Long
    MapPos = -1
    sg = Split(rSegs(rec), ";")
    For i = 0 To UBound(sg) - 1
        f = Split(sg(i), ":")
        s0 = CLng(f(0)): d0 = CLng(f(1)): l0 = CLng(f(2))
        If off >= s0 And off < s0 + l0 Then
            MapPos = d0 + off - s0
            If wantEnd Then MapPos = MapPos + 1
            Exit Function
        End If
    Next
    sg = Split(rPh(rec), ";")
    For i = 0 To UBound(sg) - 1
        f = Split(sg(i), ":")
        If CLng(f(0)) = off Then
            If wantEnd Then MapPos = CLng(f(2)) Else MapPos = CLng(f(1))
            Exit Function
        End If
    Next
End Function

' "start:end" document positions of the engine-text span [off, off + ln) of record rec (1-based), or "x"
Public Function Spike4_MapSpan(ByVal rec As Long, ByVal off As Long, ByVal ln As Long) As String
    Dim a As Long, b As Long
    If rec < 1 Or rec > rN Or ln < 1 Then Spike4_MapSpan = "x": Exit Function
    a = MapPos(rec, off, False)
    b = MapPos(rec, off + ln - 1, True)
    If a < 0 Or b < 0 Then Spike4_MapSpan = "x" Else Spike4_MapSpan = a & ":" & b
End Function

' Story walk (question 6): every StoryRanges item and its NextStoryRange chain, with paragraph counts;
' plus the per-note paragraph counts reached through Footnotes(i) / Endnotes(i).
Public Function Spike4_Stories() As String
    Dim doc As Document, sr As Range, nx As Range, s As String, i As Long, n As Long, t0 As Double
    Set doc = ActiveDocument
    For Each sr In doc.StoryRanges
        Set nx = sr
        Do While Not nx Is Nothing
            s = s & nx.StoryType & ":" & nx.Paragraphs.Count & ";"
            Set nx = nx.NextStoryRange
        Loop
    Next
    n = 0
    For i = 1 To doc.Footnotes.Count: n = n + doc.Footnotes(i).Range.Paragraphs.Count: Next
    s = s & "|fnParas=" & n & ";fnCount=" & doc.Footnotes.Count
    n = 0
    For i = 1 To doc.Endnotes.Count: n = n + doc.Endnotes(i).Range.Paragraphs.Count: Next
    s = s & ";enParas=" & n & ";enCount=" & doc.Endnotes.Count
    ' cost of leaving the other stories out: one StoryType read per item
    t0 = Ms()
    For Each sr In doc.StoryRanges
        n = sr.StoryType
    Next
    s = s & ";storyTypeLoopMs=" & Format$(Ms() - t0, "0.000")
    Spike4_Stories = s
End Function

' ------------------------------------------------------------------ performance (questions 1-4)
Private Function Med3(ByVal a As Double, ByVal b As Double, ByVal c As Double) As Double
    If (a >= b And a <= c) Or (a <= b And a >= c) Then
        Med3 = a
    ElseIf (b >= a And b <= c) Or (b <= a And b >= c) Then
        Med3 = b
    Else
        Med3 = c
    End If
End Function

Public Function Spike4_Perf() As String
    Dim doc As Document, p As Paragraph, n As Long, i As Long, rep As Long, out As String
    Dim pa() As Paragraph, rs() As Range, s As String, v As Variant, lv As Long, b As Boolean
    Dim tt(1 To 3) As Double, t0 As Double, tot As Long, arr() As String, info As String
    Dim names(1 To 24) As String, res(1 To 24, 1 To 3) As Double, q As Long, nq As Long
    Dim cache As Object, tRepag As Double, cold As Double
    Dim tabS() As Long, tabE() As Long, tabN As Long, tk As Long, ps As Long, t As Table, cntIn As Long
    Dim same As Long, body As String, cells As Long, cnt As Long
    Set doc = ActiveDocument
    Application.ScreenUpdating = False
    n = doc.Paragraphs.Count
    ReDim pa(1 To n): ReDim rs(1 To n)
    mHL = 0
    ' OutlineLevel before anything else touched the document (first 100 paragraphs)
    t0 = Ms(): i = 0
    For Each p In doc.Paragraphs
        i = i + 1: lv = p.OutlineLevel
        If i >= 100 Then Exit For
    Next
    cold = (Ms() - t0) / i
    For rep = 1 To 3
        If rep = 2 Then
            t0 = Ms(): doc.Repaginate: tRepag = Ms() - t0   ' reps 2 and 3 run on a laid-out document
        End If
        q = 0
        ' q0 For Each over Paragraphs, caching Paragraph and Range objects
        q = q + 1: names(q) = "walk_cache_ranges": t0 = Ms(): i = 0
        For Each p In doc.Paragraphs
            i = i + 1: Set pa(i) = p: Set rs(i) = p.Range
        Next
        res(q, rep) = Ms() - t0
        ' q1a per-paragraph Range.Text in a For Each walk
        q = q + 1: names(q) = "q1_para_text_walk": t0 = Ms(): tot = 0
        For Each p In doc.Paragraphs
            s = p.Range.Text: tot = tot + Len(s)
        Next
        res(q, rep) = Ms() - t0
        ' q1b one Content.Text split on vbCr
        q = q + 1: names(q) = "q1_content_text_split": t0 = Ms()
        s = doc.Content.Text: arr = Split(s, vbCr)
        res(q, rep) = Ms() - t0
        ' q1c Range.Text on cached ranges
        q = q + 1: names(q) = "q1_cached_range_text": t0 = Ms()
        For i = 1 To n: s = rs(i).Text: Next
        res(q, rep) = Ms() - t0
        ' q2 Style vs OutlineLevel
        q = q + 1: names(q) = "q2_style_name": t0 = Ms()
        For i = 1 To n: s = pa(i).Style: Next
        res(q, rep) = Ms() - t0
        q = q + 1: names(q) = "q2_outline_level": t0 = Ms()
        For i = 1 To n: lv = pa(i).OutlineLevel: Next
        res(q, rep) = Ms() - t0
        ' outline level through the style (cached per style name): no layout involved
        q = q + 1: names(q) = "q2_outline_via_style_cache": t0 = Ms()
        Set cache = CreateObject("Scripting.Dictionary")
        For i = 1 To n
            s = pa(i).Style
            If Not cache.Exists(s) Then cache.Add s, doc.Styles(s).ParagraphFormat.OutlineLevel
            lv = cache(s)
        Next
        res(q, rep) = Ms() - t0
        ' q3 Information(wdWithInTable) vs pre-computed table spans
        q = q + 1: names(q) = "q3_information_in_table": t0 = Ms(): cntIn = 0
        For i = 1 To n
            If rs(i).Information(WD_WITHIN_TABLE) Then cntIn = cntIn + 1
        Next
        res(q, rep) = Ms() - t0
        cells = cntIn
        q = q + 1: names(q) = "q3_table_spans": t0 = Ms(): cntIn = 0
        tabN = doc.Tables.Count
        ReDim tabS(1 To tabN + 1): ReDim tabE(1 To tabN + 1)
        i = 0
        For Each t In doc.Tables
            i = i + 1: tabS(i) = t.Range.Start: tabE(i) = t.Range.End
        Next
        tk = 1
        For i = 1 To n
            ps = rs(i).Start
            Do While tk <= tabN
                If tabE(tk) > ps Then Exit Do
                tk = tk + 1
            Loop
            If tk <= tabN Then
                If tabS(tk) <= ps Then cntIn = cntIn + 1
            End If
        Next
        res(q, rep) = Ms() - t0
        If cntIn <> cells Then names(q) = "q3_table_spans_MISMATCH_" & cells & "_" & cntIn
        ' q4 NoProofing, Font.Hidden, Font.Italic, Range.Italic
        q = q + 1: names(q) = "q4_noproofing": t0 = Ms()
        For i = 1 To n: v = rs(i).NoProofing: Next
        res(q, rep) = Ms() - t0
        q = q + 1: names(q) = "q4_font_hidden": t0 = Ms()
        For i = 1 To n: v = rs(i).Font.Hidden: Next
        res(q, rep) = Ms() - t0
        q = q + 1: names(q) = "q4_font_italic": t0 = Ms()
        For i = 1 To n: v = rs(i).Font.Italic: Next
        res(q, rep) = Ms() - t0
        q = q + 1: names(q) = "q4_range_italic": t0 = Ms()
        For i = 1 To n: v = rs(i).Italic: Next
        res(q, rep) = Ms() - t0
        ' story-level Find for hidden and italic runs (the walk's way to split mixed paragraphs)
        q = q + 1: names(q) = "find_italic_runs_main": t0 = Ms()
        spN = 0: italN = 0: ReDim spS(1 To 16): ReDim spE(1 To 16): ReDim spK(1 To 16)
        ReDim italS(1 To 16): ReDim italE(1 To 16)
        FindRuns doc.Content, "I"
        res(q, rep) = Ms() - t0
        cnt = italN
        ' full segment-walk extraction (all three stories), without and with keeping the records
        q = q + 1: names(q) = "extract_walk_no_output": t0 = Ms()
        s = Extract(doc, False, info)
        res(q, rep) = Ms() - t0
        q = q + 1: names(q) = "extract_walk_with_output": t0 = Ms()
        s = Extract(doc, True, info)
        res(q, rep) = Ms() - t0
        nq = q
    Next
    ' does Content.Text split give the same paragraph texts as Range.Text (fields and cells differ)?
    s = doc.Content.Text: arr = Split(s, vbCr)
    same = 0
    For i = 1 To n
        body = rs(i).Text
        If Right$(body, 2) = vbCr & Chr$(7) Then
            body = Left$(body, Len(body) - 2)
        ElseIf Right$(body, 1) = vbCr Then
            body = Left$(body, Len(body) - 1)
        End If
        If i - 1 <= UBound(arr) Then
            If arr(i - 1) = body Then same = same + 1
        End If
    Next
    Application.ScreenUpdating = True
    out = "paras=" & n & ";repaginateMs=" & Format$(tRepag, "0") & ";outlineColdPerPara=" & Format$(cold, "0.000") & _
          ";inTable=" & cells & ";italicRunsMain=" & cnt & ";splitPieces=" & (UBound(arr) + 1) & _
          ";splitSameAsParaText=" & same & ";lastExtract=" & Replace(info, ";", "|")
    For q = 1 To nq
        out = out & ";" & names(q) & "=" & Format$(res(q, 1), "0.00") & "/" & Format$(res(q, 2), "0.00") & "/" & _
              Format$(res(q, 3), "0.00") & "/med=" & Format$(Med3(res(q, 1), res(q, 2), res(q, 3)), "0.00")
    Next
    Spike4_Perf = out
End Function
