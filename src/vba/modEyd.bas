Attribute VB_Name = "modEyd"
Option Explicit

' EYD checker: the findings model, the full-document check and the eyd.* actions (Task 23).
'
' EydCheckDocument(doc) extracts every R1 paragraph (EydParagraphs, modEydScan), runs the engine
' (EydCheckText, modEydRules) on each paragraph that is not in a skip zone, in document order, and
' keeps the result as the document's model (one per doc.FullName, rebuilt on every full check):
'   model: "entries" (Collection of the Task 22 items, document order), "idx" (story|start -> item),
'          "lang" (majority language, P2), "complete" (False after a partial extraction)
'   entry: the Task 22 item itself, extended with paraKey (TextHash of the engine text), ragam and
'          words (copied by value from the engine ctx, F33), findings (Collection keyed by id)
'   finding: the engine Dictionary (aturan, kategori, mulai, panjang, teks, saran, pesan, ...; mulai /
'          panjang stay engine-text offsets) plus id ("f" & counter), story, paraStart, paraKey,
'          paraOffset (= mulai) and campur (True when an A finding was lowered to B because its range
'          spans differently formatted runs). EydResolve maps it to a document Range.
' Panel ruling (item type): one ctx Dictionary per run, reset before every paragraph; engine
' outputs are copied out by value; items are read only through it("k") and .Exists.
' Identical paragraphs (same paraKey, zone, heading case and TD-03 state) share one engine call in a
' run, never one entry: each occurrence gets its own finding Dictionaries.
' The check only reads the document (F41): no text, no mark, no Document Variable is written. It
' writes <EydDataDir()>\kandidat.tsv (LX-K candidates, F57) and the Word status bar.

Private Const WD_UNDEF As Long = 9999999
Private Const LANG_EN_US As Long = 1033
Private Const OFFER_MIN As Long = 5           ' language offer: at least this many Indonesian paragraphs
Private Const KAND_MAX As Long = 2000         ' kandidat.tsv: data lines at most

Private mModels As Object       ' doc.FullName -> model Dictionary
Private mById As Object         ' finding id -> finding (every model)
Private mFindN As Long          ' finding id counter (ids are unique for the Word session)
Private mChecking As Boolean    ' a check is running (DoEvents in the progress lets the user click)
Private mProgLog As Collection  ' the progress messages of the last run (SK_EYD_ProgressLog)
Private mLoadDec As Long        ' last decile shown for msg.eyd.loading / msg.eyd.checking (-1 = none)
Private mChkDec As Long
Private mKandSeen As Object     ' kandidat.tsv words already in the file or written this session
Private mKandPath As String     ' the file mKandSeen belongs to
Private mKandRows As Long       ' data lines in that file
Private mKandLen As Long        ' FileLen of that file when it was last read or written (-1 = none)
Private mLangNo As Object       ' doc.FullName -> True: No to the language offer, kept for the Word session

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function

Private Function EnsureState() As Boolean
    If mModels Is Nothing Then Set mModels = NewDict()
    If mById Is Nothing Then Set mById = NewDict()
    If mProgLog Is Nothing Then Set mProgLog = New Collection
    EnsureState = True
End Function

' ---------- actions ----------

' Every eyd.* action (modDispatch routes them here; F14). eyd.check and eyd.panel only read the
' document, so PreCheck lets them run on protected and read-only documents (F41).
Public Sub EydRunAction(ByVal actionId As String)
    Select Case actionId
    Case "eyd.check", "eyd.panel"                ' Task 31: eyd.panel opens the panel instead
        RunCheckAction
    Case "eyd.toggleLive"                        ' Task 27 arms or cancels the live tick here
        FlipEydSetting "live"
    Case "eyd.toggleAdvanced"
        FlipEydSetting "advanced"
    Case "eyd.toggleSkipItalic"
        FlipEydSetting "skipItalic"
    Case Else                                    ' toggleLiveDoc (27), skipMark / clearMarks (25), lexToggle (26),
        Notify T("msg.dispatch.unknown", actionId), True   ' enableRules (24), markData (32), shortcut (29)
    End Select
End Sub

Private Sub FlipEydSetting(ByVal name As String)
    Dim v As Variant, cur As Boolean
    v = EydSetting(name)
    If VarType(v) = vbBoolean Then cur = v
    SetEydSetting name, Not cur
End Sub

Private Sub RunCheckAction()
    Dim res As Object, doc As Document
    Set doc = ActiveDocument
    Set res = EydCheckDocument(doc)
    If res Is Nothing Then Exit Sub
    If res("langOffer") Then OfferLanguage doc
    Notify T("msg.eyd.checkDone", res("findings").Count)
End Sub

' Spec 10.6: Yes sets the proofing language of the whole document exactly as the proofing.language
' action does (SK_Run: Track Changes paused, one undo record); the selection is collapsed for it and
' put back. No is kept for this document for the Word session (fix round 1, M6).
Private Sub OfferLanguage(ByVal doc As Document)
    Dim key As String, sel As Range
    key = doc.FullName
    If mLangNo Is Nothing Then Set mLangNo = NewDict()
    If mLangNo.Exists(key) Then Exit Sub
    If Not Ask(T("msg.eyd.langOffer")) Then
        mLangNo(key) = True
        Exit Sub
    End If
    Set sel = Selection.Range.Duplicate                 ' any story: body, footnote or endnote (N3)
    Selection.Collapse wdCollapseStart
    SK_Run "proofing.language"
    On Error Resume Next
    sel.Select
End Sub

' ---------- the full-document check ----------

' {ms, findings (Collection, document order), skipped (Dictionary skipWhy -> count), langOffer,
' complete}. Nothing while another check is running. A partial extraction (EydLastRunComplete False)
' or an error on the way still returns (and keeps in the model) the findings collected so far.
Public Function EydCheckDocument(ByVal doc As Document) As Object
    Dim t0 As Single, res As Object, items As Collection, model As Object, ctx As Object, cache As Object
    Dim it As Object, scan As Object, prevStory As String, n As Long, i As Long, kand As Object
    Dim labels As Object, ms As Double, lang As String
    If mChecking Then Exit Function
    If doc Is Nothing Then Exit Function
    mChecking = True
    EnsureState
    t0 = Timer
    Set res = NewDict()
    Set res("findings") = New Collection
    Set res("skipped") = NewDict()
    res("langOffer") = False
    res("complete") = False
    res("ms") = 0
    Set mProgLog = New Collection
    mLoadDec = -1
    mChkDec = -1
    On Error GoTo Fail
    If Not EydDataWarm() Then ColdLoad
    ChkTick 0, 1
    Set items = EydParagraphs(doc)
    res("complete") = EydLastRunComplete()
    lang = EydLastMajority()                            ' read now: nothing else may run EydParagraphs meanwhile
    Set model = NewModel(doc)
    Set ctx = NewDict()                                 ' one ctx for the whole run (panel ruling)
    Set cache = NewDict()
    Set kand = NewDict()
    Set labels = RunLabels(doc)
    n = items.Count
    For Each it In items
        i = i + 1
        AddEntry model, it
        If it("story") <> prevStory Then                ' a legend block never runs into another story
            Set scan = EydNewScanState()
            prevStory = it("story")
        End If
        If it("zone") = "skip" Then
            CountSkip res("skipped"), CStr(it("skipWhy"))
            If Len(it("text")) > 0 Then
                If it("headingLevel") > 0 Then EydScanFeed scan, CStr(it("text")), "judul" Else EydScanFeed scan, CStr(it("text")), "isi"
            ElseIf it("skipWhy") = "peta" Then
                scan("td03Block") = False               ' ruling (N1): an unreadable paragraph closes a legend block;
            End If                                      ' a blank or hidden one leaves it as it is (ScanAdvance)
        Else
            CheckEntry doc, it, ctx, scan, labels, cache, kand, res("findings")
        End If
        ChkTick i, n
    Next it
    model("lang") = lang
    model("complete") = res("complete")
    res("langOffer") = LangOfferDue(doc, items)
    WriteKandidat kand
    GoTo Done
Fail:
    WriteLog "ERROR EYD: document check stopped (" & Err.Number & " " & Err.Description & "); findings so far kept"
    res("complete") = False
    If Not model Is Nothing Then model("complete") = False
    Resume Done
Done:
    On Error Resume Next
    ms = (Timer - t0) * 1000#
    If ms < 0 Then ms = ms + 86400000#
    res("ms") = CLng(ms)
    Application.StatusBar = ""
    mChecking = False
    Set EydCheckDocument = res
End Function

' The model of doc, new and empty; the findings of its previous model leave mById, and so do the
' models of documents that are no longer open.
Private Function NewModel(ByVal doc As Document) As Object
    Dim key As String, m As Object, opened As Object, d As Document, k As Variant
    key = doc.FullName
    Set opened = NewDict()
    On Error Resume Next
    For Each d In Documents
        opened(d.FullName) = True
    Next d
    On Error GoTo 0
    For Each k In mModels.Keys
        If CStr(k) = key Or Not opened.Exists(CStr(k)) Then ForgetModel CStr(k)
    Next k
    Set m = NewDict()
    Set m("entries") = New Collection
    Set m("idx") = NewDict()
    m("lang") = "id"
    m("complete") = False
    m("doc") = key
    Set mModels(key) = m
    Set NewModel = m
End Function

Private Sub ForgetModel(ByVal key As String)
    Dim it As Object, f As Variant
    For Each it In mModels(key)("entries")
        If it.Exists("findings") Then
            For Each f In it("findings")
                If mById.Exists(CStr(f("id"))) Then mById.Remove CStr(f("id"))
            Next f
        End If
    Next it
    mModels.Remove key
End Sub

Private Sub AddEntry(ByVal model As Object, ByVal it As Object)
    Dim key As String
    it("paraKey") = TextHash(CStr(it("text")))
    it("ragam") = 0
    it("words") = 0
    Set it("findings") = New Collection
    model("entries").Add it
    key = EntryKey(CStr(it("story")), CLng(it("start")))
    If Not model("idx").Exists(key) Then Set model("idx")(key) = it
End Sub

Private Function EntryKey(ByVal story As String, ByVal start As Long) As String
    EntryKey = story & "|" & start
End Function

Private Sub CountSkip(ByVal d As Object, ByVal why As String)
    If d.Exists(why) Then d(why) = d(why) + 1 Else d(why) = 1
End Sub

' Caption labels of the document's profile for TT-06 (the engine falls back to its own list when empty).
Private Function RunLabels(ByVal doc As Document) As Object
    On Error Resume Next
    Set RunLabels = EydCaptionLabels(GetDocProfile(doc))
    If RunLabels Is Nothing Then Set RunLabels = NewDict()
End Function

' One paragraph occurrence: the engine (or the run cache), then the per-occurrence findings.
Private Sub CheckEntry(ByVal doc As Document, ByVal it As Object, ByVal ctx As Object, ByVal scan As Object, _
                       ByVal labels As Object, ByVal cache As Object, ByVal kand As Object, ByVal all As Collection)
    Dim ck As String, hit As Variant, found As Collection, kc As Collection, v As Variant, first As Boolean
    ck = it("zone") & "|" & it("headingCase") & "|" & CStr(CBool(scan("td03Block"))) & "|" & CStr(it("text"))
    If cache.Exists(ck) Then
        hit = cache(ck)
        scan("td03Block") = hit(4)                      ' the state after this text, as the engine left it
    Else
        first = True
        ctx("zone") = it("zone")                        ' every key the engine reads or writes, every paragraph
        ctx("headingCase") = it("headingCase")
        Set ctx("scan") = scan
        Set ctx("captionLabels") = labels
        Set ctx("doc") = doc
        ctx("words") = 0
        ctx("ragam") = 0
        If ctx.Exists("kandidat") Then ctx.Remove "kandidat"
        Set found = EydCheckText(CStr(it("text")), ctx)
        Set kc = New Collection                         ' by value: strings, never the ctx Collection
        If ctx.Exists("kandidat") Then
            For Each v In ctx("kandidat")
                kc.Add CStr(v)
            Next v
        End If
        hit = Array(found, CLng(ctx("words")), CLng(ctx("ragam")), kc, CBool(scan("td03Block")))
        cache(ck) = hit
    End If
    it("words") = hit(1)
    it("ragam") = hit(2)
    TakeFindings doc, it, hit(0), first, all
    For Each v In hit(3)
        KeepKandidat it, CStr(v), kand
    Next v
End Sub

' The engine findings of one occurrence (clones after the first), minus HM-03 inside italics (F32)
' and unmappable spans; ids, positions and the mixed-format check (A -> B) are per occurrence.
Private Sub TakeFindings(ByVal doc As Document, ByVal it As Object, ByVal found As Collection, _
                         ByVal own As Boolean, ByVal all As Collection)
    Dim src As Variant, f As Object, a As Long, b As Long, r As Range
    For Each src In found
        If own Then Set f = src Else Set f = CloneFinding(src)
        If Not ItalicHm03(it, f) Then
            If SpanOf(it, CLng(f("mulai")), CLng(f("panjang")), a, b) Then
                mFindN = mFindN + 1
                f("id") = "f" & mFindN
                f("story") = it("story")
                f("paraStart") = it("start")
                f("paraKey") = it("paraKey")
                f("paraOffset") = f("mulai")
                f("campur") = False
                If f("kategori") = "A" And b > a Then
                    Set r = StoryRange(doc, CStr(it("story")), a, b)
                    If Not r Is Nothing Then
                        If MixedFormat(r) Then
                            f("kategori") = "B"
                            f("campur") = True
                        End If
                    End If
                End If
                it("findings").Add f, CStr(f("id"))
                Set mById(CStr(f("id"))) = f
                all.Add f
            End If
        End If
    Next src
End Sub

Private Function CloneFinding(ByVal src As Object) As Object
    Dim d As Object, k As Variant
    Set d = NewDict()
    For Each k In src.Keys
        If IsObject(src(k)) Then Set d(k) = src(k) Else d(k) = src(k)
    Next k
    If d.Exists("campur") Then
        If d("campur") Then d("kategori") = "A"          ' the first occurrence lowered it, not the engine
    End If
    Set CloneFinding = d
End Function

' HM-03 (cekMiring) whose every non-blank char lies inside an italic run of the item's ital string;
' no COM read (F32).
Private Function ItalicHm03(ByVal it As Object, ByVal f As Object) As Boolean
    Dim runs() As String, g() As String, txt As String, ital As String, p As Long, i As Long, c As Long
    Dim a As Long, n As Long, inRun As Boolean
    If Not f.Exists("cekMiring") Then Exit Function
    If Not f("cekMiring") Then Exit Function
    ital = CStr(it("ital"))
    If Len(ital) = 0 Then Exit Function
    a = CLng(f("mulai"))
    n = CLng(f("panjang"))
    If n <= 0 Then Exit Function
    txt = CStr(it("text"))
    runs = Split(ital, ";")
    If a < 0 Or a + n > Len(txt) Then Exit Function
    For p = a To a + n - 1
        c = AscW(Mid$(txt, p + 1, 1))
        If c <> 32 And c <> 160 And c <> 9 Then
            inRun = False
            For i = 0 To UBound(runs)
                If Len(runs(i)) > 0 Then
                    g = Split(runs(i), ":")
                    If p >= CLng(g(0)) And p < CLng(g(0)) + CLng(g(1)) Then inRun = True: Exit For
                End If
            Next i
            If Not inRun Then Exit Function
        End If
    Next p
    ItalicHm03 = True
End Function

' Story span [a, b) of the engine-text span [off, off + n) of item it; False when it does not map.
Private Function SpanOf(ByVal it As Object, ByVal off As Long, ByVal n As Long, ByRef a As Long, ByRef b As Long) As Boolean
    a = EydDocPos(it, off)
    If a < 0 Then Exit Function
    If n > 0 Then b = EydDocPosEnd(it, off + n - 1) Else b = a
    SpanOf = (b >= a)
End Function

' Range [a, b) of story "m", "f<i>" or "e<i>"; Nothing when it cannot be made.
Private Function StoryRange(ByVal doc As Document, ByVal story As String, ByVal a As Long, ByVal b As Long) As Range
    Dim r As Range
    On Error GoTo Fail
    Select Case Left$(story, 1)
    Case "f": Set r = doc.StoryRanges(wdFootnotesStory).Duplicate
    Case "e": Set r = doc.StoryRanges(wdEndnotesStory).Duplicate
    Case Else: Set r = doc.StoryRanges(wdMainTextStory).Duplicate
    End Select
    r.SetRange a, b
    If r.Start <> a Or r.End <> b Then Exit Function
    Set StoryRange = r
    Exit Function
Fail:
    Set StoryRange = Nothing
End Function

' Panel extra: an A finding over differently formatted runs is not safe to apply in one go. One read
' of r.Font: a property that is wdUndefined, or an empty font name, means mixed.
Private Function MixedFormat(ByVal r As Range) As Boolean
    Dim fnt As Font
    On Error GoTo Fail
    Set fnt = r.Font
    If fnt.Bold = WD_UNDEF Or fnt.Italic = WD_UNDEF Or fnt.Underline = WD_UNDEF Then MixedFormat = True: Exit Function
    If fnt.Size = WD_UNDEF Or fnt.Color = WD_UNDEF Then MixedFormat = True: Exit Function
    MixedFormat = (Len(fnt.Name) = 0)
    Exit Function
Fail:
    MixedFormat = True                                  ' unknown counts as mixed: never apply-safe
End Function

' Spec 10.6: of the paragraphs checked as Indonesian (at least OFFER_MIN), more than half are tagged
' English (US). Not on a protected document (the offer would change the language).
Private Function LangOfferDue(ByVal doc As Document, ByVal items As Collection) As Boolean
    Dim it As Object, total As Long, seen As Long, en As Long, r As Range, lid As Long
    On Error GoTo Fail
    If doc.ProtectionType <> wdNoProtection Or doc.ReadOnly Then Exit Function
    lid = doc.StoryRanges(wdMainTextStory).LanguageID     ' M8: one read decides a uniformly tagged document
    If lid <> LANG_EN_US And lid <> WD_UNDEF Then Exit Function
    For Each it In items
        If it("zone") <> "skip" And it("lang") = "id" Then total = total + 1
    Next it
    If total < OFFER_MIN Then Exit Function
    For Each it In items
        If it("zone") <> "skip" And it("lang") = "id" Then
            seen = seen + 1
            Set r = StoryRange(doc, CStr(it("story")), CLng(it("start")), CLng(it("end")) - 1)
            If Not r Is Nothing Then
                If r.LanguageID = LANG_EN_US Then en = en + 1
            End If
            If en * 2 > total Then LangOfferDue = True: Exit Function
            If (en + total - seen) * 2 <= total Then Exit Function
        End If
    Next it
    Exit Function
Fail:
    LangOfferDue = False
End Function

' ---------- kandidat.tsv (F57) ----------

' A kandidat item "kata<TAB>saran" of the paragraph counts only when an LX-K finding on that word
' survived the dedupe and the filters in this occurrence (another rule may win the span, e.g. US-08).
Private Sub KeepKandidat(ByVal it As Object, ByVal item As String, ByVal kand As Object)
    Dim t As Long, lo As String, f As Variant
    t = InStr(item, vbTab)
    If t <= 1 Then Exit Sub
    lo = Left$(item, t - 1)
    If kand.Exists(lo) Then Exit Sub
    For Each f In it("findings")
        If f("aturan") = "LX-K" Then
            If LCase$(CStr(f("teks"))) = lo Then
                kand(lo) = item
                Exit Sub
            End If
        End If
    Next f
End Sub

' Appends the new words of one check to <EydDataDir()>\kandidat.tsv: each word once per Word session
' (and never when the file already holds it), at most KAND_MAX data lines. A word counts as written only
' after the write succeeded. The file is read again when it changed outside this session (or is gone).
Private Sub WriteKandidat(ByVal kand As Object)
    Dim path As String, k As Variant, add As String, text As String, nAdd As Long, done As New Collection
    If kand.Count = 0 Then Exit Sub
    On Error GoTo Fail
    path = EydDataDir() & "\kandidat.tsv"
    If mKandSeen Is Nothing Or mKandPath <> path Then
        LoadKandidat path
    ElseIf KandLen(path) <> mKandLen Then
        LoadKandidat path
    End If
    For Each k In kand.Keys
        If Not mKandSeen.Exists(CStr(k)) Then
            If mKandRows + nAdd >= KAND_MAX Then Exit For
            add = add & kand(k) & vbCrLf
            done.Add CStr(k)
            nAdd = nAdd + 1
        End If
    Next k
    If nAdd = 0 Then Exit Sub
    If FileExists(path) Then
        text = ReadTextUtf8(path)
        If Len(text) > 0 And Right$(text, 1) <> vbLf Then text = text & vbCrLf
    Else
        EnsureFolder EydDataDir()
        text = "kata" & vbTab & "saran" & vbCrLf
    End If
    WriteTextUtf8 path, text & add
    For Each k In done
        mKandSeen(CStr(k)) = True
    Next k
    mKandRows = mKandRows + nAdd
    mKandLen = KandLen(path)
    Exit Sub
Fail:
    WriteLog "WARN  EYD: kandidat.tsv not written (" & Err.Description & ")"
End Sub

Private Function KandLen(ByVal path As String) As Long
    KandLen = -1
    On Error Resume Next
    If FileExists(path) Then KandLen = FileLen(path)
End Function

Private Sub LoadKandidat(ByVal path As String)
    Dim lines() As String, i As Long, ln As String, t As Long
    Set mKandSeen = NewDict()
    mKandPath = path
    mKandRows = 0
    mKandLen = KandLen(path)
    If mKandLen < 0 Then Exit Sub                       ' no file: the session set starts again (intended)
    lines = Split(ReadTextUtf8(path), vbLf)
    For i = 1 To UBound(lines)                          ' line 0 is the header
        ln = Replace(lines(i), vbCr, "")
        t = InStr(ln, vbTab)
        If t > 1 Then
            mKandSeen(Left$(ln, t - 1)) = True
            mKandRows = mKandRows + 1
        End If
    Next i
End Sub

' ---------- progress (P14) ----------

' Cold check: rules, lists, lexicons and the rule index are loaded with progress in the status bar.
Private Sub ColdLoad()
    Dim scratch As Object
    On Error GoTo Fail
    LoadTickAt 0
    EydData
    LoadTickAt 10
    EydLoadTicks 10, 60                                 ' the lexicon loops report their own steps
    EydLexicon
    LoadTickAt 60
    EydLoadTicks 60, 90
    EydEnglish
    LoadTickAt 90
    EydLoadTicks 0, 0
    KamusSaya
    EydList "@pustaka-judul"
    Set scratch = NewDict()
    EydCheckText "", scratch                            ' compiles the rule index
    LoadTickAt 100
    Exit Sub
Fail:
    EydLoadTicks 0, 0
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

' Called by modEydData inside the lexicon loops (EydLoadTicks) and by ColdLoad.
Public Sub EydLoadTick(ByVal pct As Long)
    LoadTickAt pct
End Sub

Private Sub LoadTickAt(ByVal pct As Long)
    If pct \ 10 <= mLoadDec Then Exit Sub
    mLoadDec = pct \ 10
    ShowProgress T("msg.eyd.loading", mLoadDec * 10)
End Sub

Private Sub ChkTick(ByVal i As Long, ByVal n As Long)
    Dim dec As Long
    If n <= 0 Then Exit Sub
    dec = (i * 10) \ n
    If dec <= mChkDec Then Exit Sub
    mChkDec = dec
    ShowProgress T("msg.eyd.checking", dec * 10)
End Sub

Private Sub ShowProgress(ByVal msg As String)
    If mProgLog Is Nothing Then Set mProgLog = New Collection
    mProgLog.Add msg
    On Error Resume Next
    Application.StatusBar = msg
    DoEvents                                            ' Word repaints, keys are not lost
End Sub

' ---------- model queries ----------

' Fix round 1, M11: True while EydCheckDocument runs (its progress calls DoEvents); SK_Run then refuses
' every document action until the check ends.
Public Function EydChecking() As Boolean
    EydChecking = mChecking
End Function

' test hook: pretend a check is running (True) or not (False)
Public Sub SK_EYD_SetChecking(ByVal v As Boolean)
    mChecking = v
End Sub

Public Function EydFinding(ByVal id As String) As Object
    EnsureState
    If mById.Exists(id) Then Set EydFinding = mById(id)
End Function

Private Function ModelOf(ByVal doc As Document) As Object
    Dim key As String
    EnsureState
    On Error Resume Next
    key = doc.FullName
    On Error GoTo 0
    If Len(key) = 0 Then Exit Function
    If mModels.Exists(key) Then Set ModelOf = mModels(key)
End Function

' The entry f belongs to, while f is still in the model.
Private Function EntryOf(ByVal doc As Document, ByVal f As Object) As Object
    Dim m As Object, key As String
    If Not (f.Exists("id") And f.Exists("story") And f.Exists("paraStart")) Then Exit Function
    If Not mById.Exists(CStr(f("id"))) Then Exit Function
    If Not mById(CStr(f("id"))) Is f Then Exit Function
    Set m = ModelOf(doc)
    If m Is Nothing Then Exit Function
    key = EntryKey(CStr(f("story")), CLng(f("paraStart")))
    If m("idx").Exists(key) Then Set EntryOf = m("idx")(key)
End Function

Private Sub DropFinding(ByVal doc As Document, ByVal f As Object)
    Dim it As Object
    On Error Resume Next
    If Not f.Exists("id") Then Exit Sub
    Set it = EntryOf(doc, f)
    If Not it Is Nothing Then it("findings").Remove CStr(f("id"))
    If mById.Exists(CStr(f("id"))) Then
        If mById(CStr(f("id"))) Is f Then mById.Remove CStr(f("id"))
    End If
End Sub

' F8: the document range of f, mapped through its own occurrence's segs. The range text must equal
' teks (F8 final); otherwise (or when f is no longer in the model) Nothing, and f is dropped from the
' model, so no caller edits that range. A caller whose finding moved re-checks once (EydRelocate).
Public Function EydResolve(ByVal doc As Document, ByVal f As Object) As Range
    Dim it As Object, a As Long, b As Long, r As Range
    If doc Is Nothing Or f Is Nothing Then Exit Function
    EnsureState
    On Error GoTo Fail
    Set it = EntryOf(doc, f)
    If Not it Is Nothing Then
        If SpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
            Set r = StoryRange(doc, CStr(f("story")), a, b)
            If Not r Is Nothing Then
                If r.Text = CStr(f("teks")) Then
                    Set EydResolve = r
                    Exit Function
                End If
            End If
        End If
    End If
    DropFinding doc, f
    Exit Function
Fail:
    DropFinding doc, f
    Set EydResolve = Nothing
End Function

' F8: after f's occurrence moved, one re-check of doc; the new finding with the same story, aturan,
' teks and paraOffset whose paragraph starts nearest f's old paraStart, or Nothing.
Public Function EydRelocate(ByVal doc As Document, ByVal f As Object) As Object
    Dim res As Object, g As Variant, best As Object, dist As Long, d As Long
    If doc Is Nothing Or f Is Nothing Then Exit Function
    Set res = EydCheckDocument(doc)
    If res Is Nothing Then Exit Function
    For Each g In res("findings")
        If g("story") = f("story") And g("aturan") = f("aturan") And g("teks") = f("teks") And _
           g("paraOffset") = f("paraOffset") Then
            d = Abs(CLng(g("paraStart")) - CLng(f("paraStart")))
            If best Is Nothing Then
                Set best = g
                dist = d
            ElseIf d < dist Then
                Set best = g
                dist = d
            End If
        End If
    Next g
    Set EydRelocate = best
End Function

' P2 (F22): the majority language of the last full check of doc; "id" when it was never checked.
Public Function EydDocLanguage(ByVal doc As Document) As String
    Dim m As Object
    Set m = ModelOf(doc)
    If m Is Nothing Then EydDocLanguage = "id" Else EydDocLanguage = m("lang")
End Function

' F52: the findings of the paragraph at sel that sel touches. Empty when the paragraph's text changed
' since the last check (its paraKey differs) or it was never checked, so nothing points at stale offsets.
Public Function EydFindingsAt(ByVal doc As Document, ByVal sel As Range) As Collection
    Dim out As New Collection, cur As Object, m As Object, it As Object, key As String, f As Variant
    Dim a As Long, b As Long, s As Long, e As Long
    Set EydFindingsAt = out
    If doc Is Nothing Or sel Is Nothing Then Exit Function
    On Error GoTo Fail
    Set m = ModelOf(doc)
    If m Is Nothing Then Exit Function
    Set cur = EydParagraphAt(doc, sel, CStr(m("lang")))
    If cur Is Nothing Then Exit Function
    key = EntryKey(CStr(cur("story")), CLng(cur("start")))
    If Not m("idx").Exists(key) Then Exit Function
    Set it = m("idx")(key)
    If TextHash(CStr(cur("text"))) <> it("paraKey") Then Exit Function
    ' fix round 1, I2: equal text is not an equal map (an edit inside a quote, field result, NoProofing
    ' run or tracked deletion leaves the engine text alone); equal segs and ph are
    If cur("segs") <> it("segs") Or cur("ph") <> it("ph") Or cur("end") <> it("end") Then Exit Function
    s = sel.Start
    e = sel.End
    For Each f In it("findings")
        If SpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
            If s = e Then
                If a <= s And s <= b Then out.Add f
            ElseIf a < e And s < b Then
                out.Add f
            End If
        End If
    Next f
    Exit Function
Fail:
    Set EydFindingsAt = New Collection
End Function

' ---------- test hooks ----------

' JSON {ms, complete, langOffer, skipped, findings}; each finding with story positions mulai / panjang,
' plus story, paraStart, paraOffset, paraKey and the engine keys.
Public Function SK_EYD_CheckDoc() As String
    Dim res As Object, out As Object, list As New Collection, f As Variant
    Set res = EydCheckDocument(ActiveDocument)
    Set out = NewDict()
    If res Is Nothing Then
        SK_EYD_CheckDoc = "null"
        Exit Function
    End If
    out("ms") = res("ms")
    out("complete") = res("complete")
    out("langOffer") = res("langOffer")
    Set out("skipped") = res("skipped")
    For Each f In res("findings")
        list.Add FindingView(ActiveDocument, f)
    Next f
    Set out("findings") = list
    SK_EYD_CheckDoc = JsonConverter.ConvertToJson(out)
End Function

Private Function FindingView(ByVal doc As Document, ByVal f As Object) As Object
    Dim d As Object, k As Variant, it As Object, a As Long, b As Long
    Set d = NewDict()
    For Each k In f.Keys
        If IsObject(f(k)) Then Set d(k) = f(k) Else d(k) = f(k)
    Next k
    Set it = EntryOf(doc, f)
    If Not it Is Nothing Then
        If SpanOf(it, CLng(f("paraOffset")), CLng(f("panjang")), a, b) Then
            d("mulai") = a
            d("panjang") = b - a
        End If
    End If
    Set FindingView = d
End Function

' JSON of the model finding id ("null" when it is not in the model)
Public Function SK_EYD_FindingJson(ByVal id As String) As String
    Dim f As Object
    Set f = EydFinding(id)
    If f Is Nothing Then SK_EYD_FindingJson = "null" Else SK_EYD_FindingJson = JsonConverter.ConvertToJson(f)
End Function

' JSON {ok, id, relocated, start, end, story (StoryType), text, fields} of EydResolve on finding id of
' the active document; relocate = True re-checks once (EydRelocate) when the range is stale.
Public Function SK_EYD_ResolveJson(ByVal id As String, Optional ByVal relocate As Boolean = False) As String
    Dim f As Object, g As Object, r As Range, d As Object
    Set d = NewDict()
    d("ok") = False
    d("id") = id
    d("relocated") = False
    Set f = EydFinding(id)
    If Not f Is Nothing Then
        Set r = EydResolve(ActiveDocument, f)
        If r Is Nothing And relocate Then
            Set g = EydRelocate(ActiveDocument, f)
            If Not g Is Nothing Then
                Set r = EydResolve(ActiveDocument, g)
                d("id") = g("id")
                d("relocated") = True
            End If
        End If
    End If
    If Not r Is Nothing Then
        d("ok") = True
        d("start") = r.Start
        d("end") = r.End
        d("story") = r.StoryType
        d("text") = r.Text
        d("fields") = r.Fields.Count
    End If
    SK_EYD_ResolveJson = JsonConverter.ConvertToJson(d)
End Function

' Selects the range of finding id in the active document (scrolls there); False when it is stale.
Public Function SK_EYD_SelectFinding(ByVal id As String) As Boolean
    Dim f As Object, r As Range
    Set f = EydFinding(id)
    If f Is Nothing Then Exit Function
    Set r = EydResolve(ActiveDocument, f)
    If r Is Nothing Then Exit Function
    r.Select
    SK_EYD_SelectFinding = True
End Function

' JSON array [{id, aturan, teks}] of EydFindingsAt at the current selection
Public Function SK_EYD_FindingsAtJson() As String
    Dim out As New Collection, f As Variant, d As Object
    For Each f In EydFindingsAt(ActiveDocument, Selection.Range)
        Set d = NewDict()
        d("id") = f("id")
        d("aturan") = f("aturan")
        d("teks") = f("teks")
        out.Add d
    Next f
    SK_EYD_FindingsAtJson = JsonConverter.ConvertToJson(out)
End Function

Public Function SK_EYD_DocLanguage() As String
    SK_EYD_DocLanguage = EydDocLanguage(ActiveDocument)
End Function

' JSON array of the progress messages of the last EydCheckDocument run
Public Function SK_EYD_ProgressLog() As String
    EnsureState
    SK_EYD_ProgressLog = JsonConverter.ConvertToJson(mProgLog)
End Function

' Drops the cached rules, lists and lexicons: the next check is cold (P14 tests).
Public Sub SK_EYD_Unload()
    SK_EYD_Reload
End Sub
