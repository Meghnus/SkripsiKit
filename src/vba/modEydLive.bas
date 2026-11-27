Attribute VB_Name = "modEydLive"
Option Explicit

' EYD live check (Task 27): the idle tick, the application events (clsEydEvents) and their start and stop.
'
' OnTime coexistence (Spike 1, finding 1): Word has ONE OnTime slot per process; a new OnTime cancels the
' pending one, ours or another add-in's (SK_DeferredStartup too). So:
'   - EydArmTick is the only procedure of the EYD modules that calls OnTime, always for SK_EYD_LiveTick.
'     Word's OnTime has no Schedule argument (Excel's has), so nothing can take a pending OnTime back:
'     CancelTick drops it logically (mPending False) and the dropped tick, when it fires, returns at once
'     without re-arming (as after EydShutdown, Spike 1 finding 8). Cancelling by scheduling something else
'     would itself cancel another add-in's pending timer.
'   - EydArmTick is called only from the end of a tick (the next tick), from the chain starts (EydInit,
'     eyd.toggleLive on through EydScheduleTick, eyd.toggleLiveDoc on, App_DocumentChange to a live document
'     with no tick pending), from App_WindowSelectionChange / App_DocumentChange when the tick is lost
'     (EydTickLost), from the bubble's keyboard hook (modEydUI HookKey, Task 28: Esc or a typed key while
'     the bubble shows; the tick then hides it) and from EydArmRefresh (final review I2: a click wrote the
'     .lex or asked for the underline refresh, and no tick is pending to run it).
'   - The chain lives while eyd.live is on, the add-in is enabled and the active document is live (P1,
'     EydLiveFor); otherwise a tick exits without re-arming and no EYD OnTime stays pending. It also keeps
'     going while a Word underline refresh is due (Task 26, EydLexRecheckDue), with or without a live
'     document (final review I2: the refresh step runs before the live gate).
'   - No EYD tick is armed while SK_DeferredStartup is pending; its last line arms the first one (EydInit).
'   - Accepted cost (user guide, Task 34): while the live check runs on a live document, another add-in's
'     OnTime due more than about 2 s ahead is cancelled. SetTimer + AddressOf is not used in v1. EydArmRefresh
'     also takes the slot once, on any document: 6 s after a .lex write or a Periksa EYD with the .lex consent.
' The tick (1 s ahead; Now has one-second resolution, so the gap is 1 to 2 s) never writes to the document:
' it reads the paragraph at the cursor and the one before it (EydParagraphAt, F12), re-checks them when they
' changed (EydLiveUpdate, modEyd) at most every 1.5 s and only after 700 ms without input (ticks do fire
' while typing, Spike 1), shows "n saran di paragraf ini" in the status bar, and loads cold data one slice
' per tick (EydLoadStep, P14). It returns at once while gEydBusy is set (R3) and after EydShutdown (a tick
' already pending then still fires, Spike 1 finding 8).
' Tick counts (GetTickCount, GetLastInputInfo) are DWORDs: a VBA Long turns negative after about 24.8 days of
' uptime, so they are read as unsigned Doubles and differences are taken modulo 2^32.
'
' Test mode (SK_SetTestMode): Application.OnTime is not called unless SK_EYD_SetRealTimer True, so no
' background tick runs in the hidden test Word; the bookkeeping (pending, armCalls) is the same.

Private Type LASTINPUTINFO
    cbSize As Long
    dwTime As Long
End Type

#If VBA7 Then
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
Private Declare PtrSafe Function GetLastInputInfo Lib "user32" (ByRef plii As LASTINPUTINFO) As Long
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef c As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef f As Currency) As Long
#Else
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function GetLastInputInfo Lib "user32" (ByRef plii As LASTINPUTINFO) As Long
Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef c As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef f As Currency) As Long
#End If

Private Const TWO32 As Double = 4294967296#
Private Const LOST_MS As Double = 3000#         ' a pending tick this far past its due time is lost
Private Const SCAN_GAP_MS As Double = 1500#     ' the engine runs at most this often (Spike 1)
Private Const IDLE_MS As Double = 700#          ' ... and only after this long without input
Private Const LOAD_BUDGET_MS As Double = 20#    ' a cold-load slice starts no unit after this (P14: <= 40 ms)
Private Const LIVE_VAR As String = "SkripsiKit.EYD.Live"
Private Const REFRESH_S As Long = 6             ' I2: one second past the .lex refresh delay (modEydLex, 5 s)
Private Const RECOVER_MS As Double = 20#        ' follow-up: a recovery slice starts no paragraph after this

' True after EydShutdown (add-in unload, ToggleAddin off): a tick still pending returns at once.
Public gEydStopped As Boolean

Private mEvents As clsEydEvents
Private mPending As Boolean     ' an OnTime of ours is scheduled (believed pending; always SK_EYD_LiveTick)
Private mDueMs As Double        ' its due time on TickNow
Private mLastScan As Double     ' TickNow of the last engine run (mHaveScan)
Private mHaveScan As Boolean
Private mLastKey As String      ' the paragraph at the cursor as the last tick saw it
Private mLastPrev As String     ' ... and the one before it
Private mStatus As String       ' the status bar text the tick set ("" = none)
Private mCtxFinding As Object   ' App_WindowBeforeRightClick: the finding at the clicked place
Private mCtxStart As Long       ' ... and the selection that click left: Start, End, StoryType, document
Private mCtxEnd As Long
Private mCtxStory As Long
Private mCtxDoc As String       ' its FullName (no Document reference kept)
Private mRecScan As Object      ' follow-up: the TD-03 state before the next dirty paragraph (RecoverStep)
Private mRecKey As String       ' ... valid for this document and story kind
Private mRecAt As Long          ' ... and this story position (the next paragraph's start)
Private mRecBib As Long         ' ... with this bibliography state (0 / 1; -1 = walk)
Private mRecStory As String     ' ... the item story ("m", "f<i>", "e<i>") of the paragraph read last
Private mRecBudget As Double    ' test hook: the slice budget in ms (0 = RECOVER_MS)
Private mBusySkip As Boolean    ' a tick gave up because gEydBusy was set
Private mFailLogged As Long
' test hooks
Private mFakeTick As Variant    ' Empty = GetTickCount, else a raw signed Long
Private mFakeIdle As Variant    ' Empty = GetLastInputInfo, else milliseconds
Private mClockAhead As Double   ' seconds the tick's date clock runs ahead (lexRecheckAt)
Private mRealTimer As Boolean   ' test mode: really schedule the OnTime

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function

' ---------- clocks ----------

' Milliseconds (QueryPerformanceCounter): for budgets and for the tick's own "ms" (F35: Timer is too coarse).
Public Function EydNowMs() As Double
    Static f As Currency
    Dim c As Currency
    If f = 0 Then QueryPerformanceFrequency f
    QueryPerformanceCounter c
    If f = 0 Then EydNowMs = Timer * 1000# Else EydNowMs = CDbl(c) * 1000# / CDbl(f)
End Function

' A DWORD tick count read into a signed Long, as the unsigned value it is.
Private Function TickUnsigned(ByVal raw As Long) As Double
    If raw < 0 Then TickUnsigned = CDbl(raw) + TWO32 Else TickUnsigned = CDbl(raw)
End Function

Private Function TickNow() As Double
    If IsEmpty(mFakeTick) Then TickNow = TickUnsigned(GetTickCount()) Else TickNow = TickUnsigned(CLng(mFakeTick))
End Function

' a - b on the 2^32 tick circle, in -2^31 .. 2^31
Private Function TickDiff(ByVal a As Double, ByVal b As Double) As Double
    Dim d As Double
    d = a - b
    If d < -TWO32 / 2 Then d = d + TWO32
    If d >= TWO32 / 2 Then d = d - TWO32
    TickDiff = d
End Function

' Milliseconds since the last keyboard or mouse input (GetLastInputInfo, same clock as GetTickCount).
Private Function IdleMs() As Double
    Dim li As LASTINPUTINFO, d As Double
    If Not IsEmpty(mFakeIdle) Then IdleMs = CDbl(mFakeIdle): Exit Function
    li.cbSize = LenB(li)
    If GetLastInputInfo(li) = 0 Then IdleMs = 1000000#: Exit Function
    d = TickUnsigned(GetTickCount()) - TickUnsigned(li.dwTime)
    If d < 0 Then d = d + TWO32
    IdleMs = d
End Function

' The date clock of the tick (Task 26's lexRecheckAt is a Date).
Private Function ClockNow() As Date
    ClockNow = Now + mClockAhead / 86400#
End Function

' ---------- the OnTime slot ----------

Private Function RealTimer() As Boolean
    RealTimer = Not SK_IsTestMode() Or mRealTimer
End Function

' The one place that calls OnTime (always SK_EYD_LiveTick), whenSeconds ahead. Word keeps one OnTime: the
' new one replaces a pending one, so at most one is pending. Nothing while SK_DeferredStartup is pending (its
' last line arms the first tick).
Public Sub EydArmTick(ByVal whenSeconds As Long)
    Dim t As Date
    If SK_DeferredPending() Then Exit Sub
    EydCount "armCalls"
    If whenSeconds = 0 Then EydCount "armNow"
    CancelTick
    t = Now + TimeSerial(0, 0, whenSeconds)
    If RealTimer() Then
        On Error Resume Next
        Application.OnTime When:=t, Name:="SK_EYD_LiveTick"
        If Err.Number <> 0 Then
            WriteLog "WARN  EYD: live tick not scheduled (" & Err.Number & " " & Err.Description & ")"
            Exit Sub
        End If
        On Error GoTo 0
    End If
    mPending = True
    mDueMs = TickNow() + whenSeconds * 1000#
End Sub

' Drops the pending tick: Word cannot take an OnTime back, so the tick, when it fires, finds itself dropped
' (SK_EYD_LiveTick with mPending False) and returns without doing anything or re-arming.
Private Sub CancelTick()
    mPending = False
End Sub

Public Sub EydCancelTick()
    CancelTick
End Sub

' modMain.ScheduleStartup took the slot: Word dropped our pending tick.
Public Sub EydForgetTick()
    mPending = False
End Sub

' A tick is believed pending, TickNow is more than 3 s past its due time and it has not run.
Public Function EydTickLost() As Boolean
    If Not mPending Then Exit Function
    EydTickLost = (TickDiff(TickNow(), mDueMs) > LOST_MS)
End Function

Public Function EydTickPending() As Boolean
    EydTickPending = mPending
End Function

' The macro the pending tick runs ("" when none is pending). A constant: what makes it true is that
' EydArmTick is the only OnTime call of the EYD code (test_ontime_armed_only_by_eydarmtick, static scan).
Public Function EydPendingTarget() As String
    If mPending Then EydPendingTarget = "SK_EYD_LiveTick"
End Function

Public Function EydEventsOn() As Boolean
    EydEventsOn = Not mEvents Is Nothing
End Function

' ---------- when the live check runs ----------

Private Function LiveOn() As Boolean
    Dim v As Variant
    v = EydSetting("live")
    If VarType(v) = vbBoolean Then LiveOn = v
End Function

Private Function AddinOn() As Boolean
    On Error Resume Next
    AddinOn = CBool(SK_GetSetting("enabled"))
End Function

Private Function ActiveDoc() As Document
    On Error Resume Next
    If Documents.Count > 0 Then Set ActiveDoc = ActiveDocument
End Function

' P1: the live check runs on doc when eyd.live is on and the document has SkripsiKit.EYD.Live = "aktif", or a
' SkripsiKit profile and no SkripsiKit.EYD.Live = "mati".
Public Function EydLiveFor(ByVal doc As Document) As Boolean
    If doc Is Nothing Then Exit Function
    If Not LiveOn() Then Exit Function
    EydLiveFor = LiveDocOn(doc)
End Function

' The document's own part of P1 (the panel checkbox "Periksa saat mengetik di dokumen ini").
Private Function LiveDocOn(ByVal doc As Document) As Boolean
    Dim v As String
    v = DocVar(doc, LIVE_VAR)
    If v = "aktif" Then
        LiveDocOn = True
    ElseIf v <> "mati" Then
        LiveDocOn = (Len(DocVar(doc, "SkripsiKit.Profile")) > 0)
    End If
End Function

' The chain should run now: live on, add-in enabled, a live document active, not stopped.
Private Function ChainWanted() As Boolean
    If gEydStopped Then Exit Function
    If Not AddinOn() Then Exit Function
    ChainWanted = EydLiveFor(ActiveDoc())
End Function

' ---------- start and stop ----------

' Startup with the add-in enabled (SK_Startup, the last line of SK_DeferredStartup) and ToggleAddin on: the
' user name restore (also run on its own at every startup), the application events, and the first tick when
' the chain should run and none is pending (not while SK_DeferredStartup is pending; EydArmTick).
Public Sub EydInit()
    EydRestoreUserName
    gEydStopped = False
    On Error GoTo Fail
    If mEvents Is Nothing Then
        Set mEvents = New clsEydEvents
        Set mEvents.App = Application
    End If
    If Not mPending And ChainWanted() Then EydArmTick 1
    Exit Sub
Fail:
    WriteLog "WARN  EYD: live check not started (" & Err.Number & " " & Err.Description & ")"
End Sub

' AutoExit (add-in unload) and ToggleAddin off: the pending tick is dropped (it returns at once when it fires)
' and the events released.
Public Sub EydShutdown()
    gEydStopped = True
    On Error Resume Next
    CancelTick
    EydReleaseBubble                                    ' Task 28: hidden, no keyboard hook, form unloaded
    EydClosePanel                                       ' Task 31: the panel too
    If Not mEvents Is Nothing Then Set mEvents.App = Nothing
    Set mEvents = Nothing
    Set mCtxFinding = Nothing
    ClearStatus
End Sub

' After the checker's own change (Apply, apply-safe; R3) and eyd.toggleLive on: the pending tick is dropped
' and the next one armed 1 s ahead. Nothing when eyd.live is off or the add-in disabled (F56), and (fix round
' 1, M1) nothing on a document that is not live: that tick would only take Word's one OnTime slot and stop.
Public Sub EydScheduleTick()
    If gEydStopped Then Exit Sub
    If Not LiveOn() Or Not AddinOn() Then Exit Sub
    If Not ChainWanted() Then Exit Sub
    CancelTick
    EydArmTick 1
    If mPending Then EydCount "ticksScheduled"
End Sub

' A busy section is over (a full check's DoEvents, or a modal question asked while busy): a tick that fired
' meanwhile gave up (R3), so the chain goes on, or the underline refresh it was due to run (I2).
Public Sub EydResumeAfterBusy()
    If Not mBusySkip Then Exit Sub
    mBusySkip = False
    If mPending Then Exit Sub
    EydScheduleTick
    EydArmRefresh
End Sub

' Final review M1: the one way a busy section ends (R3). Every exit of the checker's own change clears
' gEydBusy here, so a tick skipped meanwhile is never lost (it re-arms once, EydResumeAfterBusy).
Public Sub EydEndBusy()
    gEydBusy = False
    EydResumeAfterBusy
End Sub

' Final review I2: a click wrote the .lex (or Periksa EYD asked for a refresh, modEydLex): the tick that
' runs Word's underline refresh is armed even when no live document keeps the chain going. Nothing when a
' tick is pending (that one runs it), while stopped, or when no refresh is due.
Public Sub EydArmRefresh()
    If gEydStopped Or mPending Then Exit Sub
    If Not EydLexRecheckPending() Then Exit Sub
    EydArmTick REFRESH_S
End Sub

' The next tick re-reads the paragraph at the cursor even when its text did not change (Task 25 M8: after
' "Hapus tanda abaikan" its engine text did).
Public Sub EydLiveDirty()
    mLastKey = ""
    mLastPrev = ""
End Sub

' eyd.toggleLive (F56): flips eyd.live; on arms the tick (EydScheduleTick), off cancels it.
Public Sub EydToggleLive()
    Dim isOn As Boolean
    isOn = Not LiveOn()
    If isOn Then                                 ' owner 2026-11-27: the crash risk asked first, Batal the default
        If Not AskRisk(T("msg.eyd.liveOn"), T("msg.eyd.liveOnYes"), T("msg.eyd.liveOnNo")) Then Exit Sub
    End If
    SetEydSetting "live", isOn
    If isOn Then
        EydScheduleTick
    Else
        CancelTick
        EydHideBubble
        ClearStatus
    End If
End Sub

' eyd.toggleLiveDoc (P1): flips the active document's own live state by writing SkripsiKit.EYD.Live
' ("aktif" / "mati"; one undo record, only on this click). On starts the chain, off cancels the tick.
Public Sub EydToggleLiveDoc()
    Dim doc As Document, isOn As Boolean, undoOpen As Boolean
    Set doc = ActiveDocument
    isOn = Not LiveDocOn(doc)
    undoOpen = BeginUndo("periksa saat mengetik")
    If isOn Then SetDocVar doc, LIVE_VAR, "aktif" Else SetDocVar doc, LIVE_VAR, "mati"
    If undoOpen Then EndUndo
    If isOn Then
        If Not mPending And ChainWanted() Then EydArmTick 1
    Else
        CancelTick
        EydHideBubble
        ClearStatus
    End If
End Sub

' ---------- the tick ----------

' The OnTime target (public and parameterless: it is in the macro table). A dropped tick (CancelTick,
' EydShutdown, a newer arm) returns at once.
Public Sub SK_EYD_LiveTick()
    If Not mPending Then Exit Sub
    RunTick
End Sub

' One tick: {ran, skippedTyping, scanned (paragraphs the engine re-checked), ms}.
Private Function RunTick() As Object
    Dim t0 As Double, r As Object, doc As Document, more As Boolean
    t0 = EydNowMs()
    Set r = NewDict()
    r("ran") = False
    r("skippedTyping") = False
    r("scanned") = 0
    r("ms") = 0#
    Set RunTick = r
    If gEydStopped Then GoTo Done                       ' Spike 1 finding 8: pending when we stopped
    mPending = False                                    ' this is the pending tick: it ran
    If gEydBusy Then                                    ' R3: our own change; Apply reschedules at its end
        mBusySkip = True
        GoTo Done
    End If
    EydCount "ticksRun"
    r("ran") = True
    On Error GoTo Fail
    If EydBubbleHideDue() Then EydDismissBubble         ' Task 28: the bubble's hook saw Esc or typing
    EydLexRecheckDue ClockNow()                         ' Task 26: through EydSpellOk, once; never asks; I2:
    more = EydLexRecheckPending()                       ' also with live off or no live document
    If Not LiveOn() Or Not AddinOn() Then GoTo Last     ' F56: no idle OnTime loop (only a due refresh re-arms)
    Set doc = ActiveDoc()
    If doc Is Nothing Then GoTo Last
    If Not EydLiveFor(doc) Then GoTo Last               ' P1: the chain stops on a document that is not live
    If Not EydLiveReady() Then                          ' P14: one slice of the cold load, then the next tick
        If Not EydLoadStep(t0 + LOAD_BUDGET_MS) Then
            If IdleMs() >= IDLE_MS Then                 ' fix round 1 (I3): idle, so the next slice comes at
                EydArmTick 0                            ' once (Word's idle loop runs between slices)
                GoTo Done
            End If
        End If
        GoTo Rearm
    End If
    If mHaveScan Then
        If TickDiff(TickNow(), mLastScan) < SCAN_GAP_MS Then GoTo Recover
    End If
    If IdleMs() < IDLE_MS Then                          ' ticks fire while typing (Spike 1): wait for a pause
        r("skippedTyping") = True
        EydCount "ticksSkippedTyping"
        GoTo Rearm
    End If
    r("scanned") = ScanAtCursor(doc)
    If r("scanned") > 0 Then
        mLastScan = TickNow()
        mHaveScan = True
        EydCount "ticksScanned"
        GoTo Rearm                                      ' the cursor's re-check had this tick's time
    End If
Recover:                                                ' follow-up: dropped entries come back while idle
    If EydDirtyAny(doc) Then
        If IdleMs() >= IDLE_MS Then
            EydCount "recoverSlices"
            If RecoverStep(doc) Then
                EydArmTick 0                            ' more to read: the next slice at once (as the load)
                GoTo Done
            End If
            SK_EydInvalidateCount                       ' all back: the count and an open panel (no focus)
        End If
    End If
Rearm:
    EydArmTick 1
    GoTo Done
Last:
    If more Then EydArmTick 1                           ' an underline refresh is still due
Done:
    EydScanTickEnd                                      ' Task 35: also after an error inside the tick
    r("ms") = EydNowMs() - t0
    EydCountMax "tickMaxMs", CDbl(r("ms"))
    Exit Function
Fail:
    If mFailLogged < 20 Then
        mFailLogged = mFailLogged + 1
        WriteLog "WARN  EYD: live tick failed (" & Err.Number & " " & Err.Description & ")"
    End If
    Resume AfterFail
AfterFail:
    On Error Resume Next                                ' fix round 1 (M3): no 1 s loop on a document that is
    If ChainWanted() Then EydArmTick 1                  ' not live, whatever failed
    GoTo Done
End Function

' The paragraph at the cursor and the one before it (same story, same note): re-checked when either
' changed since the last tick and its model entry is stale. The TD-03 state comes from a walk back to the
' previous heading (EydScanBefore, Task 13 hand-off). The bibliography zone is not walked again when it is
' known (fix round 1, N2): the paragraph before passes its zoneOut on, and a paragraph with a model entry at
' its place (the last full check or an earlier tick) reuses that entry's zoneIn. What the tick saw is kept
' only after both updates went through (M3). The number of paragraphs the engine re-checked.
Private Function ScanAtCursor(ByVal doc As Document) As Long
    Dim sel As Range, st As Long, p As Paragraph, pv As Paragraph, lo As Long, key As String, pkey As String
    Dim lang As String, scan As Object, cur As Object, dCount As Long, n As Long, here As Long, bib As Long
    Set sel = Selection.Range
    st = sel.StoryType
    If st <> wdMainTextStory And st <> wdFootnotesStory And st <> wdEndnotesStory Then Exit Function
    Set p = sel.Paragraphs(1)
    Set pv = p.Previous
    key = doc.FullName & "|" & st & "|" & p.Range.Start & "|" & TextHash(p.Range.Text) & "|" & sel.StoryLength
    If Not pv Is Nothing Then pkey = pv.Range.Start & "|" & TextHash(pv.Range.Text)
    If key = mLastKey And pkey = mLastPrev Then Exit Function
    If st <> wdMainTextStory Then                       ' M2: the note's start only for a tick that reads
        lo = NoteStart(doc, st, p.Range.Start)
        If Not pv Is Nothing Then
            If pv.Range.Start < lo Then Set pv = Nothing
        End If
    End If
    EydScanTickBegin doc                                ' Task 35: run settings once for this tick
    lang = EydDocLanguage(doc)
    If pv Is Nothing Then Set scan = EydScanBefore(doc, p, lo) Else Set scan = EydScanBefore(doc, pv, lo)
    bib = -1
    If Not pv Is Nothing Then
        Set cur = EydParagraphAt(doc, pv.Range, lang, KnownZoneIn(doc, st, pv.Range.Start))
        If Not cur Is Nothing Then
            If EydLiveUpdate(doc, cur, scan, dCount) Then n = n + 1
            If cur.Exists("zoneOut") Then bib = cur("zoneOut")
        End If
    End If
    If bib <> 0 And bib <> 1 Then bib = KnownZoneIn(doc, st, p.Range.Start)
    Set cur = EydParagraphAt(doc, p.Range, lang, bib)
    If Not cur Is Nothing Then
        If EydLiveUpdate(doc, cur, scan, dCount, True) Then n = n + 1   ' re-review: and the entry after it
        here = FindingsOf(doc, cur)
    End If
    EydScanTickEnd
    mLastKey = key
    mLastPrev = pkey
    ShowStatus here
    If dCount <> 0 Then SK_EydInvalidateCount
    ScanAtCursor = n
End Function

' Final review follow-up: one slice of the recovery after LiveDropAfter. The dirty paragraphs of doc are read
' and brought up to date in document order (EydLiveUpdate, as the tick does at the cursor), with the TD-03
' state and the bibliography state carried from one paragraph to the next as the full check carries them;
' no paragraph is started after the budget (RECOVER_MS). The dirty start moves on after each paragraph, so
' typing that moves the text (LiveShift, EydUpdateModel move it too) or a new drop only restarts the
' carried state. A kind that fails is given up (fewer findings, never wrong ones). True when work remains.
Private Function RecoverStep(ByVal doc As Document) As Boolean
    Dim k As Variant, pos As Long, st As Long, sr As Range, r As Range, p As Paragraph, cur As Object
    Dim t0 As Double, budget As Double, dCount As Long, lang As String, key As String, one As Boolean
    On Error GoTo GiveUp                                ' re-review: before the first call that can fail
    t0 = EydNowMs()
    budget = RECOVER_MS
    If mRecBudget > 0 Then budget = mRecBudget
    lang = EydDocLanguage(doc)
    EydScanTickBegin doc
    For Each k In Array("m", "f", "e")
        pos = EydDirtyFrom(doc, CStr(k))
        If pos >= 0 Then
            Select Case k
            Case "f": st = wdFootnotesStory
            Case "e": st = wdEndnotesStory
            Case Else: st = wdMainTextStory
            End Select
            Set sr = doc.StoryRanges(st)
            key = doc.FullName & "|" & k
            Do
                If pos >= sr.End Then
                    EydSetDirty doc, CStr(k), -1
                    Exit Do
                End If
                If one And EydNowMs() - t0 >= budget Then
                    RecoverStep = True
                    GoTo Out
                End If
                Set r = sr.Duplicate
                r.SetRange pos, pos
                Set p = r.Paragraphs(1)
                If mRecScan Is Nothing Or mRecKey <> key Or mRecAt <> p.Range.Start Then
                    Set mRecScan = EydScanBefore(doc, p, NoteStart(doc, st, p.Range.Start))
                    mRecBib = KnownZoneIn(doc, st, p.Range.Start)
                    mRecKey = key
                    mRecStory = ""
                End If
                Set cur = EydParagraphAt(doc, p.Range, lang, mRecBib)
                If Not cur Is Nothing Then
                    If Len(mRecStory) > 0 And CStr(cur("story")) <> mRecStory Then Set mRecScan = EydNewScanState()
                    mRecStory = CStr(cur("story"))      ' a new note starts a new TD-03 state (the full check)
                    EydLiveUpdate doc, cur, mRecScan, dCount
                    mRecBib = -1
                    If cur.Exists("zoneOut") Then
                        If cur("zoneOut") = 0 Or cur("zoneOut") = 1 Then mRecBib = cur("zoneOut")
                    End If
                End If
                one = True
                Set p = p.Next
                If p Is Nothing Then
                    EydSetDirty doc, CStr(k), -1
                    Exit Do
                End If
                pos = p.Range.Start
                EydSetDirty doc, CStr(k), pos
                mRecAt = pos
            Loop
        End If
NextKind:
    Next k
Out:
    On Error Resume Next
    EydScanTickEnd
    Exit Function
GiveUp:
    If mFailLogged < 20 Then
        mFailLogged = mFailLogged + 1
        WriteLog "WARN  EYD: live recovery stopped (" & Err.Number & " " & Err.Description & "); the rest waits " & _
                 "for the next check"
    End If
    Set mRecScan = Nothing
    If IsEmpty(k) Then                                  ' before the loop: every kind is given up
        EydSetDirty doc, "m", -1
        EydSetDirty doc, "f", -1
        EydSetDirty doc, "e", -1
        Resume Out
    End If
    EydSetDirty doc, CStr(k), -1
    Resume NextKind
End Function

' Final re-review: a full check makes a new model; no carried TD-03 or bibliography state survives it.
Public Sub EydRecoverReset()
    Set mRecScan = Nothing
    mRecKey = ""
    mRecAt = -1
    mRecBib = -1
    mRecStory = ""
End Sub

' The bibliography state the model entry at a main-text place says that paragraph lies in (0 / 1), or -1.
Private Function KnownZoneIn(ByVal doc As Document, ByVal st As Long, ByVal start As Long) As Long
    Dim it As Object
    KnownZoneIn = -1
    If st <> wdMainTextStory Then Exit Function
    Set it = EydEntryAt(doc, "m", start)
    If it Is Nothing Then Exit Function
    If Not it.Exists("zoneIn") Then Exit Function
    If it("zoneIn") = 0 Or it("zoneIn") = 1 Then KnownZoneIn = it("zoneIn")
End Function

' The findings the model holds for the paragraph item cur.
Private Function FindingsOf(ByVal doc As Document, ByVal cur As Object) As Long
    Dim it As Object
    Set it = EydEntryAt(doc, CStr(cur("story")), CLng(cur("start")))
    If Not it Is Nothing Then FindingsOf = it("findings").Count
End Function

' The start of the note that holds story position pos (0 in the main text).
Private Function NoteStart(ByVal doc As Document, ByVal st As Long, ByVal pos As Long) As Long
    Dim notes As Object, i As Long
    If st = wdFootnotesStory Then
        Set notes = doc.Footnotes
    ElseIf st = wdEndnotesStory Then
        Set notes = doc.Endnotes
    Else
        Exit Function
    End If
    For i = 1 To notes.Count
        If pos < notes(i).Range.End Then NoteStart = notes(i).Range.Start: Exit Function
    Next i
End Function

Private Sub ShowStatus(ByVal n As Long)
    On Error Resume Next
    If n > 0 Then
        mStatus = T("msg.eyd.statusPara", n)
        Application.StatusBar = mStatus
    Else
        ClearStatus
    End If
End Sub

Private Sub ClearStatus()
    On Error Resume Next
    If Len(mStatus) = 0 Then Exit Sub
    mStatus = ""
    Application.StatusBar = ""
End Sub

' ---------- application events (clsEydEvents) ----------

' Model lookup only (F52), then the bubble (Task 28); OnTime only when the tick is lost.
Public Sub EydOnSelection(ByVal sel As Selection)
    Dim f As Object
    If gEydBusy Or gEydStopped Then Exit Sub
    On Error GoTo Fail
    Set f = BubbleFindingAt(sel.Document, sel.Range)
    If f Is Nothing Then
        EydBubbleSelectionLeft                          ' a finding dismissed by Esc may show again
        EydHideBubble
    Else
        EydShowBubble f, sel.Range
    End If
    If EydTickLost() Then EydArmTick 1
    Exit Sub
Fail:
    LogEventError "selection"
End Sub

' Caches the finding under the click and the selection the click left (Word moves the caret before this
' event, Spike 2); Word asks the menu items for their state right after.
Public Sub EydOnRightClick(ByVal sel As Selection)
    Dim fs As Collection, f As Object
    Set mCtxFinding = Nothing
    If gEydBusy Or gEydStopped Then Exit Sub
    On Error GoTo Fail
    Set fs = EydFindingsAt(sel.Document, sel.Range)
    If fs.Count = 0 Then Exit Sub
    Set f = fs(1)
    mCtxStart = sel.Start
    mCtxEnd = sel.End
    mCtxStory = sel.StoryType
    mCtxDoc = sel.Document.FullName
    Set mCtxFinding = f
    Exit Sub
Fail:
    Set mCtxFinding = Nothing
    LogEventError "right-click"
End Sub

' Task 30 (review I1): the finding the last right-click landed on, only while the selection is still the one
' that click left (same Start, End, story and document); Nothing otherwise. A menu opened without that event
' (Shift+F10, the menu key) after the caret moved therefore shows no EYD item: hiding is the safe side.
Public Function EydContextFinding() As Object
    Dim sel As Selection
    If mCtxFinding Is Nothing Then Exit Function
    On Error GoTo Fail
    Set sel = Application.Selection
    If sel.Start <> mCtxStart Or sel.End <> mCtxEnd Then Exit Function
    If sel.StoryType <> mCtxStory Then Exit Function
    If sel.Document.FullName <> mCtxDoc Then Exit Function
    Set EydContextFinding = mCtxFinding
    Exit Function
Fail:
    Set EydContextFinding = Nothing
End Function

' Another document became active: hide the bubble; a live one starts a stopped chain, a lost tick is armed
' again, a document that is not live arms nothing.
Public Sub EydOnDocumentChange()
    If gEydBusy Or gEydStopped Then Exit Sub
    On Error GoTo Fail
    EydHideBubble
    SK_EydInvalidateCount                               ' Task 29: the ribbon count of the new active document
    If mPending Then
        If EydTickLost() Then EydArmTick 1
    ElseIf ChainWanted() Then
        EydArmTick 1
    End If
    Exit Sub
Fail:
    LogEventError "document change"
End Sub

Public Sub EydOnBeforeSave()
    If gEydBusy Or gEydStopped Then Exit Sub
    On Error Resume Next
    EydHideBubble
End Sub

' Word raises this before its "save changes?" prompt, and the user may still cancel (fix round 1, I2): only
' the bubble goes. The model of a closed document goes with the next check (NewModel drops the models of
' documents no longer open), and the pending tick, finding no document, stops the chain itself.
Public Sub EydOnBeforeClose(ByVal doc As Document)
    If gEydBusy Or gEydStopped Then Exit Sub
    On Error GoTo Fail
    EydHideBubble
    Exit Sub
Fail:
    LogEventError "document close"
End Sub

Private Sub LogEventError(ByVal what As String)
    If mFailLogged < 20 Then
        mFailLogged = mFailLogged + 1
        WriteLog "WARN  EYD: " & what & " event failed (" & Err.Number & " " & Err.Description & ")"
    End If
End Sub

' ---------- test hooks ----------

Public Function SK_EYD_StatusText() As String
    SK_EYD_StatusText = mStatus
End Function

' One synchronous tick: JSON {ran, skippedTyping, scanned, ms}; ms with one decimal (F35).
Public Function SK_EYD_Tick() As String
    Dim r As Object
    Set r = RunTick()
    SK_EYD_Tick = "{""ran"":" & JsonBool(r("ran")) & ",""skippedTyping"":" & JsonBool(r("skippedTyping")) & _
                  ",""scanned"":" & CLng(r("scanned")) & ",""ms"":" & Replace(Format$(r("ms"), "0.0"), ",", ".") & "}"
End Function

Private Function JsonBool(ByVal v As Boolean) As String
    If v Then JsonBool = "true" Else JsonBool = "false"
End Function

' Runs the App_WindowSelectionChange handler body on the current selection.
Public Sub SK_EYD_FireSelection()
    EydOnSelection Selection
End Sub

Public Sub SK_EYD_FireDocumentChange()
    EydOnDocumentChange
End Sub

' Runs the App_DocumentBeforeClose handler body for the active document (the close itself is cancelled).
Public Sub SK_EYD_FireBeforeClose()
    EydOnBeforeClose ActiveDocument
End Sub

' Empty = the real GetTickCount; else a raw signed Long as GetTickCount would return it.
Public Sub SK_EYD_SetFakeTick(ByVal v As Variant)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    If IsEmpty(v) Or IsNull(v) Then mFakeTick = Empty Else mFakeTick = CLng(v)
End Sub

' Empty (or negative) = GetLastInputInfo; else the idle time in milliseconds.
Public Sub SK_EYD_SetFakeIdleMs(ByVal v As Variant)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    If IsEmpty(v) Or IsNull(v) Then
        mFakeIdle = Empty
    ElseIf CDbl(v) < 0 Then
        mFakeIdle = Empty
    Else
        mFakeIdle = CDbl(v)
    End If
End Sub

Public Function SK_EYD_TickUnsigned(ByVal raw As Long) As Double
    SK_EYD_TickUnsigned = TickUnsigned(raw)
End Function

' The idle time between two raw tick counts (across the 2^32 wrap).
Public Function SK_EYD_IdleSpan(ByVal rawLast As Long, ByVal rawNow As Long) As Double
    Dim d As Double
    d = TickUnsigned(rawNow) - TickUnsigned(rawLast)
    If d < 0 Then d = d + TWO32
    SK_EYD_IdleSpan = d
End Function

Public Sub SK_EYD_SetFakeDeferredPending(ByVal v As Boolean)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    SK_SetDeferPending v
End Sub

' The tick's date clock runs seconds ahead of Now (Task 26's lexRecheckAt).
Public Sub SK_EYD_SetClockAhead(ByVal seconds As Double)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mClockAhead = seconds
End Sub

' Test mode: True makes EydArmTick call Application.OnTime for real.
Public Sub SK_EYD_SetRealTimer(ByVal v As Boolean)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mRealTimer = v
End Sub

' Loads what the live check needs, slice after slice as the ticks would; True when ready.
Public Function SK_EYD_LiveWarm() As Boolean
    Dim i As Long
    Do While Not EydLiveReady() And i < 100000
        i = i + 1
        EydLoadStep EydNowMs() + LOAD_BUDGET_MS
    Loop
    SK_EYD_LiveWarm = EydLiveReady()
End Function

Public Function SK_EYD_LiveReady() As Boolean
    SK_EYD_LiveReady = EydLiveReady()
End Function

Public Function SK_EYD_LiveFor() As Boolean
    SK_EYD_LiveFor = EydLiveFor(ActiveDoc())
End Function

Public Function SK_EYD_TickLost() As Boolean
    SK_EYD_TickLost = EydTickLost()
End Function

' A clean live state for a test: nothing pending, nothing seen, no scan yet, fakes off.
Public Sub SK_EYD_LiveReset()
    CancelTick
    mPending = False
    mHaveScan = False
    mLastKey = ""
    mLastPrev = ""
    mBusySkip = False
    mFailLogged = 0
    Set mRecScan = Nothing
    mRecKey = ""
    ClearStatus
    EydLiveTestReset
End Sub

' Test hook (follow-up): the recovery slice budget in ms (0 = RECOVER_MS); a tiny budget forces one paragraph
' per slice.
Public Sub SK_EYD_SetRecoverBudget(ByVal ms As Double)
    If Not SK_IsTestMode() Then Exit Sub             ' test hook: refused outside test mode
    mRecBudget = ms
End Sub

' Test mode (SK_SetTestMode, before every test): the fakes go back to real and the real timer off.
Public Sub EydLiveTestReset()
    mFakeTick = Empty
    mFakeIdle = Empty
    mClockAhead = 0
    mRealTimer = False
    mRecBudget = 0
    EydBubbleTestReset                                  ' Task 28: no bubble, no hook, DPI fakes off
End Sub
