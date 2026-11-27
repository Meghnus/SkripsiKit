Attribute VB_Name = "modBusy"
Option Explicit

' Busy feedback for SkripsiKit's long actions (owner 2026-11-27): on a 350-page book a visible Word
' showed "Not Responding" while Daftar Isi and friends worked. While such an action runs the cursor is
' an hourglass and the status bar says what happens, so the user knows to wait instead of worrying.

' True while a busy-wrapped action runs (BusyStart .. BusyEnd). SK_Run then refuses other document
' commands (msg.busy.wait), like gEydBusy and gRemapBusy.
Public gSkBusy As Boolean

Private mDepth As Long    ' nesting depth: only the last BusyEnd restores the cursor

' Hourglass cursor plus the message of msgKey on the status bar. Nesting-safe: one BusyEnd ends the
' feedback of one BusyStart. Quiet mode (test mode or a hidden Word) shows nothing. Errors are
' ignored: feedback must never break the action it belongs to.
Public Sub BusyStart(ByVal msgKey As String)
    On Error Resume Next
    mDepth = mDepth + 1
    gSkBusy = True
    If SK_IsQuiet() Then Exit Sub
    System.Cursor = wdCursorWait
    Application.StatusBar = T(msgKey)
End Sub

' Ends the feedback of the matching BusyStart: once the outermost one has ended the cursor is
' restored, the status bar cleared and gSkBusy lowered.
Public Sub BusyEnd()
    On Error Resume Next
    If mDepth <= 0 Then Exit Sub             ' a BusyEnd without a BusyStart does nothing
    mDepth = mDepth - 1
    If mDepth > 0 Then Exit Sub
    gSkBusy = False
    If SK_IsQuiet() Then Exit Sub
    System.Cursor = wdCursorNormal
    Application.StatusBar = ""
End Sub

' Breathing for SkripsiKit's own whole-document loops (the remap scan does the same, see ScanProgress
' in modRemap): every 100 iterations Word repaints, so a long action no longer looks frozen. Never in
' quiet mode: no DoEvents there.
Public Sub BusyBreathe(ByVal i As Long)
    If SK_IsQuiet() Then Exit Sub
    If i Mod 100 <> 0 Then Exit Sub
    On Error Resume Next
    DoEvents                                 ' Word repaints: no "Not Responding" on a long document
End Sub
