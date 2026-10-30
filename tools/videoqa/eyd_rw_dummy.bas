Attribute VB_Name = "modSkrwDummy"
Option Explicit

' Real-Word scenario B (Task 39), not product code: a second OnTime target. tools/videoqa/eyd_realword.py
' builds this module into a small template, loads it into the Word it started, arms Application.OnTime
' for SKRW_Dummy before the typing run and reads SKRW_Fired afterwards (Word keeps one OnTime per
' process, so the EYD tick is expected to cancel it: the accepted coexistence cost, Spike 1 finding 1).

Private mFired As Long

Public Sub SKRW_Dummy()
    mFired = mFired + 1
End Sub

Public Function SKRW_Fired() As Long
    SKRW_Fired = mFired
End Function
