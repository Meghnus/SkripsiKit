Attribute VB_Name = "modNumberFit"
Option Explicit

' Room for wide numbers (owner 2026-12-26: "10." stood further in than "9." in the Daftar Isi). The widest
' number of a level decides where the text of every line of that level starts, so 9, 10 and 100 line up.
' Widths are measured, not guessed: Roman numerals and other fonts differ too much from digits.

Private Const GAP_PT As Double = 4           ' between a number and its text once room is made
Private Const TOUCH_PT As Double = 1         ' less than this counts as no room
Private Const TOC_STEP As Double = 12        ' Word's own grid for the tab after a Daftar Isi number
Private Const TOC_LONG As Long = 45          ' characters; a shorter entry never takes two lines

Private Type TEXTSIZE
    cx As Long
    cy As Long
End Type

#If VBA7 Then
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function CreateFontW Lib "gdi32" (ByVal h As Long, ByVal w As Long, ByVal esc As Long, _
    ByVal ori As Long, ByVal weight As Long, ByVal it As Long, ByVal un As Long, ByVal st As Long, ByVal cs As Long, _
    ByVal op As Long, ByVal cp As Long, ByVal q As Long, ByVal pf As Long, ByVal face As LongPtr) As LongPtr
Private Declare PtrSafe Function SelectObject Lib "gdi32" (ByVal hdc As LongPtr, ByVal obj As LongPtr) As LongPtr
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal obj As LongPtr) As Long
Private Declare PtrSafe Function GetTextExtentPoint32W Lib "gdi32" (ByVal hdc As LongPtr, ByVal s As LongPtr, _
    ByVal n As Long, ByRef sz As TEXTSIZE) As Long
#Else
Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Private Declare Function CreateFontW Lib "gdi32" (ByVal h As Long, ByVal w As Long, ByVal esc As Long, _
    ByVal ori As Long, ByVal weight As Long, ByVal it As Long, ByVal un As Long, ByVal st As Long, ByVal cs As Long, _
    ByVal op As Long, ByVal cp As Long, ByVal q As Long, ByVal pf As Long, ByVal face As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal obj As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal obj As Long) As Long
Private Declare Function GetTextExtentPoint32W Lib "gdi32" (ByVal hdc As Long, ByVal s As Long, _
    ByVal n As Long, ByRef sz As TEXTSIZE) As Long
#End If

Private mWidths As Object

' Width in points of s in a font (measured at 1000 units per em).
Public Function NumberWidth(ByVal s As String, ByVal fnt As Font) As Double
    Dim key As String, sz As TEXTSIZE, face As String, weight As Long
#If VBA7 Then
    Dim dc As LongPtr, hf As LongPtr, old As LongPtr
#Else
    Dim dc As Long, hf As Long, old As Long
#End If
    If Len(s) = 0 Then Exit Function
    If mWidths Is Nothing Then Set mWidths = CreateObject("Scripting.Dictionary")
    face = fnt.Name
    weight = 400
    If fnt.Bold <> 0 Then weight = 700
    key = face & "|" & weight & "|" & s
    If Not mWidths.Exists(key) Then
        dc = GetDC(0)
        hf = CreateFontW(-1000, 0, 0, 0, weight, 0, 0, 0, 1, 0, 0, 0, 0, StrPtr(face))
        old = SelectObject(dc, hf)
        GetTextExtentPoint32W dc, StrPtr(s), Len(s), sz
        SelectObject dc, old
        DeleteObject hf
        ReleaseDC 0, dc
        mWidths(key) = sz.cx
    End If
    NumberWidth = mWidths(key) * fnt.Size / 1000
End Function

' ---------- titles and points ----------

' A numbered title (level 1-9) or point whose number does not fit before its text: the text of the whole
' list level moves in. Lists the user made are left alone.
Public Sub FitNumber(ByVal para As Paragraph)
    Dim lf As ListFormat, s As String, lv As ListLevel, need As Double, lt As ListTemplate, st As Style
    Set lf = para.Range.ListFormat
    s = lf.ListString
    If Len(s) < 3 Then Exit Sub                             ' "9." and "a)" always fit
    Set st = para.Style
    need = NumberWidth(s, st.Font)
    Set lt = lf.ListTemplate
    If lt Is Nothing Then Exit Sub
    Set lv = lt.ListLevels(lf.ListLevelNumber)
    If lv.TrailingCharacter <> wdTrailingTab Then Exit Sub
    If lv.TextPosition <= lv.NumberPosition Then Exit Sub    ' no hanging layout to keep
    If lv.NumberPosition + need + TOUCH_PT <= lv.TextPosition Then Exit Sub
    If Len(lv.LinkedStyle) = 0 And Not IsChapterList(lt) Then Exit Sub
    lv.TextPosition = lv.NumberPosition + need + GAP_PT
    If Len(lv.LinkedStyle) > 0 Then                          ' Word shows the indents of the linked style
        st.ParagraphFormat.LeftIndent = lv.TextPosition
        st.ParagraphFormat.FirstLineIndent = lv.NumberPosition - lv.TextPosition
    End If
End Sub

' ---------- Daftar Isi ----------

' Word gives every entry a tab stop of its own after the number, by the width of that number. Per level the
' nearest of them is taken for all entries, moved on along Word's grid until the widest number fits. A title
' that may take two lines hangs there too: without it the second line starts under the number, and a page
' number that no longer fits on the line lands at the tab after the number, without its dots.
Public Sub AlignTocNumbers(ByVal doc As Document, ByVal toc As Object)
    Dim para As Paragraph, k As Long, names As Object, c As New Collection, it As Variant, s As String
    Dim pos As Double, base(1 To 9) As Double, need(1 To 9) As Double, w As Double, nm As String, n As Long
    Dim start(1 To 9) As Double, t As String
    Set names = CreateObject("Scripting.Dictionary")
    For k = 1 To 9
        names(doc.Styles(-19 - k).NameLocal) = k             ' wdStyleTOC1 = -20
    Next k
    For Each para In toc.Range.Paragraphs
        n = n + 1
        BusyBreathe n
        nm = ParaStyleName(para)
        If names.Exists(nm) Then
            t = para.Range.Text
            s = EntryNumber(t)
            If Len(s) > 0 Then pos = LeftTab(para) Else pos = 0
            If pos > 0 Then
                k = names(nm)
                c.Add Array(k, pos, para, Len(t) > TOC_LONG)
                If base(k) = 0 Or pos < base(k) Then base(k) = pos
                w = NumberWidth(s, doc.Styles(nm).Font)
                If w > need(k) Then need(k) = w
            End If
        End If
    Next para
    For k = 1 To 9
        If base(k) > 0 Then
            With doc.Styles(-19 - k).ParagraphFormat
                start(k) = .LeftIndent + .FirstLineIndent
            End With
            w = start(k) + need(k) + GAP_PT
            Do While base(k) < w
                base(k) = base(k) + TOC_STEP
            Loop
        End If
    Next k
    For Each it In c
        Set para = it(2)
        k = it(0)
        If Abs(it(1) - base(k)) > 0.1 Then MoveLeftTab para, base(k)
        If it(3) Then
            With para.Format
                .LeftIndent = base(k)
                .FirstLineIndent = start(k) - base(k)
            End With
        End If
    Next it
End Sub

' TabStops(position).Clear took the tab of the page number along, so all are set again.
Private Sub MoveLeftTab(ByVal para As Paragraph, ByVal pos As Double)
    Dim ts As TabStop, rest As New Collection, it As Variant
    For Each ts In para.TabStops
        If ts.CustomTab And ts.Alignment <> wdAlignTabLeft Then rest.Add Array(ts.Position, ts.Alignment, ts.Leader)
    Next ts
    para.TabStops.ClearAll
    para.TabStops.Add Position:=CSng(pos), Alignment:=wdAlignTabLeft, Leader:=wdTabLeaderSpaces
    For Each it In rest
        para.TabStops.Add Position:=CSng(it(0)), Alignment:=CLng(it(1)), Leader:=CLng(it(2))
    Next it
End Sub

' "10." of "10.<tab>Title<tab>6"; "" for an entry without a number.
Private Function EntryNumber(ByVal t As String) As String
    Dim f() As String
    f = Split(t, vbTab)
    If UBound(f) < 2 Then Exit Function
    If Len(f(0)) > 12 Or InStr(f(0), " ") > 0 Then Exit Function
    EntryNumber = f(0)
End Function

Private Function LeftTab(ByVal para As Paragraph) As Double
    Dim ts As TabStop
    For Each ts In para.TabStops
        If ts.CustomTab And ts.Alignment = wdAlignTabLeft Then LeftTab = ts.Position: Exit Function
    Next ts
End Function

' Test hook.
Public Function SK_NumberWidth(ByVal s As String, ByVal styleName As String) As Double
    SK_NumberWidth = NumberWidth(s, ActiveDocument.Styles(styleName).Font)
End Function
