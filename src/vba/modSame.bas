Attribute VB_Name = "modSame"
Option Explicit

' "Samakan semua" (owner 2026-11-28): the user moves ONE title (or one body paragraph) with the ruler, or
' changes the number format of one title, and a right-click item makes every title of that level (or
' every paragraph of that body style) look the same. Titles and body text are kept apart: moving a title
' never moves body text and the other way round.
' The choice is written into the document spec's overrides (headings.N.numberPos / textPos /
' numberFormat / numberStyle / trailing, bodyIndent.<style>.left / firstLine / right; read by
' modStyles), so it survives a later EnsureStyles. There is no application event, OnTime or hook here:
' Word asks the three callbacks below when the menu opens, and they only read the Selection.

Private Const CM_PER_PT As Double = 0.0352777778

' ---------- right-click item (contextMenus14.xml, tag "same") ----------

Public Sub SK_SameCtxGetLabel(ByVal control As Object, ByRef label)
    On Error Resume Next
    label = ""
    label = SameCtxLabel()
End Sub

Public Sub SK_SameCtxGetVisible(ByVal control As Object, ByRef visible)
    On Error Resume Next
    visible = False
    visible = SameCtxVisible()
End Sub

Public Sub SK_SameCtxOnAction(ByVal control As Object)
    On Error Resume Next
    SK_Run "layout.same"
End Sub

' What the item works on at the caret: True with the title level (1-9; 0 for body text) and the body
' style key ("Normal" or "SK Isi n"). Cheap: a few reads of the Selection, no document scan.
Private Function SameCtxTarget(ByRef level As Long, ByRef key As String) As Boolean
    Dim doc As Document, r As Range
    If Documents.Count = 0 Then Exit Function
    If gEydBusy Or gRemapBusy Or gSkBusy Then Exit Function
    Set doc = ActiveDocument
    If Not IsStyled(doc) Then Exit Function
    If doc.ProtectionType <> wdNoProtection Then Exit Function
    If Selection.StoryType <> wdMainTextStory Then Exit Function
    Set r = Selection.Range
    r.Collapse wdCollapseStart
    SameCtxTarget = SameTarget(doc, r.Paragraphs(1), level, key)
End Function

Public Function SameCtxVisible() As Boolean
    Dim level As Long, key As String
    SameCtxVisible = SameCtxTarget(level, key)
End Function

Public Function SameCtxLabel() As String
    Dim level As Long, key As String
    If Not SameCtxTarget(level, key) Then Exit Function
    If level = 1 Then
        SameCtxLabel = T("ctx.same.h1")
    ElseIf level > 1 Then
        SameCtxLabel = T("ctx.same.hn", level)
    Else
        SameCtxLabel = T("ctx.same.body")
    End If
End Function

' Title level of para (Heading 1-9), or the body style key of a body paragraph (Normal / SK Isi n, not a
' numbered list item); False for anything else (a caption, a table cell style, a point, a cover line...).
Private Function SameTarget(ByVal doc As Document, ByVal para As Paragraph, ByRef level As Long, _
                            ByRef key As String) As Boolean
    Dim nm As String, k As Long
    level = 0
    key = ""
    nm = ParaStyleName(para)
    For k = 1 To 9
        If nm = doc.Styles(-1 - k).NameLocal Then
            level = k
            SameTarget = True
            Exit Function
        End If
    Next k
    If nm = doc.Styles(wdStyleNormal).NameLocal Then
        key = "Normal"
    ElseIf nm Like ST_BODY_PREFIX & "[1-9]" Then
        key = nm
    Else
        Exit Function
    End If
    SameTarget = (para.Range.ListFormat.ListType = wdListNoNumbering)
End Function

' ---------- the action (layout.same) ----------

Public Sub DoSame()
    Dim doc As Document, r As Range, para As Paragraph, level As Long, key As String
    Set doc = ActiveDocument
    If Not IsStyled(doc) Then
        Notify T("msg.same.notStyled")
        Exit Sub
    End If
    EnsureStyles doc                                 ' no-op while the stamp is current
    Set r = Selection.Range
    r.Collapse wdCollapseStart
    Set para = r.Paragraphs(1)
    If Not SameTarget(doc, para, level, key) Then
        Notify T("msg.same.nothing")
        Exit Sub
    End If
    If level > 0 Then SameHeadings doc, para, level Else SameBody doc, para, key
End Sub

Private Function ToCm(ByVal pt As Double) As Double
    ToCm = Round(pt * CM_PER_PT, 2)
End Function

' Keep an override only when it differs from the default; back at the default the key goes (the
' document follows the guide again).
Private Sub SetOrClear(ByVal ov As Object, ByVal path As String, ByVal value As Variant, ByVal dflt As Variant)
    If Abs(CDbl(value) - CDbl(dflt)) < 0.005 Then
        RemovePath ov, path
    Else
        SetPath ov, path, value
    End If
End Sub

' "%<src>" of a title's number format becomes "%<dst>" (the format of level src, applied to level dst).
' False when the format cannot be moved safely: it holds a placeholder of another level, or none while
' the levels differ. Then the number format is left as it is (positions and the following character
' still apply).
Public Function MapNumberFormat(ByVal fmt As String, ByVal src As Long, ByVal dst As Long, _
                                ByRef mapped As String) As Boolean
    Dim i As Long, ch As String, n As Long
    If src = dst Then
        mapped = fmt
        MapNumberFormat = True
        Exit Function
    End If
    For i = 1 To Len(fmt) - 1
        If Mid$(fmt, i, 1) = "%" Then
            ch = Mid$(fmt, i + 1, 1)
            If ch < "1" Or ch > "9" Then Exit Function
            If CLng(ch) <> src Then Exit Function    ' a placeholder of another level
            n = n + 1
        End If
    Next i
    If n = 0 Then Exit Function
    mapped = Replace(fmt, "%" & src, "%" & dst)
    MapNumberFormat = True
End Function

Private Sub SameHeadings(ByVal doc As Document, ByVal para As Paragraph, ByVal level As Long)
    Dim spec As Object, ov As Object, p As Object, preset As String, k As String, own As Boolean
    Dim numCm As Double, textCm As Double, hasList As Boolean, numbered As Boolean
    Dim plt As ListTemplate, srcLvl As Long, fmt As String, sty As Long, trl As Long, mapped As String
    Dim dFmt As String, dSty As Long, c As Collection, it As Variant, pr As Paragraph, i As Long
    Dim st As Style, viaList As Boolean
    Set p = GetDocProfile(doc)
    preset = PStr(p, "numbering.preset", "desimal")
    own = OwnNumbering(doc)
    viaList = (Not own) And Not (FindListTemplate(doc, "SK_Bab") Is Nothing)   ' positions live in SK_Bab
    numbered = viaList And (preset <> "tanpa-nomor")                          ' and so does a number format
    hasList = (para.Range.ListFormat.ListType <> wdListNoNumbering)
    If numbered And Not hasList Then
        Notify T("msg.same.noNumber")
        Exit Sub
    End If
    ' positions: the number sits at left + first line, the text at left (the hanging layout)
    numCm = ToCm(para.LeftIndent + para.FirstLineIndent)
    textCm = ToCm(para.LeftIndent)
    ' the number format of the list the title really is in (the user's own list included)
    If numbered Then
        Set plt = para.Range.ListFormat.ListTemplate
        If plt Is Nothing Then
            numbered = False
        Else
            srcLvl = para.Range.ListFormat.ListLevelNumber
            With plt.ListLevels(srcLvl)
                fmt = .NumberFormat
                sty = .NumberStyle
                trl = .TrailingCharacter
            End With
        End If
    End If
    Set spec = GetDocSpec(doc)
    Set ov = spec("overrides")
    k = "headings." & level & "."
    SetOrClear ov, k & "numberPos", numCm, NumPos(preset, level)
    SetOrClear ov, k & "textPos", textCm, TextPos(preset, level, PNum(p, "body.firstLineIndent", 1.27))
    If numbered Then
        HeadingDefaultFormat p, preset, level, dFmt, dSty
        If MapNumberFormat(fmt, srcLvl, level, mapped) Then
            If mapped = dFmt And sty = dSty Then
                RemovePath ov, k & "numberFormat"
                RemovePath ov, k & "numberStyle"
            Else
                SetPath ov, k & "numberFormat", mapped
                SetPath ov, k & "numberStyle", sty
            End If
        End If
        SetOrClear ov, k & "trailing", trl, HeadDefaultTrailing(p, preset, level)
    End If
    SetDocSpec doc, spec
    Set p = GetDocProfile(doc)
    If viaList Then
        ApplyHeadingLevel doc, p, level
    Else
        Set st = doc.Styles(-1 - level)         ' no SK_Bab (own numbering): the Heading style carries it
        st.ParagraphFormat.LeftIndent = CmToPt(textCm)
        st.ParagraphFormat.FirstLineIndent = CmToPt(numCm - textCm)
    End If
    ' every title of the level shows the level's positions: no direct indent of its own is left
    Set c = StyleParagraphs(doc, doc.Styles(-1 - level))
    For Each it In c
        Set pr = it
        i = i + 1
        If own And pr.Range.ListFormat.ListType <> wdListNoNumbering Then
            pr.LeftIndent = CmToPt(textCm)       ' a list of the user's own: its numbering must stay
            pr.FirstLineIndent = CmToPt(numCm - textCm)
        Else
            ResetKeepingLook pr
        End If
        BusyBreathe i
    Next it
    RestampStyles doc
    If level = 1 Then
        Notify T("msg.same.doneH1", c.Count)
    Else
        Notify T("msg.same.doneHn", c.Count, level)
    End If
End Sub

Private Sub SameBody(ByVal doc As Document, ByVal para As Paragraph, ByVal key As String)
    Dim spec As Object, ov As Object, p As Object, preset As String, st As Style
    Dim lCm As Double, fCm As Double, rCm As Double, dL As Double, dF As Double, dR As Double
    Dim firstDef As Double, c As Collection, it As Variant, pr As Paragraph, i As Long
    Dim lPt As Single, fPt As Single, rPt As Single, nm As String
    Set p = GetDocProfile(doc)
    preset = PStr(p, "numbering.preset", "desimal")
    If key = "Normal" Then nm = doc.Styles(wdStyleNormal).NameLocal Else nm = key
    Set st = doc.Styles(nm)
    lCm = ToCm(para.LeftIndent)
    fCm = ToCm(para.FirstLineIndent)
    rCm = ToCm(para.RightIndent)
    firstDef = PNum(p, "body.firstLineIndent", 1.27)
    If key = "Normal" Then
        dL = 0: dF = firstDef: dR = 0
    Else
        dL = TextPos(preset, CLng(Right$(key, 1)), firstDef)
        dF = PNum(p, "bodyIndent.Normal.firstLine", firstDef)      ' an "SK Isi n" style inherits these
        dR = PNum(p, "bodyIndent.Normal.right", 0)
    End If
    Set spec = GetDocSpec(doc)
    Set ov = spec("overrides")
    If Abs(lCm - dL) < 0.005 And Abs(fCm - dF) < 0.005 And Abs(rCm - dR) < 0.005 Then
        RemovePath ov, "bodyIndent." & key
    Else
        SetPath ov, "bodyIndent." & key & ".left", lCm
        SetPath ov, "bodyIndent." & key & ".firstLine", fCm
        SetPath ov, "bodyIndent." & key & ".right", rCm
    End If
    SetDocSpec doc, spec
    lPt = CmToPt(lCm): fPt = CmToPt(fCm): rPt = CmToPt(rCm)
    With st.ParagraphFormat
        .LeftIndent = lPt
        .FirstLineIndent = fPt
        .RightIndent = rPt
    End With
    ' paragraphs of the style that still carry a direct indent of their own (and the one the user moved)
    Set c = StyleParagraphs(doc, st)
    For Each it In c
        Set pr = it
        i = i + 1
        If pr.Range.Start = para.Range.Start Then
            ResetKeepingLook pr
        ElseIf Abs(pr.LeftIndent - lPt) > 0.5 Or Abs(pr.FirstLineIndent - fPt) > 0.5 Or Abs(pr.RightIndent - rPt) > 0.5 Then
            If pr.Range.ListFormat.ListType = wdListNoNumbering Then ResetKeepingLook pr
        End If
        BusyBreathe i
    Next it
    RestampStyles doc
    Notify T("msg.same.doneBody", c.Count)
End Sub

' Paragraph.Reset drops every direct paragraph format; what the user set besides the indents (alignment,
' spacing, keep with next, page break before) is put back.
Private Sub ResetKeepingLook(ByVal pr As Paragraph)
    Dim al As Long, sb As Single, sa As Single, lr As Long, ls As Single
    Dim kn As Long, kt As Long, pb As Long
    al = pr.Alignment
    sb = pr.SpaceBefore
    sa = pr.SpaceAfter
    lr = pr.LineSpacingRule
    ls = pr.LineSpacing
    kn = pr.KeepWithNext
    kt = pr.KeepTogether
    pb = pr.PageBreakBefore
    pr.Reset
    If pr.Alignment <> al Then pr.Alignment = al
    If Abs(pr.SpaceBefore - sb) > 0.01 Then pr.SpaceBefore = sb
    If Abs(pr.SpaceAfter - sa) > 0.01 Then pr.SpaceAfter = sa
    If pr.LineSpacingRule <> lr Then pr.LineSpacingRule = lr
    If lr = wdLineSpaceAtLeast Or lr = wdLineSpaceExactly Or lr = wdLineSpaceMultiple Then
        If Abs(pr.LineSpacing - ls) > 0.01 Then pr.LineSpacing = ls
    End If
    If pr.KeepWithNext <> kn Then pr.KeepWithNext = kn
    If pr.KeepTogether <> kt Then pr.KeepTogether = kt
    If pr.PageBreakBefore <> pb Then pr.PageBreakBefore = pb
End Sub

' Every paragraph of the main story in paragraph style st (a Find for the style: the other paragraphs
' are never visited).
Private Function StyleParagraphs(ByVal doc As Document, ByVal st As Style) As Collection
    Dim c As New Collection, rng As Range, para As Paragraph, lastEnd As Long, guard As Long
    Set rng = doc.Content
    With rng.Find
        .ClearFormatting
        .Text = ""
        .Style = st
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
    End With
    Do While rng.Find.Execute
        guard = guard + 1
        If guard > 200000 Then Exit Do
        For Each para In rng.Paragraphs
            If para.Range.Start >= lastEnd Then
                c.Add para
                lastEnd = para.Range.End
            End If
        Next para
        If rng.End >= doc.Content.End - 1 Then Exit Do
        rng.Collapse wdCollapseEnd
    Loop
    rng.Find.ClearFormatting
    Set StyleParagraphs = c
End Function

' ---------- test hooks ----------

' "<visible 1/0>|<label>" through the real callbacks (a stand-in control).
Public Function SK_SameCtxProbe() As String
    Dim c As New clsRibbonCtl, vis As Variant, lb As Variant
    c.Id = "ctxSame_probe"
    c.Tag = "same"
    vis = True
    lb = "?"
    SK_SameCtxGetVisible c, vis
    SK_SameCtxGetLabel c, lb
    If CBool(vis) Then SK_SameCtxProbe = "1|" & CStr(lb) Else SK_SameCtxProbe = "0|" & CStr(lb)
End Function

' A click on the item through the real callback (a stand-in control).
Public Sub SK_SameCtxClick()
    Dim c As New clsRibbonCtl
    c.Id = "ctxSame_probe"
    c.Tag = "same"
    SK_SameCtxOnAction c
End Sub

' Test hook: MapNumberFormat as "ok|result".
Public Function SK_MapNumberFormat(ByVal fmt As String, ByVal src As Long, ByVal dst As Long) As String
    Dim m As String
    If MapNumberFormat(fmt, src, dst, m) Then SK_MapNumberFormat = "1|" & m Else SK_MapNumberFormat = "0|"
End Function
