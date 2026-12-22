Attribute VB_Name = "modCekSeksi"
Option Explicit

' Cek Format, part 1b: paper, margins and page numbers of every section, read without touching the document.
' Word makes empty header and footer parts as soon as Section.Headers / Footers is read (also LinkToPrevious
' and Exists): the document then counts as changed and is saved with six more parts (measured 2026-12-22);
' StoryRanges leaves out the headers of later sections when the first one has none; PageSetup.Orientation fails in
' a protected document. Range.WordOpenXML of a section's last character plus the next one gives that section's own
' sectPr, the header and footer parts it does not take over from the section before, the styles and the settings.
' Its only trace: after shapes in a header (this Word session), Word saves an empty shape-id counter in the settings.

Private Const NS_ALL As String = "xmlns:pkg='http://schemas.microsoft.com/office/2006/xmlPackage' " & _
    "xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' " & _
    "xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' " & _
    "xmlns:l='http://schemas.openxmlformats.org/package/2006/relationships' " & _
    "xmlns:wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing' " & _
    "xmlns:v='urn:schemas-microsoft-com:vml'"
Private Const BOX_MARK As String = "SK_LPN|"        ' modLandscape: the number box of a landscape page
Private Const FAR_INDENT As Long = 1700              ' twips: a "left" number this far in is not at the left

' Fills gSec(): where every section lies, its paper and margins, and for its default, first and even pages the
' place of the page number: a position name of the profiles (topRight, bottomCenter, ...), "none", or "?" when it
' cannot be told safely; its style: arabic, lowerRoman, upperRoman or "?"; the footnote numbering. Also gMirrored
' and gOddEven.
Public Sub ReadSections(ByVal doc As Document)
    Dim sec As Section, k As Long, dom As Object, sect As Object, n As Object, cur As Object, kind As Variant
    gSecN = doc.Sections.Count
    ReDim gSec(1 To gSecN)
    Set cur = CreateObject("Scripting.Dictionary")       ' "header|default" -> what this and the next sections show
    For Each kind In Array("default", "first", "even")
        cur("header|" & kind) = "none"
        cur("footer|" & kind) = "none"
    Next kind
    For Each sec In doc.Sections
        k = k + 1
        BusyBreathe 100                                  ' an export per section: let Word repaint each time
        gSec(k).s = sec.Range.Start
        gSec(k).e = sec.Range.End
        Set dom = SectionDom(doc, gSec(k).e)
        Set sect = dom.selectSingleNode("(//w:body//w:sectPr)[1]")
        ReadPage gSec(k), sect, Not dom.selectSingleNode("//w:settings/w:gutterAtTop") Is Nothing
        For Each n In sect.selectNodes("w:headerReference | w:footerReference")
            cur(Left$(n.baseName, 6) & "|" & n.getAttribute("w:type")) = PartNumber(dom, CStr(n.getAttribute("r:id")))
        Next n
        With gSec(k)
            .fmt = FormatName(AttrOf(sect, "w:pgNumType/@w:fmt", "decimal"))
            .pos(1) = Combined(cur, "default", .fmt)
            .pos(2) = Combined(cur, "first", .fmt)
            .pos(3) = Combined(cur, "even", .fmt)
        End With
        gSec(k).noteRule = AttrOf(sect, "w:footnotePr/w:numRestart/@w:val", _
                                  AttrOf(dom, "//w:settings/w:footnotePr/w:numRestart/@w:val", "continuous"))
        gSec(k).noteStart = Val(AttrOf(sect, "w:footnotePr/w:numStart/@w:val", "1"))
        If k = 1 Then
            gMirrored = Not dom.selectSingleNode("//w:settings/w:mirrorMargins") Is Nothing
            gOddEven = Not dom.selectSingleNode("//w:settings/w:evenAndOddHeaders") Is Nothing
        End If
    Next sec
End Sub

Private Function AttrOf(ByVal n As Object, ByVal path As String, ByVal dflt As String) As String
    Dim a As Object
    Set a = n.selectSingleNode(path)
    If a Is Nothing Then AttrOf = dflt Else AttrOf = a.Text
End Function

' Paper and margins in points; the gutter is added to its side.
Private Sub ReadPage(ByRef sec As CekSec, ByVal sect As Object, ByVal gutterTop As Boolean)
    Dim i As Long, names As Variant, gutter As Single
    names = Array("top", "bottom", "left", "right")
    sec.w = Val(AttrOf(sect, "w:pgSz/@w:w", "12240")) / 20
    sec.h = Val(AttrOf(sect, "w:pgSz/@w:h", "15840")) / 20
    sec.land = (AttrOf(sect, "w:pgSz/@w:orient", "") = "landscape")
    sec.first = Not sect.selectSingleNode("w:titlePg[not(@w:val='0' or @w:val='false')]") Is Nothing
    For i = 0 To 3
        sec.m(i + 1) = Abs(Val(AttrOf(sect, "w:pgMar/@w:" & names(i), "0"))) / 20      ' negative = "exactly"
    Next i
    gutter = Val(AttrOf(sect, "w:pgMar/@w:gutter", "0")) / 20
    If gutterTop Then
        sec.m(1) = sec.m(1) + gutter
    ElseIf Not sect.selectSingleNode("w:rtlGutter") Is Nothing Then
        sec.m(4) = sec.m(4) + gutter
    Else
        sec.m(3) = sec.m(3) + gutter
    End If
End Sub

' The export of two characters at the section end e (once per section, never its text).
Private Function SectionDom(ByVal doc As Document, ByVal e As Long) As Object
    Dim last As Long
    last = e + 1                                         ' with the next section's first character the export
    If last > doc.Content.End Then last = doc.Content.End   ' holds this section's real sectPr, not a default one
    Set SectionDom = CreateObject("MSXML2.DOMDocument.6.0")
    SectionDom.async = False
    SectionDom.preserveWhiteSpace = True
    SectionDom.setProperty "SelectionNamespaces", NS_ALL
    If Not SectionDom.loadXML(doc.Range(e - 1, last).WordOpenXML) Then Err.Raise 5, "SectionDom", "section end " & e
End Function

' Header and footer of one page kind as one position; the number style follows a "\* roman" switch in the field.
Private Function Combined(ByVal cur As Object, ByVal kind As String, ByRef fmt As String) As String
    Dim h As String, f As String, use As String, side As String
    h = cur("header|" & kind)
    f = cur("footer|" & kind)
    If h <> "none" And f <> "none" Then Combined = "?": Exit Function      ' two numbers on one page
    If h <> "none" Then
        use = h: side = "top"
    Else
        use = f: side = "bottom"
    End If
    If use = "none" Then Combined = "none": Exit Function
    If kind = "default" And Len(Split(use & "|", "|")(1)) > 0 Then fmt = Split(use, "|")(1)
    use = Split(use, "|")(0)
    Select Case use
        Case "Left", "Center", "Right": Combined = side & use
        Case "?": Combined = "?"
        Case Else: Combined = use                                          ' a landscape box names it whole
    End Select
End Function

Private Function FormatName(ByVal fmt As String) As String
    Select Case fmt
        Case "decimal", "numberInDash", "decimalZero": FormatName = "arabic"
        Case "lowerRoman", "upperRoman": FormatName = fmt
        Case Else: FormatName = "?"
    End Select
End Function

' "none", or "<Left|Center|Right|?|portrait position of a landscape box>|<style of a field switch>".
Private Function PartNumber(ByVal dom As Object, ByVal rid As String) As String
    Dim target As Object, part As Object, n As Object, code As String, para As Object
    PartNumber = "none"
    Set target = dom.selectSingleNode("//pkg:part[@pkg:name='/word/_rels/document.xml.rels']//l:Relationship[@Id='" & rid & "']/@Target")
    If target Is Nothing Then PartNumber = "?|": Exit Function
    Set part = dom.selectSingleNode("//pkg:part[@pkg:name='/word/" & target.Text & "']")
    If part Is Nothing Then PartNumber = "?|": Exit Function
    For Each n In part.selectNodes(".//w:instrText | .//w:fldSimple")
        If n.baseName = "fldSimple" Then code = "" & n.getAttribute("w:instr") Else code = n.Text
        If UCase$(Trim$(code)) = "PAGE" Or UCase$(LTrim$(code)) Like "PAGE[ \]*" Then
            Set para = n.selectSingleNode("ancestor::w:p[1]")
            PartNumber = Place(dom, n, para) & "|" & SwitchFormat(code)
            Exit Function
        End If
    Next n
End Function

Private Function SwitchFormat(ByVal code As String) As String
    If InStr(1, code, "\* roman", vbBinaryCompare) > 0 Then
        SwitchFormat = "lowerRoman"
    ElseIf InStr(1, code, "\* roman", vbTextCompare) > 0 Then
        SwitchFormat = "upperRoman"
    ElseIf InStr(1, code, "\* arabic", vbTextCompare) > 0 Then
        SwitchFormat = "arabic"
    End If
End Function

' Where the field n stands on the line; "?" for a table cell, a text box without an alignment, and so on.
Private Function Place(ByVal dom As Object, ByVal n As Object, ByVal para As Object) As String
    Dim a As Object, tabs As Long, jc As String
    Place = "?"
    If para Is Nothing Then Exit Function
    If Not n.selectSingleNode("ancestor::w:tc[1]") Is Nothing Then Exit Function
    If Not n.selectSingleNode("ancestor::w:txbxContent[1]") Is Nothing Then
        Place = BoxPlace(n)
        Exit Function
    End If
    Set a = para.selectSingleNode("w:pPr/w:framePr")
    If Not a Is Nothing Then
        Place = SideName("" & a.getAttribute("w:xAlign"))
        Exit Function
    End If
    If Not para.selectSingleNode("w:pPr/w:bidi") Is Nothing Then Exit Function
    Set a = n.selectSingleNode("(ancestor::w:r[1] | self::w:fldSimple)/preceding-sibling::w:r/w:ptab[last()]")
    If Not a Is Nothing Then
        Place = SideName("" & a.getAttribute("w:alignment"))
        Exit Function
    End If
    tabs = n.selectNodes("(ancestor::w:r[1] | self::w:fldSimple)/preceding-sibling::w:r/w:tab").Length
    jc = StyleValue(dom, para, "w:jc/@w:val")
    Select Case jc
        Case "center", "right", "end"
            If tabs = 0 Then Place = SideName(jc)
        Case Else
            If tabs > 0 Then
                Place = TabPlace(dom, para, tabs)
            ElseIf Val(StyleValue(dom, para, "w:ind/@w:left")) < FAR_INDENT Then
                Place = "Left"
            End If
    End Select
End Function

Private Function SideName(ByVal s As String) As String
    Select Case s
        Case "left", "start": SideName = "Left"
        Case "center": SideName = "Center"
        Case "right", "end": SideName = "Right"
        Case Else: SideName = "?"
    End Select
End Function

' A number in a text box: SkripsiKit's own landscape box, or a box Word aligns left / centre / right.
Private Function BoxPlace(ByVal n As Object) As String
    Dim a As Object, s As String
    BoxPlace = "?"
    Set a = n.selectSingleNode("ancestor::w:drawing[1]//wp:docPr/@descr")
    If a Is Nothing Then Set a = n.selectSingleNode("ancestor::v:shape[1]/@alt")
    If Not a Is Nothing Then s = a.Text
    If Left$(s, Len(BOX_MARK)) = BOX_MARK Then
        BoxPlace = Mid$(s, Len(BOX_MARK) + 1)
        Exit Function
    End If
    Set a = n.selectSingleNode("ancestor::wp:anchor[1]/wp:positionH/wp:align")
    If a Is Nothing Then Exit Function
    If Val("" & n.selectSingleNode("ancestor::wp:anchor[1]/wp:extent/@cx").Text) > 1080000 Then Exit Function  ' wide box
    BoxPlace = SideName(a.Text)
End Function

' A paragraph property: direct, else from its style and the styles that one is based on ("" = nowhere set).
Private Function StyleValue(ByVal dom As Object, ByVal para As Object, ByVal path As String) As String
    Dim a As Object, st As Object
    Set a = para.selectSingleNode("w:pPr/" & path)
    If Not a Is Nothing Then StyleValue = a.Text: Exit Function
    Set st = FirstStyle(dom, para)
    Do While Not st Is Nothing
        Set a = st.selectSingleNode("w:pPr/" & path)
        If Not a Is Nothing Then StyleValue = a.Text: Exit Function
        Set st = BaseOf(dom, st)
    Loop
End Function

Private Function FirstStyle(ByVal dom As Object, ByVal para As Object) As Object
    Dim a As Object
    Set a = para.selectSingleNode("w:pPr/w:pStyle/@w:val")
    If a Is Nothing Then
        Set FirstStyle = dom.selectSingleNode("//w:style[@w:type='paragraph' and @w:default='1']")
    Else
        Set FirstStyle = StyleById(dom, a.Text)
    End If
End Function

Private Function StyleById(ByVal dom As Object, ByVal id As String) As Object
    Set StyleById = dom.selectSingleNode("//w:style[@w:styleId=""" & id & """]")
End Function

Private Function BaseOf(ByVal dom As Object, ByVal st As Object) As Object
    Dim a As Object
    Set BaseOf = Nothing
    Set a = st.selectSingleNode("w:basedOn/@w:val")
    If Not a Is Nothing Then Set BaseOf = StyleById(dom, a.Text)
End Function

' The tabs-th tab stop of the paragraph: a centre or right stop puts the number there, any other is unknown.
Private Function TabPlace(ByVal dom As Object, ByVal para As Object, ByVal tabs As Long) As String
    Dim d As Object, st As Object, chain As New Collection, i As Long, t As Object, k As Variant, best As Long
    Dim n As Long, last As Long
    TabPlace = "?"
    Set d = CreateObject("Scripting.Dictionary")
    Set st = FirstStyle(dom, para)
    Do While Not st Is Nothing
        chain.Add st
        Set st = BaseOf(dom, st)
    Loop
    For i = chain.Count To 0 Step -1                     ' base styles first, the paragraph itself last
        If i = 0 Then Set st = para Else Set st = chain(i)
        For Each t In st.selectNodes("w:pPr/w:tabs/w:tab")
            If t.getAttribute("w:val") = "clear" Then
                If d.Exists(CLng(t.getAttribute("w:pos"))) Then d.Remove CLng(t.getAttribute("w:pos"))
            Else
                d(CLng(t.getAttribute("w:pos"))) = CStr(t.getAttribute("w:val"))
            End If
        Next t
    Next i
    last = -1
    For n = 1 To tabs
        best = -1
        For Each k In d.Keys
            If k > last And (best < 0 Or k < best) Then best = k
        Next k
        If best < 0 Then Exit Function
        last = best
    Next n
    If d(last) = "center" Or d(last) = "right" Then TabPlace = SideName(CStr(d(last)))
End Function

' Test hook: "default,first,even,style" per section, ";" between them.
Public Function SK_SectionNumbers() As String
    Dim k As Long
    ReadSections ActiveDocument
    For k = 1 To gSecN
        If k > 1 Then SK_SectionNumbers = SK_SectionNumbers & ";"
        SK_SectionNumbers = SK_SectionNumbers & Join(gSec(k).pos, ",") & "," & gSec(k).fmt
    Next k
End Function
