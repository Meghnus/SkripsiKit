Attribute VB_Name = "modThemeProbe"
Option Explicit

' Test hooks of the form theme (modTheme): the layout probe used by tests/test_theme.py and the form
' opener of the real-Word screenshots. Kept out of modTheme, whose code every form compiles.

' Real-Word screenshots: shows one form modally (the caller closes it).
Public Sub SK_ShowFormForShot(ByVal formName As String)
    VBA.UserForms.Add(formName).Show
End Sub

Private Function Num(ByVal v As Double) As String
    Num = Replace(CStr(Round(v, 2)), ",", ".")
End Function

' Size a caption needs: the hidden AutoSize label m with the control's font, wrapped at wrapWidth
' (0 = one line). Returns "width|height".
Private Function NeedSize(ByVal m As Object, ByVal ctl As Object, ByVal text As String, _
                          ByVal wrapWidth As Single) As String
    On Error Resume Next
    m.AutoSize = False
    m.Font.Name = ctl.Font.Name
    m.Font.Size = ctl.Font.Size
    m.Font.Bold = ctl.Font.Bold
    m.WordWrap = (wrapWidth > 0)
    m.Width = IIf(wrapWidth > 0, wrapWidth, 2000)
    m.Height = 10
    m.Caption = text
    m.AutoSize = True
    NeedSize = Num(m.Width) & "|" & Num(m.Height)
End Function

' The widest text a combo box can show (its text column); only the longest texts are measured.
Private Function WidestItem(ByVal m As Object, ByVal cbo As Object) As String
    Dim i As Long, col As Long, longest As Long, one As String, best As Double, w As Double
    WidestItem = "0|0"
    col = cbo.ColumnCount - 1
    For i = 0 To cbo.ListCount - 1
        If Len(cbo.List(i, col)) > longest Then longest = Len(cbo.List(i, col))
    Next i
    For i = 0 To cbo.ListCount - 1
        If Len(cbo.List(i, col)) >= longest * 0.8 Then
            one = NeedSize(m, cbo, CStr(cbo.List(i, col)), 0)
            w = Val(one)
            If w > best Then best = w: WidestItem = one
        End If
    Next i
End Function

' Test hook: one form as the theme leaves it. First line:
'   form|Width|Height|InsideWidth|InsideHeight|theme|compact|scroll|ScrollHeight|BackColor|workAreaPt|
'   hwnd found|dark-mode hr|caption colour hr
' then one line per control:
'   name|type|left|top|width|height|visible|wordwrap|needW|needH|lineH|BackColor|ForeColor|font|size|bold|role
' needW/needH: what the caption needs (wrapped at the control's text width when it wraps), for a combo
' box its widest item;
' lineH: the height of one line of text in the control's font.
' profileId (frmSetup): this guideline is chosen in the loaded form first, as the user does it.
Public Function SK_ThemeProbe(ByVal formName As String, Optional ByVal profileId As String = "") As String
    Dim frm As Object, ctl As Object, s As String, wrap As Boolean, need As String, lineH As String
    Dim textW As Single, cap As String, kind As String, list As New Collection, m As Object, i As Long
    On Error GoTo Fail
    Set frm = VBA.UserForms.Add(formName)
    If formName = "frmRemap" Then frm.FitLayout                  ' what UserForm_Activate does
    If Len(profileId) > 0 Then
        For i = 0 To frm.Controls("cboProfile").ListCount - 1
            If frm.Controls("cboProfile").List(i, 0) = profileId Then frm.Controls("cboProfile").ListIndex = i
        Next i
        If ComboChoiceId(frm.Controls("cboProfile")) <> profileId Then Err.Raise 5, , "no guideline " & profileId
    End If
    s = "form|" & Num(frm.Width) & "|" & Num(frm.Height) & "|" & Num(frm.InsideWidth) & "|" & _
        Num(frm.InsideHeight) & "|" & ThemeLastState() & "|" & Num(frm.ScrollHeight) & "|" & frm.BackColor & "|" & Num(WorkAreaPt()) & "|" & ThemeLastChrome()
    For Each ctl In frm.Controls                                 ' the list first: measuring adds a control
        list.Add ctl
    Next ctl
    Set m = frm.Controls.Add("Forms.Label.1", "skMeasure", False)
    For Each ctl In list
        kind = TypeName(ctl)
        cap = ""
        wrap = False
        textW = 0
        need = "0|0"
        On Error Resume Next
        cap = ctl.Caption
        wrap = ctl.WordWrap
        On Error GoTo Fail
        Select Case kind
            Case "Label": textW = ctl.Width
            Case "CheckBox", "OptionButton": textW = ctl.Width - 16          ' the box / circle and its gap
            Case "CommandButton": textW = 0: wrap = False
        End Select
        If Len(cap) > 0 Then need = NeedSize(m, ctl, cap, IIf(wrap, textW, 0))
        If kind = "ComboBox" Then need = WidestItem(m, ctl)
        lineH = Split(NeedSize(m, ctl, "Ag", 0), "|")(1)
        s = s & vbLf & ctl.Name & "|" & kind & "|" & Num(ctl.Left) & "|" & Num(ctl.Top) & "|" & _
            Num(ctl.Width) & "|" & Num(ctl.Height) & "|" & IIf(ctl.Visible, "1", "0") & "|" & _
            IIf(wrap, "1", "0") & "|" & need & "|" & lineH & "|" & ctl.BackColor & "|" & ctl.ForeColor & _
            "|" & ctl.Font.Name & "|" & Num(ctl.Font.Size) & "|" & IIf(ctl.Font.Bold, "1", "0") & "|" & _
            ControlRole(ctl)
    Next ctl
    Set m = Nothing
    frm.Controls.Remove "skMeasure"
    Set list = Nothing
    Unload frm
    SK_ThemeProbe = s
    Exit Function
Fail:
    SK_ThemeProbe = "ERROR " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frm
End Function

' Test hook: what a click on a flat button face does (clsThemeButton.Press runs the form's Public
' <button>_Click). Returns "<handlers before>|<handlers after>|<form still loaded 1/0>".
Public Function SK_ThemePress(ByVal formName As String, ByVal buttonName As String) As String
    Dim frm As Object, before As Long, i As Long, loaded As Boolean
    On Error Resume Next
    Set frm = VBA.UserForms.Add(formName)
    before = SK_ThemeHandlerCount(formName)
    ThemePressButton frm, buttonName
    Set frm = Nothing
    For i = 0 To VBA.UserForms.Count - 1
        If VBA.UserForms(i).Name = formName Then loaded = True
    Next i
    SK_ThemePress = before & "|" & SK_ThemeHandlerCount(formName) & "|" & IIf(loaded, "1", "0")
    For i = VBA.UserForms.Count - 1 To 0 Step -1
        If VBA.UserForms(i).Name = formName Then Unload VBA.UserForms(i)
    Next i
End Function
