' =====================================================================
' Stationkeeper Tools: Change Fonts and Spacing (1.60.0, WM-1). It stays open beside the document. Pick what to change,
' tick the styles, tick Font, Size or Line spacing. Each box is filled with the effort's or the Global value and the line
' beside it says which; a value picked here is for this document only. The bold line says what Change will do. Nothing is
' ticked at the start. The work is in SKW_FontSpace; the controls are built in code, so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents cboWhat As MSForms.ComboBox
Private WithEvents lstStyles As MSForms.ListBox
Private WithEvents btnTick As MSForms.CommandButton
Private WithEvents chkHand As MSForms.CheckBox
Private WithEvents chkFont As MSForms.CheckBox
Private WithEvents chkSize As MSForms.CheckBox
Private WithEvents chkLines As MSForms.CheckBox
Private WithEvents cboFont As MSForms.ComboBox
Private WithEvents cboSize As MSForms.ComboBox
Private WithEvents cboLines As MSForms.ComboBox
Private WithEvents btnAgain As MSForms.CommandButton
Private WithEvents btnChange As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblFont As MSForms.Label
Private lblSize As MSForms.Label
Private lblLines As MSForms.Label
Private lblNone As MSForms.Label
Private lblHead As MSForms.Label
Private lblNote As MSForms.Label
Private lblStatus As MSForms.Label
Private mBusy As Boolean

Private Function AddCtl(ByVal progId As String, ByVal nm As String, ByVal l As Single, ByVal t As Single, _
                        ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = Me.Controls.Add(progId, nm, True)
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    On Error Resume Next
    c.Font.Name = "Segoe UI"
    c.Font.Size = 9
    Set AddCtl = c
End Function

Private Function AddLabel(ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As MSForms.Label
    Dim c As MSForms.Label
    Set c = AddCtl("Forms.Label.1", nm, l, t, w, h)
    c.Caption = cap
    c.BackStyle = 0
    c.WordWrap = True
    Set AddLabel = c
End Function

Private Function AddBtn(ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal tip As String) As MSForms.CommandButton
    Dim c As MSForms.CommandButton
    Set c = AddCtl("Forms.CommandButton.1", nm, l, t, w, 24)
    c.Caption = SKW_Title(cap)
    c.ControlTipText = tip
    Set AddBtn = c
End Function

Private Function AddCheck(ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single) As MSForms.CheckBox
    Dim c As MSForms.CheckBox
    Set c = AddCtl("Forms.CheckBox.1", nm, l, t, w, 18)
    c.Caption = cap
    c.BackStyle = 0
    Set AddCheck = c
End Function

Private Sub UserForm_Initialize()
    Dim c As MSForms.Label, v As Variant
    mBusy = True
    Me.Caption = "Change Fonts and Spacing"
    Me.Width = 560
    Me.Height = 500
    Me.BackColor = &HFFFFFF
    Set c = AddLabel("lblWhat", "What to change", 10, 11, 90, 14)
    c.Font.Bold = True
    Set cboWhat = AddCtl("Forms.ComboBox.1", "cboWhat", 104, 8, 200, 20)
    cboWhat.Style = fmStyleDropDownList
    cboWhat.AddItem "Styles in this document"
    cboWhat.AddItem "Table styles"
    cboWhat.AddItem "The text in every table"
    cboWhat.AddItem "The selection"
    cboWhat.ListIndex = 0
    Set lstStyles = AddCtl("Forms.ListBox.1", "lstStyles", 10, 34, 524, 168)
    lstStyles.ColumnCount = 4
    lstStyles.ColumnWidths = "0 pt;200 pt;220 pt;60 pt"
    lstStyles.ListStyle = fmListStyleOption
    lstStyles.MultiSelect = fmMultiSelectMulti
    Set lblNone = AddLabel("lblNone", "", 10, 40, 524, 40)
    Set btnTick = AddBtn("btnTick", "Tick all", 10, 208, 70, "Ticks every style, or clears them when all are ticked")
    Set chkHand = AddCheck("chkHand", "Also text formatted by hand in the ticked styles", 92, 211, 300)
    chkHand.ControlTipText = "A font, a size or a spacing set on the text itself wins over its style. Tick this to change that text too."
    Set chkFont = AddCheck("chkFont", "Font", 10, 244, 90)
    Set cboFont = AddCtl("Forms.ComboBox.1", "cboFont", 104, 243, 180, 20)
    Set lblFont = AddLabel("lblFont", "", 294, 246, 240, 14)
    Set chkSize = AddCheck("chkSize", "Size (pt)", 10, 268, 90)
    Set cboSize = AddCtl("Forms.ComboBox.1", "cboSize", 104, 267, 180, 20)
    Set lblSize = AddLabel("lblSize", "", 294, 270, 240, 14)
    Set chkLines = AddCheck("chkLines", "Line spacing", 10, 292, 90)
    Set cboLines = AddCtl("Forms.ComboBox.1", "cboLines", 104, 291, 180, 20)
    Set lblLines = AddLabel("lblLines", "", 294, 294, 240, 14)
    For Each v In SKW_ValFonts()
        cboFont.AddItem v
    Next
    For Each v In Array("8", "9", "10", "10.5", "11", "12", "14", "16", "18")
        cboSize.AddItem v
    Next
    For Each v In Array("Single", "1.15", "1.5", "Double", "Exactly 12 pt", "At least 12 pt")
        cboLines.AddItem v
    Next
    Set lblHead = AddLabel("lblHead", "", 10, 322, 524, 28)
    lblHead.Font.Bold = True
    Set lblNote = AddLabel("lblNote", "", 10, 352, 524, 28)
    lblNote.ForeColor = RGB(150, 80, 0)
    Set lblStatus = AddLabel("lblStatus", "", 10, 382, 524, 28)
    Set btnAgain = AddBtn("btnAgain", "Count again", 292, 414, 90, "Reads the document and the selection again; changes nothing")
    Set btnChange = AddBtn("btnChange", "Change", 390, 414, 72, "Makes the change the bold line tells; one Ctrl+Z puts it back")
    Set btnClose = AddBtn("btnClose", "Close", 470, 414, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Change Fonts and Spacing", "Stationkeeper Tools   |   one Ctrl+Z puts it back   |   " & SKW_VERSION, "btnChange"
    mBusy = False
    ShowRows
    ShowBoxes
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Private Sub ShowRows()
    Dim a As Variant, b As Variant, n As Long, isList As Boolean
    mBusy = True
    isList = (SKW_FsWhatNow() = "styles" Or SKW_FsWhatNow() = "tstyles")
    lstStyles.Clear
    For Each a In Split(SKW_FsRows(), vbLf)
        If Len(a) > 0 Then
            b = Split(a, "|")
            lstStyles.AddItem b(0)
            lstStyles.List(n, 1) = b(1)
            lstStyles.List(n, 2) = b(2)
            lstStyles.List(n, 3) = b(3)
            lstStyles.Selected(n) = (b(4) = "1")
            n = n + 1
        End If
    Next
    lstStyles.Visible = isList And n > 0
    btnTick.Visible = isList And n > 0
    chkHand.Visible = (SKW_FsWhatNow() = "styles")
    lblNone.Visible = Not lstStyles.Visible
    Select Case SKW_FsWhatNow()
        Case "tables": lblNone.Caption = "The text in every table in the body, whatever its style. Captions inside a table are left alone."
        Case "sel": lblNone.Caption = "The text selected in the document. This window stays open: select, then press Count Again."
        Case Else: lblNone.Caption = "This document has no table styles in use."
    End Select
    mBusy = False
End Sub

' The boxes, whose value is in each, and what Change will do.
Private Sub ShowBoxes()
    mBusy = True
    chkFont.Value = SKW_FsOn("font"): chkSize.Value = SKW_FsOn("size"): chkLines.Value = SKW_FsOn("lines")
    If cboFont.Text <> SKW_FsBox("font") Then cboFont.Text = SKW_FsBox("font")
    If cboSize.Text <> SKW_FsBox("size") Then cboSize.Text = SKW_FsBox("size")
    If cboLines.Text <> SKW_FsBox("lines") Then cboLines.Text = SKW_FsBox("lines")
    ShowSays
    mBusy = False
End Sub

Private Sub ShowSays()
    lblFont.Caption = SKW_FsSays("font")
    lblSize.Caption = SKW_FsSays("size")
    lblLines.Caption = SKW_FsSays("lines")
    lblHead.Caption = SKW_FsHead()
    lblNote.Caption = SKW_FsNote()
    btnChange.Enabled = Len(SKW_FsWrong()) = 0 And SKW_FsWill() > 0
End Sub

Private Sub cboWhat_Change()
    If mBusy Or cboWhat.ListIndex < 0 Then Exit Sub
    SKW_FsWhat Split("styles|tstyles|tables|sel", "|")(cboWhat.ListIndex)
    lblStatus.Caption = ""
    ShowRows
    ShowBoxes
End Sub

Private Sub lstStyles_Change()
    Dim i As Long
    If mBusy Then Exit Sub
    For i = 0 To lstStyles.ListCount - 1
        SKW_FsTick CLng(lstStyles.List(i, 0)), lstStyles.Selected(i)
    Next
    Picked
End Sub

Private Sub btnTick_Click()
    SKW_FsTickAll
    ShowRows
    Picked
End Sub

' The ticks changed: the boxes not changed by hand follow the ticked styles.
Private Sub Picked()
    lblStatus.Caption = ""
    SKW_FsFill
    SKW_FsCount
    ShowBoxes
End Sub

Private Sub SetOn(ByVal prop As String, ByVal yes As Boolean)
    If mBusy Then Exit Sub
    SKW_FsSetOn prop, yes
    lblStatus.Caption = ""
    SKW_FsCount
    ShowSays
End Sub

Private Sub chkFont_Click()
    SetOn "font", chkFont.Value
End Sub

Private Sub chkSize_Click()
    SetOn "size", chkSize.Value
End Sub

Private Sub chkLines_Click()
    SetOn "lines", chkLines.Value
End Sub

Private Sub chkHand_Click()
    If mBusy Then Exit Sub
    SKW_FsSetHand chkHand.Value
    SKW_FsCount
    ShowSays
End Sub

' A value picked or typed: its line is ticked, since that is what the person is setting.
Private Sub SetBox(ByVal prop As String, ByVal v As String)
    If mBusy Then Exit Sub
    SKW_FsSetBox prop, v
    SKW_FsSetOn prop, True
    lblStatus.Caption = ""
    SKW_FsCount
    mBusy = True
    chkFont.Value = SKW_FsOn("font"): chkSize.Value = SKW_FsOn("size"): chkLines.Value = SKW_FsOn("lines")
    ShowSays
    mBusy = False
End Sub

Private Sub cboFont_Change()
    SetBox "font", cboFont.Text
End Sub

Private Sub cboSize_Change()
    SetBox "size", cboSize.Text
End Sub

Private Sub cboLines_Change()
    SetBox "lines", cboLines.Text
End Sub

Private Sub btnAgain_Click()
    lblStatus.Caption = SKW_FsAgain()
    ShowRows
    ShowBoxes
End Sub

Private Sub btnChange_Click()
    Dim msg As String
    msg = SKW_FsChange()
    ShowRows
    ShowBoxes
    lblStatus.Caption = msg
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long, n As Long
    For i = 0 To lstStyles.ListCount - 1
        If lstStyles.Selected(i) Then n = n + 1
    Next
    TestState = "what=" & cboWhat.Text & " | styles=" & lstStyles.ListCount & " ticked=" & n & " | font=" & chkFont.Value & "/" & cboFont.Text & "/" & lblFont.Caption & _
        " | size=" & chkSize.Value & "/" & cboSize.Text & "/" & lblSize.Caption & " | lines=" & chkLines.Value & "/" & cboLines.Text & "/" & lblLines.Caption & _
        " | head=" & lblHead.Caption & " | note=" & lblNote.Caption & " | change=" & btnChange.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "what:N", "row:NAME", "all", "hand", "font:V", "size:V", "lines:V", "onfont", "onsize", "onlines", "again", "change".
Public Function TestPress(ByVal what As String) As String
    Dim i As Long, v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "what": cboWhat.ListIndex = CLng(v)
        Case "row"
            For i = 0 To lstStyles.ListCount - 1
                If lstStyles.List(i, 1) = v Then lstStyles.Selected(i) = Not lstStyles.Selected(i)
            Next
        Case "all": btnTick_Click
        Case "hand": chkHand.Value = Not chkHand.Value
        Case "font": cboFont.Text = v
        Case "size": cboSize.Text = v
        Case "lines": cboLines.Text = v
        Case "onfont": chkFont.Value = Not chkFont.Value
        Case "onsize": chkSize.Value = Not chkSize.Value
        Case "onlines": chkLines.Value = Not chkLines.Value
        Case "again": btnAgain_Click
        Case "change": btnChange_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
