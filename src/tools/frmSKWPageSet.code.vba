' =====================================================================
' Stationkeeper Tools: Page Setup (1.61.0, WM-2). It stays open beside the document. Tick the sections, then what to set.
' Each box is filled with the effort's or the Global value and says which; a value typed here is for this document only.
' The bold line says what Change will do. Landscape Here works on the selection. The work is in SKW_PageSet; the controls
' are built in code, so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents lstSec As MSForms.ListBox
Private WithEvents btnTick As MSForms.CommandButton
Private WithEvents btnLand As MSForms.CommandButton
Private WithEvents chk1 As MSForms.CheckBox
Private WithEvents chk2 As MSForms.CheckBox
Private WithEvents chk3 As MSForms.CheckBox
Private WithEvents chk4 As MSForms.CheckBox
Private WithEvents chk5 As MSForms.CheckBox
Private WithEvents chk6 As MSForms.CheckBox
Private WithEvents txt1 As MSForms.TextBox
Private WithEvents txt2 As MSForms.TextBox
Private WithEvents txt3 As MSForms.TextBox
Private WithEvents txt4 As MSForms.TextBox
Private WithEvents txt5 As MSForms.TextBox
Private WithEvents txt6 As MSForms.TextBox
Private WithEvents cboTurn As MSForms.ComboBox
Private WithEvents cboLines As MSForms.ComboBox
Private WithEvents chkFirst As MSForms.CheckBox
Private WithEvents chkFit As MSForms.CheckBox
Private WithEvents btnAgain As MSForms.CommandButton
Private WithEvents btnChange As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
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

Private Function BoxOf(ByVal i As Long) As String
    BoxOf = Split("margin top|margin bottom|margin left|margin right|header distance|footer distance", "|")(i - 1)
End Function

Private Sub UserForm_Initialize()
    Dim c As MSForms.Label, i As Long, cap As Variant, x As Single, y As Single, v As Variant
    mBusy = True
    Me.Caption = "Page Setup"
    Me.Width = 580
    Me.Height = 500
    Me.BackColor = &HFFFFFF
    x = 26
    For Each v In Array("Section|58", "Starts|46", "Paper (in)|130", "Margins: top, bottom, left, right|160", "Header, footer|80", "Lines|50")
        Set c = AddLabel("lblH" & x, Split(v, "|")(0), x, 8, Val(Split(v, "|")(1)) + 10, 14)
        c.Font.Bold = True
        x = x + Val(Split(v, "|")(1))
    Next
    Set lstSec = AddCtl("Forms.ListBox.1", "lstSec", 10, 24, 544, 110)
    lstSec.ColumnCount = 6
    lstSec.ColumnWidths = "44 pt;46 pt;130 pt;160 pt;80 pt;50 pt"
    lstSec.ListStyle = fmListStyleOption
    lstSec.MultiSelect = fmMultiSelectMulti
    Set btnTick = AddBtn("btnTick", "Tick all", 10, 140, 70, "Ticks every section, or clears them when all are ticked")
    Set btnLand = AddBtn("btnLand", "Landscape here", 446, 140, 108, "Makes the selected pages, or the table the cursor is in, a landscape section with headers and footers that fit")
    i = 0
    For Each cap In Array("Top margin", "Bottom margin", "Left margin", "Right margin", "Header distance", "Footer distance")
        i = i + 1
        y = 174 + (i - 1) * 22
        AddCheck "chk" & i, CStr(cap), 10, y, 108
        AddCtl "Forms.TextBox.1", "txt" & i, 120, y, 50, 18
        AddLabel "lbl" & i, "", 180, y + 3, 170, 14
    Next
    Set chk1 = Me.Controls("chk1"): Set chk2 = Me.Controls("chk2"): Set chk3 = Me.Controls("chk3")
    Set chk4 = Me.Controls("chk4"): Set chk5 = Me.Controls("chk5"): Set chk6 = Me.Controls("chk6")
    Set txt1 = Me.Controls("txt1"): Set txt2 = Me.Controls("txt2"): Set txt3 = Me.Controls("txt3")
    Set txt4 = Me.Controls("txt4"): Set txt5 = Me.Controls("txt5"): Set txt6 = Me.Controls("txt6")
    Set c = AddLabel("lblTurn", "Paper direction", 360, 177, 80, 14)
    Set cboTurn = AddCtl("Forms.ComboBox.1", "cboTurn", 444, 174, 110, 20)
    cboTurn.Style = fmStyleDropDownList
    For Each v In Array("Leave as it is", "Portrait", "Landscape")
        cboTurn.AddItem v
    Next
    cboTurn.ListIndex = 0
    Set c = AddLabel("lblLn", "Line numbers", 360, 203, 80, 14)
    Set cboLines = AddCtl("Forms.ComboBox.1", "cboLines", 444, 200, 110, 20)
    cboLines.Style = fmStyleDropDownList
    For Each v In Array("Leave as they are", "From 1 on each page", "Through the document", "None")
        cboLines.AddItem v
    Next
    cboLines.ListIndex = 0
    cboLines.ListWidth = 140
    Set chkFirst = AddCheck("chkFirst", "No line numbers on page 1", 444, 222, 130)
    chkFirst.Caption = "Not on page 1"
    Set chkFit = AddCheck("chkFit", "Fit headers and footers to the text", 360, 246, 194)
    chkFit.ControlTipText = "Tables in headers and footers take the text's width, and the middle and right tab stops move to its middle and edge"
    Set lblHead = AddLabel("lblHead", "", 10, 312, 544, 28)
    lblHead.Font.Bold = True
    Set lblNote = AddLabel("lblNote", "", 10, 342, 544, 28)
    lblNote.ForeColor = RGB(150, 80, 0)
    Set lblStatus = AddLabel("lblStatus", "", 10, 372, 544, 28)
    Set btnAgain = AddBtn("btnAgain", "Count again", 312, 406, 90, "Reads the document again; changes nothing")
    Set btnChange = AddBtn("btnChange", "Change", 410, 406, 72, "Makes the change the bold line tells; one Ctrl+Z puts it back")
    Set btnClose = AddBtn("btnClose", "Close", 490, 406, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Page Setup", "Stationkeeper Tools   |   one Ctrl+Z puts it back   |   " & SKW_VERSION, "btnChange"
    mBusy = False
    ShowRows
    ShowBoxes
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Private Sub ShowRows()
    Dim a As Variant, b As Variant, n As Long, j As Long
    mBusy = True
    lstSec.Clear
    For Each a In Split(SKW_PsRows(), vbLf)
        If Len(a) > 0 Then
            b = Split(a, "|")
            lstSec.AddItem b(0)
            For j = 1 To 5
                lstSec.List(n, j) = b(j)
            Next
            lstSec.Selected(n) = (b(6) = "1")
            n = n + 1
        End If
    Next
    mBusy = False
End Sub

Private Sub ShowBoxes()
    Dim i As Long
    mBusy = True
    For i = 1 To 6
        Me.Controls("chk" & i).Value = SKW_PsOn(BoxOf(i))
        If Me.Controls("txt" & i).Text <> SKW_PsBox(BoxOf(i)) Then Me.Controls("txt" & i).Text = SKW_PsBox(BoxOf(i))
    Next
    ShowSays
    mBusy = False
End Sub

Private Sub ShowSays()
    Dim i As Long
    For i = 1 To 6
        Me.Controls("lbl" & i).Caption = SKW_PsSays(BoxOf(i))
    Next
    chkFirst.Enabled = (cboLines.ListIndex = 1 Or cboLines.ListIndex = 2)
    lblHead.Caption = SKW_PsHead()
    lblNote.Caption = SKW_PsNote()
    btnChange.Enabled = Len(SKW_PsWrong()) = 0 And SKW_PsWill() > 0
End Sub

Private Sub lstSec_Change()
    Dim i As Long
    If mBusy Then Exit Sub
    For i = 0 To lstSec.ListCount - 1
        SKW_PsTick CLng(lstSec.List(i, 0)), lstSec.Selected(i)
    Next
    Counted
End Sub

Private Sub btnTick_Click()
    SKW_PsTickAll
    ShowRows
    Counted
End Sub

Private Sub Counted()
    lblStatus.Caption = ""
    SKW_PsCount
    mBusy = True
    ShowSays
    mBusy = False
End Sub

Private Sub Ticked(ByVal i As Long)
    If mBusy Then Exit Sub
    SKW_PsSetOn BoxOf(i), Me.Controls("chk" & i).Value
    Counted
End Sub

' A value typed: its line is ticked, since that is what the person is setting.
Private Sub Typed(ByVal i As Long)
    If mBusy Then Exit Sub
    SKW_PsSetBox BoxOf(i), Me.Controls("txt" & i).Text
    SKW_PsSetOn BoxOf(i), True
    mBusy = True
    Me.Controls("chk" & i).Value = True
    mBusy = False
    Counted
End Sub

Private Sub chk1_Click()
    Ticked 1
End Sub
Private Sub chk2_Click()
    Ticked 2
End Sub
Private Sub chk3_Click()
    Ticked 3
End Sub
Private Sub chk4_Click()
    Ticked 4
End Sub
Private Sub chk5_Click()
    Ticked 5
End Sub
Private Sub chk6_Click()
    Ticked 6
End Sub
Private Sub txt1_Change()
    Typed 1
End Sub
Private Sub txt2_Change()
    Typed 2
End Sub
Private Sub txt3_Change()
    Typed 3
End Sub
Private Sub txt4_Change()
    Typed 4
End Sub
Private Sub txt5_Change()
    Typed 5
End Sub
Private Sub txt6_Change()
    Typed 6
End Sub

Private Sub Chosen()
    If mBusy Then Exit Sub
    SKW_PsChoose CStr(Split("|portrait|landscape", "|")(cboTurn.ListIndex)), CStr(Split("|page|on|none", "|")(cboLines.ListIndex)), chkFirst.Value, chkFit.Value
    Counted
End Sub

Private Sub cboTurn_Change()
    Chosen
End Sub

Private Sub cboLines_Change()
    Chosen
End Sub

Private Sub chkFirst_Click()
    Chosen
End Sub

Private Sub chkFit_Click()
    Chosen
End Sub

Private Sub btnLand_Click()
    Dim msg As String
    msg = SKW_PsLandscape()
    ShowRows
    ShowBoxes
    lblStatus.Caption = msg
End Sub

Private Sub btnAgain_Click()
    Dim msg As String
    msg = SKW_PsAgain()
    ShowRows
    ShowBoxes
    lblStatus.Caption = msg
End Sub

Private Sub btnChange_Click()
    Dim msg As String
    msg = SKW_PsChange()
    ShowRows
    ShowBoxes
    lblStatus.Caption = msg
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long, s As String
    For i = 0 To lstSec.ListCount - 1
        s = s & "[" & IIf(lstSec.Selected(i), "x ", "") & lstSec.List(i, 0) & "/" & lstSec.List(i, 2) & "/" & lstSec.List(i, 3) & "/" & lstSec.List(i, 4) & "/" & lstSec.List(i, 5) & "]"
    Next
    s = "secs=" & s & " |"
    For i = 1 To 6
        s = s & " " & Me.Controls("chk" & i).Value & "/" & Me.Controls("txt" & i).Text & "/" & Me.Controls("lbl" & i).Caption & ";"
    Next
    TestState = s & " | turn=" & cboTurn.Text & " lines=" & cboLines.Text & " first=" & chkFirst.Value & " fit=" & chkFit.Value & _
        " | head=" & lblHead.Caption & " | note=" & lblNote.Caption & " | change=" & btnChange.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "sec:N" (tick section N), "all", "on:N", "box:N=V", "turn:N", "lines:N", "first", "fit", "land", "again", "change".
Public Function TestPress(ByVal what As String) As String
    Dim v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "sec": lstSec.Selected(CLng(v) - 1) = Not lstSec.Selected(CLng(v) - 1)
        Case "all": btnTick_Click
        Case "on": Me.Controls("chk" & v).Value = Not Me.Controls("chk" & v).Value
        Case "box": Me.Controls("txt" & Left$(v, 1)).Text = Mid$(v, 3)
        Case "turn": cboTurn.ListIndex = CLng(v)
        Case "lines": cboLines.ListIndex = CLng(v)
        Case "first": chkFirst.Value = Not chkFirst.Value
        Case "fit": chkFit.Value = Not chkFit.Value
        Case "land": btnLand_Click
        Case "again": btnAgain_Click
        Case "change": btnChange_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
