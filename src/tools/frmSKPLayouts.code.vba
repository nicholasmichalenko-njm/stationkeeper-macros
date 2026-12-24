' =====================================================================
' Stationkeeper Tools: Deck Layouts (1.65.0, WM-6). Every layout of the open deck with its master and how many slides use
' it. Tick layouts no slide uses to take them out; pick one under Give the Layout to move slides onto it. The work is in
' SKP_Layouts; the controls are built in code, so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents lstLay As MSForms.ListBox
Private WithEvents btnTick As MSForms.CommandButton
Private WithEvents cboGive As MSForms.ComboBox
Private WithEvents cboWhich As MSForms.ComboBox
Private WithEvents cboOn As MSForms.ComboBox
Private WithEvents txtNums As MSForms.TextBox
Private WithEvents btnAgain As MSForms.CommandButton
Private WithEvents btnChange As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblTotals As MSForms.Label
Private lblHead As MSForms.Label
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
    Me.Caption = "Deck Layouts"
    Me.Width = 520
    Me.Height = 420
    Me.BackColor = &HFFFFFF
    Set lblTotals = AddLabel("lblTotals", "", 10, 8, 484, 14)
    Set c = AddLabel("lblH1", "Layout", 28, 28, 200, 14): c.Font.Bold = True
    Set c = AddLabel("lblH2", "Master", 246, 28, 160, 14): c.Font.Bold = True
    Set c = AddLabel("lblH3", "Slides", 426, 28, 60, 14): c.Font.Bold = True
    Set lstLay = AddCtl("Forms.ListBox.1", "lstLay", 10, 44, 484, 156)
    lstLay.ColumnCount = 4
    lstLay.ColumnWidths = "0 pt;218 pt;180 pt;50 pt"
    lstLay.ListStyle = fmListStyleOption
    lstLay.MultiSelect = fmMultiSelectMulti
    Set btnTick = AddBtn("btnTick", "Tick the unused", 10, 206, 100, "Ticks every layout no slide uses, or clears them when all are ticked")
    Set c = AddLabel("lblGive", "Give the layout", 10, 241, 80, 14): c.Font.Bold = True
    Set cboGive = AddCtl("Forms.ComboBox.1", "cboGive", 94, 238, 180, 20)
    cboGive.Style = fmStyleDropDownList
    Set c = AddLabel("lblTo", "to", 280, 241, 14, 14)
    Set cboWhich = AddCtl("Forms.ComboBox.1", "cboWhich", 296, 238, 198, 20)
    cboWhich.Style = fmStyleDropDownList
    For Each v In Array("All slides", "The slides that have the layout", "Slides by number")
        cboWhich.AddItem v
    Next
    cboWhich.ListIndex = 0
    Set cboOn = AddCtl("Forms.ComboBox.1", "cboOn", 296, 262, 198, 20)
    cboOn.Style = fmStyleDropDownList
    Set txtNums = AddCtl("Forms.TextBox.1", "txtNums", 296, 262, 198, 18)
    txtNums.ControlTipText = "Such as 1-3, 7"
    Set lblHead = AddLabel("lblHead", "", 10, 288, 484, 14)
    lblHead.Font.Bold = True
    Set lblStatus = AddLabel("lblStatus", "", 10, 304, 484, 28)
    Set btnAgain = AddBtn("btnAgain", "Count again", 214, 334, 90, "Reads the deck again; changes nothing")
    Set btnChange = AddBtn("btnChange", "Make the changes", 312, 334, 110, "Makes a copy beside the deck and changes that; your deck is not changed")
    Set btnClose = AddBtn("btnClose", "Close", 430, 334, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Deck Layouts", "Stationkeeper Tools   |   your deck is not changed   |   " & SKW_VERSION, "btnChange"
    mBusy = False
    ShowAll
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Private Sub ShowAll()
    Dim a As Variant, b As Variant
    mBusy = True
    lblTotals.Caption = SKP_LyTotals()
    cboGive.Clear
    cboOn.Clear
    cboGive.AddItem "(leave as they are)"
    For Each a In Split(SKP_LyRows(), vbLf)
        If Len(a) > 0 Then
            b = Split(a, "|")
            cboGive.AddItem b(0) & ". " & b(1)
            cboOn.AddItem b(0) & ". " & b(1)
        End If
    Next
    cboGive.ListIndex = 0
    If cboOn.ListCount > 0 Then cboOn.ListIndex = 0
    ShowRows
    ShowSays
End Sub

Private Sub ShowRows()
    Dim a As Variant, b As Variant, n As Long
    mBusy = True
    lstLay.Clear
    For Each a In Split(SKP_LyRows(), vbLf)
        If Len(a) > 0 Then
            b = Split(a, "|")
            lstLay.AddItem b(0)
            lstLay.List(n, 1) = b(1)
            lstLay.List(n, 2) = b(2)
            lstLay.List(n, 3) = b(3)
            lstLay.Selected(n) = (b(4) = "1")
            n = n + 1
        End If
    Next
    mBusy = False
End Sub

Private Function WhichNow() As String
    Select Case cboWhich.ListIndex
        Case 0: WhichNow = "all"
        Case 1: WhichNow = "on:" & (cboOn.ListIndex + 1)
        Case Else: WhichNow = txtNums.Text
    End Select
End Function

Private Sub ShowSays()
    mBusy = True
    cboWhich.Enabled = cboGive.ListIndex > 0
    cboOn.Visible = (cboWhich.ListIndex = 1)
    txtNums.Visible = (cboWhich.ListIndex = 2)
    lblHead.Caption = SKP_LyHead(cboGive.ListIndex, WhichNow())
    btnChange.Enabled = SKP_LyWill(cboGive.ListIndex, WhichNow()) > 0
    mBusy = False
End Sub

Private Sub lstLay_Change()
    Dim i As Long, no As Boolean
    If mBusy Then Exit Sub
    lblStatus.Caption = ""
    For i = 0 To lstLay.ListCount - 1
        If Not SKP_LyTick(i + 1, lstLay.Selected(i)) Then no = True
    Next
    If no Then
        ShowRows
        lblStatus.Caption = "Slides use that layout, so it stays. Give them another one first."
    End If
    ShowSays
End Sub

Private Sub btnTick_Click()
    SKP_LyTickIdle
    ShowRows
    ShowSays
End Sub

Private Sub cboGive_Change()
    If Not mBusy Then ShowSays
End Sub

Private Sub cboWhich_Change()
    If Not mBusy Then ShowSays
End Sub

Private Sub cboOn_Change()
    If Not mBusy Then ShowSays
End Sub

Private Sub txtNums_Change()
    If Not mBusy Then ShowSays
End Sub

Private Sub btnAgain_Click()
    Dim msg As String
    msg = SKP_LyOpen()
    ShowAll
    lblStatus.Caption = IIf(Len(msg) > 0, msg, "Counted again.")
End Sub

Private Sub btnChange_Click()
    Dim msg As String
    msg = SKP_LyChange(cboGive.ListIndex, WhichNow())
    ShowRows
    ShowSays
    lblTotals.Caption = SKP_LyTotals()
    lblStatus.Caption = msg
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long, s As String
    For i = 0 To lstLay.ListCount - 1
        s = s & "[" & IIf(lstLay.Selected(i), "x ", "") & lstLay.List(i, 1) & "/" & lstLay.List(i, 2) & "/" & lstLay.List(i, 3) & "]"
    Next
    TestState = lblTotals.Caption & " | " & s & " | give=" & cboGive.Text & " to=" & WhichNow() & " | head=" & lblHead.Caption & " | change=" & btnChange.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "row:N" (tick row N from 0), "unused", "give:N", "which:N", "on:N", "nums:V", "again", "change".
Public Function TestPress(ByVal what As String) As String
    Dim v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "row": lstLay.Selected(CLng(v)) = Not lstLay.Selected(CLng(v))
        Case "unused": btnTick_Click
        Case "give": cboGive.ListIndex = CLng(v)
        Case "which": cboWhich.ListIndex = CLng(v)
        Case "on": cboOn.ListIndex = CLng(v)
        Case "nums": txtNums.Text = v
        Case "again": btnAgain_Click
        Case "change": btnChange_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
