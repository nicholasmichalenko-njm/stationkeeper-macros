' =====================================================================
' Stationkeeper Tools: Restart List Numbering (1.65.0, WM-6). It stays open beside the document. The bold line says what
' Restart will do; the lower part puts a number inside a line of text. The work is in SKW_ListRef; the controls are built
' in code, so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents optHere As MSForms.OptionButton
Private WithEvents optHeads As MSForms.OptionButton
Private WithEvents cboLevel As MSForms.ComboBox
Private WithEvents btnAgain As MSForms.CommandButton
Private WithEvents btnRestart As MSForms.CommandButton
Private WithEvents btnInsert As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private cboLook As MSForms.ComboBox
Private chkFirst As MSForms.CheckBox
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

Private Function AddOpt(ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single) As MSForms.OptionButton
    Dim c As MSForms.OptionButton
    Set c = AddCtl("Forms.OptionButton.1", nm, l, t, w, 18)
    c.Caption = cap
    c.BackStyle = 0
    Set AddOpt = c
End Function

Private Function WhereNow() As String
    If optHere.Value Then WhereNow = "here" Else WhereNow = CStr(cboLevel.ListIndex + 1)
End Function

Private Sub UserForm_Initialize()
    Dim i As Long, v As Variant, c As MSForms.Label
    mBusy = True
    Me.Caption = "Restart List Numbering"
    Me.Width = 430
    Me.Height = 296
    Me.BackColor = &HFFFFFF
    Set optHere = AddOpt("optHere", "At the paragraph the cursor is in", 10, 10, 260)
    Set optHeads = AddOpt("optHeads", "After every heading of level", 10, 32, 154)
    Set cboLevel = AddCtl("Forms.ComboBox.1", "cboLevel", 168, 31, 44, 20)
    cboLevel.Style = fmStyleDropDownList
    For i = 1 To 9
        cboLevel.AddItem CStr(i)
    Next
    cboLevel.ListIndex = 0
    optHere.Value = True
    Set lblHead = AddLabel("lblHead", "", 10, 58, 394, 28)
    lblHead.Font.Bold = True
    Set btnAgain = AddBtn("btnAgain", "Look again", 246, 90, 80, "Reads the cursor's place again; changes nothing")
    Set btnRestart = AddBtn("btnRestart", "Restart", 334, 90, 70, "Starts the numbering again; one Ctrl+Z puts it back")
    Set c = AddLabel("lblIn", "A number inside a line", 10, 129, 110, 14)
    c.Font.Bold = True
    Set cboLook = AddCtl("Forms.ComboBox.1", "cboLook", 124, 126, 84, 20)
    cboLook.Style = fmStyleDropDownList
    For Each v In Split(SKW_LnLooks(), "|")
        cboLook.AddItem Split(v, "=")(0)
    Next
    cboLook.ListIndex = 1
    Set chkFirst = AddCheck("chkFirst", "Start at the first", 216, 127, 106)
    Set btnInsert = AddBtn("btnInsert", "Insert", 334, 124, 70, "Puts a number that counts by itself at the cursor")
    Set lblStatus = AddLabel("lblStatus", "", 10, 160, 394, 40)
    Set btnClose = AddBtn("btnClose", "Close", 340, 204, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Restart List Numbering", "Stationkeeper Tools   |   one Ctrl+Z puts it back   |   " & SKW_VERSION, "btnRestart"
    mBusy = False
    ShowSays
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Private Sub ShowSays()
    If mBusy Then Exit Sub
    lblStatus.Caption = ""
    lblHead.Caption = SKW_LnHead(WhereNow())
    btnRestart.Enabled = SKW_LnCan(WhereNow())
End Sub

Private Sub optHere_Click()
    ShowSays
End Sub

Private Sub optHeads_Click()
    ShowSays
End Sub

Private Sub cboLevel_Change()
    If mBusy Then Exit Sub
    If optHeads.Value Then ShowSays Else optHeads.Value = True
End Sub

Private Sub btnAgain_Click()
    ShowSays
End Sub

' What Restart will do is read again first: the cursor may have moved since the bold line was written.
Private Sub btnRestart_Click()
    Dim s As String
    s = lblHead.Caption
    If SKW_LnHead(WhereNow()) <> s Then ShowSays: lblStatus.Caption = "The cursor or the document moved. Look at the bold line, then press Restart.": Exit Sub
    s = SKW_LnRestart(WhereNow())
    ShowSays
    lblStatus.Caption = s
End Sub

Private Sub btnInsert_Click()
    lblStatus.Caption = SKW_LnInsert(CLng(Split(Split(SKW_LnLooks(), "|")(cboLook.ListIndex), "=")(1)), chkFirst.Value)
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    TestState = "where=" & WhereNow() & " look=" & cboLook.Text & " first=" & chkFirst.Value & " | head=" & lblHead.Caption & " | restart=" & btnRestart.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "here", "heads", "level:N" (from 0), "look:N" (from 0), "first", "again", "restart", "insert".
Public Function TestPress(ByVal what As String) As String
    Dim v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "here": optHere.Value = True
        Case "heads": optHeads.Value = True
        Case "level": cboLevel.ListIndex = CLng(v)
        Case "look": cboLook.ListIndex = CLng(v)
        Case "first": chkFirst.Value = Not chkFirst.Value
        Case "again": btnAgain_Click
        Case "restart": btnRestart_Click
        Case "insert": btnInsert_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
