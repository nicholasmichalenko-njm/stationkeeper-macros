' =====================================================================
' Stationkeeper Tools: Insert Cross-reference (1.67.0, RF-2). It stays open beside the document. Pick what to refer to, then the
' one, with or without its page, the first and the last, or the ones in a list; the bold line shows the words before they go in. The work is in
' SKW_RefRange; the controls are built in code, so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents cboKind As MSForms.ComboBox
Private WithEvents optOne As MSForms.OptionButton
Private WithEvents chkPage As MSForms.CheckBox
Private WithEvents optRange As MSForms.OptionButton
Private WithEvents optList As MSForms.OptionButton
Private WithEvents cboFirst As MSForms.ComboBox
Private WithEvents cboLast As MSForms.ComboBox
Private WithEvents lstPick As MSForms.ListBox
Private WithEvents btnInsert As MSForms.CommandButton
Private WithEvents btnAgain As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblFirst As MSForms.Label
Private lblLast As MSForms.Label
Private lblSays As MSForms.Label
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

Private Function AddOpt(ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single) As MSForms.OptionButton
    Dim c As MSForms.OptionButton
    Set c = AddCtl("Forms.OptionButton.1", nm, l, t, w, 18)
    c.Caption = cap
    c.BackStyle = 0
    Set AddOpt = c
End Function

Private Function AddPick(ByVal nm As String, ByVal l As Single, ByVal t As Single, ByVal w As Single) As MSForms.ComboBox
    Dim c As MSForms.ComboBox
    Set c = AddCtl("Forms.ComboBox.1", nm, l, t, w, 20)
    c.Style = fmStyleDropDownList
    Set AddPick = c
End Function

Private Sub UserForm_Initialize()
    Dim c As MSForms.Label
    mBusy = True
    Me.Caption = "Insert Cross-reference"
    Me.Width = 430
    Me.Height = 340
    Me.BackColor = &HFFFFFF
    Set c = AddLabel("lblKind", "Refer to", 10, 13, 50, 14)
    Set cboKind = AddPick("cboKind", 64, 10, 110)
    Set optOne = AddOpt("optOne", "One", 188, 11, 48)
    Set optRange = AddOpt("optRange", "First through last", 240, 11, 106)
    Set optList = AddOpt("optList", "A list", 350, 11, 56)
    optRange.Value = False
    optList.Value = False
    optOne.Value = True
    Set lblFirst = AddLabel("lblFirst", "Which one?", 10, 45, 54, 14)
    Set cboFirst = AddPick("cboFirst", 64, 42, 340)
    Set lblLast = AddLabel("lblLast", "Last", 10, 73, 50, 14)
    Set cboLast = AddPick("cboLast", 64, 70, 340)
    Set chkPage = AddCtl("Forms.CheckBox.1", "chkPage", 64, 68, 200, 18)
    chkPage.Caption = "Add its page"
    chkPage.BackStyle = 0
    chkPage.Value = False
    Set lstPick = AddCtl("Forms.ListBox.1", "lstPick", 10, 40, 394, 120)
    lstPick.MultiSelect = fmMultiSelectMulti
    lstPick.ListStyle = fmListStyleOption
    Set lblSays = AddLabel("lblSays", "", 10, 168, 394, 28)
    lblSays.Font.Bold = True
    Set lblStatus = AddLabel("lblStatus", "", 10, 200, 394, 40)
    Set btnAgain = AddBtn("btnAgain", "Read again", 172, 246, 80, "Reads the captions again after the document changed; changes nothing")
    Set btnInsert = AddBtn("btnInsert", "Insert", 262, 246, 70, "Puts it at the cursor; one Ctrl+Z takes it out")
    Set btnClose = AddBtn("btnClose", "Close", 340, 246, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Insert Cross-reference", "Stationkeeper Tools   |   one Ctrl+Z takes it out   |   " & SKW_VERSION, "btnInsert"
    FillKinds
    mBusy = False
    FillPicks
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Private Sub FillKinds()
    Dim v As Variant, i As Long, was As String
    was = cboKind.Text
    cboKind.Clear
    For Each v In Split(SKW_RgKinds(), "|")
        cboKind.AddItem v
        If v = was Then i = cboKind.ListCount - 1
    Next
    If cboKind.ListCount > 0 Then cboKind.ListIndex = i
End Sub

Private Sub FillPicks()
    Dim v As Variant
    If mBusy Then Exit Sub
    mBusy = True
    cboFirst.Clear: cboLast.Clear: lstPick.Clear
    For Each v In Split(SKW_RgChoices(cboKind.Text), vbCr)
        cboFirst.AddItem v: cboLast.AddItem v: lstPick.AddItem v
    Next
    If cboFirst.ListCount > 0 Then cboFirst.ListIndex = 0: cboLast.ListIndex = cboLast.ListCount - 1
    mBusy = False
    ShowSays
End Sub

Private Function HowNow() As String
    If optList.Value Then
        HowNow = "list"
    ElseIf optRange.Value Then
        HowNow = "range"
    Else
        HowNow = IIf(chkPage.Value, "page", "one")
    End If
End Function

Private Function PicksNow() As String
    Dim i As Long
    If optList.Value Then
        For i = 0 To lstPick.ListCount - 1
            If lstPick.Selected(i) Then PicksNow = PicksNow & "|" & (i + 1)
        Next
        PicksNow = Mid$(PicksNow, 2)
    Else
        PicksNow = CStr(cboFirst.ListIndex + 1)
        If optRange.Value Then PicksNow = PicksNow & "|" & (cboLast.ListIndex + 1)
    End If
End Function

Private Sub ShowSays()
    If mBusy Then Exit Sub
    lblFirst.Caption = IIf(optRange.Value, "First", "Which one?")
    lblFirst.Visible = Not optList.Value: cboFirst.Visible = Not optList.Value
    lblLast.Visible = optRange.Value: cboLast.Visible = optRange.Value
    chkPage.Visible = Not optRange.Value And Not optList.Value
    lstPick.Visible = optList.Value
    lblStatus.Caption = ""
    lblSays.Caption = SKW_RgSays(cboKind.Text, HowNow(), PicksNow())
    btnInsert.Enabled = SKW_RgCan(cboKind.Text, HowNow(), PicksNow())
End Sub

Private Sub cboKind_Change()
    FillPicks
End Sub

Private Sub optOne_Click()
    ShowSays
End Sub

Private Sub chkPage_Click()
    ShowSays
End Sub

Private Sub optRange_Click()
    ShowSays
End Sub

Private Sub optList_Click()
    ShowSays
End Sub

Private Sub cboFirst_Change()
    ShowSays
End Sub

Private Sub cboLast_Change()
    ShowSays
End Sub

Private Sub lstPick_Change()
    ShowSays
End Sub

Private Sub btnAgain_Click()
    Dim s As String
    s = SKW_RgOpen()
    mBusy = True
    FillKinds
    mBusy = False
    FillPicks
    lblStatus.Caption = IIf(Len(s) > 0, s, "Read again.")
End Sub

Private Sub btnInsert_Click()
    lblStatus.Caption = SKW_RgPut(cboKind.Text, HowNow(), PicksNow())
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    TestState = "kind=" & cboKind.Text & " how=" & HowNow() & " picks=" & PicksNow() & " | says=" & lblSays.Caption & " | insert=" & btnInsert.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "kind:N", "first:N", "last:N", "tick:N" (all from 0), "one", "page" (on or off), "range", "list", "again", "insert".
Public Function TestPress(ByVal what As String) As String
    Dim v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "kind": cboKind.ListIndex = CLng(v)
        Case "first": cboFirst.ListIndex = CLng(v)
        Case "last": cboLast.ListIndex = CLng(v)
        Case "tick": lstPick.Selected(CLng(v)) = Not lstPick.Selected(CLng(v))
        Case "one": optOne.Value = True
        Case "page": chkPage.Value = Not chkPage.Value
        Case "range": optRange.Value = True
        Case "list": optList.Value = True
        Case "again": btnAgain_Click
        Case "insert": btnInsert_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
