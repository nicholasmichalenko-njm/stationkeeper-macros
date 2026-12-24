' =====================================================================
' Stationkeeper Tools: Save Part as a New Document (1.64.0, WM-5). Pick the page, the selected text or each Heading 1
' section; the bold line says what will be saved. The work is in SKW_SavePart; the controls are built in code, so this
' form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents optPage As MSForms.OptionButton
Private WithEvents optSel As MSForms.OptionButton
Private WithEvents optHeads As MSForms.OptionButton
Private WithEvents btnAgain As MSForms.CommandButton
Private WithEvents btnSave As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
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

Private Function AddOpt(ByVal nm As String, ByVal cap As String, ByVal t As Single) As MSForms.OptionButton
    Dim c As MSForms.OptionButton
    Set c = AddCtl("Forms.OptionButton.1", nm, 10, t, 300, 18)
    c.Caption = cap
    c.BackStyle = 0
    Set AddOpt = c
End Function

Private Function WhatNow() As String
    WhatNow = IIf(optPage.Value, "page", IIf(optSel.Value, "selection", "heads"))
End Function

Private Sub UserForm_Initialize()
    mBusy = True
    Me.Caption = "Save Part as a New Document"
    Me.Width = 430
    Me.Height = 256
    Me.BackColor = &HFFFFFF
    Set optPage = AddOpt("optPage", "The page the cursor is on", 10)
    Set optSel = AddOpt("optSel", "The selected text", 30)
    Set optHeads = AddOpt("optHeads", "Each Heading 1 section, as its own document", 50)
    optPage.Value = True
    Set lblHead = AddLabel("lblHead", "", 10, 78, 394, 40)
    lblHead.Font.Bold = True
    Set lblStatus = AddLabel("lblStatus", "", 10, 120, 394, 42)
    Set btnAgain = AddBtn("btnAgain", "Look again", 172, 166, 82, "Reads the cursor and the selection again")
    Set btnSave = AddBtn("btnSave", "Save", 262, 166, 70, "Saves a copy with the rest taken out; the open document is not changed")
    Set btnClose = AddBtn("btnClose", "Close", 340, 166, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Save Part as a New Document", "Stationkeeper Tools   |   the open document is not changed   |   " & SKW_VERSION, "btnSave"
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
    lblHead.Caption = SKW_SpHead(WhatNow())
    btnSave.Enabled = SKW_SpCan(WhatNow())
End Sub

Private Sub optPage_Click()
    ShowSays
End Sub

Private Sub optSel_Click()
    ShowSays
End Sub

Private Sub optHeads_Click()
    ShowSays
End Sub

Private Sub btnAgain_Click()
    ShowSays
End Sub

Private Sub btnSave_Click()
    lblStatus.Caption = SKW_SpSave(WhatNow())
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    TestState = "what=" & WhatNow() & " | head=" & lblHead.Caption & " | save=" & btnSave.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "page", "selection", "heads", "again", "save".
Public Function TestPress(ByVal what As String) As String
    Select Case what
        Case "page": optPage.Value = True
        Case "selection": optSel.Value = True
        Case "heads": optHeads.Value = True
        Case "again": btnAgain_Click
        Case "save": btnSave_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
