' =====================================================================
' Stationkeeper Tools: what Update Field Codes did (1.68.0, open item 272; his card 2026-12-24, "Yes, add the button"). Those left to
' look at come first. Choose Now opens the Cross-references window on them. The work is in SKW_Numbers; the controls are built in code.
' =====================================================================
Option Explicit

Private WithEvents lstRows As MSForms.ListBox
Private WithEvents btnChoose As MSForms.CommandButton
Private WithEvents btnReport As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblSaid As MSForms.Label
Private lblWords As MSForms.Label
Private lblStatus As MSForms.Label
Private mWhy() As String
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

Private Function AddLabel(ByVal nm As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As MSForms.Label
    Dim c As MSForms.Label
    Set c = AddCtl("Forms.Label.1", nm, l, t, w, h)
    c.Caption = ""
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

Private Sub UserForm_Initialize()
    Me.Caption = "Update Field Codes"
    Me.Width = 560
    Me.Height = 372
    Me.BackColor = &HFFFFFF
    Set lblSaid = AddLabel("lblSaid", 10, 8, 530, 88)
    Set lstRows = AddCtl("Forms.ListBox.1", "lstRows", 10, 100, 530, 118)
    lstRows.ColumnCount = 4
    lstRows.ColumnWidths = "58;128;60;260"
    Set lblWords = AddLabel("lblWords", 10, 224, 530, 56)
    Set lblStatus = AddLabel("lblStatus", 270, 306, 190, 24)
    Set btnChoose = AddBtn("btnChoose", "Choose Now", 10, 300, 96, "Opens Cross-references on the ones to look at, where you point each to the right place")
    Set btnReport = AddBtn("btnReport", "Make a Report", 114, 300, 104, "This list as a Word document")
    Set btnClose = AddBtn("btnClose", "Close", 476, 300, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Update Field Codes", "Stationkeeper Tools   |   one Ctrl+Z undoes it   |   " & SKW_VERSION, "btnChoose"
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Public Sub StartOn()
    Dim v As Variant, f As Variant, i As Long
    mBusy = True
    lblSaid.Caption = SKW_NmSaid()
    lblStatus.Caption = ""
    lstRows.Clear
    v = Split(SKW_NmRows(), vbCr)
    ReDim mWhy(0 To UBound(v))
    For i = 0 To UBound(v)
        f = Split(v(i), vbTab)
        lstRows.AddItem f(0)
        lstRows.List(i, 1) = f(1)
        lstRows.List(i, 2) = f(2)
        lstRows.List(i, 3) = f(3)
        mWhy(i) = f(3) & vbCr & f(4)
    Next
    btnChoose.Visible = (SKW_NmUnsure() > 0)
    lstRows.ListIndex = 0
    mBusy = False
    ShowRow
End Sub

Private Sub ShowRow()
    If mBusy Then Exit Sub
    If lstRows.ListIndex >= 0 Then lblWords.Caption = mWhy(lstRows.ListIndex)
End Sub

Private Sub lstRows_Click()
    ShowRow
End Sub

Private Sub btnChoose_Click()
    Dim s As String
    s = SKW_NmChoose()
    If Len(s) > 0 Then lblStatus.Caption = s Else Unload Me
End Sub

Private Sub btnReport_Click()
    lblStatus.Caption = SKW_NmReport()
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long
    TestState = "rows=" & lstRows.ListCount & " choose=" & btnChoose.Visible & " | said=" & Replace(lblSaid.Caption, vbCr, " / ")
    For i = 0 To lstRows.ListCount - 1
        TestState = TestState & " | [" & lstRows.List(i, 0) & "; " & lstRows.List(i, 1) & "; " & lstRows.List(i, 2) & "; " & lstRows.List(i, 3) & "]"
    Next
    TestState = TestState & " | words=" & Replace(lblWords.Caption, vbCr, " / ") & " | status=" & lblStatus.Caption
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
