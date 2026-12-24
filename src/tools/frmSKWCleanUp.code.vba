' =====================================================================
' Stationkeeper Tools: Clean Up Document (1.63.0, WM-4). It stays open beside the document. The left side has the kinds
' with how many of each; ticking one, or picking it under Places Of, lists its places at the right, each with a tick and
' Show. The bold line says what Clean Up will do. The work is in SKW_CleanUp; the controls are built in code, so this
' form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents chk1 As MSForms.CheckBox
Private WithEvents chk2 As MSForms.CheckBox
Private WithEvents chk3 As MSForms.CheckBox
Private WithEvents chk4 As MSForms.CheckBox
Private WithEvents chk5 As MSForms.CheckBox
Private WithEvents chk6 As MSForms.CheckBox
Private WithEvents chk7 As MSForms.CheckBox
Private WithEvents chk8 As MSForms.CheckBox
Private WithEvents chk9 As MSForms.CheckBox
Private WithEvents chk10 As MSForms.CheckBox
Private WithEvents chk11 As MSForms.CheckBox
Private WithEvents cboOf As MSForms.ComboBox
Private WithEvents lstAt As MSForms.ListBox
Private WithEvents txtName As MSForms.TextBox
Private WithEvents chkCopy As MSForms.CheckBox
Private WithEvents btnTick As MSForms.CommandButton
Private WithEvents btnShow As MSForms.CommandButton
Private WithEvents btnAgain As MSForms.CommandButton
Private WithEvents btnClean As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblKept As MSForms.Label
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

Private Function KindOf(ByVal i As Long) As String
    KindOf = Split(Split(SKW_CuKinds(), "|")(i - 1), "=")(0)
End Function

Private Sub UserForm_Initialize()
    Dim c As MSForms.Label, i As Long, v As Variant
    mBusy = True
    Me.Caption = "Clean Up Document"
    Me.Width = 640
    Me.Height = 470
    Me.BackColor = &HFFFFFF
    Set c = AddLabel("lblL", "What to clean up", 10, 10, 200, 14)
    c.Font.Bold = True
    For Each v In Split(SKW_CuKinds(), "|")
        i = i + 1
        AddCheck "chk" & i, CStr(Split(v, "=")(1)), 10, 8 + i * 21, 206
    Next
    Set chk1 = Me.Controls("chk1")
    Set chk2 = Me.Controls("chk2")
    Set chk3 = Me.Controls("chk3")
    Set chk4 = Me.Controls("chk4")
    Set chk5 = Me.Controls("chk5")
    Set chk6 = Me.Controls("chk6")
    Set chk7 = Me.Controls("chk7")
    Set chk8 = Me.Controls("chk8")
    Set chk9 = Me.Controls("chk9")
    Set chk10 = Me.Controls("chk10")
    Set chk11 = Me.Controls("chk11")
    Set c = AddLabel("lblNm", "Name to put", 26, 264, 62, 14)
    Set txtName = AddCtl("Forms.TextBox.1", "txtName", 90, 261, 120, 18)
    Set c = AddLabel("lblOf", "Places of", 226, 11, 54, 14)
    c.Font.Bold = True
    Set cboOf = AddCtl("Forms.ComboBox.1", "cboOf", 282, 8, 190, 20)
    cboOf.Style = fmStyleDropDownList
    For Each v In Split(SKW_CuKinds(), "|")
        cboOf.AddItem Split(v, "=")(1)
    Next
    cboOf.ListIndex = 0
    Set btnTick = AddBtn("btnTick", "Tick all", 480, 6, 66, "Ticks every place of this kind, or clears them when all are ticked")
    Set btnShow = AddBtn("btnShow", "Show", 552, 6, 62, "Takes the document to the place picked; this window stays open")
    Set lstAt = AddCtl("Forms.ListBox.1", "lstAt", 226, 34, 388, 220)
    lstAt.ColumnCount = 4
    lstAt.ColumnWidths = "36 pt;56 pt;230 pt;300 pt"
    lstAt.ListStyle = fmListStyleOption
    lstAt.MultiSelect = fmMultiSelectMulti
    Set lblKept = AddLabel("lblKept", "", 226, 258, 388, 28)
    Set lblHead = AddLabel("lblHead", "", 10, 292, 604, 28)
    lblHead.Font.Bold = True
    Set lblNote = AddLabel("lblNote", "", 10, 322, 604, 14)
    lblNote.ForeColor = RGB(150, 80, 0)
    Set lblStatus = AddLabel("lblStatus", "", 10, 338, 604, 34)
    Set chkCopy = AddCheck("chkCopy", "Work in a copy", 10, 379, 110)
    chkCopy.ControlTipText = "Makes a copy beside the document and cleans that; your document is not changed"
    Set btnAgain = AddBtn("btnAgain", "Count again", 372, 376, 90, "Reads the document again; changes nothing")
    Set btnClean = AddBtn("btnClean", "Clean up", 470, 376, 74, "Takes out what the bold line tells")
    Set btnClose = AddBtn("btnClose", "Close", 552, 376, 62, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Clean Up Document", "Stationkeeper Tools   |   only what is ticked goes   |   " & SKW_VERSION, "btnClean"
    txtName.Text = SKW_CuName()
    chkCopy.Value = True
    mBusy = False
    ShowKinds
    ShowPlaces
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Private Sub ShowKinds()
    Dim a As Variant, b As Variant, i As Long
    mBusy = True
    For Each a In Split(SKW_CuRows(), vbLf)
        i = i + 1
        b = Split(a, "|")
        Me.Controls("chk" & i).Caption = b(1) & " (" & b(2) & ")"
        Me.Controls("chk" & i).Enabled = (b(2) <> "0")
        Me.Controls("chk" & i).Value = (b(3) = "1")
    Next
    mBusy = False
End Sub

Private Sub ShowPlaces()
    Dim a As Variant, b As Variant, n As Long
    mBusy = True
    lstAt.Clear
    For Each a In Split(SKW_CuPlaces(KindOf(cboOf.ListIndex + 1)), vbLf)
        If Len(a) > 0 Then
            b = Split(a, "|")
            lstAt.AddItem b(0)
            lstAt.List(n, 1) = b(1)
            lstAt.List(n, 2) = b(2)
            lstAt.List(n, 3) = b(3)
            lstAt.Selected(n) = (b(4) = "1")
            n = n + 1
        End If
    Next
    lblKept.Caption = SKW_CuKeptSay(KindOf(cboOf.ListIndex + 1))
    btnShow.Enabled = n > 0
    btnTick.Enabled = n > 0
    mBusy = False
    ShowSays
End Sub

Private Sub ShowSays()
    lblHead.Caption = SKW_CuHead()
    lblNote.Caption = SKW_CuNote()
    btnClean.Enabled = SKW_CuWill() > 0
End Sub

Private Sub Ticked(ByVal i As Long)
    If mBusy Then Exit Sub
    lblStatus.Caption = ""
    SKW_CuSetOn KindOf(i), Me.Controls("chk" & i).Value
    If cboOf.ListIndex <> i - 1 Then cboOf.ListIndex = i - 1 Else ShowSays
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
Private Sub chk7_Click()
    Ticked 7
End Sub
Private Sub chk8_Click()
    Ticked 8
End Sub
Private Sub chk9_Click()
    Ticked 9
End Sub
Private Sub chk10_Click()
    Ticked 10
End Sub
Private Sub chk11_Click()
    Ticked 11
End Sub

Private Sub cboOf_Change()
    If Not mBusy Then ShowPlaces
End Sub

Private Sub lstAt_Change()
    Dim i As Long
    If mBusy Then Exit Sub
    For i = 0 To lstAt.ListCount - 1
        SKW_CuTick KindOf(cboOf.ListIndex + 1), CLng(lstAt.List(i, 0)), lstAt.Selected(i)
    Next
    ShowSays
End Sub

Private Sub txtName_Change()
    If mBusy Then Exit Sub
    SKW_CuSetName txtName.Text
    ShowSays
End Sub

Private Sub chkCopy_Click()
    If mBusy Then Exit Sub
    SKW_CuSetCopy chkCopy.Value
    ShowSays
End Sub

Private Sub btnTick_Click()
    SKW_CuTickAll KindOf(cboOf.ListIndex + 1)
    ShowPlaces
End Sub

Private Sub btnShow_Click()
    If lstAt.ListIndex < 0 Then lblStatus.Caption = "Pick a place first.": Exit Sub
    lblStatus.Caption = SKW_CuShow(KindOf(cboOf.ListIndex + 1), CLng(lstAt.List(lstAt.ListIndex, 0)))
End Sub

Private Sub btnAgain_Click()
    Dim msg As String
    msg = SKW_CuAgain()
    ShowKinds
    ShowPlaces
    lblStatus.Caption = msg
End Sub

Private Sub btnClean_Click()
    Dim msg As String
    msg = SKW_CuClean()
    ShowKinds
    ShowPlaces
    lblStatus.Caption = msg
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long, s As String
    For i = 1 To 11
        s = s & IIf(Me.Controls("chk" & i).Value, "x ", "") & Me.Controls("chk" & i).Caption & "; "
    Next
    s = s & "| of=" & cboOf.Text & " places="
    For i = 0 To lstAt.ListCount - 1
        If i < 40 Then s = s & "[" & IIf(lstAt.Selected(i), "x ", "") & lstAt.List(i, 1) & " / " & lstAt.List(i, 2) & " / " & lstAt.List(i, 3) & "]"
    Next
    TestState = s & " | kept=" & lblKept.Caption & " | head=" & lblHead.Caption & " | note=" & lblNote.Caption & " | clean=" & btnClean.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "kind:N" (tick kind N from 1), "of:N", "place:N" (tick place N from 0), "row:N", "all", "show", "name:V", "copy", "again", "clean".
Public Function TestPress(ByVal what As String) As String
    Dim v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "kind": Me.Controls("chk" & v).Value = Not Me.Controls("chk" & v).Value
        Case "of": cboOf.ListIndex = CLng(v)
        Case "place": lstAt.Selected(CLng(v)) = Not lstAt.Selected(CLng(v))
        Case "row": lstAt.ListIndex = CLng(v)
        Case "all": btnTick_Click
        Case "show": btnShow_Click
        Case "name": txtName.Text = v
        Case "copy": chkCopy.Value = Not chkCopy.Value
        Case "again": btnAgain_Click
        Case "clean": btnClean_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
