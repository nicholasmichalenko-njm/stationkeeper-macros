' =====================================================================
' Stationkeeper Tools: Fix Dashes and Numbers (1.50.0, TE5 and TE6 of claude/stationkeeper-technical-editing-direction.md)
' A window beside the document, built as Keep Together's is. It opens on a scan and changes nothing until Fix. All,
' then one line per group the scan found (break dashes, number ranges, e.g. and quotes and US, prefixes, -ly words and
' compounds, unit symbols, numbers before units, data rates, unit powers (1.54.0)), each with its tick and its count; Items opens a group in
' the list below, one row per place (the words as written, page, the words around them and the fix), and Show takes the
' document there. Nothing is ticked at the start. Fix makes the ticked changes as plain edits, in one Undo step. The
' work is in SKW_TeFix; the controls are built in code, so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents chkAll As MSForms.CheckBox
Private WithEvents chkG1 As MSForms.CheckBox
Private WithEvents chkG2 As MSForms.CheckBox
Private WithEvents chkG3 As MSForms.CheckBox
Private WithEvents chkG4 As MSForms.CheckBox
Private WithEvents chkG5 As MSForms.CheckBox
Private WithEvents chkG6 As MSForms.CheckBox
Private WithEvents chkG7 As MSForms.CheckBox
Private WithEvents chkG8 As MSForms.CheckBox
Private WithEvents chkG9 As MSForms.CheckBox
Private WithEvents btnG1 As MSForms.CommandButton
Private WithEvents btnG2 As MSForms.CommandButton
Private WithEvents btnG3 As MSForms.CommandButton
Private WithEvents btnG4 As MSForms.CommandButton
Private WithEvents btnG5 As MSForms.CommandButton
Private WithEvents btnG6 As MSForms.CommandButton
Private WithEvents btnG7 As MSForms.CommandButton
Private WithEvents btnG8 As MSForms.CommandButton
Private WithEvents btnG9 As MSForms.CommandButton
Private WithEvents lstItems As MSForms.ListBox
Private WithEvents btnShow As MSForms.CommandButton
Private WithEvents btnJoin As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblNone As MSForms.Label
Private lblList As MSForms.Label
Private lblStatus As MSForms.Label
Private mRowGrp(1 To 9) As String     ' which group each line shows
Private mOpen As String               ' the group open in the list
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

Private Function AddBtn(ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single) As MSForms.CommandButton
    Dim c As MSForms.CommandButton
    Set c = AddCtl("Forms.CommandButton.1", nm, l, t, w, 24)
    c.Caption = SKW_Title(cap)            ' 1.55.0: button words in title case
    Set AddBtn = c
End Function

Private Function AddChk(ByVal nm As String, ByVal l As Single, ByVal t As Single, ByVal w As Single) As MSForms.CheckBox
    Dim c As MSForms.CheckBox
    Set c = AddCtl("Forms.CheckBox.1", nm, l, t, w, 18)
    c.BackStyle = 0
    c.TripleState = True
    Set AddChk = c
End Function

Private Function Chk(ByVal i As Long) As MSForms.CheckBox
    Select Case i
        Case 1: Set Chk = chkG1
        Case 2: Set Chk = chkG2
        Case 3: Set Chk = chkG3
        Case 4: Set Chk = chkG4
        Case 5: Set Chk = chkG5
        Case 6: Set Chk = chkG6
        Case 7: Set Chk = chkG7
        Case 8: Set Chk = chkG8
        Case 9: Set Chk = chkG9
    End Select
End Function

Private Function Btn(ByVal i As Long) As MSForms.CommandButton
    Select Case i
        Case 1: Set Btn = btnG1
        Case 2: Set Btn = btnG2
        Case 3: Set Btn = btnG3
        Case 4: Set Btn = btnG4
        Case 5: Set Btn = btnG5
        Case 6: Set Btn = btnG6
        Case 7: Set Btn = btnG7
        Case 8: Set Btn = btnG8
        Case 9: Set Btn = btnG9
    End Select
End Function

Private Sub UserForm_Initialize()
    Dim i As Long, y As Single
    mBusy = True
    Me.Caption = "Fix Dashes and Numbers"
    Me.Width = 540
    Me.Height = 532
    Me.BackColor = &HFFFFFF
    Set chkAll = AddChk("chkAll", 10, 10, 200)
    chkAll.Caption = "All"
    Set lblNone = AddLabel("lblNone", 10, 32, 500, 16)
    y = 32
    Set chkG1 = AddChk("chkG1", 24, y, 420): Set btnG1 = AddBtn("btnG1", "Items", 450, y - 3, 64): y = y + 22
    Set chkG2 = AddChk("chkG2", 24, y, 420): Set btnG2 = AddBtn("btnG2", "Items", 450, y - 3, 64): y = y + 22
    Set chkG3 = AddChk("chkG3", 24, y, 420): Set btnG3 = AddBtn("btnG3", "Items", 450, y - 3, 64): y = y + 22
    Set chkG4 = AddChk("chkG4", 24, y, 420): Set btnG4 = AddBtn("btnG4", "Items", 450, y - 3, 64): y = y + 22
    Set chkG5 = AddChk("chkG5", 24, y, 420): Set btnG5 = AddBtn("btnG5", "Items", 450, y - 3, 64): y = y + 22
    Set chkG6 = AddChk("chkG6", 24, y, 420): Set btnG6 = AddBtn("btnG6", "Items", 450, y - 3, 64): y = y + 22
    Set chkG7 = AddChk("chkG7", 24, y, 420): Set btnG7 = AddBtn("btnG7", "Items", 450, y - 3, 64): y = y + 22
    Set chkG8 = AddChk("chkG8", 24, y, 420): Set btnG8 = AddBtn("btnG8", "Items", 450, y - 3, 64): y = y + 22
    Set chkG9 = AddChk("chkG9", 24, y, 420): Set btnG9 = AddBtn("btnG9", "Items", 450, y - 3, 64): y = y + 22
    y = y + 4
    For i = 1 To 9
        Btn(i).ControlTipText = "Lists this group's places below, each with its own tick and its fix"
    Next
    Set lblList = AddLabel("lblList", 10, y, 500, 14)
    lblList.Font.Bold = True
    Set lstItems = AddCtl("Forms.ListBox.1", "lstItems", 10, y + 16, 504, 120)
    lstItems.ColumnCount = 4
    lstItems.ColumnWidths = "0 pt;90 pt;40 pt;360 pt"
    lstItems.ListStyle = fmListStyleOption
    lstItems.MultiSelect = fmMultiSelectMulti
    Set btnShow = AddBtn("btnShow", "Show", 10, y + 140, 64)
    btnShow.ControlTipText = "Takes the document to the highlighted place and selects it; this window stays open"
    Set lblStatus = AddLabel("lblStatus", 82, y + 140, 432, 44)
    Set btnJoin = AddBtn("btnJoin", "Fix", 380, y + 190, 64)
    btnJoin.ControlTipText = "Makes the ticked changes as plain edits; one Ctrl+Z puts them all back"
    Set btnClose = AddBtn("btnClose", "Close", 450, y + 190, 64)
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Fix Dashes and Numbers", "Stationkeeper Tools   |   one Ctrl+Z puts them back   |   " & SKW_VERSION, "btnJoin"
    mOpen = ""
    mBusy = False
    Refresh
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

' Puts the window in step with the list: the group lines, All, the open group's rows, Fix.
Private Sub Refresh(Optional ByVal keepList As Boolean = False)
    Dim lines As Variant, i As Long, a As Variant, st As Long, rows As String, r As Variant, b As Variant, n As Long, allSt As Long
    mBusy = True
    For i = 1 To 9
        Chk(i).Visible = False: Btn(i).Visible = False: mRowGrp(i) = ""
    Next
    lines = Split(SKW_TfGroups(), vbLf)
    i = 0
    allSt = -1
    For Each a In lines
        If Len(a) > 0 Then
            i = i + 1
            b = Split(a, "|")
            mRowGrp(i) = b(0)
            Chk(i).Caption = b(1)
            st = CLng(b(3))
            Chk(i).Value = Choose(st + 1, False, Null, True)
            Chk(i).Visible = True: Btn(i).Visible = True
            If allSt = -1 Then
                allSt = st
            ElseIf allSt <> st Then
                allSt = 1
            End If
        End If
    Next
    If i = 0 Then
        lblNone.Caption = "Nothing to fix: the dashes, number ranges, prefixes, compounds and units follow the rules in use."
    Else
        lblNone.Caption = ""
    End If
    chkAll.Visible = i > 0
    If i > 0 Then chkAll.Value = Choose(allSt + 1, False, Null, True)
    If Len(mOpen) > 0 Then
        If Len(SKW_TfItems(mOpen)) = 0 Then mOpen = ""
    End If
    If Len(mOpen) = 0 And i > 0 Then mOpen = mRowGrp(1)
    If keepList Then GoTo Bottom          ' a row's own tick: the list already shows it
    lstItems.Clear
    If Len(mOpen) > 0 Then
        lblList.Caption = SKW_TfGroupName(mOpen) & ": each place"
        rows = SKW_TfItems(mOpen)
        n = 0
        For Each r In Split(rows, vbLf)
            If Len(r) > 0 Then
                b = Split(r, "|")
                lstItems.AddItem b(0)
                lstItems.List(n, 1) = b(1)
                lstItems.List(n, 2) = b(2)
                lstItems.List(n, 3) = b(3)
                lstItems.Selected(n) = (b(4) = "1")
                n = n + 1
            End If
        Next
    Else
        lblList.Caption = ""
    End If
    lstItems.Visible = Len(mOpen) > 0
    btnShow.Visible = Len(mOpen) > 0
Bottom:
    btnJoin.Enabled = SKW_TfTickedCount() > 0
    mBusy = False
End Sub

' A group's tick: ticks its rows, or clears them when all were ticked. What the box shows comes from the list.
Private Sub GroupClick(ByVal i As Long)
    If mBusy Or Len(mRowGrp(i)) = 0 Then Exit Sub
    SKW_TfTickGroup mRowGrp(i), SKW_TfGroupState(mRowGrp(i)) <> 2
    lblStatus.Caption = ""
    Refresh
End Sub

Private Sub chkG1_Click()
    GroupClick 1
End Sub

Private Sub chkG2_Click()
    GroupClick 2
End Sub

Private Sub chkG3_Click()
    GroupClick 3
End Sub

Private Sub chkG4_Click()
    GroupClick 4
End Sub

Private Sub chkG5_Click()
    GroupClick 5
End Sub

Private Sub chkG6_Click()
    GroupClick 6
End Sub

Private Sub chkG7_Click()
    GroupClick 7
End Sub

Private Sub chkG8_Click()
    GroupClick 8
End Sub

Private Sub chkG9_Click()
    GroupClick 9
End Sub

Private Sub OpenGroup(ByVal i As Long)
    If Len(mRowGrp(i)) = 0 Then Exit Sub
    mOpen = mRowGrp(i)
    Refresh
End Sub

Private Sub btnG1_Click()
    OpenGroup 1
End Sub

Private Sub btnG2_Click()
    OpenGroup 2
End Sub

Private Sub btnG3_Click()
    OpenGroup 3
End Sub

Private Sub btnG4_Click()
    OpenGroup 4
End Sub

Private Sub btnG5_Click()
    OpenGroup 5
End Sub

Private Sub btnG6_Click()
    OpenGroup 6
End Sub

Private Sub btnG7_Click()
    OpenGroup 7
End Sub

Private Sub btnG8_Click()
    OpenGroup 8
End Sub

Private Sub btnG9_Click()
    OpenGroup 9
End Sub

' All: ticks every group, or clears everything when every group was ticked.
Private Sub chkAll_Click()
    Dim i As Long, allOn As Boolean
    If mBusy Then Exit Sub
    allOn = True
    For i = 1 To 9
        If Len(mRowGrp(i)) > 0 Then
            If SKW_TfGroupState(mRowGrp(i)) <> 2 Then allOn = False
        End If
    Next
    SKW_TfTickAll Not allOn
    lblStatus.Caption = ""
    Refresh
End Sub

' A row's own tick.
Private Sub lstItems_Change()
    Dim i As Long
    If mBusy Then Exit Sub
    For i = 0 To lstItems.ListCount - 1
        SKW_TfTick lstItems.List(i, 0), lstItems.Selected(i)
    Next
    Refresh True
End Sub

Private Sub btnShow_Click()
    If lstItems.ListIndex < 0 Then lblStatus.Caption = "Pick a row first.": Exit Sub
    lblStatus.Caption = SKW_TfShow(lstItems.List(lstItems.ListIndex, 0))
End Sub

Private Sub btnJoin_Click()
    lblStatus.Caption = SKW_TfJoin()
    mOpen = ""
    Refresh
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long, s As String, v As Variant
    s = "all=" & IIf(chkAll.Visible, IIf(IsNull(chkAll.Value), "some", chkAll.Value), "hidden") & " groups="
    For i = 1 To 9
        If Chk(i).Visible Then
            v = Chk(i).Value
            s = s & "[" & Chk(i).Caption & " = " & IIf(IsNull(v), "some", v) & "]"
        End If
    Next
    s = s & " | open=" & lblList.Caption & " rows="
    For i = 0 To lstItems.ListCount - 1
        s = s & "[" & lstItems.List(i, 1) & " / " & lstItems.List(i, 2) & " / " & lstItems.List(i, 3) & " = " & lstItems.Selected(i) & "]"
    Next
    s = s & " | none=" & lblNone.Caption & " | join=" & btnJoin.Enabled & " | status=" & lblStatus.Caption
    TestState = s
End Function

' what: "all", "group:N" (line N's tick), "open:N", "row:N" (row N's tick, from 0), "show:N", "join" (Fix).
Public Function TestPress(ByVal what As String) As String
    Dim n As Long
    If InStr(what, ":") > 0 Then n = CLng(Split(what, ":")(1))
    Select Case Split(what, ":")(0)
        Case "all": chkAll_Click
        Case "group": GroupClick n
        Case "open": OpenGroup n
        Case "row"
            lstItems.Selected(n) = Not lstItems.Selected(n)
        Case "show"
            lstItems.ListIndex = n
            btnShow_Click
        Case "join": btnJoin_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
