' =====================================================================
' Stationkeeper Tools: Quick Parts (1.66.0, open item 269, QP-6). The effort's Quick Parts with a search, the selection
' saved as one, and the ones in this document that are out of date. The work is in SKW_Parts; the controls are built in
' code, so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents txtFind As MSForms.TextBox
Private WithEvents lstParts As MSForms.ListBox
Private WithEvents btnInsert As MSForms.CommandButton
Private WithEvents btnReplace As MSForms.CommandButton
Private WithEvents btnSave As MSForms.CommandButton
Private WithEvents lstOld As MSForms.ListBox
Private WithEvents btnShow As MSForms.CommandButton
Private WithEvents btnAgain As MSForms.CommandButton
Private WithEvents btnUpdate As MSForms.CommandButton
Private WithEvents btnAll As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private txtName As MSForms.TextBox
Private cboCat As MSForms.ComboBox
Private lblParts As MSForms.Label
Private lblOld As MSForms.Label
Private lblStatus As MSForms.Label
Private mRows As Collection
Private mOld As Collection
Private mDoc As Object
Private mSure As String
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

Private Sub UserForm_Initialize()
    Dim c As MSForms.Label
    mBusy = True
    Me.Caption = "Quick Parts"
    Me.Width = 480
    Me.Height = 470
    Me.BackColor = &HFFFFFF
    Set c = AddLabel("lblFind", "Find", 10, 13, 40, 14)
    Set txtFind = AddCtl("Forms.TextBox.1", "txtFind", 54, 10, 200, 20)
    Set lblParts = AddLabel("lblParts", "", 264, 13, 190, 14)
    Set lstParts = AddCtl("Forms.ListBox.1", "lstParts", 10, 36, 444, 96)
    lstParts.ColumnCount = 4
    lstParts.ColumnWidths = "150 pt;90 pt;50 pt;140 pt"
    Set btnInsert = AddBtn("btnInsert", "Insert", 262, 138, 70, "Puts it in at the cursor")
    Set btnReplace = AddBtn("btnReplace", "Replace from selection", 340, 138, 114, "The selection takes this Quick Part's place, for this effort only")
    Set c = AddLabel("lblSave", "Save the selection as", 10, 173, 100, 14)
    Set txtName = AddCtl("Forms.TextBox.1", "txtName", 112, 170, 132, 20)
    Set c = AddLabel("lblCat", "in", 250, 173, 12, 14)
    Set cboCat = AddCtl("Forms.ComboBox.1", "cboCat", 264, 170, 112, 20)
    cboCat.ControlTipText = "Its category. Pick one or type another"
    Set btnSave = AddBtn("btnSave", "Save", 384, 168, 70, "Saves the selection as a new Quick Part, for this effort only")
    Set lblOld = AddLabel("lblOld", "", 10, 202, 444, 28)
    lblOld.Font.Bold = True
    Set lstOld = AddCtl("Forms.ListBox.1", "lstOld", 10, 232, 444, 82)
    lstOld.ColumnCount = 4
    lstOld.ColumnWidths = "140 pt;50 pt;100 pt;140 pt"
    lstOld.ListStyle = fmListStyleOption
    lstOld.MultiSelect = fmMultiSelectMulti
    Set btnShow = AddBtn("btnShow", "Show", 10, 320, 60, "Goes to the last one ticked")
    Set btnAgain = AddBtn("btnAgain", "Look again", 76, 320, 80, "Reads the effort's Quick Parts and the document in front")
    Set btnUpdate = AddBtn("btnUpdate", "Update ticked", 268, 320, 94, "A table keeps its words. A header, footer, cover or marking is put in new; only its fill-in boxes keep what was typed")
    Set btnAll = AddBtn("btnAll", "Update all", 370, 320, 84, "A table keeps its words. A header, footer, cover or marking is put in new; only its fill-in boxes keep what was typed")
    Set lblStatus = AddLabel("lblStatus", "", 10, 350, 366, 42)
    Set btnClose = AddBtn("btnClose", "Close", 390, 356, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Quick Parts", "Stationkeeper Tools   |   what you save is for this effort only   |   " & SKW_VERSION, "btnInsert"
    mBusy = False
    LookNow
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Private Sub LookNow()
    Dim z As Object, cats As Object, why As String
    lblStatus.Caption = ""
    mSure = ""
    mBusy = True
    Set cats = CreateObject("Scripting.Dictionary")
    cats.CompareMode = 1
    cboCat.Clear
    For Each z In SKW_DesignRows("quick_parts")
        If Len(z("category")) > 0 And Not cats.Exists(z("category")) Then cats(z("category")) = True: cboCat.AddItem z("category")
    Next
    mBusy = False
    ShowParts
    ShowOld
    why = SKW_NoDesigns()
    If Len(why) > 0 Then lblStatus.Caption = why
End Sub

Private Sub ShowParts()
    Dim z As Object, i As Long, all_ As Long
    mBusy = True
    Set mRows = SKW_PartList(txtFind.Text)
    all_ = SKW_DesignRows("quick_parts").Count
    lstParts.Clear
    For Each z In mRows
        lstParts.AddItem z("name")
        i = lstParts.ListCount - 1
        lstParts.List(i, 1) = z("category")
        lstParts.List(i, 2) = z("kind")
        lstParts.List(i, 3) = z("words")
    Next
    lblParts.Caption = IIf(mRows.Count = all_, all_ & " in this effort", mRows.Count & " of " & all_)
    mBusy = False
    Buttons
End Sub

Private Sub ShowOld()
    Dim x As Object, i As Long, why As String, gone As Long
    mBusy = True
    lstOld.Clear
    Set mDoc = Nothing
    Set mOld = New Collection
    If Documents.Count > 0 Then
        Set mDoc = ActiveDocument
        Set mOld = SKW_PartsOld(mDoc, why, gone)
    End If
    For Each x In mOld
        lstOld.AddItem x("name")
        i = lstOld.ListCount - 1
        lstOld.List(i, 1) = x("kind")
        lstOld.List(i, 2) = x("page")
        lstOld.List(i, 3) = x("words")
    Next
    If Len(why) > 0 Then
        lblOld.Caption = "Out of date in this document: not looked for. " & why
    ElseIf mOld.Count = 0 Then
        lblOld.Caption = "Out of date in this document: none."
    Else
        lblOld.Caption = "Out of date in this document: " & mOld.Count
    End If
    If gone > 0 Then lblOld.Caption = lblOld.Caption & " " & gone & IIf(gone = 1, " is of a Quick Part", " are of Quick Parts") & " the effort no longer has."
    mBusy = False
    Buttons
End Sub

Private Function Picked() As Object
    If lstParts.ListIndex >= 0 Then Set Picked = mRows(lstParts.ListIndex + 1)
End Function

Private Function Ticked(ByVal all_ As Boolean) As String
    Dim i As Long
    For i = 0 To lstOld.ListCount - 1
        If all_ Or lstOld.Selected(i) Then Ticked = Ticked & IIf(Len(Ticked) > 0, vbLf, "") & mOld(i + 1)("mark")
    Next
End Function

Private Sub Buttons()
    If mBusy Then Exit Sub
    btnInsert.Enabled = lstParts.ListIndex >= 0
    btnReplace.Enabled = lstParts.ListIndex >= 0
    btnUpdate.Enabled = Len(Ticked(False)) > 0
    btnShow.Enabled = btnUpdate.Enabled
    btnAll.Enabled = lstOld.ListCount > 0
End Sub

' The list is of the document it was read from. Another one in front is read first, never changed unseen.
Private Function SameDoc() As Boolean
    If Documents.Count > 0 And Not mDoc Is Nothing Then SameDoc = (ActiveDocument Is mDoc)
    If SameDoc Then Exit Function
    ShowOld
    lblStatus.Caption = "Another document is in front now, and the list is of that one. Look at it, then press the button again."
End Function

Private Sub txtFind_Change()
    If Not mBusy Then ShowParts
End Sub

Private Sub lstParts_Click()
    mSure = ""
    Buttons
End Sub

Private Sub lstOld_Change()
    Buttons
End Sub

Private Sub btnInsert_Click()
    If Picked() Is Nothing Then Exit Sub
    lblStatus.Caption = SKW_PartInsert(Picked()("part"))
End Sub

Private Sub btnReplace_Click()
    Dim ok As Boolean, z As Object
    Set z = Picked()
    If z Is Nothing Then Exit Sub
    If mSure <> z("part") Then
        mSure = z("part")
        lblStatus.Caption = "The selection will take the place of " & z("name") & " for this effort. The app keeps the one before. Press Replace From Selection again to do it."
        Exit Sub
    End If
    mSure = ""
    lblStatus.Caption = SKW_PartSave("", "", z("part"), ok)
End Sub

Private Sub btnSave_Click()
    Dim ok As Boolean
    lblStatus.Caption = SKW_PartSave(txtName.Text, cboCat.Text, "", ok)
    If ok Then txtName.Text = ""
End Sub

Private Sub btnShow_Click()
    Dim i As Long, nm As String
    For i = 0 To lstOld.ListCount - 1
        If lstOld.Selected(i) Then nm = mOld(i + 1)("mark")
    Next
    If Len(nm) = 0 Then Exit Sub
    If Not SKW_PartShow(mDoc, nm) Then lblStatus.Caption = "It is not there any more. Press Look Again."
End Sub

Private Sub Update(ByVal all_ As Boolean)
    Dim said As String
    If Not SameDoc() Then Exit Sub
    said = SKW_PartsUpdate(mDoc, Ticked(all_))
    ShowOld
    lblStatus.Caption = said
End Sub

Private Sub btnUpdate_Click()
    Update False
End Sub

Private Sub btnAll_Click()
    Update True
End Sub

Private Sub btnAgain_Click()
    LookNow
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long, a As String, b As String
    For i = 0 To lstParts.ListCount - 1
        a = a & "[" & lstParts.List(i, 0) & " / " & lstParts.List(i, 1) & " / " & lstParts.List(i, 2) & "]"
    Next
    For i = 0 To lstOld.ListCount - 1
        b = b & "[" & IIf(lstOld.Selected(i), "x ", "") & lstOld.List(i, 0) & " / " & lstOld.List(i, 1) & " / " & lstOld.List(i, 2) & " / " & lstOld.List(i, 3) & "]"
    Next
    TestState = "count=" & lblParts.Caption & " | parts=" & a & " | insert=" & btnInsert.Enabled & " replace=" & btnReplace.Enabled & " | cats=" & cboCat.ListCount & " | " & lblOld.Caption & " | old=" & b & _
        " | update=" & btnUpdate.Enabled & " all=" & btnAll.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "find:words", "pick:N", "name:text", "cat:text", "tick:N", "insert", "replace", "save", "show", "update", "all", "again".
Public Function TestPress(ByVal what As String) As String
    Dim v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "find": txtFind.Text = v
        Case "pick": lstParts.ListIndex = CLng(v)
        Case "name": txtName.Text = v
        Case "cat": cboCat.Text = v
        Case "tick": lstOld.Selected(CLng(v)) = Not lstOld.Selected(CLng(v))
        Case "insert": btnInsert_Click
        Case "replace": btnReplace_Click
        Case "save": btnSave_Click
        Case "show": btnShow_Click
        Case "update": btnUpdate_Click
        Case "all": btnAll_Click
        Case "again": btnAgain_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
