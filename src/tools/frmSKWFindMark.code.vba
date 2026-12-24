' =====================================================================
' Stationkeeper Tools: Find and Highlight (1.62.0, WM-3). It stays open beside the document. Pick what to look for and
' press Find: every place is listed with its page, and Show goes there. Then Highlight in the color picked, or Select.
' Clear Highlighting takes out the color picked, or all of it. The work is in SKW_FindMark; the controls are built in
' code, so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents cboKind As MSForms.ComboBox
Private WithEvents cboText As MSForms.ComboBox
Private WithEvents cboSaved As MSForms.ComboBox
Private WithEvents btnSave As MSForms.CommandButton
Private WithEvents btnForget As MSForms.CommandButton
Private WithEvents btnFind As MSForms.CommandButton
Private WithEvents lstFound As MSForms.ListBox
Private WithEvents btnShow As MSForms.CommandButton
Private WithEvents btnMark As MSForms.CommandButton
Private WithEvents btnSelect As MSForms.CommandButton
Private WithEvents btnClear As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private chkWhole As MSForms.CheckBox
Private chkCase As MSForms.CheckBox
Private cboColor As MSForms.ComboBox
Private cboClear As MSForms.ComboBox
Private lblText As MSForms.Label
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

Private Function KindAt() As String
    If cboKind.ListIndex >= 0 Then KindAt = Split(Split(SKW_FmKinds(), "|")(cboKind.ListIndex), "=")(0)
End Function

Private Function ColorAt(ByVal nm As String) As Long
    Select Case nm
        Case "Yellow": ColorAt = wdYellow
        Case "Bright green": ColorAt = wdBrightGreen
        Case "Turquoise": ColorAt = wdTurquoise
        Case "Pink": ColorAt = wdPink
        Case "Red": ColorAt = wdRed
        Case "Gray": ColorAt = wdGray25
        Case Else: ColorAt = 0
    End Select
End Function

Private Sub UserForm_Initialize()
    Dim c As MSForms.Label, v As Variant
    mBusy = True
    Me.Caption = "Find and Highlight"
    Me.Width = 560
    Me.Height = 470
    Me.BackColor = &HFFFFFF
    Set c = AddLabel("lblKind", "Look for", 10, 11, 56, 14)
    c.Font.Bold = True
    Set cboKind = AddCtl("Forms.ComboBox.1", "cboKind", 70, 8, 170, 20)
    cboKind.Style = fmStyleDropDownList
    For Each v In Split(SKW_FmKinds(), "|")
        cboKind.AddItem Split(v, "=")(1)
    Next
    cboKind.ListIndex = 0
    Set c = AddLabel("lblSaved", "Saved searches", 268, 11, 80, 14)
    Set cboSaved = AddCtl("Forms.ComboBox.1", "cboSaved", 350, 8, 100, 20)
    cboSaved.ControlTipText = "Pick a saved search, or type a name and press Save"
    Set btnSave = AddBtn("btnSave", "Save", 454, 6, 38, "Saves this search under the name typed at the left, on this PC")
    Set btnForget = AddBtn("btnForget", "Take out", 494, 6, 48, "Takes the saved search picked out of the list")
    Set lblText = AddLabel("lblText", "", 10, 39, 56, 14)
    Set cboText = AddCtl("Forms.ComboBox.1", "cboText", 70, 36, 286, 20)
    Set chkWhole = AddCheck("chkWhole", "Whole words", 364, 37, 82)
    chkWhole.Value = True
    Set chkCase = AddCheck("chkCase", "Match case", 446, 37, 90)
    Set btnFind = AddBtn("btnFind", "Find", 470, 62, 64, "Lists every place; changes nothing")
    Set lblHead = AddLabel("lblHead", "", 10, 64, 450, 26)
    lblHead.Font.Bold = True
    Set lstFound = AddCtl("Forms.ListBox.1", "lstFound", 10, 92, 524, 200)
    lstFound.ColumnCount = 3
    lstFound.ColumnWidths = "0 pt;50 pt;600 pt"
    Set btnShow = AddBtn("btnShow", "Show", 10, 300, 60, "Takes the document to the highlighted row; this window stays open")
    Set btnSelect = AddBtn("btnSelect", "Select all found", 76, 300, 104, "Selects every place in the body together, to change them all in Word")
    Set btnMark = AddBtn("btnMark", "Highlight", 370, 300, 78, "Highlights every place found in this color")
    Set cboColor = AddCtl("Forms.ComboBox.1", "cboColor", 454, 302, 80, 20)
    cboColor.Style = fmStyleDropDownList
    Set btnClear = AddBtn("btnClear", "Clear highlighting", 340, 330, 108, "Takes this highlighting out of the whole document, whoever put it there")
    Set cboClear = AddCtl("Forms.ComboBox.1", "cboClear", 454, 332, 80, 20)
    cboClear.Style = fmStyleDropDownList
    cboClear.AddItem "Any color"
    For Each v In Array("Yellow", "Bright green", "Turquoise", "Pink", "Red", "Gray")
        cboColor.AddItem v
        cboClear.AddItem v
    Next
    cboColor.ListIndex = 0
    cboClear.ListIndex = 1
    Set lblStatus = AddLabel("lblStatus", "", 10, 330, 320, 40)
    Set btnClose = AddBtn("btnClose", "Close", 470, 376, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Find and Highlight", "Stationkeeper Tools   |   words are never changed   |   " & SKW_VERSION, "btnFind"
    FillSaved
    mBusy = False
    NewKind
    ShowFound
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Private Sub FillSaved()
    Dim v As Variant, was As Boolean
    was = mBusy
    mBusy = True
    cboSaved.Clear
    For Each v In Split(SKW_FmSaved(), vbLf)
        If Len(v) > 0 Then cboSaved.AddItem v
    Next
    mBusy = was
End Sub

Private Sub NewKind()
    Dim v As Variant, k As String, typed As Boolean
    k = KindAt()
    typed = (k = "words" Or k = "begins")
    mBusy = True
    cboText.Clear
    cboText.Text = ""
    For Each v In Split(SKW_FmChoices(k), vbLf)
        If Len(v) > 0 Then cboText.AddItem v
    Next
    cboText.Visible = SKW_FmNeeds(k)
    lblText.Visible = SKW_FmNeeds(k)
    lblText.Caption = IIf(typed, "Words", IIf(k = "style", "Style", IIf(k = "font", "Font", "Level")))
    cboText.ControlTipText = IIf(typed, "Separate several with a semicolon", "")
    chkWhole.Visible = (k = "words")
    chkCase.Visible = typed
    mBusy = False
End Sub

Private Sub ShowFound()
    Dim a As Variant, b As Variant, n As Long
    lstFound.Clear
    For Each a In Split(SKW_FmRows(), vbLf)
        If Len(a) > 0 Then
            b = Split(a, "|")
            lstFound.AddItem b(0)
            lstFound.List(n, 1) = b(1)
            lstFound.List(n, 2) = b(2)
            n = n + 1
        End If
    Next
    btnShow.Enabled = n > 0
    btnMark.Enabled = n > 0
    btnSelect.Enabled = n > 0
End Sub

Private Sub cboKind_Change()
    If Not mBusy Then NewKind
End Sub

Private Sub cboSaved_Change()
    Dim s As String, b As Variant, i As Long
    If mBusy Or cboSaved.ListIndex < 0 Then Exit Sub
    s = SKW_FmRecall(cboSaved.Text)
    If Len(s) = 0 Then Exit Sub
    b = Split(s, vbTab)
    For i = 0 To cboKind.ListCount - 1
        If Split(Split(SKW_FmKinds(), "|")(i), "=")(0) = b(0) Then cboKind.ListIndex = i
    Next
    cboText.Text = b(1)
    chkWhole.Value = (b(2) = "1")
    chkCase.Value = (b(3) = "1")
    btnFind_Click
End Sub

Private Sub btnSave_Click()
    Dim nm As String
    nm = cboSaved.Text
    lblStatus.Caption = SKW_FmSave(nm, KindAt(), cboText.Text, chkWhole.Value, chkCase.Value)
    FillSaved
    mBusy = True
    cboSaved.Text = nm
    mBusy = False
End Sub

Private Sub btnForget_Click()
    lblStatus.Caption = SKW_FmForget(cboSaved.Text)
    FillSaved
    mBusy = True
    cboSaved.Text = ""
    mBusy = False
End Sub

Private Sub btnFind_Click()
    lblStatus.Caption = ""
    lblHead.Caption = SKW_FmFind(KindAt(), cboText.Text, chkWhole.Value, chkCase.Value)
    ShowFound
End Sub

Private Sub btnShow_Click()
    If lstFound.ListIndex < 0 Then lblStatus.Caption = "Pick a place first.": Exit Sub
    lblStatus.Caption = SKW_FmShow(CLng(lstFound.List(lstFound.ListIndex, 0)))
End Sub

Private Sub btnMark_Click()
    lblStatus.Caption = SKW_FmMark(ColorAt(cboColor.Text), cboColor.Text)
End Sub

Private Sub btnSelect_Click()
    lblStatus.Caption = SKW_FmSelect()
End Sub

' Counts first, then a second press clears: highlighting a person put there is lost work.
Private Sub btnClear_Click()
    Dim n As Long
    n = SKW_FmLit(ColorAt(cboClear.Text))
    If n > 0 And btnClear.Tag <> cboClear.Text & "|" & n Then
        btnClear.Tag = cboClear.Text & "|" & n
        lblStatus.Caption = n & IIf(n = 1, " place is", " places are") & " highlighted" & IIf(cboClear.ListIndex = 0, "", " in " & LCase$(cboClear.Text)) & ". Press Clear Highlighting again to take it off."
        Exit Sub
    End If
    btnClear.Tag = ""
    lblStatus.Caption = SKW_FmClear(ColorAt(cboClear.Text), cboClear.Text)
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long, s As String
    For i = 0 To lstFound.ListCount - 1
        If i < 40 Then s = s & "[" & lstFound.List(i, 1) & " / " & lstFound.List(i, 2) & "]"
    Next
    TestState = "kind=" & cboKind.Text & " text=" & cboText.Text & " choices=" & cboText.ListCount & " saved=" & cboSaved.ListCount & " | head=" & lblHead.Caption & _
        " | rows=" & s & " | mark=" & btnMark.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "kind:N", "text:V", "whole", "case", "find", "row:N", "color:N", "clearcolor:N", "mark", "select", "show", "clear", "name:V", "pick:N", "save", "forget".
Public Function TestPress(ByVal what As String) As String
    Dim v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "kind": cboKind.ListIndex = CLng(v)
        Case "text": cboText.Text = v
        Case "whole": chkWhole.Value = Not chkWhole.Value
        Case "case": chkCase.Value = Not chkCase.Value
        Case "find": btnFind_Click
        Case "row": lstFound.ListIndex = CLng(v)
        Case "color": cboColor.ListIndex = CLng(v)
        Case "clearcolor": cboClear.ListIndex = CLng(v)
        Case "mark": btnMark_Click
        Case "select": btnSelect_Click
        Case "show": btnShow_Click
        Case "clear": btnClear_Click
        Case "name": cboSaved.Text = v
        Case "pick": cboSaved.ListIndex = CLng(v)
        Case "save": btnSave_Click
        Case "forget": btnForget_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
