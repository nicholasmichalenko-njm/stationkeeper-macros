' =====================================================================
' Stationkeeper Tools: the Cross-references window (1.68.0, open item 272, XP-3; Insert Cross-reference in 1.67.0). It stays open
' beside the document and has three views: the list of every reference with where it points and what to do about it; Insert; and
' Point It Elsewhere. The list and its repairs are in SKW_RefList, the writing in SKW_RefRange. The controls are built in code,
' so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents optAll As MSForms.OptionButton
Private WithEvents optLook As MSForms.OptionButton
Private WithEvents lstRefs As MSForms.ListBox
Private WithEvents btnDo As MSForms.CommandButton
Private WithEvents btnOpenIns As MSForms.CommandButton
Private WithEvents btnFix As MSForms.CommandButton
Private WithEvents btnAgain As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private WithEvents optTable As MSForms.OptionButton
Private WithEvents optFigure As MSForms.OptionButton
Private WithEvents optSection As MSForms.OptionButton
Private WithEvents txtFind As MSForms.TextBox
Private WithEvents lstPick As MSForms.ListBox
Private WithEvents lstTo As MSForms.ListBox
Private WithEvents cboReads As MSForms.ComboBox
Private WithEvents chkPage As MSForms.CheckBox
Private WithEvents optRange As MSForms.OptionButton
Private WithEvents optList As MSForms.OptionButton
Private WithEvents cboJoin As MSForms.ComboBox
Private WithEvents txtOwn As MSForms.TextBox
Private WithEvents btnInsert As MSForms.CommandButton
Private WithEvents btnPoint As MSForms.CommandButton
Private WithEvents btnBack As MSForms.CommandButton
Private lblSentence As MSForms.Label
Private lblTo As MSForms.Label
Private lblTarget As MSForms.Label
Private lblWhy As MSForms.Label
Private lblFind As MSForms.Label
Private lblReads As MSForms.Label
Private lblJoin As MSForms.Label
Private lblOwn As MSForms.Label
Private lblSays As MSForms.Label
Private lblWarn As MSForms.Label
Private lblStatus As MSForms.Label
Private mBusy As Boolean
Private mView As String                    ' list, insert or point
Private mTicks As Object                   ' places ticked in Insert, kept while the kind or Find changes
Private mRefs As Variant                   ' the list's rows: each reference's number
Private mPicks As Variant                  ' the picking list's rows: each place's number
Private mPointing As Long                  ' the reference being pointed elsewhere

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

Private Function AddOpt(ByVal nm As String, ByVal cap As String, ByVal grp As String, ByVal l As Single, ByVal t As Single, ByVal w As Single) As MSForms.OptionButton
    Dim c As MSForms.OptionButton
    Set c = AddCtl("Forms.OptionButton.1", nm, l, t, w, 18)
    c.Caption = cap
    c.GroupName = grp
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
    mBusy = True
    Set mTicks = CreateObject("Scripting.Dictionary")
    mView = "list"
    Me.Caption = "Cross-references"
    Me.Width = 660
    Me.Height = 372
    Me.BackColor = &HFFFFFF
    ' ---- the list
    Set optAll = AddOpt("optAll", "All", "look", 10, 8, 90)
    Set optLook = AddOpt("optLook", "To look at", "look", 104, 8, 130)
    optAll.Value = True
    Set lstRefs = AddCtl("Forms.ListBox.1", "lstRefs", 10, 30, 370, 232)
    lstRefs.ColumnCount = 3
    lstRefs.ColumnWidths = "128;64;170"
    lstRefs.ControlTipText = "Double-click one to see it in the document"
    Set lblSentence = AddLabel("lblSentence", "", 392, 30, 246, 74)
    Set lblTo = AddLabel("lblTo", "Points to", 392, 108, 246, 14)
    lblTo.Font.Bold = True
    Set lblTarget = AddLabel("lblTarget", "", 392, 124, 246, 52)
    Set lblWhy = AddLabel("lblWhy", "", 392, 180, 246, 52)
    Set btnDo = AddBtn("btnDo", "Point It Elsewhere...", 392, 238, 134, "")
    ' ---- Insert, and Point It Elsewhere
    Set optTable = AddOpt("optTable", "Tables", "kind", 10, 8, 62)
    Set optFigure = AddOpt("optFigure", "Figures", "kind", 76, 8, 64)
    Set optSection = AddOpt("optSection", "Sections", "kind", 144, 8, 72)
    optTable.Value = True
    Set lblFind = AddLabel("lblFind", "Find", 224, 10, 26, 14)
    Set txtFind = AddCtl("Forms.TextBox.1", "txtFind", 252, 7, 128, 19)
    Set lstPick = AddCtl("Forms.ListBox.1", "lstPick", 10, 30, 370, 232)
    lstPick.MultiSelect = fmMultiSelectMulti
    lstPick.ListStyle = fmListStyleOption
    Set lstTo = AddCtl("Forms.ListBox.1", "lstTo", 10, 30, 370, 232)
    Set lblReads = AddLabel("lblReads", "Reads as", 392, 34, 56, 14)
    Set cboReads = AddPick("cboReads", 452, 30, 186)
    Set chkPage = AddCtl("Forms.CheckBox.1", "chkPage", 452, 56, 180, 18)
    chkPage.Caption = "Add its page"
    chkPage.BackStyle = 0
    chkPage.Value = False
    Set optRange = AddOpt("optRange", "First through last", "many", 392, 30, 120)
    Set optList = AddOpt("optList", "A list", "many", 520, 30, 80)
    optRange.Value = True
    Set lblJoin = AddLabel("lblJoin", "Joined with", 392, 58, 60, 14)
    Set cboJoin = AddPick("cboJoin", 452, 54, 186)
    Set lblOwn = AddLabel("lblOwn", "Word or mark", 392, 84, 60, 26)
    Set txtOwn = AddCtl("Forms.TextBox.1", "txtOwn", 452, 80, 90, 19)
    txtOwn.MaxLength = 20
    Set lblSays = AddLabel("lblSays", "", 392, 114, 246, 52)
    lblSays.Font.Bold = True
    Set lblWarn = AddLabel("lblWarn", "", 392, 170, 246, 60)
    ' ---- below both
    Set lblStatus = AddLabel("lblStatus", "", 10, 268, 628, 28)
    Set btnOpenIns = AddBtn("btnOpenIns", "Insert...", 10, 300, 76, "A new reference at the cursor")
    Set btnFix = AddBtn("btnFix", "Fix the Sure Ones", 94, 300, 118, "Puts back lost links whose caption or heading is certain, and refreshes old numbers. Typed ones are left alone.")
    Set btnAgain = AddBtn("btnAgain", "Read Again", 220, 300, 84, "Reads the document again after you changed it; changes nothing")
    Set btnInsert = AddBtn("btnInsert", "Insert", 10, 300, 76, "Puts it at the cursor; one Ctrl+Z takes it out")
    Set btnPoint = AddBtn("btnPoint", "Point It Here", 10, 300, 96, "")
    Set btnBack = AddBtn("btnBack", "Back to the List", 114, 300, 104, "")
    Set btnClose = AddBtn("btnClose", "Close", 574, 300, 64, "")
    btnClose.Cancel = True
    FillReads
    FillJoins
    frmSKWBrand.Dress Me, "Cross-references", "Stationkeeper Tools   |   one Ctrl+Z takes a change back   |   " & SKW_VERSION, "btnOpenIns"
    mBusy = False
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

' view: list, look (those to look at) or insert. Reads the document in front.
Public Sub StartOn(ByVal view As String)
    Dim msg As String
    mTicks.RemoveAll
    msg = SKW_RlRead()
    mBusy = True
    FillJoins                                       ' the Rules row may have changed
    If view = "look" Then optLook.Value = True Else optAll.Value = True
    mBusy = False
    FillRefs 0
    If view = "insert" Then ShowView "insert" Else ShowView "list"
    lblStatus.Caption = msg
End Sub

Private Sub ShowView(ByVal v As String)
    Dim onList As Boolean
    mView = v
    onList = (v = "list")
    optAll.Visible = onList: optLook.Visible = onList: lstRefs.Visible = onList
    lblSentence.Visible = onList: lblTo.Visible = onList: lblTarget.Visible = onList: lblWhy.Visible = onList
    btnOpenIns.Visible = onList: btnFix.Visible = onList: btnAgain.Visible = onList
    optTable.Visible = Not onList: optFigure.Visible = Not onList: optSection.Visible = Not onList
    lblFind.Visible = Not onList: txtFind.Visible = Not onList: btnBack.Visible = Not onList
    lstPick.Visible = (v = "insert"): btnInsert.Visible = (v = "insert")
    lstTo.Visible = (v = "point"): btnPoint.Visible = (v = "point")
    lblStatus.Caption = ""
    If onList Then
        ShowRef
    Else
        btnDo.Visible = False
        FillPicks
    End If
    If v <> "insert" Then ShowSays
End Sub

' ---------------------------------------------------------------------
' The list
' ---------------------------------------------------------------------
Private Sub FillRefs(ByVal pick As Long)
    Dim v As Variant, f As Variant, i As Long
    mBusy = True
    optAll.Caption = "All " & SKW_RlCount(False)
    optLook.Caption = "To look at " & SKW_RlCount(True)
    lstRefs.Clear
    v = Split(SKW_RlRows(optLook.Value), vbCr)
    mRefs = v
    For i = 0 To UBound(v)
        f = Split(v(i), vbTab)
        mRefs(i) = f(0)
        lstRefs.AddItem f(2)
        lstRefs.List(i, 1) = f(1)
        lstRefs.List(i, 2) = f(3)
    Next
    btnFix.Enabled = SKW_RlSure()
    If pick >= lstRefs.ListCount Then pick = lstRefs.ListCount - 1
    If pick >= 0 Then lstRefs.ListIndex = pick
    mBusy = False
    ShowRef
End Sub

Private Function RefNow() As Long
    If lstRefs.ListIndex >= 0 Then RefNow = CLng(mRefs(lstRefs.ListIndex))
End Function

Private Sub ShowRef()
    Dim n As Long, can As String
    If mBusy Or mView <> "list" Then Exit Sub
    n = RefNow()
    If n = 0 Then
        lblSentence.Caption = IIf(SKW_RlCount(False) = 0, "This document has no cross-references yet. Insert... puts one in.", "Nothing to look at.")
        lblTarget.Caption = "": lblWhy.Caption = "": lblTo.Visible = False: btnDo.Visible = False
        Exit Sub
    End If
    lblTo.Visible = True
    lblSentence.Caption = SKW_RlTell(n, "sentence")
    lblTarget.Caption = SKW_RlTell(n, "target")
    lblWhy.Caption = SKW_RlTell(n, "why")
    can = SKW_RlCan(n)
    btnDo.Visible = (Len(can) > 0)
    btnDo.Caption = IIf(can = "link", "Make It Live", "Point It Elsewhere...")
    btnDo.ControlTipText = IIf(can = "link", "Word's own reference in place of the typed words", "Pick the table, figure or section it should point to")
End Sub

Private Sub optAll_Click()
    If Not mBusy Then FillRefs 0
End Sub

Private Sub optLook_Click()
    If Not mBusy Then FillRefs 0
End Sub

Private Sub lstRefs_Click()
    If mBusy Then Exit Sub
    lblStatus.Caption = ""
    ShowRef
End Sub

Private Sub lstRefs_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    lblStatus.Caption = SKW_RlShow(RefNow())
End Sub

Private Sub Did(ByVal s As String)
    Dim at As Long
    at = lstRefs.ListIndex
    FillRefs at                                     ' in To look at, the next one takes its place
    lblStatus.Caption = s
End Sub

Private Sub btnDo_Click()
    Dim n As Long
    n = RefNow()
    If SKW_RlCan(n) = "link" Then
        Did SKW_RlLink(n)
    ElseIf SKW_RlCan(n) = "point" Then
        mPointing = n
        ShowView "point"
        lblStatus.Caption = "Pick what " & SKW_Excerpt(lstRefs.List(lstRefs.ListIndex, 0), 60) & " should point to."
    End If
End Sub

Private Sub btnFix_Click()
    Did SKW_RlFix()
End Sub

Private Sub btnAgain_Click()
    Dim s As String
    s = SKW_RlRead()
    Did IIf(Len(s) > 0, s, "Read again.")
End Sub

Private Sub btnOpenIns_Click()
    mTicks.RemoveAll
    ShowView "insert"
End Sub

Private Sub btnBack_Click()
    ShowView "list"
End Sub

' ---------------------------------------------------------------------
' Picking a table, figure or section
' ---------------------------------------------------------------------
Private Function KindNow() As String
    KindNow = IIf(optSection.Value, "Section", IIf(optFigure.Value, "Figure", "Table"))
End Function

Private Sub FillReads()
    Dim k As String, at As Long
    k = IIf(KindNow() = "Section", "Section 2.1", KindNow() & " 2-1")
    at = cboReads.ListIndex
    cboReads.Clear
    cboReads.AddItem k
    cboReads.AddItem Mid$(k, InStr(k, " ") + 1) & ", the number alone"
    cboReads.AddItem k & ", with its title"
    cboReads.AddItem "Its title alone"
    cboReads.ListIndex = IIf(at < 0, 0, at)
End Sub

' The word set on Rules comes first.
Private Sub FillJoins()
    Dim rule As String, v As Variant
    rule = SKW_RgRule()
    cboJoin.Clear
    cboJoin.AddItem IIf(LCase$(rule) = "en dash", ChrW(8211) & " (en dash)", rule) & " (your rule)"
    For Each v In Array("through", "to", "En dash")
        If LCase$(v) <> LCase$(rule) Then cboJoin.AddItem IIf(v = "En dash", ChrW(8211) & " (en dash)", v)
    Next
    cboJoin.AddItem "My own..."
    cboJoin.ListIndex = 0
End Sub

' The word between the two ends, with its spaces; "" when his own can't be used.
Private Function JoinNow() As String
    Dim v As String
    If cboJoin.ListIndex <= 0 Then JoinNow = SKW_RgJoin(): Exit Function
    v = cboJoin.List(cboJoin.ListIndex, 0)
    If v = "My own..." Then
        If SKW_RgJoinOk(txtOwn.Text) Then JoinNow = SKW_RgJoined(txtOwn.Text)
    ElseIf InStr(v, "en dash") > 0 Then
        JoinNow = SKW_RgJoined("En dash")
    Else
        JoinNow = SKW_RgJoined(v)
    End If
End Function

Private Sub FillPicks()
    Dim v As Variant, i As Long, at As Long, l As MSForms.ListBox
    If mBusy Then Exit Sub
    mBusy = True
    FillReads
    If mView = "point" Then Set l = lstTo Else Set l = lstPick
    l.Clear
    v = Split(SKW_RgRows(KindNow(), txtFind.Text), vbCr)
    mPicks = v
    For i = 0 To UBound(v)
        at = InStr(v(i), "|")
        mPicks(i) = Left$(v(i), at - 1)
        l.AddItem Mid$(v(i), at + 1)
        If mView = "insert" Then
            If mTicks.Exists(CStr(mPicks(i))) Then l.Selected(i) = True
        End If
    Next
    mBusy = False
    If UBound(v) < 0 Then lblStatus.Caption = SKW_RgNone(KindNow(), txtFind.Text) Else lblStatus.Caption = ""
    ShowSays
End Sub

Private Function PicksNow() As String
    PicksNow = Join(mTicks.Keys, "|")
End Function

Private Function ReadsNow() As String
    ReadsNow = Split("label|number|title|words", "|")(IIf(cboReads.ListIndex < 0, 0, cboReads.ListIndex))
End Function

Private Function ManyNow() As String
    ManyNow = IIf(optList.Value, "list", "range")
End Function

Private Sub ShowSays()
    Dim ins As Boolean, many As Boolean, own As Boolean
    If mBusy Then Exit Sub
    ins = (mView = "insert")
    many = ins And mTicks.Count > 1
    own = many And ManyNow() = "range" And cboJoin.ListIndex = cboJoin.ListCount - 1
    lblReads.Visible = ins And Not many: cboReads.Visible = ins And Not many: chkPage.Visible = ins And Not many
    optRange.Visible = many: optList.Visible = many
    lblJoin.Visible = many And ManyNow() = "range": cboJoin.Visible = many And ManyNow() = "range"
    lblOwn.Visible = own: txtOwn.Visible = own
    lblSays.Visible = ins: lblWarn.Visible = ins
    btnPoint.Enabled = (mView = "point" And lstTo.ListIndex >= 0)
    If Not ins Then Exit Sub
    btnInsert.Enabled = SKW_RgCan(PicksNow(), ReadsNow(), chkPage.Value, ManyNow(), JoinNow())
    If btnInsert.Enabled Then
        lblSays.Caption = SKW_RgSays(PicksNow(), ReadsNow(), chkPage.Value, ManyNow(), JoinNow())
        lblWarn.Caption = SKW_RgWarn(PicksNow(), ManyNow(), JoinNow())
    Else
        lblSays.Caption = ""
        lblWarn.Caption = SKW_RgSays(PicksNow(), ReadsNow(), chkPage.Value, ManyNow(), JoinNow())
    End If
End Sub

Private Sub optTable_Click()
    ClearTicks
End Sub

Private Sub optFigure_Click()
    ClearTicks
End Sub

Private Sub optSection_Click()
    ClearTicks
End Sub

' Ticks out of sight would go in unseen, so another kind starts with none.
Private Sub ClearTicks()
    If mBusy Then Exit Sub
    mTicks.RemoveAll
    FillPicks
End Sub

Private Sub txtFind_Change()
    FillPicks
End Sub

Private Sub lstPick_Change()
    Dim i As Long
    If mBusy Then Exit Sub
    For i = 0 To lstPick.ListCount - 1
        If lstPick.Selected(i) Then
            mTicks(CStr(mPicks(i))) = True
        ElseIf mTicks.Exists(CStr(mPicks(i))) Then
            mTicks.Remove CStr(mPicks(i))
        End If
    Next
    lblStatus.Caption = ""
    ShowSays
End Sub

Private Sub lstTo_Click()
    ShowSays
End Sub

Private Sub lstTo_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    btnPoint_Click
End Sub

Private Sub cboReads_Change()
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

Private Sub cboJoin_Change()
    ShowSays
End Sub

Private Sub txtOwn_Change()
    ShowSays
End Sub

Private Sub btnInsert_Click()
    Dim s As String, bad As String
    s = SKW_RgPut(PicksNow(), ReadsNow(), chkPage.Value, ManyNow(), JoinNow())
    bad = SKW_RlRead()                              ' the new one is in the list
    mTicks.RemoveAll
    FillRefs 0
    FillPicks
    lblStatus.Caption = s & IIf(Len(bad) > 0, " " & bad, "")
End Sub

Private Sub btnPoint_Click()
    Dim s As String
    If lstTo.ListIndex < 0 Then Exit Sub
    s = SKW_RlPoint(mPointing, CLng(mPicks(lstTo.ListIndex)))
    ShowView "list"
    Did s
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long
    TestState = "view=" & mView
    If mView = "list" Then
        TestState = TestState & " | " & optAll.Caption & " | " & optLook.Caption & " | row=" & lstRefs.ListIndex
        For i = 0 To lstRefs.ListCount - 1
            TestState = TestState & " | [" & lstRefs.List(i, 0) & "; " & lstRefs.List(i, 1) & "; " & lstRefs.List(i, 2) & "]"
        Next
        TestState = TestState & " | sentence=" & Replace(lblSentence.Caption, vbCr, " / ") & " | target=" & Replace(lblTarget.Caption, vbCr, " / ") & " | why=" & lblWhy.Caption & _
            " | do=" & IIf(btnDo.Visible, btnDo.Caption, "") & " | fix=" & btnFix.Enabled
    ElseIf mView = "insert" Then
        TestState = TestState & " | kind=" & KindNow() & " picks=" & mTicks.Count & " reads=" & ReadsNow() & " many=" & IIf(optRange.Visible, ManyNow(), "") & " own=" & txtOwn.Visible & _
            " | says=" & lblSays.Caption & " | warn=" & lblWarn.Caption & " | insert=" & btnInsert.Enabled
    Else
        TestState = TestState & " | kind=" & KindNow() & " rows=" & lstTo.ListCount & " | point=" & btnPoint.Enabled
    End If
    TestState = TestState & " | status=" & lblStatus.Caption
End Function

' what: "row:N", "tick:N", "to:N", "reads:N", "join:N" (all from 0), "find:words", "own:words", or a button or choice by its short name.
Public Function TestPress(ByVal what As String) As String
    Dim v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "all": optAll.Value = True
        Case "look": optLook.Value = True
        Case "row": lstRefs.ListIndex = CLng(v)
        Case "do": btnDo_Click
        Case "fix": btnFix_Click
        Case "again": btnAgain_Click
        Case "openinsert": btnOpenIns_Click
        Case "back": btnBack_Click
        Case "tables": optTable.Value = True
        Case "figures": optFigure.Value = True
        Case "sections": optSection.Value = True
        Case "find": txtFind.Text = v
        Case "tick": lstPick.Selected(CLng(v)) = Not lstPick.Selected(CLng(v))
        Case "reads": cboReads.ListIndex = CLng(v)
        Case "page": chkPage.Value = Not chkPage.Value
        Case "range": optRange.Value = True
        Case "list": optList.Value = True
        Case "join": cboJoin.ListIndex = CLng(v)
        Case "own": txtOwn.Text = v
        Case "insert": btnInsert_Click
        Case "to": lstTo.ListIndex = CLng(v)
        Case "point": btnPoint_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
