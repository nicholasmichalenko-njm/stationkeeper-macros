' =====================================================================
' Stationkeeper Tools: Fix This Table (1.66.0, open item 269, QP-4). The table at the cursor takes the look of one of the
' effort's table Quick Parts. The list and the picture come from the effort's template; the work is in SKW_FixTable. The
' controls are built in code, so this form needs no designer.
' =====================================================================
Option Explicit

Private Const PIC_ROWS As Long = 6
Private Const PIC_COLS As Long = 8
Private Const PIC_LEFT As Single = 210
Private Const PIC_TOP As Single = 62
Private Const PIC_WIDE As Single = 230

Private WithEvents lstDesigns As MSForms.ListBox
Private WithEvents cboHeads As MSForms.ComboBox
Private WithEvents cboFirst As MSForms.ComboBox
Private WithEvents btnAgain As MSForms.CommandButton
Private WithEvents btnAll As MSForms.CommandButton
Private WithEvents btnFix As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private chkOthers As MSForms.CheckBox
Private lblTable As MSForms.Label
Private lblKnown As MSForms.Label
Private lblStatus As MSForms.Label
Private mHere As Object
Private mHeadsSet As Boolean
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
    Dim c As MSForms.Label, i As Long, j As Long
    mBusy = True
    Me.Caption = "Fix This Table"
    Me.Width = 466
    Me.Height = 366
    Me.BackColor = &HFFFFFF
    Set lblTable = AddLabel("lblTable", "", 10, 10, 430, 14)
    lblTable.Font.Bold = True
    Set lblKnown = AddLabel("lblKnown", "", 10, 26, 430, 28)
    Set lstDesigns = AddCtl("Forms.ListBox.1", "lstDesigns", 10, PIC_TOP, 190, 98)
    lstDesigns.ControlTipText = "The effort's table Quick Parts"
    For i = 1 To PIC_ROWS
        For j = 1 To PIC_COLS
            Set c = AddCtl("Forms.Label.1", "pic" & i & "_" & j, PIC_LEFT, PIC_TOP, 10, 15)
            c.Font.Size = 7
            c.BorderStyle = 1
            c.BorderColor = &HC0C0C0
            c.WordWrap = False
            c.Visible = False
        Next
    Next
    Set c = AddLabel("lblFirst", "The first row is", 10, 171, 74, 14)
    Set cboFirst = AddCtl("Forms.ComboBox.1", "cboFirst", 88, 168, 112, 20)
    cboFirst.Style = fmStyleDropDownList
    cboFirst.AddItem "a caption"
    cboFirst.AddItem "a header row"
    Set c = AddLabel("lblHeads", "Header rows", 210, 171, 60, 14)
    Set cboHeads = AddCtl("Forms.ComboBox.1", "cboHeads", 272, 168, 60, 20)
    cboHeads.Style = fmStyleDropDownList
    For i = 0 To 3
        cboHeads.AddItem CStr(i)
    Next
    Set lblStatus = AddLabel("lblStatus", "", 10, 194, 430, 54)
    Set btnAgain = AddBtn("btnAgain", "Look again", 196, 250, 82, "Reads the table the cursor is in now")
    Set btnFix = AddBtn("btnFix", "Fix this table", 286, 250, 84, "Gives this table the look picked above. One Ctrl+Z undoes it")
    Set btnClose = AddBtn("btnClose", "Close", 378, 250, 62, "")
    btnClose.Cancel = True
    Set chkOthers = AddCheck("chkOthers", "", 10, 284, 300)
    Set btnAll = AddBtn("btnAll", "Fix every table", 340, 281, 100, "Fixes the tables in a copy of the document and lists them. This document is not changed")
    frmSKWBrand.Dress Me, "Fix This Table", "Stationkeeper Tools   |   words and merged cells stay   |   " & SKW_VERSION, "btnFix"
    mBusy = False
    LookNow
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

' Reads the table at the cursor and fills the window.
Private Sub LookNow()
    Dim why As String, z As Object, i As Long, n As Long, others As Long
    mBusy = True
    Set mHere = SKW_FtHere(why)
    lblStatus.Caption = ""
    lblKnown.Caption = ""
    lstDesigns.Clear
    For Each z In SKW_DesignRows("table_designs")
        lstDesigns.AddItem z("name")
    Next
    cboFirst.ListIndex = -1
    mHeadsSet = False
    If mHere Is Nothing Then
        lblTable.Caption = why
        If lstDesigns.ListCount > 0 Then lstDesigns.ListIndex = 0
    Else
        lblTable.Caption = mHere("words")
        If mHere("known") > 0 Then
            lstDesigns.ListIndex = mHere("known") - 1
            lblKnown.Caption = "It is " & lstDesigns.List(lstDesigns.ListIndex) & IIf(mHere("old"), ", and that design has changed since.", ".")
        Else
            lstDesigns.ListIndex = mHere("guess") - 1
            lblKnown.Caption = "It does not say which design it is. The nearest one is picked; pick another if that is wrong. It is remembered after this."
        End If
        If mHere("first") = "caption" Then cboFirst.ListIndex = 0
        If mHere("first") = "header" Then cboFirst.ListIndex = 1
        If mHere("heads") > 0 Then mHeadsSet = True: cboHeads.ListIndex = IIf(mHere("heads") > 3, 3, mHere("heads"))
    End If
    If lstDesigns.ListCount > 0 And Documents.Count > 0 Then SKW_FtCount ActiveDocument, n, others
    chkOthers.Caption = "Also the " & others & IIf(others = 1, " table that does", " tables that do") & " not say a design: use the one picked"
    chkOthers.Value = False
    chkOthers.Visible = others > 0
    btnAll.Enabled = lstDesigns.ListCount > 0 And n + others > 0
    mBusy = False
    ShowPick
End Sub

Private Sub ShowPick()
    Dim z As Object
    If mBusy Then Exit Sub
    If lstDesigns.ListIndex >= 0 Then
        Set z = SKW_DesignRows("table_designs")(lstDesigns.ListIndex + 1)
        If Not mHeadsSet Then
            mBusy = True
            cboHeads.ListIndex = IIf(SKW_DesignHeads(z) > 3, 3, SKW_DesignHeads(z))
            mBusy = False
        End If
        Draw z
    End If
    cboFirst.Enabled = Not mHere Is Nothing
    cboHeads.Enabled = Not mHere Is Nothing
    btnFix.Enabled = (Not mHere Is Nothing) And lstDesigns.ListIndex >= 0 And cboFirst.ListIndex >= 0
    If Not mHere Is Nothing And cboFirst.ListIndex < 0 Then lblStatus.Caption = "Say what the first row is. It is one cell across, and nothing says if it is a caption or a header."
End Sub

' The picture: the design's rows, their fills and what each is.
Private Sub Draw(ByVal z As Object)
    Dim i As Long, j As Long, x As Object, c As Object, k As Object, at As Single, w As Single, cols As Long, one As Object
    For i = 1 To PIC_ROWS
        For j = 1 To PIC_COLS
            Me.Controls("pic" & i & "_" & j).Visible = False
        Next
    Next
    cols = z("columns")
    If cols < 1 Then cols = 1
    i = 0
    For Each x In z("rows")
        i = i + 1
        If i > PIC_ROWS Then Exit For
        at = PIC_LEFT
        j = 0
        For Each c In x("cells")
            j = j + 1
            If j > PIC_COLS Then Exit For
            w = PIC_WIDE * c("span") / cols
            Set k = Me.Controls("pic" & i & "_" & j)
            k.Left = at
            k.Top = lstDesigns.Top + (i - 1) * 16         ' beside the list, which the blue header moved down
            k.Width = w
            k.BackStyle = 1                               ' the header's Dress makes a white label see-through
            k.BackColor = SKW_FtColor(c("fill"), &HFFFFFF)
            k.ForeColor = IIf(SKW_FtDark(k.BackColor), &HFFFFFF, &H404040)
            k.TextAlign = c("align") + 1
            If c("align") > 2 Then k.TextAlign = 1
            k.Caption = IIf(j = 1, " " & RoleWord(x("role")), "")
            k.Visible = True
            at = at + w
        Next
    Next
End Sub

Private Function RoleWord(ByVal role As String) As String
    Select Case role
        Case "caption": RoleWord = "Caption"
        Case "header": RoleWord = "Header"
        Case "band": RoleWord = "Every other row"
        Case "total": RoleWord = "Total"
        Case "note": RoleWord = "Note"
        Case Else: RoleWord = "Text"
    End Select
End Function

' The cursor can move while the window is open. A table that is not the one shown is shown first, never fixed unseen.
Private Function SameTable() As Boolean
    Dim now_ As Object, why As String
    Set now_ = SKW_FtHere(why)
    If now_ Is Nothing Then LookNow: lblStatus.Caption = "": Exit Function
    If now_("start") = mHere("start") And now_("words") = mHere("words") And now_("doc") Is mHere("doc") Then SameTable = True: Exit Function
    LookNow
    lblStatus.Caption = "The cursor is in another table now, shown above. Press Fix This Table again if that is the one."
End Function

Private Sub lstDesigns_Click()
    ShowPick
End Sub

Private Sub cboFirst_Change()
    If mBusy Then Exit Sub
    lblStatus.Caption = ""
    ShowPick
End Sub

Private Sub cboHeads_Change()
    If mBusy Then Exit Sub
    mHeadsSet = True
End Sub

Private Sub btnAgain_Click()
    LookNow
End Sub

Private Sub btnFix_Click()
    Dim said As String, ok As Boolean
    If mHere Is Nothing Then Exit Sub
    If Not SameTable() Then Exit Sub
    said = SKW_FtFix(mHere, lstDesigns.ListIndex + 1, IIf(cboFirst.ListIndex = 0, "caption", "header"), cboHeads.ListIndex, ok)
    If ok Then LookNow
    lblStatus.Caption = said
End Sub

Private Sub btnAll_Click()
    If Documents.Count = 0 Then Exit Sub
    lblStatus.Caption = SKW_FtFixAll(ActiveDocument, lstDesigns.ListIndex + 1, chkOthers.Value)
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long, s As String
    For i = 1 To PIC_ROWS
        If Me.Controls("pic" & i & "_1").Visible Then s = s & Trim$(Me.Controls("pic" & i & "_1").Caption) & ","
    Next
    TestState = "table=" & lblTable.Caption & " | known=" & lblKnown.Caption & " | design=" & lstDesigns.ListIndex & " of " & lstDesigns.ListCount & " | picture=" & s & _
        " | first=" & cboFirst.ListIndex & " heads=" & cboHeads.ListIndex & " fix=" & btnFix.Enabled & " all=" & btnAll.Enabled & " | others=" & chkOthers.Caption & "/" & chkOthers.Visible & " | status=" & lblStatus.Caption
End Function

' Where the picture is and whether its colors show: under the words above it, over the boxes below it, inside the window.
Public Function TestPicture() As String
    Dim i As Long, j As Long, k As Object, n As Long, fills As Long, under As Boolean, over As Boolean, inside As Boolean, solid As Boolean, plain As Boolean
    under = True: over = True: inside = True: solid = True: plain = True
    For i = 1 To PIC_ROWS
        For j = 1 To PIC_COLS
            Set k = Me.Controls("pic" & i & "_" & j)
            If k.Visible Then
                n = n + 1
                If k.Top < lblKnown.Top + lblKnown.Height Then under = False
                If k.Top + k.Height > cboFirst.Top Then over = False
                If k.Left + k.Width > Me.InsideWidth Then inside = False
                If k.BackStyle <> 1 Then solid = False
                If k.BackColor <> &HFFFFFF Then fills = fills + 1
                If k.ForeColor = k.BackColor Then plain = False
            End If
        Next
    Next
    TestPicture = "cells=" & n & " under=" & under & " over=" & over & " inside=" & inside & " solid=" & solid & " readable=" & plain & " filled=" & fills
End Function

' what: "design:N", "first:N", "heads:N", "others", "again", "fix", "all".
Public Function TestPress(ByVal what As String) As String
    Dim v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "design": lstDesigns.ListIndex = CLng(v)
        Case "first": cboFirst.ListIndex = CLng(v)
        Case "heads": cboHeads.ListIndex = CLng(v)
        Case "others": chkOthers.Value = Not chkOthers.Value
        Case "again": btnAgain_Click
        Case "fix": btnFix_Click
        Case "all": btnAll_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
