' =====================================================================
' Stationkeeper Tools: Fit to Page Limit (1.56.0, PL-2 and PL-3 of claude/stationkeeper-where-things-stand-direction.md)
' A window beside the document, built as Keep Together's is. It opens on a report and changes nothing. At the top, the
' limit in use, the count against it and what is not counted. Then Sizes and spacing, ready to fix: one row each with its
' tick, from what to what, what the RFP allows and about how much it saves. Then where else space is going, by hand, with
' Show; when the volume is still over, each section against its page budget. Nothing is ticked at the start. Tighten
' Ticked changes the whole volume and Word counts again; Undo Last Fix goes back one fix at a time. The work is in
' SKW_PageFit; the controls are built in code, so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents cboLimit As MSForms.ComboBox
Private WithEvents lstFix As MSForms.ListBox
Private WithEvents lstHand As MSForms.ListBox
Private WithEvents btnShow As MSForms.CommandButton
Private WithEvents btnCount As MSForms.CommandButton
Private WithEvents btnUndo As MSForms.CommandButton
Private WithEvents btnJoin As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lstSec As MSForms.ListBox
Private lblTop As MSForms.Label
Private lblNot As MSForms.Label
Private lblFix As MSForms.Label
Private lblOff As MSForms.Label
Private lblHand As MSForms.Label
Private lblSec As MSForms.Label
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
    c.Caption = SKW_Title(cap)
    Set AddBtn = c
End Function

Private Sub UserForm_Initialize()
    Dim a As Variant
    mBusy = True
    Me.Caption = "Fit to Page Limit"
    Me.Width = 580
    Me.Height = 548
    Me.BackColor = &HFFFFFF
    Set lblTop = AddLabel("lblTop", 10, 8, 350, 18)
    lblTop.Font.Bold = True
    lblTop.Font.Size = 11
    Set cboLimit = AddCtl("Forms.ComboBox.1", "cboLimit", 366, 6, 188, 20)
    cboLimit.Style = fmStyleDropDownList
    cboLimit.ControlTipText = "The page limit this document is counted against"
    For Each a In Split(SKW_PfLimits(), vbLf)
        If Len(a) > 0 Then cboLimit.AddItem a
    Next
    Set lblNot = AddLabel("lblNot", 10, 29, 544, 38)
    Set lblFix = AddLabel("lblFix", 10, 70, 544, 14)
    lblFix.Font.Bold = True
    Set lstFix = AddCtl("Forms.ListBox.1", "lstFix", 10, 86, 544, 112)
    lstFix.ColumnCount = 5
    lstFix.ColumnWidths = "0 pt;150 pt;150 pt;165 pt;60 pt"
    lstFix.ListStyle = fmListStyleOption
    lstFix.MultiSelect = fmMultiSelectMulti
    Set lblOff = AddLabel("lblOff", 10, 200, 544, 38)
    Set lblHand = AddLabel("lblHand", 10, 241, 544, 14)
    lblHand.Font.Bold = True
    Set lstHand = AddCtl("Forms.ListBox.1", "lstHand", 10, 257, 470, 84)
    lstHand.ColumnCount = 4
    lstHand.ColumnWidths = "0 pt;180 pt;40 pt;245 pt"
    Set btnShow = AddBtn("btnShow", "Show", 490, 257, 64)
    btnShow.ControlTipText = "Takes the document to the highlighted place and selects it; this window stays open"
    Set lblSec = AddLabel("lblSec", 10, 345, 544, 14)
    lblSec.Font.Bold = True
    Set lstSec = AddCtl("Forms.ListBox.1", "lstSec", 10, 361, 544, 54)
    lstSec.ColumnCount = 3
    lstSec.ColumnWidths = "300 pt;120 pt;110 pt"
    Set lblStatus = AddLabel("lblStatus", 10, 419, 544, 40)
    Set btnCount = AddBtn("btnCount", "Count again", 10, 462, 90)
    btnCount.ControlTipText = "Reads the document and has Word count it again; changes nothing"
    Set btnUndo = AddBtn("btnUndo", "Undo last fix", 280, 462, 94)
    btnUndo.ControlTipText = "Takes back the last fix made here, one at a time"
    Set btnJoin = AddBtn("btnJoin", "Tighten ticked", 380, 462, 104)
    btnJoin.ControlTipText = "Changes the ticked sizes and spacing for the whole volume, then Word counts again"
    Set btnClose = AddBtn("btnClose", "Close", 490, 462, 64)
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Fit to Page Limit", "Stationkeeper Tools   |   words are never cut   |   " & SKW_VERSION, "btnJoin"
    mBusy = False
    Refresh
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

' Puts the window in step with the last count and list.
Private Sub Refresh()
    Dim r As Variant, b As Variant, n As Long, s As String
    mBusy = True
    lblTop.Caption = SKW_PfTop()
    lblTop.ForeColor = IIf(SKW_PfOver(), RGB(178, 34, 34), RGB(20, 40, 70))
    lblNot.Caption = SKW_PfNotCounted()
    cboLimit.Visible = cboLimit.ListCount > 0
    cboLimit.ListIndex = SKW_PfLimitRow() - 1
    lstFix.Clear
    For Each r In Split(SKW_PfFixes(), vbLf)
        If Len(r) > 0 Then
            b = Split(r, "|")
            lstFix.AddItem b(0)
            lstFix.List(n, 1) = b(1)
            lstFix.List(n, 2) = b(2)
            lstFix.List(n, 3) = b(3)
            lstFix.List(n, 4) = b(4)
            lstFix.Selected(n) = (b(5) = "1")
            n = n + 1
        End If
    Next
    lblFix.Caption = IIf(n > 0, "Sizes and spacing: ready to fix  (what changes, what the RFP says, pages saved)", "Sizes and spacing: nothing to tighten")
    lblOff.Caption = SKW_PfNotOffered()
    lstHand.Clear
    n = 0
    For Each r In Split(SKW_PfByHand(), vbLf)
        If Len(r) > 0 Then
            b = Split(r, "|")
            lstHand.AddItem b(0)
            lstHand.List(n, 1) = b(1)
            lstHand.List(n, 2) = "p. " & b(2)
            lstHand.List(n, 3) = b(3)
            n = n + 1
        End If
    Next
    lblHand.Caption = IIf(n > 0, "Where else space is going, and what to check against the RFP: by hand for now", "Where else space is going: nothing found")
    btnShow.Enabled = n > 0
    lstSec.Clear
    n = 0
    If SKW_PfOver() Then s = SKW_PfSections()
    For Each r In Split(s, vbLf)
        If Len(r) > 0 Then
            b = Split(r, "|")
            lstSec.AddItem b(0)
            lstSec.List(n, 1) = b(1) & " of " & b(2) & " pages"
            lstSec.List(n, 2) = b(3)
            n = n + 1
        End If
    Next
    lstSec.Visible = n > 0
    If n > 0 Then
        lblSec.Caption = "Sections against their page budgets. The volume lead decides where words come out."
    ElseIf SKW_PfOver() Then
        lblSec.Caption = "Still over. The volume lead decides where words come out."
    Else
        lblSec.Caption = ""
    End If
    Buttons
    mBusy = False
End Sub

Private Sub Buttons()
    btnJoin.Enabled = SKW_PfTickedCount() > 0
    btnUndo.Enabled = SKW_PfDoneCount() > 0
End Sub

Private Sub cboLimit_Change()
    Dim msg As String
    If mBusy Or cboLimit.ListIndex < 0 Then Exit Sub
    SKW_PfUseLimit cboLimit.ListIndex + 1
    msg = SKW_PfScan(False)
    lblStatus.Caption = msg
    Refresh
End Sub

Private Sub lstFix_Change()
    Dim i As Long
    If mBusy Then Exit Sub
    For i = 0 To lstFix.ListCount - 1
        SKW_PfTick lstFix.List(i, 0), lstFix.Selected(i)
    Next
    Buttons
End Sub

Private Sub btnShow_Click()
    If lstHand.ListIndex < 0 Then lblStatus.Caption = "Pick a row first.": Exit Sub
    lblStatus.Caption = SKW_PfShow(lstHand.List(lstHand.ListIndex, 0))
End Sub

Private Sub lstHand_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    btnShow_Click
End Sub

Private Sub btnCount_Click()
    Dim msg As String
    msg = SKW_PfScan(False)
    lblStatus.Caption = IIf(Len(msg) > 0, msg, "Counted again by Word.")
    Refresh
End Sub

Private Sub btnUndo_Click()
    lblStatus.Caption = SKW_PfUndo()
    Refresh
End Sub

Private Sub btnJoin_Click()
    lblStatus.Caption = SKW_PfTighten()
    Refresh
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long, s As String
    s = "top=" & lblTop.Caption & " limit=" & cboLimit.Text & " fixes="
    For i = 0 To lstFix.ListCount - 1
        s = s & "[" & lstFix.List(i, 1) & " / " & lstFix.List(i, 2) & " / " & lstFix.List(i, 3) & " = " & lstFix.Selected(i) & "]"
    Next
    s = s & " | off=" & lblOff.Caption & " | hand=" & lstHand.ListCount & " | sections=" & lstSec.ListCount & " " & lblSec.Caption
    TestState = s & " | join=" & btnJoin.Enabled & " undo=" & btnUndo.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "row:N" (row N's tick, from 0), "show:N", "count", "join" (Tighten Ticked), "undo".
Public Function TestPress(ByVal what As String) As String
    Dim n As Long
    If InStr(what, ":") > 0 Then n = CLng(Split(what, ":")(1))
    Select Case Split(what, ":")(0)
        Case "row": lstFix.Selected(n) = Not lstFix.Selected(n)
        Case "show": lstHand.ListIndex = n: btnShow_Click
        Case "count": btnCount_Click
        Case "join": btnJoin_Click
        Case "undo": btnUndo_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
