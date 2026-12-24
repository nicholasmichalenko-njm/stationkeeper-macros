' =====================================================================
' Stationkeeper Tools: Insert a Field (1.67.0, RF-4). It stays open beside the document. The list on the left is the app's;
' the right side says what the picked one does, asks one or two questions, and shows an example and the code before it goes in.
' The work is in SKW_FieldNeed; the controls are built in code, so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents lstNeed As MSForms.ListBox
Private WithEvents cboOne As MSForms.ComboBox
Private WithEvents cboTwo As MSForms.ComboBox
Private WithEvents btnInsert As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblNote As MSForms.Label
Private lblOne As MSForms.Label
Private lblTwo As MSForms.Label
Private lblExample As MSForms.Label
Private lblCode As MSForms.Label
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

Private Sub UserForm_Initialize()
    Dim v As Variant, c As MSForms.Label
    mBusy = True
    Me.Caption = "Insert a Field"
    Me.Width = 560
    Me.Height = 350
    Me.BackColor = &HFFFFFF
    Set c = AddLabel("lblNeed", "What do you need?", 10, 10, 200, 14)
    Set lstNeed = AddCtl("Forms.ListBox.1", "lstNeed", 10, 26, 250, 226)
    Set lblNote = AddLabel("lblNote", "", 272, 26, 262, 40)
    Set lblOne = AddLabel("lblOne", "", 272, 70, 262, 14)
    Set cboOne = AddCtl("Forms.ComboBox.1", "cboOne", 272, 85, 262, 20)
    Set lblTwo = AddLabel("lblTwo", "", 272, 110, 262, 14)
    Set cboTwo = AddCtl("Forms.ComboBox.1", "cboTwo", 272, 125, 262, 20)
    Set lblExample = AddLabel("lblExample", "", 272, 152, 262, 28)
    lblExample.Font.Bold = True
    Set lblCode = AddLabel("lblCode", "", 272, 182, 262, 28)
    Set lblStatus = AddLabel("lblStatus", "", 272, 212, 262, 40)
    Set btnInsert = AddBtn("btnInsert", "Insert", 392, 258, 70, "Puts it at the cursor; one Ctrl+Z takes it out")
    Set btnClose = AddBtn("btnClose", "Close", 470, 258, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Insert a Field", "Stationkeeper Tools   |   one Ctrl+Z takes it out   |   " & SKW_VERSION, "btnInsert"
    For Each v In Split(SKW_FnNames(), vbCr)
        lstNeed.AddItem v
    Next
    mBusy = False
    If lstNeed.ListCount > 0 Then lstNeed.ListIndex = 0
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Private Function Row() As Long
    Row = lstNeed.ListIndex + 1
End Function

' A question and its answers. Lists to pick from are closed; a style, a label or a property can also be typed.
Private Sub FillAsk(ByVal k As Long, ByVal l As MSForms.Label, ByVal c As MSForms.ComboBox)
    Dim a As Variant, o As Variant, there As Boolean
    there = (SKW_FnAsks(Row()) >= k)
    l.Visible = there: c.Visible = there
    c.Clear
    l.Caption = ""
    If Not there Then Exit Sub
    a = Split(SKW_FnAsk(Row(), k), vbTab)
    l.Caption = a(0)
    c.Style = IIf(a(1) = "pick" Or a(1) = "level", fmStyleDropDownList, fmStyleDropDownCombo)
    For Each o In Split(a(3), vbLf)
        c.AddItem o
    Next
    If c.ListCount > 0 And c.Style = fmStyleDropDownList Then c.ListIndex = 0 Else c.Text = a(2)
End Sub

Private Function Given() As String
    If Not cboOne.Visible Then Exit Function
    Given = cboOne.Text
    If cboTwo.Visible Then Given = Given & vbTab & cboTwo.Text
End Function

Private Sub lstNeed_Click()
    If mBusy Or lstNeed.ListIndex < 0 Then Exit Sub
    mBusy = True
    FillAsk 1, lblOne, cboOne
    FillAsk 2, lblTwo, cboTwo
    mBusy = False
    ShowIt
End Sub

Private Sub ShowIt()
    Dim bad As String, id As String, s As String
    If mBusy Then Exit Sub
    id = SKW_FnSays(Row(), "id")
    bad = SKW_FnProblem(Row(), Given())
    lblNote.Caption = IIf(id = "range", "Insert opens Reference a Range, where you pick the first and the last.", IIf(id = "ref_page", "The number and the page both follow the caption.", SKW_FnSays(Row(), "note")))
    s = ""
    If Len(bad) = 0 Then s = SKW_FnExample(Row(), Given())
    lblExample.Caption = IIf(Len(s) > 0, "Example: " & s, "")
    s = SKW_FnText(Row(), Given())
    lblCode.Caption = IIf(Len(s) > 0, "Code: " & s, "")
    lblStatus.Caption = bad
    btnInsert.Enabled = (Len(bad) = 0)
End Sub

Private Sub cboOne_Change()
    Dim v As Variant
    If mBusy Then Exit Sub
    If SKW_FnSays(Row(), "id") = "ref_page" Then
        mBusy = True
        cboTwo.Clear
        For Each v In Split(SKW_FnCaptions(cboOne.Text), vbLf)
            cboTwo.AddItem v
        Next
        If cboTwo.ListCount > 0 Then cboTwo.ListIndex = 0
        mBusy = False
    End If
    ShowIt
End Sub

Private Sub cboTwo_Change()
    ShowIt
End Sub

Private Sub btnInsert_Click()
    If SKW_FnSays(Row(), "id") = "range" Then
        Unload Me
        ReferenceRange
        Exit Sub
    End If
    lblStatus.Caption = SKW_FnPut(Row(), Given())
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    TestState = "need=" & SKW_FnSays(Row(), "name") & " | note=" & lblNote.Caption & " | asks=" & IIf(cboOne.Visible, lblOne.Caption & "=" & cboOne.Text, "") & IIf(cboTwo.Visible, "; " & lblTwo.Caption & "=" & cboTwo.Text, "") & _
        " | " & Replace(lblExample.Caption, "Example: ", "example=") & " | " & Replace(lblCode.Caption, "Code: ", "code=") & " | insert=" & btnInsert.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "need:N" (from 0), "one:answer", "two:answer", "insert".
Public Function TestPress(ByVal what As String) As String
    Dim v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "need": lstNeed.ListIndex = CLng(v)
        Case "one": cboOne.Text = v
        Case "two": cboTwo.Text = v
        Case "insert": btnInsert_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
