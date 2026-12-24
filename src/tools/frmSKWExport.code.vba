' =====================================================================
' Stationkeeper Tools: Export Comments and Changes (1.64.0, WM-5). Pick what to write out, whose, and where to; the bold
' line says how many rows there are. The work is in SKW_Export; the controls are built in code, so this form needs no
' designer.
' =====================================================================
Option Explicit

Private WithEvents cboWhat As MSForms.ComboBox
Private WithEvents cboWho As MSForms.ComboBox
Private WithEvents btnExport As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private cboTo As MSForms.ComboBox
Private chkPlaces As MSForms.CheckBox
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
    KindAt = Split(Split(SKW_EX_KINDS, "|")(cboWhat.ListIndex), "=")(0)
End Function

Private Function WhoAt() As String
    If cboWho.ListIndex > 0 Then WhoAt = cboWho.Text
End Function

Private Sub UserForm_Initialize()
    Dim c As MSForms.Label, v As Variant
    mBusy = True
    Me.Caption = "Export Comments and Changes"
    Me.Width = 430
    Me.Height = 268
    Me.BackColor = &HFFFFFF
    Set c = AddLabel("lblWhat", "Write out", 10, 13, 70, 14)
    Set cboWhat = AddCtl("Forms.ComboBox.1", "cboWhat", 84, 10, 220, 20)
    cboWhat.Style = fmStyleDropDownList
    For Each v In Split(SKW_EX_KINDS, "|")
        cboWhat.AddItem Split(v, "=")(1)
    Next
    cboWhat.ListIndex = 0
    Set c = AddLabel("lblWho", "Reviewer", 10, 41, 70, 14)
    Set cboWho = AddCtl("Forms.ComboBox.1", "cboWho", 84, 38, 220, 20)
    cboWho.Style = fmStyleDropDownList
    Set c = AddLabel("lblTo", "To", 10, 69, 70, 14)
    Set cboTo = AddCtl("Forms.ComboBox.1", "cboTo", 84, 66, 220, 20)
    cboTo.Style = fmStyleDropDownList
    cboTo.AddItem "A new Excel workbook"
    cboTo.AddItem "A table in a new Word document"
    cboTo.ListIndex = 0
    Set chkPlaces = AddCheck("chkPlaces", "Page and line numbers", 84, 92, 180)
    chkPlaces.Value = True
    Set lblHead = AddLabel("lblHead", "", 10, 118, 394, 28)
    lblHead.Font.Bold = True
    Set lblStatus = AddLabel("lblStatus", "", 10, 146, 394, 28)
    Set btnExport = AddBtn("btnExport", "Export", 262, 178, 70, "Opens the new file, not saved yet; the document or deck is only read")
    Set btnClose = AddBtn("btnClose", "Close", 340, 178, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "Export Comments and Changes", "Stationkeeper Tools   |   changes nothing   |   " & SKW_VERSION, "btnExport"
    mBusy = False
    NewKind
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Private Sub NewKind()
    Dim people As Object, k As Variant, n As Long, bad As String
    Set people = CreateObject("Scripting.Dictionary")
    n = SKW_ExRead(KindAt(), "", False, bad, people).Count
    mBusy = True
    cboWho.Clear
    cboWho.AddItem "Everyone"
    For Each k In people.Keys
        cboWho.AddItem k
    Next
    cboWho.ListIndex = 0
    cboWho.Enabled = people.Count > 0
    chkPlaces.Visible = (KindAt() = "comments" Or KindAt() = "changes")
    mBusy = False
    Say n, bad
End Sub

Private Sub Say(ByVal n As Long, ByVal bad As String)
    lblStatus.Caption = ""
    If Len(bad) > 0 Then lblHead.Caption = bad Else lblHead.Caption = "Will write " & Format$(n, "#,##0") & IIf(n = 1, " row.", " rows.")
    btnExport.Enabled = n > 0
End Sub

Private Sub cboWhat_Change()
    If Not mBusy Then NewKind
End Sub

Private Sub cboWho_Change()
    Dim bad As String, n As Long
    If mBusy Then Exit Sub
    n = SKW_ExRead(KindAt(), WhoAt(), False, bad, CreateObject("Scripting.Dictionary")).Count
    Say n, bad
End Sub

Private Sub btnExport_Click()
    lblStatus.Caption = SKW_ExRun(KindAt(), WhoAt(), chkPlaces.Value, IIf(cboTo.ListIndex = 0, "excel", "word"))
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    TestState = "what=" & cboWhat.Text & " who=" & cboWho.Text & "/" & cboWho.ListCount & " to=" & cboTo.Text & " places=" & chkPlaces.Value & "/" & chkPlaces.Visible & _
        " | head=" & lblHead.Caption & " | export=" & btnExport.Enabled & " | status=" & lblStatus.Caption
End Function

' what: "what:N", "who:N", "to:N", "places", "export".
Public Function TestPress(ByVal what As String) As String
    Dim v As String
    If InStr(what, ":") > 0 Then v = Mid$(what, InStr(what, ":") + 1): what = Left$(what, InStr(what, ":") - 1)
    Select Case what
        Case "what": cboWhat.ListIndex = CLng(v)
        Case "who": cboWho.ListIndex = CLng(v)
        Case "to": cboTo.ListIndex = CLng(v)
        Case "places": chkPlaces.Value = Not chkPlaces.Value
        Case "export": btnExport_Click
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
