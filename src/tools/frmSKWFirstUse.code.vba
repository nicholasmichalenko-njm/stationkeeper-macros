' =====================================================================
' Stationkeeper Tools: First Use (1.36.0, M-FU2; app 4.197.0, FU4)
' The Stationkeeper app finds each first-use problem in a volume's draft.
' This form goes through them beside the document, in reading order: it
' stays open while you click and type in the document. Each finding shows
' "3 of 14", the acronym and its meaning, what is wrong, the words around
' it, the change it would make and its answer so far. The document goes to
' it and selects it. Accept makes the change now as a tracked change; Deny
' keeps the text as it is (1.47.0, M-AM5: were Fix and Leave as it is). Both answers are kept for the app (one set of
' answers, in the app or in Word). Next checks the next place again: text
' that no longer matches says so and is left. Make all accepted makes
' the ones already accepted. Nothing is saved: save the document
' yourself. The controls are built in code, so this form needs no designer.
' =====================================================================
Option Explicit

Private WithEvents cboVol As MSForms.ComboBox
Private WithEvents btnFix As MSForms.CommandButton
Private WithEvents btnLeave As MSForms.CommandButton
Private WithEvents btnBack As MSForms.CommandButton
Private WithEvents btnNext As MSForms.CommandButton
Private WithEvents btnAll As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblVol As MSForms.Label
Private lblCount As MSForms.Label
Private lblTerm As MSForms.Label
Private lblKind As MSForms.Label
Private lblWhere As MSForms.Label
Private lblChange As MSForms.Label
Private lblAnswer As MSForms.Label
Private lblStatus As MSForms.Label
Private mAt As Long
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
    Set c = AddCtl("Forms.CommandButton.1", nm, l, t, w, 26)
    c.Caption = SKW_Title(cap)            ' 1.55.0: button words in title case
    Set AddBtn = c
End Function

Private Sub UserForm_Initialize()
    Dim s As String, v As Variant
    mBusy = True
    Me.Caption = "First Use"
    Me.Width = 440
    Me.Height = 330
    Me.BackColor = &HFFFFFF
    Set lblVol = AddLabel("lblVol", 10, 10, 60, 14)
    lblVol.Caption = "Volume"
    Set cboVol = AddCtl("Forms.ComboBox.1", "cboVol", 70, 6, 240, 20)
    cboVol.Style = fmStyleDropDownList
    Set lblCount = AddLabel("lblCount", 330, 10, 94, 14)
    lblCount.TextAlign = fmTextAlignRight
    Set lblTerm = AddLabel("lblTerm", 10, 34, 414, 18)
    lblTerm.Font.Size = 11: lblTerm.Font.Bold = True
    Set lblKind = AddLabel("lblKind", 10, 54, 414, 14)
    Set lblWhere = AddLabel("lblWhere", 10, 72, 414, 44)
    lblWhere.ForeColor = &H606060
    Set lblChange = AddLabel("lblChange", 10, 120, 414, 44)
    Set lblAnswer = AddLabel("lblAnswer", 10, 168, 414, 14)
    Set lblStatus = AddLabel("lblStatus", 10, 186, 414, 28)
    lblStatus.ForeColor = &H606060
    Set btnFix = AddBtn("btnFix", "Accept", 10, 220, 60)
    btnFix.ControlTipText = "Accepts this fix: makes the change now, as a tracked change, then goes to the next"
    btnFix.Default = True
    Set btnLeave = AddBtn("btnLeave", "Deny", 76, 220, 90)
    Set btnBack = AddBtn("btnBack", "Back", 172, 220, 56)
    Set btnNext = AddBtn("btnNext", "Next", 234, 220, 56)
    Set btnAll = AddBtn("btnAll", "Make all accepted", 296, 220, 128)
    btnAll.ControlTipText = "Makes every change already accepted, in the app or here, one tracked change each"
    Set btnClose = AddBtn("btnClose", "Close", 364, 252, 60)
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, "First Use", "Stationkeeper Tools   |   one set of answers with the Stationkeeper app   |   " & SKW_VERSION, "btnFix"
    s = SKW_FuOpen(SKW_FuVolume())
    If Left$(s, 5) = "VOLS|" Then
        For Each v In Split(Mid$(s, 6), vbTab)
            cboVol.AddItem v
        Next
        lblStatus.Caption = "Pick this document's volume."
    Else
        cboVol.AddItem SKW_FuVolume()
        cboVol.ListIndex = 0
        cboVol.Enabled = False
    End If
    mBusy = False
    ShowAt 1
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
End Sub

Private Sub cboVol_Change()
    If mBusy Or cboVol.ListIndex < 0 Then Exit Sub
    lblStatus.Caption = ""
    If Left$(SKW_FuOpen(cboVol.Value), 3) = "NO|" Then lblStatus.Caption = "That volume's findings could not be read."
    ShowAt 1
End Sub

' Shows finding i and takes the document to it.
Private Sub ShowAt(ByVal i As Long)
    Dim x As Object, n As Long, why As String
    n = SKW_FuCount()
    If i < 1 Then i = 1
    If i > n Then i = n
    mAt = i
    btnFix.Enabled = n > 0: btnLeave.Enabled = n > 0: btnAll.Enabled = n > 0
    btnBack.Enabled = i > 1: btnNext.Enabled = i < n
    If n = 0 Then
        lblCount.Caption = ""
        lblTerm.Caption = IIf(Len(SKW_FuVolume()) > 0, "No first-use findings for this volume.", "")
        lblKind.Caption = "": lblWhere.Caption = "": lblChange.Caption = "": lblAnswer.Caption = ""
        Exit Sub
    End If
    Set x = SKW_FuItem(i)
    lblCount.Caption = i & " of " & n
    lblTerm.Caption = x("term") & IIf(Len(x("definition")) > 0, "   " & x("definition"), "")
    lblKind.Caption = SKW_FuKindWords(i)
    lblWhere.Caption = "..." & x("where") & "..."
    lblChange.Caption = SKW_FuChange(i)
    lblAnswer.Caption = "Answer: " & SKW_FuAnswerWords(i)
    btnFix.Caption = SKW_Title(Split(SKW_FuButtonWords(i), "|")(0))       ' 1.41.0 (M-UO): Used once is Write it out here / Keep the acronym
    btnLeave.Caption = SKW_Title(Split(SKW_FuButtonWords(i), "|")(1))
    why = SKW_FuShow(i)
    If Len(why) > 0 Then lblStatus.Caption = why
End Sub

' 1.44.0: on the last finding the window shows the same one again, and its Show no longer finds the words just
' changed; the button's own words ("Fixed: 1 tracked change(s).") stay, not "The text here changed...".
Private Sub btnFix_Click()
    Dim s As String
    s = SKW_FuFix(mAt)
    lblStatus.Caption = s
    If mAt < SKW_FuCount() Then
        ShowAt mAt + 1
    Else
        ShowAt mAt
        lblStatus.Caption = s
    End If
End Sub

Private Sub btnLeave_Click()
    Dim s As String
    s = SKW_FuLeave(mAt)
    lblStatus.Caption = s
    If mAt < SKW_FuCount() Then
        ShowAt mAt + 1
    Else
        ShowAt mAt
        lblStatus.Caption = s
    End If
End Sub

Private Sub btnBack_Click()
    lblStatus.Caption = ""
    ShowAt mAt - 1
End Sub

Private Sub btnNext_Click()
    lblStatus.Caption = ""
    ShowAt mAt + 1
End Sub

Private Sub btnAll_Click()
    lblStatus.Caption = Replace(SKW_FuFixAll(), vbCr, "  ")
    ShowAt mAt
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    TestState = "count=" & lblCount.Caption & " | term=" & lblTerm.Caption & " | kind=" & lblKind.Caption & " | change=" & _
        Replace(Replace(Replace(lblChange.Caption, vbCrLf, " / "), vbCr, " / "), vbLf, " / ") & " | " & lblAnswer.Caption & " | status=" & lblStatus.Caption & _
        " | back=" & btnBack.Enabled & " next=" & btnNext.Enabled & " vols=" & cboVol.ListCount & _
        " buttons=" & btnFix.Caption & "/" & btnLeave.Caption
End Function

Public Function TestPress(ByVal what As String) As String
    Select Case what
        Case "fix": btnFix_Click
        Case "leave": btnLeave_Click
        Case "back": btnBack_Click
        Case "next": btnNext_Click
        Case "all": btnAll_Click
        Case Else
            If Left$(what, 4) = "vol:" Then cboVol.Value = Mid$(what, 5)
    End Select
    TestPress = TestState()
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
