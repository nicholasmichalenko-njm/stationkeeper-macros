' =====================================================================
' Stationkeeper Tools: the Technical Edit window (1.59.0, TW-2 of claude/stationkeeper-technical-editing-direction.md)
' It stays open beside the document. The upper list has one line for each kind of edit, with how many were found, fixed
' and left; kinds with something to do come first, and By Hand comes last. Picking a line lists its places below, each
' with its page, the words around it, its fix and a tick; Show takes the document there. Nothing is ticked at the start.
' The work is in SKW_TeWindow; the controls are built in code, so this form needs no designer.
' 1.72.0: the same window for the deck open in PowerPoint (SKP_TeWindow does the work then), kept above PowerPoint, with a
' heading for each group: Writing, Speaker Notes, Format, By Hand.
' =====================================================================
Option Explicit

Private WithEvents lstKinds As MSForms.ListBox
Private WithEvents lstItems As MSForms.ListBox
Private WithEvents btnTick As MSForms.CommandButton
Private WithEvents btnShow As MSForms.CommandButton
Private WithEvents btnAgain As MSForms.CommandButton
Private WithEvents btnFix As MSForms.CommandButton
Private WithEvents btnRight As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private mPlaced As Boolean
Private Const FULL_W As Single = 560  ' the window's width, and the least it narrows to beside PowerPoint (1.75.0, D89)
Private Const LEAST_W As Single = 430
Private lblList As MSForms.Label
Private lblStatus As MSForms.Label
Private lblNotes As MSForms.Label
Private mOpen As String               ' the kind open in the lower list
Private mBusy As Boolean
Private mDeck As Boolean              ' the deck's window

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
    mDeck = SKW_TeForDeck
    Me.Caption = IIf(mDeck, "Deck Technical Edit", "Technical Edit")
    Me.Width = FULL_W
    Me.Height = 540
    Me.BackColor = &HFFFFFF
    Set c = AddLabel("lblK", "Kind of edit", 14, 8, 300, 14): c.Font.Bold = True
    Set c = AddLabel("lblF", "Found", 350, 8, 50, 14): c.Font.Bold = True
    Set c = AddLabel("lblX", "Fixed", 408, 8, 50, 14): c.Font.Bold = True
    Set c = AddLabel("lblL", "Left", 466, 8, 50, 14): c.Font.Bold = True
    Set lstKinds = AddCtl("Forms.ListBox.1", "lstKinds", 10, 24, 524, 170)
    lstKinds.ColumnCount = 5
    lstKinds.ColumnWidths = "0 pt;336 pt;58 pt;58 pt;50 pt"
    Set lblList = AddLabel("lblList", "", 10, 200, 524, 14)
    lblList.Font.Bold = True
    Set lstItems = AddCtl("Forms.ListBox.1", "lstItems", 10, 216, 524, 150)
    lstItems.ColumnCount = 3
    lstItems.ColumnWidths = "0 pt;34 pt;620 pt"
    lstItems.ListStyle = fmListStyleOption
    lstItems.MultiSelect = fmMultiSelectMulti
    Set btnTick = AddBtn("btnTick", "Tick all", 10, 372, 70, "Ticks every place of this kind, or clears them when all are ticked")
    Set btnShow = AddBtn("btnShow", "Show", 86, 372, 64, IIf(mDeck, "Takes PowerPoint to the highlighted place; this window stays open", "Takes the document to the highlighted place; this window stays open"))
    Set lblStatus = AddLabel("lblStatus", "", 160, 372, 374, 38)
    Set lblNotes = AddLabel("lblNotes", "", 10, 414, 524, 38)
    Set btnRight = AddBtn("btnRight", "This is right", 10, 456, 90, "Keeps the highlighted name as written, for this effort only")
    btnRight.Visible = False                               ' for people's names (1.77.0)
    Set btnAgain = AddBtn("btnAgain", "Check again", 300, 456, 90, IIf(mDeck, "Reads the deck again, after changes made by hand", "Reads the document again, after changes made by hand"))
    Set btnFix = AddBtn("btnFix", "Fix", 396, 456, 64, IIf(mDeck, "Makes the ticked changes in the edited copy, with one comment on each slide changed", "Makes the ticked changes: words as tracked changes with a comment, marks as plain edits"))
    Set btnClose = AddBtn("btnClose", "Close", 470, 456, 64, "")
    btnClose.Cancel = True
    frmSKWBrand.Dress Me, Me.Caption, "Stationkeeper Tools   |   " & IIf(mDeck, "fixes go into one copy of the deck", "one Ctrl+Z puts a fix back") & "   |   " & SKW_VERSION, "btnFix"
    mBusy = False
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    frmSKWBrand.SetIcon Me
    If mDeck And Not mPlaced Then                          ' 1.74.0 (D89): once; after that it stays where it is put
        Narrow frmSKWBrand.FitBeside(Me, "PPTFrameClass", LEAST_W)
        frmSKWBrand.Beside Me, "PPTFrameClass"
    End If
    mPlaced = True
    If mDeck Then frmSKWBrand.OnTop Me
End Sub

' Makes the window w points wide: the lists and words give up the room, and what stands at the right moves with the edge.
Private Sub Narrow(ByVal w As Single)
    Dim d As Single, c As Object
    d = Me.Width - w
    If d <= 0 Or w < LEAST_W Then Exit Sub
    Me.Width = w
    lstKinds.ColumnWidths = "0 pt;" & CLng(336 - d) & " pt;58 pt;58 pt;50 pt"    ' before its width: a list takes its old width back when its columns change
    For Each c In Me.Controls
        Select Case c.Name
            Case "lblF", "lblX", "lblL", "btnAgain", "btnFix", "btnClose": c.Left = c.Left - d
            Case "lblK", "lstKinds", "lstItems", "lblList", "lblStatus", "lblNotes", "lblSKBand", "lblSKTitle", "lblSKSubtitle", "lblSKLine": c.Width = c.Width - d
        End Select
    Next
End Sub

' ---- the work: the document's or the deck's ----
Private Function Kinds() As String
    If mDeck Then Kinds = SKP_TwKinds() Else Kinds = SKW_TwKinds()
End Function

Private Function Items() As String
    If mDeck Then Items = SKP_TwItems(mOpen) Else Items = SKW_TwItems(mOpen)
End Function

Private Function Head() As String
    If mDeck Then Head = SKP_TwHead(mOpen) Else Head = SKW_TwHead(mOpen)
End Function

Private Function NumTicked() As Long
    If mDeck Then NumTicked = SKP_TwTicked() Else NumTicked = SKW_TwTicked()
End Function

' The list was made again (the window opened, Fix or Check Again): msg goes on the status line.
Public Sub Reload(ByVal msg As String)
    FillKinds
    FillItems
    If mDeck Then lblNotes.Caption = SKP_TwNotes() Else lblNotes.Caption = SKW_TwNotes()
    lblStatus.Caption = msg
End Sub

Private Sub FillKinds()
    Dim a As Variant, b As Variant, n As Long, at As Long, g As String, was As String
    mBusy = True
    at = -1
    lstKinds.Clear
    For Each a In Split(Kinds(), vbLf)
        If Len(a) > 0 Then
            b = Split(a, "|")
            If UBound(b) > 5 Then g = b(6) Else g = IIf(b(5) = "1", "By Hand", "")
            If g <> was Then
                was = g
                lstKinds.AddItem ""
                lstKinds.List(n, 1) = g
                n = n + 1
            End If
            lstKinds.AddItem b(0)
            lstKinds.List(n, 1) = IIf(Len(g) > 0, "    ", "") & b(1)
            lstKinds.List(n, 2) = b(2)
            lstKinds.List(n, 3) = b(3)
            lstKinds.List(n, 4) = b(4)
            If b(0) = mOpen Then at = n
            n = n + 1
        End If
    Next
    If at < 0 And n > 0 Then
        at = 0
        If Len(lstKinds.List(0, 0)) = 0 And n > 1 Then at = 1     ' the first line is a heading
    End If
    mOpen = ""
    If at >= 0 Then
        mOpen = lstKinds.List(at, 0)
        lstKinds.ListIndex = at
    End If
    mBusy = False
End Sub

Private Sub FillItems()
    Dim a As Variant, b As Variant, n As Long, hand As Boolean
    mBusy = True
    hand = Right$(mOpen, 1) = "#"
    lstItems.Clear
    lstItems.ListStyle = IIf(hand, fmListStylePlain, fmListStyleOption)
    lstItems.MultiSelect = IIf(hand, fmMultiSelectSingle, fmMultiSelectMulti)
    lblList.Caption = Head()
    For Each a In Split(Items(), vbLf)
        If Len(a) > 0 Then
            b = Split(a, "|")
            lstItems.AddItem b(0)
            lstItems.List(n, 1) = b(1)
            lstItems.List(n, 2) = b(2)
            If Not hand Then lstItems.Selected(n) = (b(3) = "1")
            n = n + 1
        End If
    Next
    btnTick.Enabled = n > 0 And Not hand
    btnShow.Enabled = n > 0
    btnRight.Visible = (mOpen = "names" Or mOpen = "n:names")
    btnRight.Enabled = n > 0
    If mDeck Then btnAgain.Caption = SKP_TwAgainWord(mOpen)
    mBusy = False
    Ticked
End Sub

Private Sub Ticked()
    Dim n As Long
    n = NumTicked()
    btnFix.Enabled = n > 0
    If n > 0 Then lblStatus.Caption = n & " ticked in all. Press Fix."
End Sub

Private Sub lstKinds_Click()
    If mBusy Or lstKinds.ListIndex < 0 Then Exit Sub
    mOpen = lstKinds.List(lstKinds.ListIndex, 0)
    lblStatus.Caption = ""
    FillItems
End Sub

' A place's own tick.
Private Sub lstItems_Change()
    Dim i As Long
    If mBusy Or Right$(mOpen, 1) = "#" Then Exit Sub
    For i = 0 To lstItems.ListCount - 1
        If mDeck Then SKP_TwTick CLng(lstItems.List(i, 0)), lstItems.Selected(i) Else SKW_TwTick CLng(lstItems.List(i, 0)), lstItems.Selected(i)
    Next
    lblStatus.Caption = ""
    Ticked
End Sub

Private Sub btnTick_Click()
    If mDeck Then SKP_TwTickKind mOpen Else SKW_TwTickKind mOpen
    lblStatus.Caption = ""
    FillItems
End Sub

Private Sub btnShow_Click()
    If lstItems.ListIndex < 0 Then lblStatus.Caption = "Pick a place first.": Exit Sub
    If mDeck Then lblStatus.Caption = SKP_TwShow(CLng(lstItems.List(lstItems.ListIndex, 0))) Else lblStatus.Caption = SKW_TwShow(CLng(lstItems.List(lstItems.ListIndex, 0)))
End Sub

' The highlighted name is right as written: its places leave the list.
Private Sub btnRight_Click()
    If lstItems.ListIndex < 0 Then lblStatus.Caption = "Pick a place first.": Exit Sub
    If mDeck Then Reload SKP_TwRight(CLng(lstItems.List(lstItems.ListIndex, 0))) Else Reload SKW_TwRight(CLng(lstItems.List(lstItems.ListIndex, 0)))
End Sub

Private Sub btnAgain_Click()
    If mDeck Then Reload SKP_TwAgain(mOpen) Else Reload SKW_TwAgain()
End Sub

Private Sub btnFix_Click()
    If mDeck Then Reload SKP_TwFix() Else Reload SKW_TwFix()
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- for the tests ----
Public Function TestState() As String
    Dim i As Long, s As String
    s = "kinds="
    For i = 0 To lstKinds.ListCount - 1
        s = s & "[" & Trim$(lstKinds.List(i, 1)) & " " & lstKinds.List(i, 2) & "/" & lstKinds.List(i, 3) & "/" & lstKinds.List(i, 4) & "]"
    Next
    s = s & " | open=" & lblList.Caption & " rows="
    For i = 0 To lstItems.ListCount - 1
        s = s & "[" & lstItems.List(i, 1) & " / " & lstItems.List(i, 2) & " = " & lstItems.Selected(i) & "]"
    Next
    TestState = s & " | fix=" & btnFix.Enabled & " | tick=" & btnTick.Enabled & IIf(btnRight.Visible, " | right=" & btnRight.Enabled, "") & " | status=" & lblStatus.Caption & " | notes=" & lblNotes.Caption
End Function

' what: "open:N" (line N of the kinds, from 0), "row:N" (place N's tick, from 0), "show:N", "right:N" (This Is Right), "tick" (Tick All), "again", "fix".
Public Function TestPress(ByVal what As String) As String
    Dim n As Long
    If InStr(what, ":") > 0 Then n = CLng(Split(what, ":")(1))
    Select Case Split(what, ":")(0)
        Case "open": lstKinds.ListIndex = n
        Case "row": lstItems.Selected(n) = Not lstItems.Selected(n)
        Case "show"
            lstItems.ListIndex = n
            btnShow_Click
        Case "right"
            lstItems.ListIndex = n
            btnRight_Click
        Case "tick": btnTick_Click
        Case "again": btnAgain_Click
        Case "fix": btnFix_Click
    End Select
    TestPress = TestState()
End Function

' The window at w points: its width, and the names of controls that reach past its edge or over one another in a row.
Public Function TestNarrow(ByVal w As Single) As String
    Dim c As Object, o As Object, s As String
    Narrow w
    For Each c In Me.Controls
        If c.Left < 0 Or c.Left + c.Width > Me.InsideWidth + 1 Then s = s & "[" & c.Name & " past the edge: " & c.Left & "+" & c.Width & " of " & Me.InsideWidth & "]"
        If c.Name Like "btn*" Or c.Name = "lblF" Or c.Name = "lblX" Or c.Name = "lblL" Then
            For Each o In Me.Controls
                If Not o.Name Like "lblSK*" And o.Name <> c.Name And o.Name <> "lblK" Then
                    If o.Left < c.Left + c.Width And c.Left < o.Left + o.Width And o.Top < c.Top + c.Height And c.Top < o.Top + o.Height Then s = s & "[" & c.Name & " over " & o.Name & "]"
                End If
            Next
        End If
    Next
    TestNarrow = CLng(Me.Width) & " columns=" & Replace(lstKinds.ColumnWidths, ";", ",") & " wrong=" & s
End Function

Public Function TestBrand() As String
    TestBrand = frmSKWBrand.Probe(Me) & " modeless"
End Function
