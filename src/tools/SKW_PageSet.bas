Attribute VB_Name = "SKW_PageSet"
' =====================================================================
' Stationkeeper Tools: Page Setup (1.61.0, WM-2 of "His own macros, sorted" on
' claude/stationkeeper-technical-editing-direction.md; his card of 2026-12-23 21:20 MT, "Build all ten, in order").
'   PageSetupTool  opens a window beside the document. Tick the sections, or all of them, then what to set: each margin, the
'              header and footer distance, the paper direction, line numbers, and headers and footers fitted to the text
'              width (their tables, and the tab stops that put words in the middle and at the right). Each box is filled
'              with the effort's or the Global value and says which (SKW_Values). It says how many sections will change
'              before anything does, and one Undo puts a change back.
'              Landscape Here makes the selected pages, or the table the cursor is in, a landscape section of their own,
'              with headers and footers that fit it and the sections around it kept as they were.
' Only what is ticked is set. Words are never changed, and no list is written.
' The window (frmSKWPageSet) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private Const BOXES As String = "margin top|margin bottom|margin left|margin right|header distance|footer distance"
Private Const NEAR As Double = 0.006        ' inches; Word keeps a margin in twentieths of a point

Private mDoc As Object
Private mTicked As Object          ' section number -> True
Private mOn As Object              ' box -> True when it is ticked to be set
Private mVal As Object             ' box -> what it holds
Private mOwn As Object             ' box -> True when the person changed it
Private mTurn As String            ' "", portrait, landscape
Private mLines As String           ' "", page, on, none
Private mNotFirst As Boolean       ' line numbers, but not on page 1
Private mFit As Boolean            ' headers and footers fitted to the text width
Private mCount As Long
Private mSections As Long          ' how many sections the list was made from

Public Function SKW_PsOpen() As String
    Dim p As Variant
    If Documents.Count = 0 Then SKW_PsOpen = "Open a document first.": Exit Function
    Set mDoc = ActiveDocument
    If mDoc.ProtectionType <> wdNoProtection Then
        SKW_PsOpen = "This document is protected, so its pages cannot be changed. Take the protection off (Review, Restrict Editing) and try again."
        Exit Function
    End If
    Set mTicked = CreateObject("Scripting.Dictionary")
    Set mOn = CreateObject("Scripting.Dictionary")
    Set mVal = CreateObject("Scripting.Dictionary")
    Set mOwn = CreateObject("Scripting.Dictionary")
    For Each p In Split(BOXES, "|")
        mOn(p) = False: mVal(p) = "": mOwn(p) = False
    Next
    mTurn = "": mLines = "": mNotFirst = False: mFit = False
    SKW_PsFill
    mSections = mDoc.Sections.Count
    If mSections = 1 Then mTicked(CLng(1)) = True
    SKW_PsCount
End Function

Private Function StillOpen() As Boolean
    Dim s As String
    On Error Resume Next
    s = mDoc.FullName
    If Err.Number = 0 Then mDoc.Activate
    StillOpen = (Err.Number = 0)
End Function

' ---------------------------------------------------------------------
' The sections
' ---------------------------------------------------------------------
Private Function Inch(ByVal pts As Double) As String
    Inch = SKW_ValNum(pts / 72)
End Function

Private Function TextWidth(ByVal ps As Object) As Double
    TextWidth = ps.PageWidth - ps.LeftMargin - ps.RightMargin
    On Error Resume Next
    TextWidth = TextWidth - ps.Gutter
End Function

' One line each: "2|p. 5|8.5 x 11 portrait|1, 1, 1, 1|0.5, 0.5|No|1".
Public Function SKW_PsRows() As String
    Dim s As Object, ps As Object, r As Object, i As Long, t As String
    For Each s In mDoc.Sections
        i = i + 1
        Set ps = s.PageSetup
        Set r = s.Range.Duplicate
        r.Collapse wdCollapseStart
        t = t & IIf(i > 1, vbLf, "") & i & "|p. " & SKW_Page(r) & "|" & Inch(ps.PageWidth) & " x " & Inch(ps.PageHeight) & _
            IIf(ps.Orientation = wdOrientLandscape, " landscape", " portrait") & "|" & Inch(ps.TopMargin) & ", " & Inch(ps.BottomMargin) & ", " & _
            Inch(ps.LeftMargin) & ", " & Inch(ps.RightMargin) & "|" & Inch(ps.HeaderDistance) & ", " & Inch(ps.FooterDistance) & "|" & _
            IIf(ps.LineNumbering.Active, "Yes", "No") & "|" & IIf(mTicked.Exists(i), "1", "0")
    Next
    SKW_PsRows = t
End Function

Public Sub SKW_PsTick(ByVal i As Long, ByVal yes As Boolean)
    If yes Then
        mTicked(i) = True
    ElseIf mTicked.Exists(i) Then
        mTicked.Remove i
    End If
End Sub

Public Function SKW_PsTickAll()        ' a function, so Word and the menu do not list it as a macro
    Dim i As Long, all As Boolean
    all = (mTicked.Count = mDoc.Sections.Count)
    mTicked.RemoveAll
    If all Then Exit Function
    For i = 1 To mDoc.Sections.Count
        mTicked(i) = True
    Next
End Function

' ---------------------------------------------------------------------
' The boxes and choices
' ---------------------------------------------------------------------
Public Function SKW_PsFill()        ' a function, so Word and the menu do not list it as a macro
    Dim p As Variant, v As String
    For Each p In Split(BOXES, "|")
        If Not mOwn(p) Then
            v = SKW_ValFor(CStr(p))
            If Len(v) > 0 Then mVal(p) = Split(v, "|")(0) Else mVal(p) = ""
        End If
    Next
End Function

Public Function SKW_PsBox(ByVal box As String) As String
    SKW_PsBox = mVal(box)
End Function

Public Function SKW_PsOn(ByVal box As String) As Boolean
    SKW_PsOn = mOn(box)
End Function

Public Function SKW_PsSays(ByVal box As String) As String
    SKW_PsSays = SKW_ValSay(SKW_ValFor(box), mVal(box))
End Function

Public Sub SKW_PsSetOn(ByVal box As String, ByVal yes As Boolean)
    mOn(box) = yes
End Sub

Public Sub SKW_PsSetBox(ByVal box As String, ByVal v As String)
    Dim f As String
    v = Trim$(v)
    f = SKW_ValFor(box)
    If Len(f) > 0 Then f = Split(f, "|")(0)
    mOwn(box) = (StrComp(v, f, vbTextCompare) <> 0)
    mVal(box) = v
End Sub

' turn: "", portrait, landscape. lines: "" (leave), page (from 1 on each page), on (through the document), none.
Public Sub SKW_PsChoose(ByVal turn As String, ByVal lines As String, ByVal notFirst As Boolean, ByVal fit As Boolean)
    mTurn = turn: mLines = lines: mNotFirst = notFirst: mFit = fit
End Sub

Private Function AnyBox() As Boolean
    Dim p As Variant
    For Each p In Split(BOXES, "|")
        If mOn(p) Then AnyBox = True
    Next
End Function

Private Function BoxName(ByVal box As String) As String
    If Left$(box, 6) = "margin" Then BoxName = Mid$(box, 8) & " margin" Else BoxName = box
End Function

Public Function SKW_PsWrong() As String
    Dim p As Variant, v As Double, k As Variant, ps As Object, l As Double, r As Double, t As Double, b As Double, w As Double, h As Double
    If Not AnyBox() And Len(mTurn) = 0 And Len(mLines) = 0 And Not mFit Then SKW_PsWrong = "Tick or pick what to set.": Exit Function
    For Each p In Split(BOXES, "|")
        If mOn(p) Then
            If Not SKW_ValRead(mVal(p), v) Then SKW_PsWrong = "Type the " & BoxName(CStr(p)) & " in inches, such as 1.": Exit Function
            If v > 22 Then SKW_PsWrong = "The " & BoxName(CStr(p)) & " is in inches; " & SKW_ValNum(v) & " is more than Word takes.": Exit Function
        End If
    Next
    If mTicked.Count = 0 Then SKW_PsWrong = "Tick the sections to change.": Exit Function
    For Each k In mTicked.Keys
        If k > mDoc.Sections.Count Then SKW_PsWrong = "The sections changed. Press Count Again.": Exit Function
        Set ps = mDoc.Sections(k).PageSetup
        w = ps.PageWidth / 72: h = ps.PageHeight / 72
        If (mTurn = "landscape" And w < h) Or (mTurn = "portrait" And w > h) Then v = w: w = h: h = v
        l = WillBe("margin left", ps.LeftMargin): r = WillBe("margin right", ps.RightMargin)
        t = WillBe("margin top", Abs(ps.TopMargin)): b = WillBe("margin bottom", Abs(ps.BottomMargin))
        If w - l - r < 0.5 Or h - t - b < 0.5 Then SKW_PsWrong = "Those margins leave no room for text on the pages of section " & k & ".": Exit Function
    Next
End Function

Private Function WillBe(ByVal box As String, ByVal pts As Double) As Double
    Dim v As Double
    v = pts / 72
    If mOn(box) Then SKW_ValRead mVal(box), v
    WillBe = v
End Function

' Worth knowing: a margin narrower than the RFP allows.
Public Function SKW_PsNote() As String
    Dim p As Variant, v As Double, least As Double, s As String, any1 As Boolean
    For Each p In Split(BOXES, "|")
        If mOn(p) Then any1 = True
        If mOn(p) And Left$(p, 6) = "margin" Then
            least = SKW_ValLeast(CStr(p))
            If SKW_ValRead(mVal(p), v) And least > 0 And v < least - NEAR Then s = s & "The RFP asks for a " & BoxName(CStr(p)) & " of " & SKW_ValNum(least) & " in or more. "
        End If
    Next
    If mNotFirst And (mLines = "page" Or mLines = "on") Then s = s & "A paragraph that starts on page 1 and runs on to page 2 has no line numbers."
    If any1 Then s = SKW_ValOtherTemplate(mDoc) & s
    SKW_PsNote = Trim$(s)
End Function

' ---------------------------------------------------------------------
' What a section holds, against what is picked
' ---------------------------------------------------------------------
Private Function GetBox(ByVal ps As Object, ByVal box As String) As Double
    Select Case box
        Case "margin top": GetBox = ps.TopMargin / 72
        Case "margin bottom": GetBox = ps.BottomMargin / 72
        Case "margin left": GetBox = ps.LeftMargin / 72
        Case "margin right": GetBox = ps.RightMargin / 72
        Case "header distance": GetBox = ps.HeaderDistance / 72
        Case "footer distance": GetBox = ps.FooterDistance / 72
    End Select
End Function

Private Sub SetOne(ByVal ps As Object, ByVal box As String, ByVal v As Double)
    Select Case box
        Case "margin top": ps.TopMargin = v * 72
        Case "margin bottom": ps.BottomMargin = v * 72
        Case "margin left": ps.LeftMargin = v * 72
        Case "margin right": ps.RightMargin = v * 72
        Case "header distance": ps.HeaderDistance = v * 72
        Case "footer distance": ps.FooterDistance = v * 72
    End Select
End Sub

Private Function Lacks(ByVal i As Long) As Boolean
    Dim ps As Object, p As Variant, v As Double
    Set ps = mDoc.Sections(i).PageSetup
    Lacks = True
    For Each p In Split(BOXES, "|")
        If mOn(p) Then
            SKW_ValRead mVal(p), v
            If Abs(GetBox(ps, CStr(p)) - v) > NEAR Then Exit Function
        End If
    Next
    If mTurn = "landscape" And ps.Orientation <> wdOrientLandscape Then Exit Function
    If mTurn = "portrait" And ps.Orientation <> wdOrientPortrait Then Exit Function
    If mLines = "none" And ps.LineNumbering.Active Then Exit Function
    If mLines = "page" Or mLines = "on" Then
        If Not ps.LineNumbering.Active Then Exit Function
        If ps.LineNumbering.RestartMode <> RestartBy() Then Exit Function
        If i = 1 Then
            If FirstPage(False) > 0 Then Exit Function
        End If
    End If
    If mFit Then
        If FitHF(i, False) > 0 Then Exit Function
    End If
    Lacks = False
End Function

Private Function RestartBy() As Long
    RestartBy = IIf(mLines = "on", wdRestartContinuous, wdRestartPage)
End Function

' The paragraphs that start on page 1 and do not have line numbers as picked. doIt: sets them.
Private Function FirstPage(ByVal doIt As Boolean) As Long
    Dim p As Object, r As Object, st As Object, off As Boolean
    For Each p In mDoc.Paragraphs
        Set r = p.Range.Duplicate
        r.Collapse wdCollapseStart
        If r.Information(wdActiveEndPageNumber) > 1 And r.Start > 0 Then Exit For
        off = mNotFirst
        If Not off Then
            Set st = SKW_ParaStyle(p.Range)
            If Not st Is Nothing Then off = st.ParagraphFormat.NoLineNumber
        End If
        If CBool(p.Range.ParagraphFormat.NoLineNumber) <> off Then
            FirstPage = FirstPage + 1
            If doIt Then p.Range.ParagraphFormat.NoLineNumber = off
        End If
    Next
End Function

' ---------------------------------------------------------------------
' Headers and footers fitted to a section's text width
' ---------------------------------------------------------------------
Private Function HF(ByVal sec As Object, ByVal k As Long) As Object
    If k <= 3 Then Set HF = sec.Headers(k) Else Set HF = sec.Footers(k - 3)
End Function

Private Function IsThere(ByVal x As Object) As Boolean
    On Error Resume Next
    IsThere = x.Exists
End Function

Private Function IsLinked(ByVal x As Object) As Boolean
    On Error Resume Next
    IsLinked = x.LinkToPrevious
End Function

' How many tables and lines in section i's headers and footers do not fit its text width. doIt: fits them. A header that
' follows the section before is made this section's own first when the two are not as wide, and the section after keeps
' what it had.
Private Function FitHF(ByVal i As Long, ByVal doIt As Boolean) As Long
    Dim k As Long, x As Object, w As Double, n As Long, own As Boolean
    w = TextWidth(mDoc.Sections(i).PageSetup)
    For k = 1 To 6
        Set x = HF(mDoc.Sections(i), k)
        If IsThere(x) Then
            n = Misfits(x, w, False)
            If n > 0 Then
                FitHF = FitHF + n
                If doIt Then
                    If i < mDoc.Sections.Count Then
                        If IsLinked(HF(mDoc.Sections(i + 1), k)) Then
                            own = Not mTicked.Exists(i + 1)
                            If Not own Then own = Abs(TextWidth(mDoc.Sections(i + 1).PageSetup) - w) > 0.5
                            If own Then HF(mDoc.Sections(i + 1), k).LinkToPrevious = False
                        End If
                    End If
                    If i > 1 Then
                        If IsLinked(x) Then x.LinkToPrevious = False
                    End If
                    Misfits x, w, True
                End If
            End If
        End If
    Next
End Function

Private Function Misfits(ByVal x As Object, ByVal w As Double, ByVal doIt As Boolean) As Long
    Dim t As Object, p As Object, at As Double, i As Long, last As Double
    For Each t In x.Range.Tables
        at = RowWidth(t)
        If at > 0 And Abs(at - w) > 2 Then
            Misfits = Misfits + 1
            If doIt Then FitTable t, at, w
        End If
    Next
    For Each p In x.Range.Paragraphs
        If Not p.Range.Information(wdWithInTable) Then
            last = 0
            For i = 1 To p.TabStops.Count
                If p.TabStops(i).Alignment = wdAlignTabRight And p.TabStops(i).Position > last Then last = p.TabStops(i).Position
            Next
            If last > 0 And Abs(last - w) > 2 And InStr(p.Range.Text, vbTab) > 0 Then
                Misfits = Misfits + 1
                If doIt Then MoveTabs p, last, w
            End If
        End If
    Next
End Function

Private Function RowWidth(ByVal t As Object) As Double
    Dim c As Object
    For Each c In t.Range.Cells
        If c.RowIndex > 1 Then Exit For
        If c.Width < 9999 Then RowWidth = RowWidth + c.Width
    Next
End Function

' Every cell by the same factor, so the columns keep their shares.
Private Sub FitTable(ByVal t As Object, ByVal was As Double, ByVal w As Double)
    Dim c As Object
    t.AllowAutoFit = False
    For Each c In t.Range.Cells
        c.SetWidth ColumnWidth:=c.Width * w / was, RulerStyle:=wdAdjustNone
    Next
    t.PreferredWidthType = wdPreferredWidthPercent
    t.PreferredWidth = 100
End Sub

' The right-hand tab stop to the text's edge, and the one that was in the middle to the new middle. Others stay.
Private Sub MoveTabs(ByVal p As Object, ByVal last As Double, ByVal w As Double)
    Dim n As Long, i As Long, pos() As Double, al() As Long, ld() As Long
    n = p.TabStops.Count
    ReDim pos(1 To n): ReDim al(1 To n): ReDim ld(1 To n)
    For i = 1 To n
        pos(i) = p.TabStops(i).Position: al(i) = p.TabStops(i).Alignment: ld(i) = p.TabStops(i).Leader
        If al(i) = wdAlignTabRight And Abs(pos(i) - last) < 0.5 Then
            pos(i) = w
        ElseIf al(i) = wdAlignTabCenter And Abs(pos(i) - last / 2) < 4 Then
            pos(i) = w / 2
        End If
    Next
    p.TabStops.ClearAll
    For i = 1 To n
        p.TabStops.Add pos(i), al(i), ld(i)
    Next
End Sub

' ---------------------------------------------------------------------
' Counting and changing
' ---------------------------------------------------------------------
Public Function SKW_PsCount()        ' a function, so Word and the menu do not list it as a macro
    Dim k As Variant
    mCount = 0
    mSections = mDoc.Sections.Count
    If Len(SKW_PsWrong()) > 0 Then Exit Function
    For Each k In mTicked.Keys
        SKW_Pulse
        If Lacks(CLng(k)) Then mCount = mCount + 1
    Next
End Function

Public Function SKW_PsWill() As Long
    SKW_PsWill = mCount
End Function

Public Function SKW_PsHead() As String
    Dim w As String
    w = SKW_PsWrong()
    If Len(w) > 0 Then SKW_PsHead = w: Exit Function
    If mCount = 0 Then SKW_PsHead = "Nothing to change: the ticked sections already have these values.": Exit Function
    SKW_PsHead = mCount & " of " & mDoc.Sections.Count & " section" & IIf(mDoc.Sections.Count = 1, "", "s") & " will change: " & Goal() & "."
End Function

Private Function Goal() As String
    Dim p As Variant, s As String, v As Double
    For Each p In Split(BOXES, "|")
        If mOn(p) Then
            SKW_ValRead mVal(p), v
            s = s & ", " & BoxName(CStr(p)) & " " & SKW_ValNum(v) & " in"
        End If
    Next
    If Len(mTurn) > 0 Then s = s & ", " & mTurn
    Select Case mLines
        Case "page": s = s & ", line numbers from 1 on each page" & IIf(mNotFirst, " but none on page 1", "")
        Case "on": s = s & ", line numbers through the document" & IIf(mNotFirst, " but none on page 1", "")
        Case "none": s = s & ", no line numbers"
    End Select
    If mFit Then s = s & ", headers and footers fitted to the text width"
    Goal = Mid$(s, 3)
End Function

Private Sub Apply(ByVal i As Long)
    Dim ps As Object, p As Variant, v As Double
    Set ps = mDoc.Sections(i).PageSetup
    ' Direction first: Word turns the margins with the paper, and the ones picked are set after.
    If mTurn = "landscape" And ps.Orientation <> wdOrientLandscape Then ps.Orientation = wdOrientLandscape
    If mTurn = "portrait" And ps.Orientation <> wdOrientPortrait Then ps.Orientation = wdOrientPortrait
    For Each p In Split(BOXES, "|")
        If mOn(p) Then
            SKW_ValRead mVal(p), v
            If Abs(GetBox(ps, CStr(p)) - v) > NEAR Then SetOne ps, CStr(p), v
        End If
    Next
    If mLines = "none" Then
        If ps.LineNumbering.Active Then ps.LineNumbering.Active = False
    ElseIf Len(mLines) > 0 Then
        ps.LineNumbering.Active = True
        ps.LineNumbering.RestartMode = RestartBy()
        If i = 1 Then FirstPage True
    End If
End Sub

Public Function SKW_PsChange() As String
    Dim msg As String, before As Long, i As Long, track As Boolean, was As Long, done As Long
    If Not StillOpen() Then SKW_PsChange = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    before = mCount: was = mSections
    SKW_PsCount
    msg = SKW_PsWrong()
    If Len(msg) > 0 Then SKW_PsChange = msg: Exit Function
    If mCount <> before Or was <> mSections Then
        SKW_PsChange = "The document changed since it was counted, so it is counted again and nothing was changed. Press Change again."
        Exit Function
    End If
    If before = 0 Then SKW_PsChange = SKW_PsHead(): Exit Function
    msg = SKW_Begin("Page Setup", True)
    If Len(msg) > 0 Then SKW_PsChange = msg: Exit Function
    track = mDoc.TrackRevisions
    SKW_UndoMark mDoc
    On Error GoTo Fail
    mDoc.TrackRevisions = False
    For i = 1 To mDoc.Sections.Count
        If mTicked.Exists(i) Then
            If Lacks(i) Then Apply i
        End If
    Next
    If mFit Then                                    ' after every section has its width
        For i = 1 To mDoc.Sections.Count
            If mTicked.Exists(i) Then FitHF i, True
        Next
    End If
    mDoc.TrackRevisions = track
    On Error GoTo 0
    SKW_Finish
    msg = Goal()
    SKW_PsCount
    done = before - mCount
    SKW_PsChange = "Changed " & done & " of " & before & " section" & IIf(before = 1, "", "s") & ": " & msg & ". One Ctrl+Z puts it back." & _
        IIf(mCount > 0, " Word did not take the change in the rest.", "")
    Exit Function
Fail:
    msg = Err.Description
    Resume PutBack
PutBack:
    SKW_PsChange = PutItBack(msg, track)
    SKW_PsCount
End Function

Private Function PutItBack(ByVal why As String, ByVal track As Boolean) As String
    On Error Resume Next
    mDoc.TrackRevisions = track
    SKW_Finish
    SKW_PutBack mDoc
    PutItBack = "Word stopped (" & why & "), so the change was put back."
End Function

Public Function SKW_PsAgain() As String
    Dim k As Variant
    If Not StillOpen() Then SKW_PsAgain = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    For Each k In mTicked.Keys
        If k > mDoc.Sections.Count Then mTicked.Remove k
    Next
    SKW_PsFill
    SKW_PsCount
End Function

' ---------------------------------------------------------------------
' Landscape Here
' ---------------------------------------------------------------------
' The selected paragraphs, or the table or paragraph the cursor is in, as a landscape section of their own.
Public Function SKW_PsLandscape() As String
    Dim r As Object, sec As Object, msg As String, track As Boolean, a As Long, b As Long, i As Long, k As Long, brk As Object, wasW As Double, fitted As Long, held As Object
    If Not StillOpen() Then SKW_PsLandscape = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    Set r = mDoc.ActiveWindow.Selection.Range.Duplicate
    If r.StoryType <> wdMainTextStory Then SKW_PsLandscape = "Put the cursor in the body of the document, not in a header, a note or a text box.": Exit Function
    a = r.Paragraphs(1).Range.Start
    b = r.Paragraphs(r.Paragraphs.Count).Range.End
    ' A table is taken whole.
    If mDoc.Range(a, a).Information(wdWithInTable) Then a = mDoc.Range(a, a).Tables(1).Range.Start
    If b > a + 1 Then
        If mDoc.Range(b - 1, b - 1).Information(wdWithInTable) Then b = mDoc.Range(b - 1, b - 1).Tables(1).Range.End
    End If
    If mDoc.Range(a, a).Sections(1).Range.Start <> mDoc.Range(b - 1, b - 1).Sections(1).Range.Start Then
        SKW_PsLandscape = "The selection runs over a section break. Tick its sections above and pick Landscape instead.": Exit Function
    End If
    Set sec = mDoc.Range(a, a).Sections(1)
    If sec.PageSetup.Orientation = wdOrientLandscape Then SKW_PsLandscape = "This is in a landscape section already.": Exit Function
    msg = SKW_Begin("Landscape Here", True)
    If Len(msg) > 0 Then SKW_PsLandscape = msg: Exit Function
    track = mDoc.TrackRevisions
    SKW_UndoMark mDoc
    On Error GoTo Fail
    mDoc.TrackRevisions = False
    ' The break after goes in first, so the place of the one before does not move.
    If b < sec.Range.End - 1 And b < mDoc.Content.End - 1 Then AddBreak b
    If a > sec.Range.Start Then AddBreak a: a = a + 1
    Set sec = mDoc.Range(a, a).Sections(1)
    i = sec.Index
    ' Its own headers and footers, and the section after keeps its own.
    For k = 1 To 6
        If i < mDoc.Sections.Count Then
            If IsThere(HF(mDoc.Sections(i + 1), k)) Then HF(mDoc.Sections(i + 1), k).LinkToPrevious = False
        End If
        If i > 1 Then
            If IsThere(HF(sec, k)) Then HF(sec, k).LinkToPrevious = False
        End If
    Next
    sec.PageSetup.Orientation = wdOrientLandscape
    ' Fit this section alone, whatever is ticked in the window.
    Set held = mTicked
    Set mTicked = CreateObject("Scripting.Dictionary")
    mTicked(i) = True
    fitted = FitHF(i, True)
    Set mTicked = held
    mDoc.TrackRevisions = track
    On Error GoTo 0
    SKW_Finish
    mTicked.RemoveAll                               ' the section numbers moved
    SKW_PsCount
    SKW_PsLandscape = "Section " & i & " is landscape now" & IIf(fitted > 0, ", with its headers and footers fitted to the wider page", "") & ". One Ctrl+Z puts it back."
    Exit Function
Fail:
    msg = Err.Description
    Resume PutBack
PutBack:
    If Not held Is Nothing Then Set mTicked = held
    SKW_PsLandscape = PutItBack(msg, track)
End Function

' A next-page section break at a paragraph's start. The break's own line takes the Normal style, so a break before a heading
' is not a heading itself.
Private Sub AddBreak(ByVal at As Long)
    mDoc.Range(at, at).InsertBreak wdSectionBreakNextPage
    If mDoc.Range(at, at).Paragraphs(1).Range.End = at + 1 Then mDoc.Range(at, at + 1).ParagraphFormat.Reset: mDoc.Range(at, at + 1).Style = wdStyleNormal
End Sub

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' Sets margins, header and footer distance, paper direction and line numbers (with or without page 1) for the whole document or the sections you tick, and fits headers and footers to the text width. Each box is filled with the effort's or the Global value and says which. Landscape Here makes the selected pages or table a landscape section with headers that fit. One Ctrl+Z puts it back.
Public Sub PageSetupTool()
    Dim msg As String
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    msg = SKW_PsOpen()
    If Len(msg) > 0 Then SKW_Say msg: Exit Sub
    frmSKWPageSet.Show vbModeless
End Sub
