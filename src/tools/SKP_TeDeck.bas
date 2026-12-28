Attribute VB_Name = "SKP_TeDeck"
' =====================================================================
' Stationkeeper Tools for PowerPoint: the Technical Edit window's reading of a deck (1.72.0; LD-3 of
' claude/stationkeeper-technical-editing-direction.md, "Large PowerPoint decks").
' Every stretch of words (a box: a shape's text, a table cell, a SmartArt shape, a slide's notes) is read from PowerPoint and
' put, paragraph by paragraph, in a hidden Word document: titles as Heading 1, bulleted ones as list items, table cells in a
' table. The Word window's own scans then run on that document (SKW_TeFind), so there is one copy of the rules, and each
' place they find is taken back to its box and its letter there. The hidden document is closed without saving.
' Not read: the slide number, footer and date (Format's), and words in charts and pictures (Copy Review's).
' =====================================================================
Option Explicit

Private mBoxes As Collection         ' each a Dictionary: slide, sid, title (the slide's), hidden, shape, in, row, col, node, text, istitle
Private mStart() As Long             ' each paragraph put in the document: where it starts there,
Private mBoxOf() As Long             ' its box,
Private mOff() As Long               ' and where it starts in the box's text (from 0)
Private mPlaces As Long
Private mBuf() As String             ' the lines for the document, and how each is set: 0 plain, 1 title, 2 bulleted
Private mHow() As Byte
Private mLines As Long
Private mTblBuf() As String, mTblBox() As Long, mTblOff() As Long, mTblN As Long

Public Function SKP_TdBoxes() As Collection
    If mBoxes Is Nothing Then Set mBoxes = New Collection
    Set SKP_TdBoxes = mBoxes
End Function

' ---------------------------------------------------------------------
' The boxes
' ---------------------------------------------------------------------
Private Sub AddBox(ByVal sld As Object, ByVal title As String, ByVal hid As Boolean, ByVal shapeId As Long, ByVal kind As String, ByVal r As Long, ByVal c As Long, _
                   ByVal node As Long, ByVal t As String, ByVal isTitle As Boolean, ByVal tr As Object)
    Dim b As Object, v As Variant, i As Long, off As Long, bul As Long, n As Long
    If Len(Trim$(Replace(Replace(t, vbCr, ""), Chr$(11), ""))) = 0 Then Exit Sub
    Set b = CreateObject("Scripting.Dictionary")
    b("slide") = sld.SlideIndex: b("sid") = sld.SlideID: b("title") = title: b("hidden") = hid
    b("shape") = shapeId: b("in") = kind: b("row") = r: b("col") = c: b("node") = node
    b("text") = t: b("istitle") = isTitle
    mBoxes.Add b
    b("n") = mBoxes.Count
    v = Split(t, vbCr)
    If kind = "table" Then
        For i = 0 To UBound(v)
            If Len(Trim$(v(i))) > 0 Then
                If mTblN > UBound(mTblBuf) Then ReDim Preserve mTblBuf(0 To mTblN * 2): ReDim Preserve mTblBox(0 To mTblN * 2): ReDim Preserve mTblOff(0 To mTblN * 2)
                mTblBuf(mTblN) = v(i): mTblBox(mTblN) = mBoxes.Count: mTblOff(mTblN) = off
                mTblN = mTblN + 1
            End If
            off = off + Len(v(i)) + 1
        Next
        Exit Sub
    End If
    If Not isTitle And (kind = "text") Then bul = Bulleted(tr)
    For i = 0 To UBound(v)
        n = 0
        If isTitle Then
            n = 1
        ElseIf bul = -1 Then
            n = 2
        ElseIf bul <> 0 Then                             ' some are, some are not
            If Bulleted(tr.Paragraphs(i + 1)) <> 0 Then n = 2
        End If
        AddLine CStr(v(i)), n, mBoxes.Count, off
        off = off + Len(v(i)) + 1
    Next
    AddLine "", 0, 0, 0                                  ' a list ends with its box
End Sub

Private Function Bulleted(ByVal tr As Object) As Long
    On Error Resume Next
    Bulleted = tr.ParagraphFormat.Bullet.Visible
End Function

Private Sub AddLine(ByVal t As String, ByVal how As Long, ByVal box As Long, ByVal off As Long)
    If mLines > UBound(mBuf) Then
        ReDim Preserve mBuf(0 To mLines * 2): ReDim Preserve mHow(0 To mLines * 2)
        ReDim Preserve mBoxOf(0 To mLines * 2): ReDim Preserve mOff(0 To mLines * 2)
    End If
    mBuf(mLines) = t: mHow(mLines) = how: mBoxOf(mLines) = box: mOff(mLines) = off
    mLines = mLines + 1
End Sub

Private Function HasArt(ByVal sh As Object) As Boolean
    On Error Resume Next
    HasArt = sh.HasSmartArt
End Function

Private Sub ReadShape(ByVal sld As Object, ByVal title As String, ByVal hid As Boolean, ByVal sh As Object)
    Dim ph As Long, r As Long, c As Long, nR As Long, nC As Long, cel As Object, seen As Object, k As String, i As Long, n As Long, tr As Object, merged As Boolean
    If sh.Type = 14 Then
        On Error Resume Next
        ph = sh.PlaceholderFormat.Type
        On Error GoTo 0
        If ph = 13 Or ph = 15 Or ph = 16 Then Exit Sub   ' slide number, footer, date
    End If
    If sh.HasTable Then
        nR = sh.Table.Rows.Count: nC = sh.Table.Columns.Count
        For r = 1 To nR
            For c = 1 To nC
                Set cel = sh.Table.Cell(r, c)
                merged = False
                On Error Resume Next
                merged = cel.Merged
                On Error GoTo 0
                k = ""
                If merged Then                            ' each cell of a merged one gives the same words
                    If seen Is Nothing Then Set seen = CreateObject("Scripting.Dictionary")
                    k = Format$(cel.Shape.Left, "0.0") & "|" & Format$(cel.Shape.Top, "0.0")
                    If seen.Exists(k) Then GoTo NextCell
                    seen(k) = 1
                End If
                AddBox sld, title, hid, sh.Id, "table", r, c, 0, cel.Shape.TextFrame.TextRange.Text, False, Nothing
NextCell:
            Next
        Next
    ElseIf HasArt(sh) Then
        n = sh.SmartArt.AllNodes.Count
        For i = 1 To n
            AddBox sld, title, hid, sh.Id, "smartart", 0, 0, i, sh.SmartArt.AllNodes(i).TextFrame2.TextRange.Text, False, Nothing
        Next
    ElseIf sh.HasTextFrame Then
        If sh.TextFrame.HasText Then
            Set tr = sh.TextFrame.TextRange
            AddBox sld, title, hid, sh.Id, "text", 0, 0, 0, tr.Text, ph = 1 Or ph = 3 Or ph = 5, tr
        End If
    End If
End Sub

Private Function NotesShape(ByVal sld As Object) As Object
    Dim sh As Object, has1 As Boolean
    On Error Resume Next
    has1 = True
    has1 = sld.HasNotesPage                               ' asking for a notes page that is not there makes one
    If Not has1 Then Exit Function
    For Each sh In sld.NotesPage.Shapes
        If sh.Type = 14 Then
            If sh.PlaceholderFormat.Type = 2 Then Set NotesShape = sh: Exit Function
        End If
    Next
End Function

' Every box of the deck, in slide order. Returns how many shapes PowerPoint would not let be read.
Private Function ReadDeck(ByVal p As Object) As Long
    Dim sld As Object, sh As Object, title As String, hid As Boolean, n As Long, nS As Long, bad As Long
    Set mBoxes = New Collection
    ReDim mBuf(0 To 999): ReDim mHow(0 To 999): ReDim mBoxOf(0 To 999): ReDim mOff(0 To 999)
    ReDim mTblBuf(0 To 999): ReDim mTblBox(0 To 999): ReDim mTblOff(0 To 999)
    mLines = 0: mTblN = 0
    nS = p.Slides.Count
    For Each sld In p.Slides
        n = n + 1
        SKW_Status "Reading slide " & n & " of " & nS
        title = SKP_SlideTitleOf(sld)
        hid = (sld.SlideShowTransition.Hidden <> 0)
        For Each sh In SKP_Shapes(sld)
            If sh.Type <> 6 Then
                On Error Resume Next
                ReadShape sld, title, hid, sh
                If Err.Number <> 0 Then bad = bad + 1
                On Error GoTo 0
            End If
        Next
        Set sh = NotesShape(sld)
        If Not sh Is Nothing Then
            If sh.HasTextFrame Then AddBox sld, title, hid, sh.Id, "notes", 0, 0, 0, sh.TextFrame.TextRange.Text, False, Nothing
        End If
    Next
    ReadDeck = bad
End Function

' The box's text frame in deck p (its TextRange has the words), or Nothing when it is gone.
Public Function SKP_TdFrame(ByVal p As Object, ByVal b As Object) As Object
    Dim sld As Object, sh As Object
    On Error Resume Next
    If b("in") = "notes" Then
        Set sld = p.Slides.FindBySlideID(b("sid"))
        If sld Is Nothing Then Exit Function
        Set SKP_TdFrame = NotesShape(sld).TextFrame
        Exit Function
    End If
    Set sh = SKP_FindShape(p, b("sid"), b("shape"))
    If sh Is Nothing Then Exit Function
    Select Case b("in")
        Case "table": Set SKP_TdFrame = sh.Table.Cell(b("row"), b("col")).Shape.TextFrame
        Case "smartart": Set SKP_TdFrame = sh.SmartArt.AllNodes(b("node")).TextFrame2
        Case Else: Set SKP_TdFrame = sh.TextFrame
    End Select
End Function

' ---------------------------------------------------------------------
' The hidden document, and the way back from it
' ---------------------------------------------------------------------
Private Function MakeDoc() As Object
    Dim d As Object, p As Object, i As Long, k As Long, at As Long, nBody As Long, t As String
    Set d = Documents.Add(Visible:=False)
    d.TrackRevisions = False
    ReDim Preserve mBuf(0 To mLines)                       ' one empty line more: the document's last paragraph, or the table's place
    mBuf(mLines) = ""
    nBody = mLines
    t = Join(mBuf, vbCr)
    If mTblN > 0 Then
        ReDim Preserve mTblBuf(0 To mTblN - 1)
        t = t & vbCr & Join(mTblBuf, vbCr)
    End If
    d.Content.Text = t
    ReDim mStart(0 To nBody + mTblN)
    ReDim Preserve mBoxOf(0 To nBody + mTblN): ReDim Preserve mOff(0 To nBody + mTblN)
    For Each p In d.Paragraphs
        If i < nBody Then
            If mHow(i) = 1 Then p.Style = wdStyleHeading1
            If mHow(i) = 2 Then p.Style = wdStyleListBullet
            mStart(i) = p.Range.Start
        Else
            at = p.Range.Start: mStart(i) = at: mBoxOf(i) = 0  ' the empty line
            Exit For
        End If
        i = i + 1
    Next
    mPlaces = nBody + 1
    If mTblN > 0 Then
        d.Range(at + 1, d.Content.End).ConvertToTable Separator:=0, NumColumns:=1, AutoFit:=False     ' wdSeparateByParagraphs
        For Each p In d.Tables(1).Range.Paragraphs
            t = p.Range.Text
            If Left$(t, 1) <> vbCr And k < mTblN Then      ' a row's end is a paragraph of its own
                mStart(mPlaces) = p.Range.Start: mBoxOf(mPlaces) = mTblBox(k): mOff(mPlaces) = mTblOff(k)
                mPlaces = mPlaces + 1
                k = k + 1
            End If
        Next
    End If
    Set MakeDoc = d
End Function

' The paragraph that holds a place of the document.
Private Function PlaceOf(ByVal at As Long) As Long
    Dim lo As Long, hi As Long, m As Long
    hi = mPlaces - 1
    Do While lo < hi
        m = (lo + hi + 1) \ 2
        If mStart(m) <= at Then lo = m Else hi = m - 1
    Loop
    PlaceOf = lo
End Function

' A banned phrase's words around it, from its own box: in the document the words before it can be another slide's.
Private Function OwnWords(ByVal t As String, ByVal at As Long, ByVal x As Object) As String
    Dim a As Long, i As Long
    a = IIf(at > 25, at - 25, 0)
    If x("hand") Then i = InStrRev(x("words"), "  (") Else i = InStrRev(x("words"), "  ->  ")
    OwnWords = SKW_TeOneLine(Mid$(t, a + 1, at - a) & "[" & x("raw") & "]" & Mid$(t, at + Len(x("raw")) + 1, 25))
    If i > 0 Then OwnWords = OwnWords & Mid$(x("words"), i)
End Function

' Reads the deck and finds every place its rules name: SKW_TeFind's Dictionaries, with box (the number in SKP_TdBoxes) and at
' (from 0, in the box's text). missed: places that could not be taken back to a slide, and shapes that could not be read.
Public Function SKP_TdFind(ByVal p As Object, ByRef missed As Long) As Collection
    Dim out As New Collection, d As Object, x As Object, i As Long, b As Object, at As Long, errN As Long, errT As String, en As Long
    Set SKP_TdFind = out
    missed = ReadDeck(p)
    If mBoxes.Count = 0 Then Exit Function
    On Error GoTo Fail
    Application.ScreenUpdating = False
    Set SKW_TeDeck = p
    SKW_Status "Getting the words ready..."
    Set d = MakeDoc()
    For Each x In SKW_TeFind(d, missed)
        i = PlaceOf(x("at"))
        If mBoxOf(i) = 0 Then
            missed = missed + 1
        Else
            Set b = mBoxes(mBoxOf(i))
            at = x("at") - mStart(i) + mOff(i)
            If at < 0 Then
                missed = missed + 1
            ElseIf Mid$(b("text"), at + 1, Len(x("raw"))) <> x("raw") Then
                missed = missed + 1
            Else
                en = InStr(at + 1, b("text"), vbCr)
                If x("rule") <> "list_lead" Or en > 0 Then          ' a lead-in is in its list's own box
                    x("box") = mBoxOf(i): x("at") = at
                    If x("rule") = "banned" Then x("words") = OwnWords(b("text"), at, x)
                    out.Add x
                End If
            End If
        End If
    Next
Done:
    On Error Resume Next
    Set SKW_TeDeck = Nothing
    If Not d Is Nothing Then d.Close False
    Application.ScreenUpdating = True
    SKW_Status ""
    On Error GoTo 0
    If errN <> 0 Then Err.Raise errN, "SKP_TeDeck", errT
    Exit Function
Fail:
    errN = Err.Number: errT = Err.Description
    Resume Done
End Function
