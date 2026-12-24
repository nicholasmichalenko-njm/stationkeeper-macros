Attribute VB_Name = "SKW_CleanUp"
' =====================================================================
' Stationkeeper Tools: Clean Up Document (1.63.0, WM-4 of "His own macros, sorted" on
' claude/stationkeeper-technical-editing-direction.md; his card of 2026-12-23 21:20 MT, "Build all ten, in order").
'   CleanUpDocument  opens a window beside the document with eleven kinds of leftovers and how many of each there are:
'              section breaks, manual page breaks, empty paragraphs, paragraph marks in the selected text, extra spaces,
'              non-breaking spaces, hidden text, header and footer content, resolved comments, names on comments and
'              bookmarks. Pick a kind to see its places, each with Show and a tick. Nothing is ticked at the start, and
'              only what is ticked goes. One Undo puts a clean up back.
'              Hidden text and header and footer content are words that would be gone, so those are taken out in a copy.
'              The other kinds can be cleaned in a copy too, which is how the window starts.
' Left alone, and said so: a break or an empty paragraph that keeps two tables apart or holds a picture, a non-breaking
' space Keep Together asks for, hidden index and contents entries, and Word's own hidden bookmarks.
' The window (frmSKWCleanUp) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private Const KINDS As String = "sect=Section breaks|page=Manual page breaks|empty=Empty paragraphs|join=Paragraph marks in the selection|" & _
    "spaces=Extra spaces|nbsp=Non-breaking spaces|hidden=Hidden text|hf=Header and footer content|done=Resolved comments|author=Names on comments|marks=Bookmarks"
Private Const MOST As Long = 500                 ' places listed for a kind; every one found is counted and changed

Private mDoc As Object
Private mItems As Object           ' kind -> Collection of places: r, t (its text when read), to (what it becomes), where, words, note, tick
Private mKept As Object            ' kind -> how many are left alone, with why in mWhy
Private mWhy As Object
Private mOn As Object              ' kind -> True when ticked
Private mSelA As Long              ' the selected text when the window opened or was counted again
Private mSelB As Long
Private mName As String            ' the name to put on comments
Private mCopy As Boolean

Public Function SKW_CuKinds() As String
    SKW_CuKinds = KINDS
End Function

Private Function KindName(ByVal kind As String) As String
    Dim v As Variant
    For Each v In Split(KINDS, "|")
        If Split(v, "=")(0) = kind Then KindName = Split(v, "=")(1)
    Next
End Function

Public Function SKW_CuOpen() As String
    Dim v As Variant
    If Documents.Count = 0 Then SKW_CuOpen = "Open a document first.": Exit Function
    Set mDoc = ActiveDocument
    If mDoc.ProtectionType <> wdNoProtection Then
        SKW_CuOpen = "This document is protected, so it cannot be cleaned up. Take the protection off (Review, Restrict Editing) and try again."
        Exit Function
    End If
    Set mOn = CreateObject("Scripting.Dictionary")
    For Each v In Split(KINDS, "|")
        mOn(Split(v, "=")(0)) = False
    Next
    mName = "Reviewer"
    mCopy = True
    TakeSelection
    SKW_CuOpen = Scan()
End Function

Private Function StillOpen() As Boolean
    Dim s As String
    On Error Resume Next
    s = mDoc.FullName
    If Err.Number = 0 Then mDoc.Activate
    StillOpen = (Err.Number = 0)
End Function

Private Sub TakeSelection()
    Dim r As Object
    mSelA = 0: mSelB = 0
    On Error Resume Next
    Set r = mDoc.ActiveWindow.Selection.Range
    If r Is Nothing Then Exit Sub
    If r.StoryType = wdMainTextStory Then mSelA = r.Start: mSelB = r.End
End Sub

' ---------------------------------------------------------------------
' Reading the document
' ---------------------------------------------------------------------
Private Sub Add(ByVal kind As String, ByVal r As Object, ByVal toWhat As String, ByVal words As String, Optional ByVal note As String = "", Optional ByVal where As String = "")
    Dim x As Object
    Set x = CreateObject("Scripting.Dictionary")
    x("kind") = kind
    Set x("r") = r
    x("t") = ""
    If kind <> "marks" And kind <> "author" And kind <> "done" Then x("t") = r.Text
    x("to") = toWhat
    x("words") = words
    x("note") = note
    x("where") = where
    x("tick") = (Len(note) = 0)
    mItems(kind).Add x
End Sub

Private Sub Keep(ByVal kind As String, ByVal why As String)
    mKept(kind) = mKept(kind) + 1
    If InStr(mWhy(kind), why) = 0 Then mWhy(kind) = mWhy(kind) & IIf(Len(mWhy(kind)) > 0, "; ", "") & why
End Sub

Private Function Scan() As String
    Dim v As Variant, k As String, msg As String, was As Boolean, view As Object, saved As Boolean
    Set mItems = CreateObject("Scripting.Dictionary")
    Set mKept = CreateObject("Scripting.Dictionary")
    Set mWhy = CreateObject("Scripting.Dictionary")
    For Each v In Split(KINDS, "|")
        k = Split(v, "=")(0)
        mItems.Add k, New Collection
        mKept(k) = 0: mWhy(k) = ""
    Next
    msg = SKW_Begin("Clean Up Document", False)
    If Len(msg) > 0 Then Scan = msg: Exit Function
    On Error GoTo Fail
    saved = mDoc.Saved
    Set view = mDoc.ActiveWindow.View
    was = view.ShowHiddenText
    view.ShowHiddenText = True               ' Word finds hidden text only while it shows it
    ReadSections
    ReadBody
    ReadSpaces
    ReadHidden
    ReadHeaders
    ReadComments
    ReadMarks
    view.ShowHiddenText = was
    If saved And Not mDoc.Saved Then mDoc.Saved = True     ' reading changed nothing
    SKW_Finish
    Exit Function
Fail:
    Scan = "Word could not finish reading the document (" & Err.Description & ")."
    On Error Resume Next
    view.ShowHiddenText = was
    SKW_Finish
End Function

Private Function CharAt(ByVal at As Long) As String
    Dim r As Object
    If at < 0 Or at >= mDoc.Content.End Then Exit Function
    Set r = mDoc.Content.Duplicate
    r.SetRange at, at + 1
    CharAt = r.Text
End Function

Private Function InTable(ByVal at As Long) As Boolean
    Dim r As Object
    If at < 0 Or at >= mDoc.Content.End Then Exit Function
    Set r = mDoc.Content.Duplicate
    r.SetRange at, at
    InTable = r.Information(wdWithInTable)
End Function

' Is what lies from a to b all that keeps two tables apart?
Private Function Between(ByVal a As Long, ByVal b As Long) As Boolean
    If a < 1 Then Exit Function
    If InTable(a) Then Exit Function
    Between = InTable(a - 1) And InTable(b)
End Function

Private Function Floats(ByVal r As Object) As Boolean
    On Error Resume Next
    Floats = (r.ShapeRange.Count > 0)
End Function

Private Function PartOf(ByVal a As Object, ByVal k As Long) As Object
    If k <= 3 Then Set PartOf = a.Headers(k) Else Set PartOf = a.Footers(k - 3)
End Function

Private Function Linked(ByVal x As Object) As Boolean
    On Error Resume Next
    Linked = x.LinkToPrevious
End Function

Private Sub ReadSections()
    Dim i As Long, r As Object, n As Long, kind As String
    n = mDoc.Sections.Count
    For i = 1 To n - 1
        SKW_Pulse
        Set r = mDoc.Sections(i).Range.Duplicate
        r.SetRange r.End - 1, r.End
        If Between(r.Start, r.End) Then
            Keep "sect", "they keep two tables apart"
        ElseIf Floats(r) Then
            Keep "sect", "a picture is anchored there"
        Else
            Select Case mDoc.Sections(i + 1).PageSetup.SectionStart
                Case wdSectionContinuous: kind = "Continuous"
                Case wdSectionEvenPage: kind = "Even page"
                Case wdSectionOddPage: kind = "Odd page"
                Case Else: kind = "Next page"
            End Select
            Add "sect", r, "", kind & " break after section " & i, Unlike(i)
        End If
    Next
End Sub

' Word gives the pages before a deleted break the settings of the pages after it, so a break between unlike sections says so.
Private Function Unlike(ByVal i As Long) As String
    Dim a As Object, b As Object, s As String, k As Long, x As Object, y As Object
    Set a = mDoc.Sections(i).PageSetup
    Set b = mDoc.Sections(i + 1).PageSetup
    If a.Orientation <> b.Orientation Or Abs(a.PageWidth - b.PageWidth) > 1 Or Abs(a.PageHeight - b.PageHeight) > 1 Then s = s & ", paper"
    If Abs(a.TopMargin - b.TopMargin) > 1 Or Abs(a.BottomMargin - b.BottomMargin) > 1 Or Abs(a.LeftMargin - b.LeftMargin) > 1 Or Abs(a.RightMargin - b.RightMargin) > 1 Then s = s & ", margins"
    If a.TextColumns.Count <> b.TextColumns.Count Then s = s & ", columns"
    If CBool(a.LineNumbering.Active) <> CBool(b.LineNumbering.Active) Then s = s & ", line numbers"
    k = 0
    If a.DifferentFirstPageHeaderFooter <> b.DifferentFirstPageHeaderFooter Then k = 1
    If k = 0 Then
        For k = 1 To 6
            Set x = PartOf(mDoc.Sections(i), k)
            Set y = PartOf(mDoc.Sections(i + 1), k)
            If y.Exists And Not Linked(y) Then
                If x.Range.Text <> y.Range.Text Then Exit For
            End If
        Next
        If k > 6 Then k = 0
    End If
    If k > 0 Then s = s & ", headers or footers"
    If mDoc.Sections(i + 1).Footers(1).PageNumbers.RestartNumberingAtSection Then s = s & ", page numbers"
    If Len(s) > 0 Then Unlike = "Would change the pages before it: " & Mid$(s, 3)
End Function

' Only spaces, tabs and its end?
Private Function Blank(ByVal t As String) As Boolean
    If Right$(t, 1) <> vbCr Then Exit Function
    Blank = (Len(Replace(Replace(Replace(Left$(t, Len(t) - 1), " ", ""), vbTab, ""), ChrW(160), "")) = 0)
End Function

' Page breaks, empty paragraphs and the paragraph marks in the selection, in one walk through the body.
Private Sub ReadBody()
    Dim p As Object, t As String, a As Long, b As Long, r As Object, i As Long, last As Long, before As String, lastText As String, lastEnd As Long, x As Object
    Dim only As Boolean, toWhat As String
    last = mDoc.Content.End
    lastEnd = -1
    For Each p In mDoc.Paragraphs
        SKW_Pulse
        Set r = p.Range
        a = r.Start: b = r.End
        t = r.Text
        ' ---- a mark in the selection, between two lines that both hold words
        If lastEnd = a And a > mSelA And a < mSelB And Len(lastText) > 0 Then
            If Not Blank(t) And Right$(lastText, 1) = vbCr And Not Blank(lastText) And Not InTable(a) And InStr(t & lastText, Chr$(12)) = 0 Then
                Set x = r.Duplicate
                x.SetRange a - 1, a
                Add "join", x, IIf(Right$(lastText, 2) = " " & vbCr, "", " "), SKW_Excerpt(Right$(lastText, 26), 26) & " [] " & SKW_Excerpt(t, 26)
            End If
        End If
        ' ---- empty
        If Blank(t) Then
            If b >= last Then
                ' the document's last paragraph cannot be taken out
            ElseIf b - a <> Len(t) Then
                Keep "empty", "they hold a field or a marker"
            ElseIf Between(a, b) Then
                Keep "empty", "they keep two tables apart"
            ElseIf Floats(r) Then
                Keep "empty", "a picture is anchored there"
            Else
                Add "empty", r.Duplicate, "", "After: " & SKW_Excerpt(lastText, 50)
            End If
        End If
        ' ---- page breaks (a section's break is the same letter, at the section's end)
        i = InStr(t, Chr$(12))
        Do While i > 0
            If b - a <> Len(t) Then
                Keep "page", "a field shares their paragraph"
                Exit Do
            End If
            If Not (i = Len(t) And IsSectionEnd(b)) Then
                Set x = r.Duplicate
                only = (Replace(t, Chr$(12), "") = vbCr And InStr(i + 1, t, Chr$(12)) = 0 And i = 1)
                If only And b < last Then
                    x.SetRange a, b                    ' a paragraph that holds the break alone goes with it
                    toWhat = ""
                Else
                    x.SetRange a + i - 1, a + i
                    toWhat = ""
                    If i > 1 And i < Len(t) - 1 Then toWhat = vbCr
                End If
                If Between(a, b) And only Then
                    Keep "page", "they keep two tables apart"
                ElseIf Floats(x) Then
                    Keep "page", "a picture is anchored there"
                Else
                    Add "page", x, toWhat, "After: " & SKW_Excerpt(IIf(i > 1, Left$(t, i - 1), lastText), 50)
                End If
            End If
            i = InStr(i + 1, t, Chr$(12))
        Loop
        lastText = t
        lastEnd = b
    Next
End Sub

Private Function IsSectionEnd(ByVal at As Long) As Boolean
    Dim i As Long
    For i = 1 To mDoc.Sections.Count - 1
        If mDoc.Sections(i).Range.End = at Then IsSectionEnd = True: Exit Function
        If mDoc.Sections(i).Range.End > at Then Exit Function
    Next
End Function

Private Sub ReadSpaces()
    Dim st As Object, p As Object, t As String, m As Object, r As Object, base As Long, asked As Object, i As Long, a As String, b As String
    Dim rx As Object, tail As Object, nb As String, fresh As Boolean
    nb = ChrW(160)
    Set rx = SKW_TeRx("([^ " & nb & "\t\r\n\v\x07])([ " & nb & "]{2,})(?=[^ " & nb & "\t\r\n\v\x07])")
    Set tail = SKW_TeRx("([^ " & nb & "\t\r\n\v\x07])([ " & nb & "]+)(?=[\r\x07]*$)")
    fresh = True
    SKW_TeStart mDoc
    For Each st In SKW_TeStories(mDoc)
        Set r = st.Duplicate
        For Each p In st.Paragraphs
            SKW_Pulse
            t = SKW_TeParaText(p)
            If InStr(t, "  ") > 0 Or InStr(t, nb) > 0 Or InStr(t, " " & vbCr) > 0 Or InStr(t, " " & Chr$(7)) > 0 Then
                If Not SKW_TeIsToc(p) Then
                    base = p.Range.Start
                    For Each m In rx.Execute(t)
                        Spaces r, base, t, m, IIf(InStr(m.SubMatches(1), nb) > 0, nb, " ")
                    Next
                    For Each m In tail.Execute(t)
                        Spaces r, base, t, m, ""
                    Next
                    If InStr(t, nb) > 0 Then
                        Set asked = SKW_KtAsked(t, fresh)
                        fresh = False
                        For i = 1 To Len(t)
                            If Mid$(t, i, 1) = nb Then
                                a = " ": b = " "
                                If i > 1 Then a = Mid$(t, i - 1, 1)
                                If i < Len(t) Then b = Mid$(t, i + 1, 1)
                                If a <> " " And a <> nb And b <> " " And b <> nb And b <> vbCr And b <> Chr$(7) Then
                                    If asked.Exists(CLng(i - 1)) Then
                                        Keep "nbsp", "Keep Together asks for them"
                                    ElseIf SKW_TeSpan(r, base, t, i - 1, 1) Then
                                        Add "nbsp", r.Duplicate, " ", SKW_TeAround(t, i - 1, 1)
                                    End If
                                End If
                            End If
                        Next
                    End If
                End If
            End If
        Next
    Next
End Sub

Private Sub Spaces(ByVal r As Object, ByVal base As Long, ByVal t As String, ByVal m As Object, ByVal toWhat As String)
    Dim at As Long, n As Long
    at = m.FirstIndex + Len(m.SubMatches(0))
    n = Len(m.SubMatches(1))
    If Not SKW_TeSpan(r, base, t, at, n) Then Exit Sub
    If r.Font.Underline <> wdUnderlineNone Then
        Keep "spaces", "they are underlined, as a line to fill in"
    Else
        Add "spaces", r.Duplicate, toWhat, SKW_TeAround(t, at, n)
    End If
End Sub

Private Sub ReadHidden()
    Dim st As Object, f As Object, last As Long
    For Each st In SKW_Stories(mDoc)
        If st.StoryType <> wdCommentsStory Then
            Set f = st.Duplicate
            With f.Find
                .ClearFormatting
                .Text = ""
                .Format = True
                .Font.Hidden = True
                .Forward = True
                .Wrap = wdFindStop
                .MatchWildcards = False
            End With
            last = -1
            Do While f.Find.Execute
                If f.Start <= last Or f.End <= f.Start Or f.Start < st.Start Or f.End > st.End Then Exit Do
                last = f.Start
                If f.Fields.Count > 0 Or InStr(f.Text, Chr$(19)) > 0 Then
                    Keep "hidden", "they are index or contents entries"
                Else
                    Add "hidden", f.Duplicate, "", SKW_Excerpt(f.Text, 60)
                End If
                If f.End >= st.End Then Exit Do
                f.Collapse wdCollapseEnd
            Loop
        End If
    Next
End Sub

Private Sub ReadHeaders()
    Dim i As Long, k As Long, x As Object, s As String, n As Long, t As String
    For i = 1 To mDoc.Sections.Count
        For k = 1 To 6
            Set x = PartOf(mDoc.Sections(i), k)
            If x.Exists And (i = 1 Or Not Linked(x)) Then
                t = SKW_TeOneLine(x.Range.Text)
                n = SKW_HfFloats(x).Count
                If Len(t) > 0 Or n > 0 Or x.Range.Tables.Count > 0 Then
                    s = Choose(IIf(k > 3, k - 3, k), "", "first page ", "even pages ") & IIf(k <= 3, "header", "footer")
                    Add "hf", x.Range.Duplicate, "", UCase$(Left$(s, 1)) & Mid$(s, 2) & ": " & IIf(Len(t) > 0, SKW_Excerpt(t, 50), "") & _
                        IIf(n > 0, " (" & n & IIf(n = 1, " shape)", " shapes)"), ""), "", "Section " & i
                    mItems("hf")(mItems("hf").Count)("part") = k
                    mItems("hf")(mItems("hf").Count)("sec") = i
                End If
            End If
        Next
    Next
End Sub

Private Function IsReply(ByVal c As Object) As Boolean
    On Error Resume Next
    IsReply = Not (c.Ancestor Is Nothing)
End Function

Private Sub ReadComments()
    Dim c As Object, names As Object, k As Variant
    Set names = CreateObject("Scripting.Dictionary")
    For Each c In mDoc.Comments
        SKW_Pulse
        If Not IsReply(c) Then
            If c.Done Then Add "done", c, "", c.Author & ": " & SKW_Excerpt(c.Range.Text, 60), "", "p. " & SKW_Page(c.Scope)
        End If
        If Not names.Exists(c.Author) Then names.Add c.Author, New Collection
        names(c.Author).Add c
    Next
    For Each k In names.Keys
        Add "author", names(k), "", IIf(Len(k) > 0, k, "(no name)") & ", " & names(k).Count & IIf(names(k).Count = 1, " comment", " comments"), "", "Comments"
        mItems("author")(mItems("author").Count)("name") = k
    Next
End Sub

' Every bookmark a person made. One a cross-reference or a link uses says so and is not ticked.
Private Sub ReadMarks()
    Dim b As Object, was As Boolean, used As Object, st As Object, f As Object, h As Object, nm As String
    Set used = CreateObject("Scripting.Dictionary")
    used.CompareMode = vbTextCompare
    For Each st In SKW_Stories(mDoc)
        For Each f In st.Fields
            If f.Type = wdFieldRef Or f.Type = wdFieldPageRef Or f.Type = wdFieldNoteRef Then used(SKW_FieldBookmark(f)) = 1
        Next
    Next
    For Each h In mDoc.Hyperlinks
        nm = ""
        On Error Resume Next
        nm = h.SubAddress
        On Error GoTo 0
        If Len(nm) > 0 Then used(nm) = 1
    Next
    was = mDoc.Bookmarks.ShowHidden
    mDoc.Bookmarks.ShowHidden = False
    For Each b In mDoc.Bookmarks
        Add "marks", b, "", b.Name & ": " & SKW_Excerpt(b.Range.Text, 50), IIf(used.Exists(b.Name), "A cross-reference or link uses it", ""), "p. " & SKW_Page(b.Range)
    Next
    mDoc.Bookmarks.ShowHidden = was
End Sub

' ---------------------------------------------------------------------
' What the window shows
' ---------------------------------------------------------------------
Private Function Num(ByVal n As Long, ByVal one As String, ByVal many As String) As String
    Num = Format$(n, "#,##0") & " " & IIf(n = 1, one, many)
End Function

' One line each: "sect|Section breaks|4|1".
Public Function SKW_CuRows() As String
    Dim v As Variant, k As String, s As String
    For Each v In Split(KINDS, "|")
        k = Split(v, "=")(0)
        s = s & vbLf & k & "|" & Split(v, "=")(1) & "|" & mItems(k).Count & "|" & IIf(mOn(k), "1", "0")
    Next
    SKW_CuRows = Mid$(s, 2)
End Function

Private Function WhereOf(ByVal x As Object) As String
    Dim s As String
    If Len(x("where")) = 0 Then
        s = SKW_Page(x("r"))
        If Left$(s, 1) Like "[0-9]" Then x("where") = "p. " & s Else x("where") = SKW_StoryName(x("r").StoryType)
    End If
    WhereOf = x("where")
End Function

' A kind's places: "3|p. 12|the words|note|1".
Public Function SKW_CuPlaces(ByVal kind As String) As String
    Dim x As Object, i As Long, s As String
    For Each x In mItems(kind)
        i = i + 1
        If i > MOST Then Exit For
        s = s & IIf(i > 1, vbLf, "") & i & "|" & WhereOf(x) & "|" & Replace(x("words"), "|", "/") & "|" & x("note") & "|" & IIf(x("tick"), "1", "0")
    Next
    SKW_CuPlaces = s
End Function

' What the list does not hold, in a line under it.
Public Function SKW_CuKeptSay(ByVal kind As String) As String
    If mKept(kind) > 0 Then SKW_CuKeptSay = Format$(mKept(kind), "#,##0") & " more " & IIf(mKept(kind) = 1, "is", "are") & " left alone: " & mWhy(kind) & ". "
    If mItems(kind).Count > MOST Then SKW_CuKeptSay = SKW_CuKeptSay & "The first " & MOST & " are listed; all that are ticked go. "
    If kind = "join" And mSelB <= mSelA Then SKW_CuKeptSay = "Select the text whose lines should run together, then press Count Again. "
    If kind = "hf" And mItems(kind).Count > 0 Then SKW_CuKeptSay = SKW_CuKeptSay & "Sections linked to one of these empty with it. "
    SKW_CuKeptSay = Trim$(SKW_CuKeptSay)
End Function

Public Sub SKW_CuSetOn(ByVal kind As String, ByVal yes As Boolean)
    mOn(kind) = yes
End Sub

Public Sub SKW_CuTick(ByVal kind As String, ByVal i As Long, ByVal yes As Boolean)
    If i >= 1 And i <= mItems(kind).Count Then mItems(kind)(i)("tick") = yes
End Sub

Public Sub SKW_CuTickAll(ByVal kind As String)
    Dim x As Object, all As Boolean
    all = True
    For Each x In mItems(kind)
        If Not x("tick") Then all = False
    Next
    For Each x In mItems(kind)
        x("tick") = Not all
    Next
End Sub

Public Sub SKW_CuSetName(ByVal nm As String)
    mName = Trim$(nm)
End Sub

Public Function SKW_CuName() As String
    SKW_CuName = mName
End Function

Public Sub SKW_CuSetCopy(ByVal yes As Boolean)
    mCopy = yes
End Sub

Private Function Ticked(ByVal kind As String) As Long
    Dim x As Object
    If Not mOn(kind) Then Exit Function
    For Each x In mItems(kind)
        If x("tick") Then Ticked = Ticked + 1
    Next
End Function

' Words would be gone: a copy it is, whatever the box says.
Public Function SKW_CuMustCopy() As Boolean
    SKW_CuMustCopy = (Ticked("hidden") + Ticked("hf") > 0)
End Function

Public Function SKW_CuInCopy() As Boolean
    SKW_CuInCopy = mCopy Or SKW_CuMustCopy()
End Function

Public Function SKW_CuWill() As Long
    Dim k As Variant
    For Each k In mOn.Keys
        SKW_CuWill = SKW_CuWill + Ticked(CStr(k))
    Next
End Function

Private Function Said(ByVal kind As String, ByVal n As Long) As String
    Select Case kind
        Case "sect": Said = Num(n, "section break", "section breaks")
        Case "page": Said = Num(n, "page break", "page breaks")
        Case "empty": Said = Num(n, "empty paragraph", "empty paragraphs")
        Case "join": Said = Num(n, "paragraph mark", "paragraph marks")
        Case "spaces": Said = "extra spaces in " & Num(n, "place", "places")
        Case "nbsp": Said = Num(n, "non-breaking space", "non-breaking spaces")
        Case "hidden": Said = "hidden text in " & Num(n, "place", "places")
        Case "hf": Said = Num(n, "header or footer", "headers and footers")
        Case "done": Said = Num(n, "resolved comment", "resolved comments")
        Case "author": Said = Num(n, "name", "names") & " on comments"
        Case "marks": Said = Num(n, "bookmark", "bookmarks")
    End Select
End Function

Public Function SKW_CuHead() As String
    Dim k As Variant, s As String
    For Each k In mOn.Keys
        If Ticked(CStr(k)) > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & Said(CStr(k), Ticked(CStr(k)))
    Next
    If Len(s) = 0 Then SKW_CuHead = "Tick what to clean up. Nothing changes until you press Clean Up.": Exit Function
    SKW_CuHead = "Will clean up " & s & ", " & IIf(SKW_CuInCopy(), "in a copy.", "in this document.")
End Function

Public Function SKW_CuNote() As String
    If Ticked("author") > 0 And Len(mName) = 0 Then SKW_CuNote = "Type the name to put on the comments.": Exit Function
    If SKW_CuMustCopy() And Not mCopy Then SKW_CuNote = "Hidden text and headers and footers hold words, so this is done in a copy."
End Function

Public Function SKW_CuShow(ByVal kind As String, ByVal i As Long) As String
    Dim x As Object, r As Object
    If i < 1 Or i > mItems(kind).Count Then SKW_CuShow = "Pick a place first.": Exit Function
    If Not StillOpen() Then SKW_CuShow = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    Set x = mItems(kind)(i)
    On Error GoTo Fail
    Select Case kind
        Case "done": Set r = x("r").Scope
        Case "author": Set r = x("r")(1).Scope
        Case "marks": Set r = x("r").Range
        Case Else: Set r = x("r")
    End Select
    r.Select
    mDoc.ActiveWindow.ScrollIntoView r, True
    SKW_CuShow = "Shown: " & WhereOf(x) & "."
    Exit Function
Fail:
    SKW_CuShow = "Word could not go to it (" & Err.Description & "). Press Count Again."
End Function

Public Function SKW_CuAgain() As String
    If Not StillOpen() Then SKW_CuAgain = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    TakeSelection
    SKW_CuAgain = Scan()
    If Len(SKW_CuAgain) = 0 Then SKW_CuAgain = "Counted again."
End Function

' ---------------------------------------------------------------------
' Cleaning up
' ---------------------------------------------------------------------
Public Function SKW_CuClean() As String
    Dim was As Object, k As Variant, c As Collection, i As Long, counts As Object, orig As Object, target As String, msg As String, track As Boolean, copied As Boolean
    Dim n As Long, gone As Long, s As String, view As Object, hid As Boolean, refused As Long
    If SKW_CuWill() = 0 Then SKW_CuClean = "Tick what to clean up first.": Exit Function
    If Ticked("author") > 0 And Len(mName) = 0 Then SKW_CuClean = "Type the name to put on the comments.": Exit Function
    If Not StillOpen() Then SKW_CuClean = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    copied = SKW_CuInCopy()
    If copied Then
        If Len(mDoc.Path) = 0 Or Not mDoc.Saved Then SKW_CuClean = "Save the document first. The copy is made from the saved file.": Exit Function
        If LCase$(Left$(mDoc.Path, 4)) = "http" Then SKW_CuClean = "This document is open from SharePoint or OneDrive. Save it to a folder on this PC first, so a copy can be made beside it.": Exit Function
    End If
    ' ---- read again, and go on only if it holds what the window shows
    Set was = CreateObject("Scripting.Dictionary")
    Set counts = CreateObject("Scripting.Dictionary")
    For Each k In mOn.Keys
        counts(k) = mItems(k).Count
        s = ""
        For i = 1 To mItems(k).Count
            s = s & IIf(mItems(k)(i)("tick"), "1", "0")
        Next
        was(k) = s
    Next
    If copied Then
        Set orig = mDoc
        msg = OpenCopy(target)
        If Len(msg) > 0 Then SKW_CuClean = msg: Exit Function
    End If
    msg = Scan()
    If Len(msg) = 0 Then
        For Each k In mOn.Keys
            If mOn(k) And mItems(k).Count <> counts(k) Then msg = "The document changed since it was counted, so nothing is cleaned up. Look at the numbers and press Clean Up again."
        Next
    End If
    If Len(msg) > 0 Then
        If copied Then DropCopy orig, target
        If copied Then Scan
        SKW_CuClean = msg
        Exit Function
    End If
    For Each k In mOn.Keys
        If mItems(k).Count = counts(k) Then
            For i = 1 To mItems(k).Count
                mItems(k)(i)("tick") = (Mid$(was(k), i, 1) = "1")
            Next
        End If
    Next
    msg = SKW_Begin("Clean Up Document", True)
    If Len(msg) > 0 Then
        If copied Then DropCopy orig, target
        If copied Then Scan
        SKW_CuClean = msg
        Exit Function
    End If
    s = SKW_CuHead()
    track = mDoc.TrackRevisions
    Set view = mDoc.ActiveWindow.View
    hid = view.ShowHiddenText
    SKW_UndoMark mDoc
    On Error GoTo Fail
    view.ShowHiddenText = True
    mDoc.TrackRevisions = False
    TextOut n, gone
    HeadersOut n
    CommentsOut n, refused
    MarksOut n
    mDoc.TrackRevisions = track
    view.ShowHiddenText = hid
    SKW_Finish
    On Error GoTo 0
    s = Replace(s, "Will clean up", "Cleaned up")
    If gone > 0 Then s = s & " " & Num(gone, "place was", "places were") & " inside another and went with it."
    If refused > 0 Then s = s & " This Word keeps the names on " & Num(refused, "comment", "comments") & "; use File, Info, Inspect Document for those."
    If copied Then
        On Error Resume Next
        mDoc.Save
        If Err.Number <> 0 Then s = s & " The copy could not be saved (" & Err.Description & "): save it yourself."
        On Error GoTo 0
        s = s & " The copy is " & mDoc.Name & ", open now. Your document is not changed."
    Else
        s = s & " One Ctrl+Z puts it back."
    End If
    For Each k In mOn.Keys
        mOn(k) = False
    Next
    TakeSelection
    msg = Scan()
    SKW_CuClean = s & IIf(Len(msg) > 0, " " & msg, "")
    Exit Function
Fail:
    msg = Err.Description
    Resume PutBack
PutBack:
    On Error Resume Next
    mDoc.TrackRevisions = track
    view.ShowHiddenText = hid
    SKW_Finish
    If copied Then
        DropCopy orig, target
        SKW_CuClean = "Word stopped (" & msg & "), so the copy was thrown away. Your document is not changed."
    Else
        SKW_PutBack mDoc
        SKW_CuClean = "Word stopped (" & msg & "), so everything was put back. Try it in a copy, or one kind at a time."
    End If
    Scan
End Function

Private Function OpenCopy(ByRef target As String) As String
    Dim fso As Object, base As String, ext As String, n As Long, c As Object
    On Error GoTo Fail
    Set fso = CreateObject("Scripting.FileSystemObject")
    base = mDoc.Path & "\" & SKW_Stem(mDoc.Name) & " (cleaned up"
    ext = SKW_Ext(mDoc.Name)
    target = base & ")" & ext
    n = 1
    Do While fso.FileExists(target)
        n = n + 1
        target = base & " " & n & ")" & ext
    Loop
    fso.CopyFile mDoc.FullName, target, False
    Set c = Documents.Open(FileName:=target, AddToRecentFiles:=False, Visible:=True)
    Set mDoc = c
    mDoc.Activate
    Exit Function
Fail:
    OpenCopy = "The copy could not be made (" & Err.Description & "). Your document is not changed."
End Function

Private Sub DropCopy(ByVal orig As Object, ByVal target As String)
    On Error Resume Next
    mDoc.Close SaveChanges:=0
    CreateObject("Scripting.FileSystemObject").DeleteFile target, True
    Set mDoc = orig
    mDoc.Activate
End Sub

' The kinds that are pieces of text, from the end of each part of the document to its start, so no place moves before its turn.
Private Sub TextOut(ByRef n As Long, ByRef gone As Long)
    Dim all() As Object, m As Long, k As Variant, x As Object, i As Long, st As String, low As Long
    ReDim all(1 To 1)
    For Each k In Array("sect", "page", "empty", "join", "spaces", "nbsp", "hidden")
        If mOn(k) Then
            For Each x In mItems(k)
                If x("tick") Then
                    m = m + 1
                    If m > UBound(all) Then ReDim Preserve all(1 To m * 2)
                    x("a") = x("r").Start: x("b") = x("r").End
                    Set all(m) = x
                End If
            Next
        End If
    Next
    If m = 0 Then Exit Sub
    SortDown all, 1, m
    For i = 1 To m
        SKW_Pulse
        Set x = all(i)
        If StoryKey(x("r")) <> st Then st = StoryKey(x("r")): low = 2147483647
        If x("b") > low Then
            gone = gone + 1                          ' inside or across one that is done already
        Else
            If x("r").Text <> x("t") Then Err.Raise 5, , "the text changed while it was read"
            low = x("a")
            OneOut x
            n = n + 1
        End If
    Next
End Sub

Private Function StoryKey(ByVal r As Object) As String
    StoryKey = CStr(r.StoryType)
    If r.StoryType = wdMainTextStory Or r.StoryType = wdFootnotesStory Or r.StoryType = wdEndnotesStory Then Exit Function
    On Error Resume Next
    StoryKey = StoryKey & "/" & r.Information(wdActiveEndSectionNumber)      ' headers of several sections share a type
End Function

' Later places first; of two that start together, the longer first.
Private Function Before(ByVal x As Object, ByVal y As Object) As Boolean
    Dim a As String, b As String
    a = StoryKey(x("r")): b = StoryKey(y("r"))
    If a <> b Then Before = (a < b): Exit Function
    If x("b") <> y("b") Then Before = (x("b") > y("b")): Exit Function
    Before = (x("a") < y("a"))
End Function

Private Sub SortDown(all() As Object, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, p As Object, t As Object
    i = lo: j = hi
    Set p = all((lo + hi) \ 2)
    Do While i <= j
        Do While Before(all(i), p): i = i + 1: Loop
        Do While Before(p, all(j)): j = j - 1: Loop
        If i <= j Then
            Set t = all(i): Set all(i) = all(j): Set all(j) = t
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then SortDown all, lo, j
    If i < hi Then SortDown all, i, hi
End Sub

Private Sub OneOut(ByVal x As Object)
    Dim r As Object, i As Long, k As Long, y As Object, c As String
    Set r = x("r")
    If x("kind") = "sect" Then
        i = r.Sections(1).Index
        For k = 1 To 6                               ' the section after shows what this one holds: it takes its own copy first
            Set y = PartOf(mDoc.Sections(i + 1), k)
            If Linked(y) Then y.LinkToPrevious = False
        Next
        c = CharAt(r.Start - 1)
        If r.Start > 0 And c <> vbCr And c <> Chr$(12) And InStr(c, Chr$(7)) = 0 Then
            r.InsertBefore vbCr                      ' words before the break stay a paragraph of their own
            r.SetRange r.End - 1, r.End
        End If
        r.Delete
    ElseIf Len(x("to")) > 0 Then
        r.Text = x("to")
    Else
        r.Delete
    End If
End Sub

Private Sub HeadersOut(ByRef n As Long)
    Dim x As Object, h As Object, sh As Object
    If Not mOn("hf") Then Exit Sub
    For Each x In mItems("hf")
        If x("tick") Then
            Set h = PartOf(mDoc.Sections(x("sec")), x("part"))
            For Each sh In SKW_HfFloats(h)
                sh.Delete
            Next
            Do While h.Range.Tables.Count > 0
                h.Range.Tables(1).Delete
            Loop
            h.Range.Delete
            n = n + 1
        End If
    Next
End Sub

Private Sub CommentsOut(ByRef n As Long, ByRef refused As Long)
    Dim x As Object, c As Object
    ' ---- names first: a resolved comment may be in both
    If mOn("author") Then
        For Each x In mItems("author")
            If x("tick") Then
                For Each c In x("r")
                    On Error Resume Next
                    c.Author = mName
                    c.Initial = Left$(mName, 1)
                    On Error GoTo 0
                    If c.Author <> mName Then refused = refused + 1
                Next
                n = n + 1
            End If
        Next
    End If
    If mOn("done") Then
        For Each x In mItems("done")
            If x("tick") Then x("r").DeleteRecursively: n = n + 1      ' its replies go with it
        Next
    End If
End Sub

Private Sub MarksOut(ByRef n As Long)
    Dim x As Object
    If Not mOn("marks") Then Exit Sub
    For Each x In mItems("marks")
        If x("tick") Then x("r").Delete: n = n + 1                    ' the mark goes; its words stay
    Next
End Sub

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' Lists what is left over in a document, with how many of each: section breaks, manual page breaks, empty paragraphs, paragraph marks in the selected text, extra spaces, non-breaking spaces, hidden text, header and footer content, resolved comments, names on comments and bookmarks. Tick the kinds and places to clean up; Show goes to each one. It works in a copy unless you untick that.
Public Sub CleanUpDocument()
    Dim msg As String
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    msg = SKW_CuOpen()
    If Len(msg) > 0 Then SKW_Say msg: Exit Sub
    frmSKWCleanUp.Show vbModeless
End Sub
