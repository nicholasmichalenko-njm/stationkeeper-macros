Attribute VB_Name = "SKW_FindMark"
' =====================================================================
' Stationkeeper Tools: Find and Highlight (1.62.0, WM-3 of "His own macros, sorted" on
' claude/stationkeeper-technical-editing-direction.md; his card of 2026-12-23 21:20 MT, "Build all ten, in order").
'   FindAndHighlight  opens a window beside the document. Pick what to look for: words, words that begin a set way,
'                     placeholders, a style, a font, fonts not allowed, extra spaces, foot and inch marks, headings of a
'                     level. Every place is listed with its page and Show. Highlight marks them in the color picked; Select
'                     selects them together instead; Clear Highlighting takes out one color or all of it. A search can be
'                     saved by name on this PC. One Undo puts a highlight or a clearing back.
' Words are never changed. Hidden text, comments and the words a tracked change deleted are not looked in. No list is written.
' The window (frmSKWFindMark) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private Const MOST As Long = 500                 ' rows shown; every place found is counted, highlighted and selected
Private Const KINDS As String = "words=Words|begins=Words that begin with|placeholders=Placeholders|style=Text in a style|font=Text in a font|" & _
    "badfont=Fonts not allowed|spaces=Extra spaces|marks=Foot and inch marks|level=Headings of a level"

Private mDoc As Object
Private mFound As Collection       ' each a Dictionary: r (its range), t (its words), around
Private mWhat As String            ' what was looked for, in words
Private mMissed As Long
Private mRx As Object
Private mAllowed As Object

Public Function SKW_FmOpen() As String
    If Documents.Count = 0 Then SKW_FmOpen = "Open a document first.": Exit Function
    Set mDoc = ActiveDocument
    Set mFound = New Collection
    mWhat = ""
End Function

Private Function StillOpen() As Boolean
    Dim s As String
    On Error Resume Next
    s = mDoc.FullName
    If Err.Number = 0 Then mDoc.Activate
    StillOpen = (Err.Number = 0)
End Function

Public Function SKW_FmKinds() As String
    SKW_FmKinds = KINDS
End Function

' What the box offers for a kind: styles, fonts or levels, one to a line; "" when it is typed or not needed.
Public Function SKW_FmChoices(ByVal kind As String) As String
    Dim v As Variant, s As String, c As Collection, i As Long, seen As Object, k As Variant
    If kind = "level" Then
        For i = 1 To 9
            s = s & vbLf & "Level " & i
        Next
    ElseIf kind = "style" Then
        For Each v In SKW_RemapStyleNames(True)
            s = s & vbLf & v
        Next
    ElseIf kind = "font" Then
        Set seen = CreateObject("Scripting.Dictionary")
        seen.CompareMode = vbTextCompare
        FontsUsed seen
        For Each k In seen.Keys
            s = s & vbLf & k
        Next
    End If
    SKW_FmChoices = Mid$(s, 2)
End Function

' Does the kind need something typed or picked?
Public Function SKW_FmNeeds(ByVal kind As String) As Boolean
    SKW_FmNeeds = InStr("|words|begins|style|font|level|", "|" & kind & "|") > 0
End Function

' ---------------------------------------------------------------------
' Looking
' ---------------------------------------------------------------------
Private Function Esc(ByVal s As String) As String
    Dim i As Long, c As String
    s = Replace(s, ChrW(160), " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        Select Case c
            Case "\", "^", "$", ".", "|", "?", "*", "+", "(", ")", "[", "]", "{", "}", "/", "-": Esc = Esc & "\" & c
            Case "'", ChrW(8217), ChrW(8216): Esc = Esc & "['" & ChrW(8216) & ChrW(8217) & "]"
            Case """", ChrW(8220), ChrW(8221): Esc = Esc & "[""" & ChrW(8220) & ChrW(8221) & "]"
            Case " ": Esc = Esc & "[ " & ChrW(160) & "]+"
            Case Else: Esc = Esc & c
        End Select
    Next
End Function

' Split at semicolons only, so a phrase may hold a comma.
Private Function ListOf(ByVal s As String) As Collection
    Dim c As New Collection, v As Variant
    For Each v In Split(s, ";")
        If Len(Trim$(v)) > 0 Then c.Add Trim$(v)
    Next
    Set ListOf = c
End Function

Private Function WordCh(ByVal c As String) As Boolean
    If Len(c) = 1 Then WordCh = c Like "[A-Za-z0-9_]"
End Function

' One pattern for a list of words. Its second group is the place; the first is the letter before, when one is looked at.
Private Function Pattern(ByVal words As Collection, ByVal how As String) As String
    Dim v As Variant, s As String, a() As String, n As Long, i As Long, j As Long, w As String, t As String
    If words.Count = 0 Then Exit Function
    ReDim a(1 To words.Count)
    For Each v In words
        n = n + 1: a(n) = Trim$(v)
    Next
    For i = 2 To n                                   ' the longest first, so "Kestrel Two" is found before "Kestrel"
        t = a(i): j = i - 1
        Do While j >= 1
            If Len(a(j)) >= Len(t) Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = t
    Next
    For i = 1 To n
        w = a(i)
        If Len(w) > 0 Then
            t = Esc(w)
            If how = "whole" And WordCh(Right$(w, 1)) Then t = t & "(?!\w)"
            If how = "begins" Then t = t & "(?:[^ " & ChrW(160) & "\t\r\n\v\x07,;()\[\]""" & ChrW(8221) & "]*\w)?"
            s = s & "|" & t
        End If
    Next
    If Len(s) = 0 Then Exit Function
    Pattern = IIf(how = "any", "()", "(^|\W)") & "(" & Mid$(s, 2) & ")"
End Function

Private Sub AddPlace(ByVal r As Object, ByVal around As String)
    Dim x As Object
    Set x = CreateObject("Scripting.Dictionary")
    Set x("r") = r.Duplicate
    x("t") = r.Text
    x("around") = around
    mFound.Add x
End Sub

' Finds every place. Returns what to tell. Changes nothing.
Public Function SKW_FmFind(ByVal kind As String, ByVal text As String, ByVal whole As Boolean, ByVal matchCase As Boolean) As String
    Dim msg As String, words As Collection, st As Object, sty As Object, f As Variant, pat As String, lev As Long
    If Not StillOpen() Then SKW_FmFind = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    Set mFound = New Collection
    mWhat = "": mMissed = 0
    text = Trim$(text)
    If SKW_FmNeeds(kind) And Len(text) = 0 Then SKW_FmFind = IIf(kind = "words" Or kind = "begins", "Type what to look for. Separate several with a semicolon.", "Pick one from the list."): Exit Function
    Set mRx = Nothing
    Select Case kind
        Case "words": mWhat = """" & text & """": pat = Pattern(ListOf(text), IIf(whole, "whole", "any"))
        Case "begins": mWhat = "words that begin with """ & text & """": pat = Pattern(ListOf(text), "begins")
        Case "placeholders": mWhat = "placeholders": pat = Pattern(SKW_Placeholders(), "any")
        Case "spaces": mWhat = "extra spaces": pat = "(\S)([ " & ChrW(160) & "]{2,})(?=\S)"
        Case "marks": mWhat = "foot and inch marks"
        Case "style"
            Set sty = SKW_GetStyle(mDoc, text)
            If sty Is Nothing Then SKW_FmFind = "This document has no style named " & text & ".": Exit Function
            mWhat = "text in the style " & text
        Case "font": mWhat = "text in the font " & text
        Case "badfont"
            Set mAllowed = CreateObject("Scripting.Dictionary")
            mAllowed.CompareMode = vbTextCompare
            For Each f In SKW_ValAllowed()
                mAllowed(CStr(f)) = 1
            Next
            If mAllowed.Count = 0 Then SKW_FmFind = "No Fonts allowed list is set, so there is nothing to check against.": Exit Function
            mWhat = "text in fonts that are not allowed"
        Case "level"
            lev = Val(Mid$(text, InStrRev(text, " ") + 1))
            If lev < 1 Or lev > 9 Then SKW_FmFind = "Pick a level from 1 to 9.": Exit Function
            mWhat = "headings of level " & lev
    End Select
    If kind = "words" Or kind = "begins" Or kind = "placeholders" Or kind = "spaces" Then
        If Len(pat) = 0 Then SKW_FmFind = "There is nothing to look for.": Exit Function
        Set mRx = SKW_TeRx(pat, Not matchCase Or kind = "placeholders")
    End If
    msg = SKW_Begin("Find and Highlight", False)
    If Len(msg) > 0 Then SKW_FmFind = msg: Exit Function
    On Error GoTo Fail
    SKW_TeStart mDoc
    For Each st In SKW_Stories(mDoc)
        If st.StoryType <> wdCommentsStory Then
            Select Case kind
                Case "style"
                    For Each f In SKW_StyleRanges(st, sty)
                        If Len(SKW_TeOneLine(f.Text)) > 0 Then AddPlace f, SKW_Excerpt(f.Text, 70)
                    Next
                Case "level": If st.StoryType = wdMainTextStory Then Heads st, lev
                Case "font", "badfont": InFonts st, kind, text
                Case Else: InText st, kind
            End Select
        End If
    Next
    SKW_Finish
    mMissed = SKW_TeMissed()
    SKW_FmFind = SKW_FmHead()
    Exit Function
Fail:
    SKW_FmFind = "Word could not finish looking (" & Err.Description & ")."
    SKW_Finish
End Function

Private Sub InText(ByVal st As Object, ByVal kind As String)
    Dim p As Object, t As String, base As Long, m As Object, r As Object, v As Variant, i As Long, at As Long, n As Long
    Set r = st.Duplicate
    For Each p In st.Paragraphs
        SKW_Pulse
        t = SKW_TeParaText(p)
        If Len(t) > 1 Then
            base = p.Range.Start
            If kind = "marks" Then
                For Each v In Split(SKW_TeSizeMarks(t), "|")
                    If Len(v) > 0 Then
                        i = CLng(v)
                        at = SKW_TeAmountAt(t, i): n = i - at + 1
                        If at >= 0 Then
                            If SKW_TeSpan(r, base, t, at, n) Then AddPlace r, SKW_TeAround(t, at, n)
                        End If
                    End If
                Next
            Else
                For Each m In mRx.Execute(t)
                    at = m.FirstIndex + Len(m.SubMatches(0))
                    n = Len(m.SubMatches(1))
                    If SKW_TeSpan(r, base, t, at, n) Then AddPlace r, SKW_TeAround(t, at, n)
                Next
            End If
        End If
    Next
End Sub

Private Sub Heads(ByVal st As Object, ByVal lev As Long)
    Dim p As Object, r As Object
    For Each p In st.Paragraphs
        SKW_Pulse
        If p.OutlineLevel = lev Then
            Set r = p.Range
            If Len(SKW_TeOneLine(r.Text)) > 0 Then AddPlace r, SKW_Excerpt(r.Text, 70)
        End If
    Next
End Sub

Private Function RealFont(ByVal nm As String) As String
    RealFont = nm
    If Left$(nm, 1) <> "+" Then Exit Function
    On Error Resume Next
    If InStr(LCase$(nm), "head") > 0 Then
        RealFont = mDoc.DocumentTheme.ThemeFontScheme.MajorFont(1).Name
    Else
        RealFont = mDoc.DocumentTheme.ThemeFontScheme.MinorFont(1).Name
    End If
End Function

Private Function Wanted(ByVal nm As String, ByVal kind As String, ByVal font As String) As Boolean
    If Len(nm) = 0 Then Exit Function
    nm = RealFont(nm)
    If kind = "font" Then Wanted = (StrComp(nm, font, vbTextCompare) = 0) Else Wanted = Not mAllowed.Exists(nm)
End Function

' Text in a font, paragraph by paragraph; a paragraph in several fonts is read word by word, and side by side words are one place.
Private Sub InFonts(ByVal st As Object, ByVal kind As String, ByVal font As String)
    Dim p As Object, r As Object, w As Object, c As Object, nm As String, run As Object
    For Each p In st.Paragraphs
        SKW_Pulse
        Set r = p.Range
        If Len(SKW_TeOneLine(r.Text)) > 0 Then
            nm = r.Font.Name
            If Len(nm) > 0 Then
                If Wanted(nm, kind, font) Then AddPlace r, SKW_Excerpt(r.Text, 50) & "  (" & RealFont(nm) & ")"
            Else
                Set run = Nothing
                For Each w In r.Words
                    nm = w.Font.Name
                    If Len(nm) > 0 Then
                        Extend run, w, Wanted(nm, kind, font)
                    Else
                        For Each c In w.Characters
                            Extend run, c, Wanted(c.Font.Name, kind, font)
                        Next
                    End If
                Next
                Extend run, r, False
            End If
        End If
    Next
End Sub

' A piece that belongs is joined to the run before it; one that does not ends the run, which is then a place.
Private Sub Extend(ByRef run As Object, ByVal piece As Object, ByVal yes As Boolean)
    If yes Then
        If run Is Nothing Then Set run = piece.Duplicate Else run.End = piece.End
    ElseIf Not run Is Nothing Then
        If Len(SKW_TeOneLine(run.Text)) > 0 Then AddPlace run, SKW_Excerpt(run.Text, 50) & "  (" & RealFont(run.Font.Name) & ")"
        Set run = Nothing
    End If
End Sub

Private Sub FontsUsed(ByVal seen As Object)
    Dim st As Object, p As Object, w As Object, nm As String
    For Each st In SKW_Stories(mDoc)
        If st.StoryType <> wdCommentsStory Then
            For Each p In st.Paragraphs
                nm = p.Range.Font.Name
                If Len(nm) > 0 Then
                    seen(RealFont(nm)) = 1
                Else
                    For Each w In p.Range.Words
                        nm = w.Font.Name
                        If Len(nm) > 0 Then seen(RealFont(nm)) = 1
                    Next
                End If
            Next
        End If
    Next
End Sub

' ---------------------------------------------------------------------
' The list
' ---------------------------------------------------------------------
Private Function Places(ByVal n As Long) As String
    Places = Format$(n, "#,##0") & IIf(n = 1, " place", " places")
End Function

Public Function SKW_FmCount() As Long
    SKW_FmCount = mFound.Count
End Function

Public Function SKW_FmHead() As String
    If Len(mWhat) = 0 Then Exit Function
    If mFound.Count = 0 Then
        SKW_FmHead = "Found no " & mWhat & "."
        If Left$(mWhat, 1) = """" Then SKW_FmHead = "Did not find " & mWhat & "."
    Else
        SKW_FmHead = Places(mFound.Count) & ": " & mWhat & "." & IIf(mFound.Count > MOST, " The first " & MOST & " are listed.", "")
    End If
    If mMissed > 0 Then SKW_FmHead = SKW_FmHead & " " & Places(mMissed) & IIf(mMissed = 1, " more runs through a field or a tracked change and is left out.", " more run through a field or a tracked change and are left out.")
End Function

' One line each: "3|p. 12|the words around it".
Public Function SKW_FmRows() As String
    Dim x As Object, i As Long, s As String
    For Each x In mFound
        i = i + 1
        If i > MOST Then Exit For
        s = s & IIf(i > 1, vbLf, "") & i & "|" & PageOf(x("r")) & "|" & Replace(x("around"), "|", "/")
    Next
    SKW_FmRows = s
End Function

Private Function PageOf(ByVal r As Object) As String
    Dim s As String
    s = SKW_Page(r)
    If Left$(s, 1) Like "[0-9]" Then PageOf = "p. " & s Else PageOf = SKW_StoryName(r.StoryType)
End Function

Private Function Same(ByVal x As Object) As Boolean
    On Error Resume Next
    Same = (x("r").Text = x("t"))
End Function

Public Function SKW_FmShow(ByVal i As Long) As String
    Dim x As Object
    If i < 1 Or i > mFound.Count Then SKW_FmShow = "Pick a place first.": Exit Function
    If Not StillOpen() Then SKW_FmShow = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    Set x = mFound(i)
    If Not Same(x) Then SKW_FmShow = "The words there changed. Press Find again.": Exit Function
    On Error GoTo Fail
    x("r").Select
    mDoc.ActiveWindow.ScrollIntoView x("r"), True
    SKW_FmShow = "Shown: " & PageOf(x("r")) & "."
    Exit Function
Fail:
    SKW_FmShow = "Word could not go to it (" & Err.Description & ")."
End Function

' ---------------------------------------------------------------------
' Highlight, Select, Clear Highlighting
' ---------------------------------------------------------------------
Public Function SKW_FmMark(ByVal color As Long, ByVal colorName As String) As String
    Dim x As Object, n As Long, gone As Long, msg As String, track As Boolean
    If mFound.Count = 0 Then SKW_FmMark = "Find something first.": Exit Function
    If Not StillOpen() Then SKW_FmMark = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    msg = SKW_Begin("Highlight", True)
    If Len(msg) > 0 Then SKW_FmMark = msg: Exit Function
    track = mDoc.TrackRevisions
    SKW_UndoMark mDoc
    On Error GoTo Fail
    mDoc.TrackRevisions = False
    For Each x In mFound
        SKW_Pulse
        If Same(x) Then
            x("r").HighlightColorIndex = color
            n = n + 1
        Else
            gone = gone + 1
        End If
    Next
    mDoc.TrackRevisions = track
    SKW_Finish
    SKW_FmMark = "Highlighted " & Places(n) & " in " & LCase$(colorName) & ". One Ctrl+Z puts it back." & IIf(gone > 0, " " & Places(gone) & " changed since the search: press Find again.", "")
    Exit Function
Fail:
    msg = Err.Description
    Resume PutBack
PutBack:
    SKW_FmMark = PutItBack(msg, track)
End Function

Private Function PutItBack(ByVal why As String, ByVal track As Boolean) As String
    On Error Resume Next
    mDoc.TrackRevisions = track
    SKW_Finish
    SKW_PutBack mDoc
    PutItBack = "Word stopped (" & why & "), so nothing is changed. Is the document protected?"
End Function

' Every place selected together, so a style, a font or a key can be used on all of them. Word selects places apart from one
' another only through its editing permissions, so they are given for a moment and taken away again.
Public Function SKW_FmSelect() As String
    Dim x As Object, n As Long, others As Long, saved As Boolean, first As Object, msg As String, track As Boolean
    If mFound.Count = 0 Then SKW_FmSelect = "Find something first.": Exit Function
    If Not StillOpen() Then SKW_FmSelect = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    For Each x In mFound
        If x("r").StoryType <> wdMainTextStory Then
            others = others + 1
        ElseIf Same(x) Then
            n = n + 1
            If first Is Nothing Then Set first = x("r")
        End If
    Next
    If n = 0 Then SKW_FmSelect = "Nothing in the body to select. Word cannot select in headers, notes and text boxes together.": Exit Function
    If n > 1 Then
        If mDoc.ProtectionType <> wdNoProtection Or HasEditors() Then SKW_FmSelect = "This document uses editing permissions, so its places cannot be selected together. Use Highlight or Show.": Exit Function
        saved = mDoc.Saved
        msg = SKW_Begin("Select", True)
        If Len(msg) > 0 Then SKW_FmSelect = msg: Exit Function
        track = mDoc.TrackRevisions
    SKW_UndoMark mDoc
        On Error GoTo Fail
        For Each x In mFound
            If x("r").StoryType = wdMainTextStory Then
                If Same(x) Then x("r").Editors.Add wdEditorEveryone
            End If
        Next
        mDoc.SelectAllEditableRanges wdEditorEveryone
        mDoc.DeleteAllEditableRanges wdEditorEveryone
        SKW_Finish
        On Error GoTo 0
        If saved Then mDoc.Saved = True
    Else
        first.Select
    End If
    SKW_FmSelect = "Selected " & Places(n) & ". Click in the document's window to work on them." & IIf(others > 0, " " & Places(others) & " in headers, notes or text boxes cannot be selected with them.", "")
    Exit Function
Fail:
    msg = Err.Description
    Resume PutBack
PutBack:
    SKW_FmSelect = PutItBack(msg, track)
End Function

Private Function HasEditors() As Boolean
    Dim r As Object
    On Error Resume Next
    Set r = mDoc.Content.GoToEditableRange(wdEditorEveryone)
    HasEditors = Not r Is Nothing
End Function

' The highlighted places in one color, or in any (color 0).
Private Function Lit(ByVal color As Long) As Collection
    Dim out As New Collection, st As Object, f As Object, last As Long, w As Object, c As Object
    For Each st In SKW_Stories(mDoc)
        If st.StoryType <> wdCommentsStory Then
            Set f = st.Duplicate
            With f.Find
                .ClearFormatting
                .Text = ""
                .Format = True
                .Highlight = True
                .Forward = True
                .Wrap = wdFindStop
                .MatchWildcards = False
            End With
            last = -1
            Do While f.Find.Execute
                If f.Start <= last Or f.End <= f.Start Or f.Start < st.Start Or f.End > st.End Then Exit Do
                last = f.Start
                If color = 0 Or f.HighlightColorIndex = color Then
                    out.Add f.Duplicate
                ElseIf f.HighlightColorIndex > 16 Then          ' several colors side by side
                    For Each w In f.Words
                        If w.HighlightColorIndex = color Then
                            out.Add w.Duplicate
                        ElseIf w.HighlightColorIndex > 16 Then
                            For Each c In w.Characters
                                If c.HighlightColorIndex = color Then out.Add c.Duplicate
                            Next
                        End If
                    Next
                End If
                If f.End >= st.End Then Exit Do
                f.Collapse wdCollapseEnd
            Loop
        End If
    Next
    Set Lit = out
End Function

Public Function SKW_FmLit(ByVal color As Long) As Long
    If StillOpen() Then SKW_FmLit = Lit(color).Count
End Function

Public Function SKW_FmClear(ByVal color As Long, ByVal colorName As String) As String
    Dim c As Collection, r As Object, msg As String, track As Boolean, w As String
    If Not StillOpen() Then SKW_FmClear = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    w = IIf(color = 0, "", " in " & LCase$(colorName))
    Set c = Lit(color)
    If c.Count = 0 Then SKW_FmClear = "Nothing is highlighted" & w & ".": Exit Function
    msg = SKW_Begin("Clear Highlighting", True)
    If Len(msg) > 0 Then SKW_FmClear = msg: Exit Function
    track = mDoc.TrackRevisions
    SKW_UndoMark mDoc
    On Error GoTo Fail
    mDoc.TrackRevisions = False
    For Each r In c
        r.HighlightColorIndex = wdNoHighlight
    Next
    mDoc.TrackRevisions = track
    SKW_Finish
    SKW_FmClear = "Took the highlighting" & w & " off " & Places(c.Count) & ". One Ctrl+Z puts it back."
    Exit Function
Fail:
    msg = Err.Description
    Resume PutBack
PutBack:
    SKW_FmClear = PutItBack(msg, track)
End Function

' ---------------------------------------------------------------------
' Saved searches, kept for this person on this PC
' ---------------------------------------------------------------------
Private Function Kept() As String
    Kept = GetSetting(SKW_APP, "Find", "saved", "")
End Function

' The names, one to a line.
Public Function SKW_FmSaved() As String
    Dim a As Variant, s As String
    For Each a In Split(Kept(), vbLf)
        If Len(a) > 0 Then s = s & vbLf & Split(a, vbTab)(0)
    Next
    SKW_FmSaved = Mid$(s, 2)
End Function

' A saved search: "kind", tab, "text", tab, "1 when whole words", tab, "1 when the case must match"; or "".
Public Function SKW_FmRecall(ByVal nm As String) As String
    Dim a As Variant
    For Each a In Split(Kept(), vbLf)
        If Len(a) > 0 Then
            If StrComp(Split(a, vbTab)(0), nm, vbTextCompare) = 0 Then SKW_FmRecall = Mid$(a, InStr(a, vbTab) + 1): Exit Function
        End If
    Next
End Function

Private Function Without(ByVal nm As String) As String
    Dim a As Variant, s As String
    For Each a In Split(Kept(), vbLf)
        If Len(a) > 0 Then
            If StrComp(Split(a, vbTab)(0), nm, vbTextCompare) <> 0 Then s = s & vbLf & a
        End If
    Next
    Without = Mid$(s, 2)
End Function

Public Function SKW_FmSave(ByVal nm As String, ByVal kind As String, ByVal text As String, ByVal whole As Boolean, ByVal matchCase As Boolean) As String
    Dim s As String
    nm = Trim$(Replace(Replace(nm, vbTab, " "), vbLf, " "))
    If Len(nm) = 0 Then SKW_FmSave = "Type a name for the search.": Exit Function
    s = Without(nm)
    s = s & IIf(Len(s) > 0, vbLf, "") & nm & vbTab & kind & vbTab & Replace(Replace(text, vbTab, " "), vbLf, " ") & vbTab & IIf(whole, "1", "0") & vbTab & IIf(matchCase, "1", "0")
    SaveSetting SKW_APP, "Find", "saved", s
    SKW_FmSave = "Saved as " & nm & ", on this PC."
End Function

Public Function SKW_FmForget(ByVal nm As String) As String
    If Len(SKW_FmRecall(nm)) = 0 Then SKW_FmForget = "Pick a saved search first.": Exit Function
    SaveSetting SKW_APP, "Find", "saved", Without(nm)
    SKW_FmForget = "Took out the saved search " & nm & "."
End Function

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' Finds words, words that begin a set way, placeholders such as TBD, text in a style or a font, fonts not allowed, extra spaces, foot and inch marks or the headings of a level, and lists every place with its page and Show. Highlight them in a color, or select them together. Clear Highlighting takes out one color or all. A search can be saved by name. Words are never changed; one Ctrl+Z puts it back.
Public Sub FindAndHighlight()
    Dim msg As String
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    msg = SKW_FmOpen()
    If Len(msg) > 0 Then SKW_Say msg: Exit Sub
    frmSKWFindMark.Show vbModeless
End Sub
