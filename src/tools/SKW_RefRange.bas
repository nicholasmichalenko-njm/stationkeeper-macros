Attribute VB_Name = "SKW_RefRange"
' =====================================================================
' Stationkeeper Tools: Insert Cross-reference (1.67.0, open item 270, RF-2; claude/stationkeeper-cross-references-direction.md,
' "References that hold, ranges, and fields by what they do", point 5, and "Cross-references and field codes are two things").
'   AddCrossReference opens a window: pick one table, figure or exhibit, with or without its page ("Table 2-3 on page 14"), the
'                     first and the last ("Tables 2-1 through 2-6"), or tick several ("Tables 2-1, 2-3, and 2-4"). It goes in
'                     at the cursor and every number is live. (InsertCrossReference is a command of Word's own, so not that name.)
' One: a REF field to a hidden bookmark on the label and number, and a PAGEREF to the same one for its page.
' Several: the label is typed once and each number is Word's own REF field to a hidden bookmark on the caption's number alone, named
' as Cross-reference: Number Only names it (_Ref...n), so both tools share one bookmark.
' It also makes the ranges Copy Review found live (SKW_RgOne, called by SKW_XrOne in SKW_Fields; Stationkeeper 4.345.0), and
' links a heading whose number is typed in it, such as "Appendix A: Resumes" (SKW_RgLinkTyped).
' The joining word is the Rules row "xref_range_word": through, to or En dash.
' =====================================================================
Option Explicit

Private Const NUM As String = "((?:[IVX]+|[A-Z]|\d+)(?:[.\-" & "~" & "][A-Za-z0-9]+)*)"
Private mDoc As Object
Private mCaps As Object              ' label -> Collection of captions, by number

' ---------------------------------------------------------------------
' The captions whose numbers are fields
' ---------------------------------------------------------------------
Private Function NumRx(ByVal before As String, ByVal after As String) As Object
    Set NumRx = SKW_TeRx(before & Replace(NUM, "~", ChrW(8209) & ChrW(8211)) & after)
End Function

' "2-10" sorts after "2-9"; an appendix's "A-1" after every number.
Private Function SortKey(ByVal n As String) As String
    Dim m As Object
    For Each m In SKW_TeRx("\d+|[A-Za-z]+").Execute(n)
        If Left$(m.Value, 1) Like "[0-9]" Then SortKey = SortKey & Right$("00000000" & m.Value, 8) & "." Else SortKey = SortKey & "~" & UCase$(m.Value) & "."
    Next
End Function

Private Function Plain(ByVal n As String) As String
    Plain = Replace(Replace(n, ChrW(8209), "-"), ChrW(8211), "-")
End Function

' label -> Collection of Dictionaries (label, number, title, all: its words in full, key, r: the number alone, whole: label and number), by number.
Private Function Captions(ByVal d As Object) As Object
    Dim all As Object, st As Object, f As Object, c As Object, col As Collection, i As Long, put1 As Boolean
    Set all = CreateObject("Scripting.Dictionary")
    all.CompareMode = vbTextCompare
    For Each st In SKW_Stories(d)
        If st.StoryType = wdMainTextStory Or st.StoryType = wdTextFrameStory Then
            For Each f In st.Fields
                SKW_Pulse
                If f.Type = wdFieldSequence Then
                    Set c = CaptionOf(f)
                    If Not c Is Nothing Then
                        If Not all.Exists(c("label")) Then all.Add c("label"), New Collection
                        Set col = all(c("label"))
                        put1 = False
                        For i = 1 To col.Count
                            If c("key") < col(i)("key") Then col.Add c, , i: put1 = True: Exit For
                        Next
                        If Not put1 Then col.Add c
                    End If
                End If
            Next
        End If
    Next
    Set Captions = all
End Function

' The same, for SKW_RefMemory.
Public Function SKW_RgCaptions(ByVal d As Object) As Object
    Set SKW_RgCaptions = Captions(d)
End Function

' The caption a SEQ field numbers, or Nothing: its paragraph starts with a label and a number, and the field ends the number.
Private Function CaptionOf(ByVal f As Object) As Object
    Dim p As Object, t As String, m As Object, c As Object, r As Object, w As Object
    On Error GoTo Done
    Set p = f.Result.Paragraphs(1).Range
    t = p.Text
    For Each m In NumRx("^([A-Za-z]+)([ " & ChrW(160) & "]+)", "").Execute(t)
        Set r = p.Duplicate
        r.SetRange p.Start + Len(m.SubMatches(0)) + Len(m.SubMatches(1)), f.Result.End + 1
        If r.Text = m.SubMatches(2) Then
            Set w = p.Duplicate
            w.SetRange p.Start, r.End
            Set c = CreateObject("Scripting.Dictionary")
            c("label") = CStr(m.SubMatches(0))
            c("number") = CStr(m.SubMatches(2))
            c("all") = SKW_TeRx("^(?:[.:]|\s)+").Replace(Mid$(t, m.Length + 1), "")
            c("all") = Replace(Replace(c("all"), vbCr, ""), Chr$(7), "")       ' in a table cell its mark reads as two
            c("title") = SKW_Excerpt(c("all"), 70)
            c("key") = SortKey(c("number"))
            Set c("r") = r
            Set c("whole") = w
            Set CaptionOf = c
        End If
        Exit For
    Next
Done:
End Function

' ---------------------------------------------------------------------
' Bookmarks. The caller has hidden bookmarks showing.
' ---------------------------------------------------------------------
' The hidden cross-reference bookmark that holds exactly r, or "".
Private Function MarkOn(ByVal r As Object) As String
    Dim bs As Object, b As Object
    Set bs = r.Paragraphs(1).Range.Bookmarks
    bs.ShowHidden = True
    For Each b In bs
        If LCase$(Left$(b.Name, 4)) = "_ref" Then
            If b.Range.Start = r.Start And b.Range.End = r.End Then MarkOn = b.Name: Exit Function
        End If
    Next
End Function

Private Function NewMark(ByVal d As Object, ByVal r As Object) As String
    Dim nm As String
    NewMark = MarkOn(r)
    If Len(NewMark) > 0 Then Exit Function
    Randomize
    Do
        nm = "_Ref" & Format$(100000000 + Int(Rnd() * 800000000), "0")
    Loop While d.Bookmarks.Exists(nm) Or d.Bookmarks.Exists(nm & "n")
    d.Bookmarks.Add nm, r
    NewMark = nm
End Function

' The bookmark on a caption's number alone.
Private Function NumberMark(ByVal d As Object, ByVal c As Object) As String
    Dim nm As String
    NumberMark = MarkOn(c("r"))
    If Len(NumberMark) > 0 Then Exit Function
    nm = Left$(NewMark(d, c("whole")), 39) & "n"
    If d.Bookmarks.Exists(nm) Then nm = NewMark(d, c("r")) Else d.Bookmarks.Add nm, c("r")
    NumberMark = nm
End Function

' ---------------------------------------------------------------------
' Writing: parts holds Array(words, "") or Array("", a field's code)
' ---------------------------------------------------------------------
' Puts the parts in place of r. They go in after r, last one first, and then r's own words go, so it reads the same whether
' or not changes are tracked. When a part can't go in, what went in is taken out again and r stays as it was.
' Returns "" or why it stopped.
Private Function WriteParts(ByVal d As Object, ByVal r As Object, ByVal parts As Collection) As String
    Dim i As Long, x As Object, f As Object, at As Long, was As Long
    at = r.End
    was = StoryEnd(r)
    On Error GoTo Fail
    For i = parts.Count To 1 Step -1
        Set x = r.Duplicate
        x.SetRange at, at
        If Len(parts(i)(1)) = 0 Then
            x.InsertAfter parts(i)(0)
        Else
            Set f = OneField(x, parts(i)(1))
            If InStr(1, f.Result.Text, "Error!", vbTextCompare) > 0 Or Len(f.Result.Text) = 0 Or Left$(f.Result.Text, 1) = "!" Then WriteParts = "Word has nothing to show for it": Exit For
            If f.Type = wdFieldStyleRef And f.Result.Text = "0" Then WriteParts = "the heading has no number in this document": Exit For
        End If
    Next
    If Len(WriteParts) = 0 And r.Start < at Then
        Set x = r.Duplicate
        x.SetRange r.Start, at
        x.Delete
    End If
TakeOut:
    On Error Resume Next
    If Len(WriteParts) > 0 And StoryEnd(r) > was Then
        Set x = r.Duplicate
        x.SetRange at, at + StoryEnd(r) - was
        x.Delete
    End If
    Exit Function
Fail:
    WriteParts = "Word could not write it (" & Err.Description & ")"
    Resume TakeOut
End Function

' A field at x. A code that ends in a field of its own, such as = 4 + { SEQ Requirement }, gets that one put inside it.
Private Function OneField(ByVal x As Object, ByVal code As String) As Object
    Dim f As Object, r As Object, i As Long
    i = InStr(code, "{")
    If i = 0 Then Set OneField = x.Fields.Add(x, wdFieldEmpty, code, False): Exit Function
    Set f = x.Fields.Add(x, wdFieldEmpty, Trim$(Left$(code, i - 1)), False)
    f.ShowCodes = True
    Set r = f.Code
    r.Collapse wdCollapseEnd
    r.Fields.Add r, wdFieldEmpty, Trim$(Replace(Mid$(code, i + 1), "}", "")), False
    f.ShowCodes = False
    f.Update
    Set OneField = f
End Function

Private Function StoryEnd(ByVal r As Object) As Long
    Dim x As Object
    Set x = r.Duplicate
    x.WholeStory
    StoryEnd = x.End
End Function

Private Function RefCode(ByVal nm As String) As String
    RefCode = "REF " & nm & " \h"
End Function

Public Function SKW_RgJoin() As String
    Dim v As String
    v = LCase$(Trim$(SKW_TeRuleValue("xref_range_word", "through")))
    Select Case v
        Case "en dash": SKW_RgJoin = ChrW(8211)
        Case "to": SKW_RgJoin = " to "
        Case Else: SKW_RgJoin = " through "
    End Select
End Function

Private Function Plural(ByVal label As String) As String
    Plural = label & IIf(LCase$(Right$(label, 1)) = "s" Or LCase$(Right$(label, 1)) = "x", "es", "s")
End Function

' ---------------------------------------------------------------------
' The window's functions
' ---------------------------------------------------------------------
Public Function SKW_RgOpen() As String
    SKW_RgOpen = SKW_RgDoc()
    If Len(SKW_RgOpen) > 0 Then Exit Function
    Set mDoc = ActiveDocument
    SKW_RgOpen = ReadCaps()
End Function

' Why nothing can be put in the open document, or "".
Public Function SKW_RgDoc() As String
    If Documents.Count = 0 Then SKW_RgDoc = "Open a document first.": Exit Function
    If ActiveDocument.ProtectionType <> wdNoProtection Then SKW_RgDoc = "This document is protected, so nothing can be put in. Take the protection off (Review, Restrict Editing) and try again."
End Function

Private Function ReadCaps() As String
    Dim codes As Boolean
    ReadCaps = SKW_Begin("Read the captions", False)
    If Len(ReadCaps) > 0 Then Exit Function
    On Error GoTo Fail
    codes = mDoc.ActiveWindow.View.ShowFieldCodes
    mDoc.ActiveWindow.View.ShowFieldCodes = False
    Set mCaps = Captions(mDoc)
    mDoc.ActiveWindow.View.ShowFieldCodes = codes
    SKW_Finish
    If mCaps.Count = 0 Then ReadCaps = "No table, figure or exhibit here has a caption that Word numbers. Run Update Field Codes first: it makes typed caption numbers live."
    Exit Function
Fail:
    ReadCaps = "The captions could not be read (" & Err.Description & ")."
    On Error Resume Next
    mDoc.ActiveWindow.View.ShowFieldCodes = codes
    SKW_Finish
End Function

Public Function SKW_RgStillOpen(ByVal d As Object) As Boolean
    Dim s As String
    On Error Resume Next
    s = d.FullName
    If Err.Number = 0 Then d.Activate
    SKW_RgStillOpen = (Err.Number = 0)
End Function

' The labels that have captions, joined with "|".
Public Function SKW_RgKinds() As String
    Dim k As Variant
    For Each k In mCaps.Keys
        SKW_RgKinds = SKW_RgKinds & IIf(Len(SKW_RgKinds) > 0, "|", "") & k
    Next
End Function

' A label's captions, one a line, by number.
Public Function SKW_RgChoices(ByVal label As String) As String
    Dim c As Object
    If Not mCaps.Exists(label) Then Exit Function
    For Each c In mCaps(label)
        SKW_RgChoices = SKW_RgChoices & IIf(Len(SKW_RgChoices) > 0, vbCr, "") & c("number") & "  " & c("title")
    Next
End Function

' The captions picked, in order. how: "one", "page" (one, with its page), "range" or "list"; picks: places in the choices, from 1, joined with "|".
Private Function Picked(ByVal label As String, ByVal how As String, ByVal picks As String, ByRef bad As String) As Collection
    Dim out As New Collection, i As Long, has As String
    Set Picked = out
    If Not mCaps.Exists(label) Then bad = "Pick what to refer to.": Exit Function
    has = "|" & picks & "|"
    For i = 1 To mCaps(label).Count
        If InStr(has, "|" & i & "|") > 0 Then out.Add mCaps(label)(i)
    Next
    If how = "one" Or how = "page" Then
        If out.Count <> 1 Then bad = "Pick the one to refer to."
        Exit Function
    End If
    If out.Count < 2 Then bad = IIf(how = "range", "Pick two different ones, the first and the last.", "Tick two or more.")
End Function

' Array(words, caption or Nothing) in order.
Private Function Wording(ByVal label As String, ByVal how As String, ByVal caps As Collection) As Collection
    Dim out As New Collection, i As Long, sep As String
    out.Add Array(Plural(label) & " ", Nothing)
    For i = 1 To caps.Count
        If i > 1 Then
            If how = "range" Then
                sep = SKW_RgJoin()
            ElseIf caps.Count = 2 Then
                sep = " and "
            Else
                sep = IIf(i = caps.Count, ", and ", ", ")
            End If
            out.Add Array(sep, Nothing)
        End If
        out.Add Array(caps(i)("number"), caps(i))
    Next
    Set Wording = out
End Function

' What it would write, or why it can't.
Public Function SKW_RgSays(ByVal label As String, ByVal how As String, ByVal picks As String) As String
    Dim caps As Collection, bad As String, w As Variant
    Set caps = Picked(label, how, picks, bad)
    If Len(bad) > 0 Then SKW_RgSays = bad: Exit Function
    If how = "one" Or how = "page" Then
        SKW_RgSays = label & " " & caps(1)("number")
        If how = "page" Then SKW_RgSays = SKW_RgSays & " on page " & caps(1)("whole").Information(wdActiveEndAdjustedPageNumber)
        Exit Function
    End If
    For Each w In Wording(label, how, caps)
        SKW_RgSays = SKW_RgSays & w(0)
    Next
End Function

Public Function SKW_RgCan(ByVal label As String, ByVal how As String, ByVal picks As String) As Boolean
    Dim bad As String, c As Collection
    Set c = Picked(label, how, picks, bad)
    SKW_RgCan = (Len(bad) = 0)
End Function

' Puts it at the cursor (after the selected words, which stay). One Undo.
Public Function SKW_RgPut(ByVal label As String, ByVal how As String, ByVal picks As String) As String
    Dim caps As Collection, bad As String, says As String, w As Variant, parts As New Collection, words As String
    words = IIf(how = "page", "one", how)                ' the page may have changed since; the caption must not
    If Not SKW_RgStillOpen(mDoc) Then SKW_RgPut = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    says = SKW_RgSays(label, words, picks)
    bad = ReadCaps()                                     ' the captions may have moved since they were listed
    If Len(bad) > 0 Then SKW_RgPut = bad: Exit Function
    Set caps = Picked(label, how, picks, bad)
    If Len(bad) > 0 Then SKW_RgPut = bad: Exit Function
    If SKW_RgSays(label, words, picks) <> says Then SKW_RgPut = "The captions changed since they were listed. Pick again.": Exit Function
    If words = "one" Then
        parts.Add Array("", RefCode("<w>"), caps(1))
        If how = "page" Then parts.Add Array(" on page ", ""): parts.Add Array("", "PAGEREF <w> \h", caps(1))
    Else
        For Each w In Wording(label, how, caps)
            If w(1) Is Nothing Then parts.Add Array(w(0), "") Else parts.Add Array("", RefCode("<n>"), w(1))
        Next
    End If
    bad = SKW_RgPutParts(mDoc, "Insert cross-reference", parts)
    If Len(bad) > 0 Then
        SKW_RgPut = "Word could not put it in here (" & bad & "). Nothing was changed."
    Else
        SKW_RgPut = "Put in at the cursor: " & says & IIf(how = "page", " with its page. Both follow the caption.", IIf(how = "one", ". It follows its caption.", ". The numbers follow their captions.")) & " One Ctrl+Z takes it out."
    End If
End Function

' Puts words and fields at the cursor, in one Undo; selected words stay, and it goes after them. parts: Array(words, ""),
' Array("", a field's code), or Array("", a code, a caption) where <n> stands for the bookmark on the caption's number and
' <w> for the one on its label and number. Returns "" or why it was put back.
Public Function SKW_RgPutParts(ByVal d As Object, ByVal title As String, ByVal parts As Collection) As String
    Dim r As Object, was As Boolean, codes As Boolean, bad As String, ready As New Collection, p As Variant, s As String
    Set r = d.ActiveWindow.Selection.Range
    r.Collapse wdCollapseEnd
    SKW_RgPutParts = SKW_Begin(title, True)
    If Len(SKW_RgPutParts) > 0 Then Exit Function
    was = d.Bookmarks.ShowHidden
    codes = d.ActiveWindow.View.ShowFieldCodes
    SKW_UndoMark d
    On Error GoTo Fail
    d.ActiveWindow.View.ShowFieldCodes = False
    d.Bookmarks.ShowHidden = True
    For Each p In parts
        s = p(1)
        If InStr(s, "<n>") > 0 Then s = Replace(s, "<n>", NumberMark(d, p(2)))
        If InStr(s, "<w>") > 0 Then s = Replace(s, "<w>", NewMark(d, p(2)("whole")))
        ready.Add Array(p(0), s)
    Next
    bad = WriteParts(d, r, ready)
    If Len(bad) > 0 Then Err.Raise vbObjectError + 513, , bad
    d.Bookmarks.ShowHidden = was
    d.ActiveWindow.View.ShowFieldCodes = codes
    SKW_Finish
    Exit Function
Fail:
    bad = Err.Description
    Resume PutBack
PutBack:
    On Error Resume Next
    d.Bookmarks.ShowHidden = was
    d.ActiveWindow.View.ShowFieldCodes = codes
    SKW_Finish
    SKW_PutBack d
    SKW_RgPutParts = bad
End Function

' Puts in a live cross-reference at the cursor: one table, figure or exhibit, with or without its page, a first through a last, such as Tables 2-1 through 2-6, or a list, such as Figures 3-1, 3-2, and 3-5. Every number follows its caption. The joining word is set on Rules. One Ctrl+Z takes it out.
Public Sub AddCrossReference()
    Dim msg As String
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    msg = SKW_RgOpen()
    If Len(msg) > 0 Then SKW_Say msg: Exit Sub
    frmSKWRefRange.Show vbModeless
End Sub

' ---------------------------------------------------------------------
' The ranges Copy Review found
' ---------------------------------------------------------------------
' Text of the same length, compared loosely: no case, one kind of dash and space.
Private Function Loose(ByVal s As String) As String
    s = Replace(Replace(Replace(s, ChrW(8211), "-"), ChrW(8208), "-"), ChrW(8209), "-")
    Loose = LCase$(Replace(Replace(Replace(s, ChrW(160), " "), vbTab, " "), Chr$(30), "-"))
End Function

' Where the paragraph pr shows the words typed, as one range that takes in any field in them, or Nothing. Words Word
' already marks as deleted are passed over, so a range that was made live is not found again.
Public Function SKW_RgFind(ByVal pr As Object, ByVal typed As String) As Object
    Dim t As String, f As Object, x As Object, r As Object, i As Long, k As Long, a As Long, b As Long, n As Long
    Dim s() As Long, e() As Long, off() As Long, inField() As Boolean, cut As Collection, at As Long, first As Long, last1 As Long, endAt As Long
    If Len(typed) = 0 Then Exit Function
    ReDim s(0 To 0): ReDim e(0 To 0): ReDim off(0 To 0): ReDim inField(0 To 0)
    Set cut = New Collection
    For Each x In pr.Revisions
        If x.Type = wdRevisionDelete Then cut.Add x.Range
    Next
    ' ---- the stretches a reader sees, each with where it starts in t
    at = pr.Start
    For Each f In pr.Fields
        If f.Code.Start - 1 >= at Then
            Add1 pr, at, f.Code.Start - 1, False, cut, s, e, off, inField, n, t
            Add1 pr, f.Result.Start, f.Result.End, True, cut, s, e, off, inField, n, t
            at = f.Result.End + 1
        End If
    Next
    Add1 pr, at, pr.End, False, cut, s, e, off, inField, n, t
    i = InStr(Loose(t), Loose(typed))
    If i = 0 Then Exit Function
    a = i - 1: b = a + Len(typed)
    first = -1
    For k = 1 To n
        endAt = off(k) + (e(k) - s(k))
        If first < 0 And a < endAt Then
            first = s(k) + (a - off(k))
            If inField(k) Then
                If a > off(k) Then Exit Function         ' it starts inside what a field shows
                first = FieldAt(pr, s(k)).Code.Start - 1
            End If
        End If
        If b <= endAt Then
            last1 = s(k) + (b - off(k))
            If inField(k) Then
                If b < endAt Then Exit Function
                last1 = e(k) + 1
            End If
            Exit For
        End If
    Next
    If first < 0 Or last1 <= first Then Exit Function
    Set r = pr.Duplicate
    r.SetRange first, last1
    Set SKW_RgFind = r
End Function

' The paragraph that shows the words what, looked for from the app's own paragraph number outward (15 either way), when Word's
' Find does not reach over the fields in them. Nothing when none does.
Public Function SKW_RgParaNear(ByVal d As Object, ByVal what As String, ByVal para As Long) As Object
    Dim n As Long, k As Long, i As Long, sign As Variant
    n = d.Paragraphs.Count
    For k = 0 To 15
        For Each sign In Array(1, -1)
            i = para + k * sign
            If i >= 1 And i <= n And (k > 0 Or sign = 1) Then
                If Not SKW_RgFind(d.Paragraphs(i).Range, what) Is Nothing Then Set SKW_RgParaNear = d.Paragraphs(i).Range: Exit Function
            End If
        Next
    Next
End Function

Private Function FieldAt(ByVal pr As Object, ByVal at As Long) As Object
    Dim f As Object
    For Each f In pr.Fields
        If f.Result.Start = at Then Set FieldAt = f: Exit Function
    Next
End Function

' Adds a to b of the paragraph to the stretches, without what is marked as deleted.
Private Sub Add1(ByVal pr As Object, ByVal a As Long, ByVal b As Long, ByVal isField As Boolean, ByVal cut As Collection, ByRef s() As Long, ByRef e() As Long, _
                 ByRef off() As Long, ByRef inField() As Boolean, ByRef n As Long, ByRef t As String)
    Dim c As Object, x As Object, stopAt As Long, nextAt As Long, w As String
    Do While a < b
        stopAt = b: nextAt = b
        For Each c In cut
            If c.Start <= a And c.End > a Then stopAt = a: nextAt = IIf(c.End < b, c.End, b): Exit For
            If c.Start > a And c.Start < stopAt Then stopAt = c.Start: nextAt = stopAt
        Next
        If stopAt > a Then
            Set x = pr.Duplicate
            x.SetRange a, stopAt
            w = x.Text
            n = n + 1
            ReDim Preserve s(0 To n): ReDim Preserve e(0 To n): ReDim Preserve off(0 To n): ReDim Preserve inField(0 To n)
            s(n) = a: e(n) = stopAt: off(n) = Len(t): inField(n) = isField
            If Len(w) <> stopAt - a Then w = String$(stopAt - a, Chr$(1))      ' something in it takes places it does not show
            t = t & w
        End If
        a = nextAt
    Loop
End Sub

' One range or list made live at r. Every target is looked up before anything changes. Returns "" or why it was skipped.
Public Function SKW_RgOne(ByVal d As Object, ByVal r As Object, ByVal fx As Object) As String
    Dim p As Object, t As Object, all As Object, c As Object, parts As New Collection, found As New Collection, why As String, i As Long, codes As Boolean
    codes = d.ActiveWindow.View.ShowFieldCodes
    d.ActiveWindow.View.ShowFieldCodes = False
    On Error GoTo Fail
    Set all = Captions(d)
    For Each p In fx("parts")
        If p.Exists("target") Then
            Set t = p("target")
            If SKW_XrGet(t, "kind") = "heading" Then
                Set c = HeadingOf(d, t, why)
            Else
                Set c = CaptionFor(d, all, t)
                If c Is Nothing Then why = "the target is not in this document (" & SKW_XrGet(t, "text") & ")"
            End If
            If Len(why) > 0 Then SKW_RgOne = why: GoTo Done
            found.Add c
        End If
    Next
    For Each p In fx("parts")
        If Not p.Exists("target") Then
            parts.Add Array(SKW_XrGet(p, "text"), "")
        Else
            i = i + 1
            Set c = found(i)
            If c.Exists("counted") Then
                parts.Add Array("", "REF " & NewMark(d, c("whole")) & " \w \h")
            ElseIf c.Exists("key") Then
                parts.Add Array("", RefCode(NumberMark(d, c)))
            Else
                parts.Add Array("", RefCode(NewMark(d, c("r"))))
            End If
        End If
    Next
    SKW_RgOne = WriteParts(d, r, parts)
Done:
    d.ActiveWindow.View.ShowFieldCodes = codes
    Exit Function
Fail:
    SKW_RgOne = "Word could not make the range (" & Err.Description & ")"
    On Error Resume Next
    d.ActiveWindow.View.ShowFieldCodes = codes
End Function

' The caption a target names: the one its bookmark is on, else the one with its label and number.
Private Function CaptionFor(ByVal d As Object, ByVal all As Object, ByVal t As Object) As Object
    Dim label As String, bm As String, c As Object, r As Object
    label = SKW_XrGet(t, "label"): bm = SKW_XrGet(t, "bookmark")
    If Not all.Exists(label) Then Exit Function
    If Len(bm) > 0 Then
        If d.Bookmarks.Exists(bm) Then
            Set r = d.Bookmarks(bm).Range
            For Each c In all(label)
                If r.StoryType = c("whole").StoryType And r.Start < c("whole").End And r.End > c("whole").Start Then Set CaptionFor = c: Exit Function
            Next
        End If
    End If
    For Each c In all(label)
        If StrComp(Plain(c("number")), Plain(SKW_XrGet(t, "number")), vbTextCompare) = 0 Then Set CaptionFor = c: Exit Function
    Next
End Function

' The heading a target names, by its words.
Private Function HeadingPara(ByVal d As Object, ByVal t As Object) As Object
    Dim h As Object, p As Object, want As String
    want = SKW_XrGet(t, "text")
    If Len(want) = 0 Then Exit Function
    For Each h In SKW_TextRanges(d.Content, SKW_FuFindText(Left$(want, 200)), False, True, False, 200)
        Set p = h.Paragraphs(1)
        If p.OutlineLevel <> wdOutlineLevelBodyText Then
            If Loose(SKW_TeOneLine(p.Range.Text)) = Loose(SKW_TeOneLine(want)) Then Set HeadingPara = p: Exit Function
        End If
    Next
End Function

' A section for a range: its number as Word counts it, or as it is typed at the start of the heading.
Private Function HeadingOf(ByVal d As Object, ByVal t As Object, ByRef why As String) As Object
    Dim p As Object, c As Object, r As Object, s As String, m As Object
    Set p = HeadingPara(d, t)
    If p Is Nothing Then why = "the target is not in this document (" & SKW_XrGet(t, "text") & ")": Exit Function
    Set c = CreateObject("Scripting.Dictionary")
    s = Trim$(p.Range.ListFormat.ListString)
    Set r = p.Range.Duplicate
    If Len(s) > 0 Then
        If Not s Like "[0-9]*" Then why = "its heading's number has a word in it (" & s & "), so the number cannot be linked alone": Exit Function
        r.SetRange p.Range.Start, p.Range.End - 1
        c("counted") = True
        Set c("whole") = r
    Else
        For Each m In NumRx("^(?:[A-Za-z]+\s+)?", "(?=[.:]|\s)").Execute(p.Range.Text)
            If p.Range.Fields.Count = 0 Then
                r.SetRange p.Range.Start + m.Length - Len(m.SubMatches(0)), p.Range.Start + m.Length
                If r.Text = m.SubMatches(0) And Plain(r.Text) = Plain(SKW_XrGet(t, "number")) Then Set c("r") = r
            End If
            Exit For
        Next
        If Not c.Exists("r") Then why = "the heading has no number (" & SKW_XrGet(t, "text") & ")": Exit Function
    End If
    Set HeadingOf = c
End Function

' True when what stands before a heading's words in Word's own list is a number: "3.1", "A.", "Appendix A".
Public Function SKW_RgCounted(ByVal before As String) As Boolean
    SKW_RgCounted = SKW_TeRx("^(?:[a-z]+\s+)?(?:\d+(?:[.\-][a-z0-9]+)*|[a-z]|[ivx]+)[.):]?$", True).Test(Trim$(before))
End Function

' Links typed, such as "Appendix A", to a heading that has those words typed at its start. Returns "" or why not.
Public Function SKW_RgLinkTyped(ByVal d As Object, ByVal r As Object, ByVal t As Object) As String
    Dim p As Object, x As Object, typed As String, parts As New Collection
    typed = SKW_TeOneLine(r.Text)
    SKW_RgLinkTyped = "the heading has no number in Word"
    Set p = HeadingPara(d, t)
    If p Is Nothing Or Len(typed) = 0 Then Exit Function
    If p.Range.Fields.Count > 0 Then Exit Function
    Set x = p.Range.Duplicate
    x.SetRange p.Range.Start, p.Range.Start + Len(typed)
    If Loose(x.Text) <> Loose(typed) Then Exit Function
    If Mid$(p.Range.Text, Len(typed) + 1, 1) Like "[A-Za-z0-9]" Then Exit Function
    parts.Add Array("", RefCode(NewMark(d, x)))
    SKW_RgLinkTyped = WriteParts(d, r, parts)
End Function
