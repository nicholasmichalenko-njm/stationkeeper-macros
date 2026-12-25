Attribute VB_Name = "SKW_RefRange"
' =====================================================================
' Stationkeeper Tools: Insert, in the Cross-references window (1.67.0, open item 270, RF-2; claude/stationkeeper-cross-references-direction.md,
' "References that hold, ranges, and fields by what they do", point 5, and "Cross-references and field codes are two things").
'   AddCrossReference opens the Cross-references window (1.68.0, open item 272, XP-3): the list of them, which SKW_RefList reads
'                     and repairs, and Insert, which is here: one table, figure, exhibit or section, with or without its title or
'                     page, the first and the last ("Tables 2-1 through 2-6"), or several ("Tables 2-1, 2-3, and 2-4"). It goes in
'                     at the cursor and every number is live. (InsertCrossReference is a command of Word's own, so not that name.)
' One: a REF field to a hidden bookmark on the label and number, and a PAGEREF to the same one for its page.
' Several: the label is typed once and each number is Word's own REF field to a hidden bookmark on the caption's number alone, named
' as Cross-reference: Number Only names it (_Ref...n), so both tools share one bookmark.
' It also makes the ranges Copy Review found live (SKW_RgOne, called by SKW_XrOne in SKW_Fields; Stationkeeper 4.345.0), and
' links a heading whose number is typed in it, such as "Appendix A: Resumes" (SKW_RgLinkTyped).
' The joining word starts at the Rules row "xref_range_word": through, to, En dash, or one of his own; the window can change it once.
' =====================================================================
Option Explicit

Private Const NUM As String = "((?:[IVX]+|[A-Z]|\d+)(?:[.\-" & "~" & "][A-Za-z0-9]+)*)"
Private mDoc As Object
Private mAll As Collection           ' every caption and heading (SKW_RfPlaces)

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

' The joining word set on Rules, with its spaces.
Public Function SKW_RgJoin() As String
    SKW_RgJoin = SKW_RgJoined(SKW_RgRule())
End Function

Public Function SKW_RgRule() As String
    SKW_RgRule = Trim$(SKW_TeRuleValue("xref_range_word", "through"))
    If Len(SKW_RgRule) = 0 Then SKW_RgRule = "through"
End Function

' A word stands between spaces, a mark sits against the numbers (as the app's xrefrange.joined).
Public Function SKW_RgJoined(ByVal v As String) As String
    v = Trim$(v)
    If LCase$(v) = "en dash" Then v = ChrW(8211)
    If LCase$(v) = "through" Or LCase$(v) = "to" Then v = LCase$(v)
    If v Like "[A-Za-z]*" Then SKW_RgJoined = " " & v & " " Else SKW_RgJoined = v
End Function

' Whether a joining word of his own can be used: a word or two, or a mark. And, or and a comma make a list, not a range.
Public Function SKW_RgJoinOk(ByVal v As String) As Boolean
    v = LCase$(Trim$(v))
    If v = "and" Or v = "or" Then Exit Function
    SKW_RgJoinOk = SKW_TeRx("^(?:[a-z][a-z ]{0,19}|[\-" & ChrW(8211) & ChrW(8212) & ChrW(8594) & "/~:+>]{1,3})$").Test(v)
End Function

Private Function Plural(ByVal label As String) As String
    Plural = label & IIf(LCase$(Right$(label, 1)) = "s" Or LCase$(Right$(label, 1)) = "x", "es", "s")
End Function

' ---------------------------------------------------------------------
' The window's functions. A pick is a place's number in the list of every caption and heading, from 1.
' ---------------------------------------------------------------------
Public Function SKW_RgOpen() As String
    SKW_RgOpen = SKW_RgDoc()
    If Len(SKW_RgOpen) > 0 Then Exit Function
    Set mDoc = ActiveDocument
    SKW_RgOpen = ReadAll()
End Function

' Why nothing can be put in the open document, or "".
Public Function SKW_RgDoc() As String
    If Documents.Count = 0 Then SKW_RgDoc = "Open a document first.": Exit Function
    If ActiveDocument.ProtectionType <> wdNoProtection Then SKW_RgDoc = "This document is protected, so nothing can be put in. Take the protection off (Review, Restrict Editing) and try again."
End Function

Private Function ReadAll() As String
    Dim codes As Boolean, c As Object
    ReadAll = SKW_Begin("Read the captions and headings", False)
    If Len(ReadAll) > 0 Then Exit Function
    codes = mDoc.ActiveWindow.View.ShowFieldCodes
    On Error GoTo Fail
    mDoc.ActiveWindow.View.ShowFieldCodes = False
    Set mAll = SKW_RfPlaces(mDoc)
    For Each c In mAll                             ' Undo empties every range kept here, so the words are kept too
        If c.Exists("whole") Then c("read") = c("whole").Text
    Next
    mDoc.ActiveWindow.View.ShowFieldCodes = codes
    SKW_Finish
    Exit Function
Fail:
    ReadAll = "The captions could not be read (" & Err.Description & ")."
    On Error Resume Next
    mDoc.ActiveWindow.View.ShowFieldCodes = codes
    SKW_Finish
End Function

' The document the window was opened for, and its captions and headings.
Public Function SKW_RgDocNow() As Object
    Set SKW_RgDocNow = mDoc
End Function

Public Function SKW_RgPlaces() As Collection
    Set SKW_RgPlaces = mAll
End Function

Public Function SKW_RgStillOpen(ByVal d As Object) As Boolean
    Dim s As String
    On Error Resume Next
    s = d.FullName
    If Err.Number = 0 Then d.Activate
    SKW_RgStillOpen = (Err.Number = 0)
End Function

' Table, Figure (exhibits and every other label with them) or Section.
Private Function Group(ByVal c As Object) As String
    Select Case LCase$(c("kind"))
        Case "heading": Group = "Section"
        Case "table": Group = "Table"
        Case Else: Group = "Figure"
    End Select
End Function

' The places of a kind whose words hold find, one a line: its number in the list, a bar, its words. Subsections are set in.
Public Function SKW_RgRows(ByVal kind As String, ByVal find As String) As String
    Dim i As Long, s As String, c As Object
    For i = 1 To mAll.Count
        Set c = mAll(i)
        If Group(c) = kind Then
            s = SKW_RfCalled(c)
            If InStr(1, Loose(s), Loose(Trim$(find))) > 0 Then
                If kind = "Section" Then s = Space$(3 * (c("level") - 1)) & s
                SKW_RgRows = SKW_RgRows & IIf(Len(SKW_RgRows) > 0, vbCr, "") & i & "|" & s
            End If
        End If
    Next
End Function

' What to say when a kind has none to show.
Public Function SKW_RgNone(ByVal kind As String, ByVal find As String) As String
    If Len(SKW_RgRows(kind, "")) > 0 And Len(find) > 0 Then
        SKW_RgNone = "None by that name."
    ElseIf kind = "Section" Then
        SKW_RgNone = "No heading here uses Word's heading styles."
    Else
        SKW_RgNone = "No " & IIf(kind = "Table", "table", "figure or exhibit") & " here has a caption that Word numbers. Run Update Field Codes first: it makes typed caption numbers live."
    End If
End Function

' The places picked, in order. picks: their numbers in the list, joined with "|".
Private Function Picked(ByVal picks As String) As Collection
    Dim out As New Collection, i As Long, has As String
    has = "|" & picks & "|"
    For i = 1 To mAll.Count
        If InStr(has, "|" & i & "|") > 0 Then out.Add mAll(i)
    Next
    Set Picked = out
End Function

Private Function NumberOf(ByVal c As Object) As String
    NumberOf = c("number")
    If c.Exists("r") Then If Len(c("r").Text) > 0 Then NumberOf = c("r").Text   ' empty after an Undo: as it was read
    Do While Right$(NumberOf, 1) = "."
        NumberOf = Left$(NumberOf, Len(NumberOf) - 1)
    Loop
End Function

' A caption's label and number, such as Table 2-1.
Private Function LabelOf(ByVal c As Object) As String
    LabelOf = c("whole").Text
    If Len(LabelOf) = 0 Then LabelOf = c("read")
End Function

' A place's number alone, as Array(words shown, code, place). A heading Word counts has no number to bookmark, so Word reads it with \w.
Public Function SKW_RgNumber(ByVal c As Object) As Variant
    If c.Exists("whole") Then SKW_RgNumber = Array(NumberOf(c), RefCode("<n>"), c) Else SKW_RgNumber = Array(NumberOf(c), "REF <h> \w \h", c)
End Function

' One reference in pieces, each Array(words shown, code or "", place). reads: label (Table 2-1), number, title (with its title) or
' words (its title alone). bad: why it can't be written.
Public Function SKW_RgOneRef(ByVal c As Object, ByVal reads As String, ByVal page As Boolean, ByRef bad As String) As Collection
    Dim out As New Collection, head As Boolean
    Set SKW_RgOneRef = out
    head = (c("kind") = "Heading")
    If reads <> "words" And Len(c("number")) = 0 Then bad = "This heading has no number. Pick Its title alone.": Exit Function
    If reads = "title" Or reads = "words" Then
        If Len(c("words")) = 0 Then bad = "It has no title. Pick another way for it to read.": Exit Function
        If c.Exists("whole") And c("from") < 0 Then bad = "Its title holds something Word can't repeat. Pick another way for it to read.": Exit Function
    End If
    If reads = "number" Then
        out.Add SKW_RgNumber(c)
    ElseIf reads <> "words" Then
        If head And NumberOf(c) Like "[0-9]*" Then out.Add Array("Section ", "", Nothing)
        If c.Exists("whole") Then out.Add Array(LabelOf(c), RefCode("<w>"), c) Else out.Add SKW_RgNumber(c)
    End If
    If reads = "title" Then out.Add Array(", ", "", Nothing)
    If reads = "title" Or reads = "words" Then out.Add Array(c("words"), RefCode(IIf(c.Exists("whole"), "<t>", "<h>")), c)
    If page Then
        out.Add Array(" on page ", "", Nothing)
        out.Add Array("", SKW_RgPageCode(c), c)
    End If
End Function

Public Function SKW_RgPageCode(ByVal c As Object) As String
    SKW_RgPageCode = "PAGEREF " & IIf(c.Exists("whole"), "<w>", "<h>") & " \h"
End Function

' What is picked, in pieces. many: range (the first through the last) or list; join: the word between the two ends, with its spaces.
Private Function Pieces(ByVal picks As String, ByVal reads As String, ByVal page As Boolean, ByVal many As String, ByVal join As String, ByRef bad As String) As Collection
    Dim out As New Collection, caps As Collection, i As Long, sep As String, c As Object
    Set Pieces = out
    Set caps = Picked(picks)
    If caps.Count = 0 Then bad = "Tick one, or more than one for a range or a list.": Exit Function
    If caps.Count = 1 Then Set Pieces = SKW_RgOneRef(caps(1), reads, page, bad): Exit Function
    For Each c In caps
        If LCase$(c("kind")) <> LCase$(caps(1)("kind")) Then bad = "Tick ones of the same kind.": Exit Function
        If Not NumberOf(c) Like "[0-9]*" And c("kind") = "Heading" Then bad = IIf(Len(c("number")) = 0, "A heading with no number can't be in a range or a list.", "A range or a list takes headings numbered with figures, such as 2.1."): Exit Function
    Next
    If many = "range" And Len(Trim$(join)) = 0 Then bad = "Type a word such as up to, or one mark such as -.": Exit Function
    out.Add Array(IIf(caps(1)("kind") = "Heading", "Sections", Plural(caps(1)("kind"))) & " ", "", Nothing)
    For i = 1 To caps.Count
        If i = 1 Or i = caps.Count Or many <> "range" Then
            If i > 1 Then
                If many = "range" Then
                    sep = join
                ElseIf caps.Count = 2 Then
                    sep = " and "
                Else
                    sep = IIf(i = caps.Count, ", and ", ", ")
                End If
                out.Add Array(sep, "", Nothing)
            End If
            out.Add SKW_RgNumber(caps(i))
        End If
    Next
End Function

' What it would write, or why it can't.
Public Function SKW_RgSays(ByVal picks As String, ByVal reads As String, ByVal page As Boolean, ByVal many As String, ByVal join As String) As String
    Dim bad As String, w As Variant, all As Collection
    Set all = Pieces(picks, reads, page, many, join, bad)
    If Len(bad) > 0 Then SKW_RgSays = bad: Exit Function
    For Each w In all
        If Left$(w(1), 7) = "PAGEREF" Then SKW_RgSays = SKW_RgSays & SKW_RgPageOf(w(2)) Else SKW_RgSays = SKW_RgSays & w(0)
    Next
End Function

Public Function SKW_RgCan(ByVal picks As String, ByVal reads As String, ByVal page As Boolean, ByVal many As String, ByVal join As String) As Boolean
    Dim bad As String, c As Collection
    Set c = Pieces(picks, reads, page, many, join, bad)
    SKW_RgCan = (Len(bad) = 0)
End Function

Public Function SKW_RgPageOf(ByVal c As Object) As String
    SKW_RgPageOf = SKW_Page(SKW_RfPart(mDoc, c, "all"))
End Function

' A caution about a dash that joins numbers with a dash of their own, or "".
Public Function SKW_RgWarn(ByVal picks As String, ByVal many As String, ByVal join As String) As String
    Dim caps As Collection, a As String, b As String
    Set caps = Picked(picks)
    If caps.Count < 2 Or many <> "range" Then Exit Function
    If Trim$(join) <> "-" And Trim$(join) <> ChrW(8211) And Trim$(join) <> ChrW(8212) Then Exit Function
    a = NumberOf(caps(1)): b = NumberOf(caps(caps.Count))
    If InStr(Loose(a), "-") > 0 Or InStr(Loose(b), "-") > 0 Then SKW_RgWarn = "A dash next to " & a & " and " & b & " is hard to read. A word is clearer."
End Function

' Puts it at the cursor (after the selected words, which stay). One Undo.
Public Function SKW_RgPut(ByVal picks As String, ByVal reads As String, ByVal page As Boolean, ByVal many As String, ByVal join As String) As String
    Dim bad As String, says As String, w As Variant, parts As New Collection, all As Collection, n As Long
    If Not SKW_RgStillOpen(mDoc) Then SKW_RgPut = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    says = SKW_RgSays(picks, reads, False, many, join)   ' the page may have changed since; the caption must not
    bad = ReadAll()                                      ' the captions may have moved since they were listed
    If Len(bad) > 0 Then SKW_RgPut = bad: Exit Function
    If SKW_RgSays(picks, reads, False, many, join) <> says Then SKW_RgPut = "The captions changed since they were listed. Pick again.": Exit Function
    Set all = Pieces(picks, reads, page, many, join, bad)
    If Len(bad) > 0 Then SKW_RgPut = bad: Exit Function
    For Each w In all
        If w(2) Is Nothing Then parts.Add Array(w(0), "") Else parts.Add Array("", w(1), w(2)): n = n + 1
    Next
    bad = SKW_RgPutParts(mDoc, "Insert cross-reference", parts)
    If Len(bad) > 0 Then
        SKW_RgPut = "Word could not put it in here (" & bad & "). Nothing was changed."
    Else
        SKW_RgPut = "Put in at the cursor: " & says & IIf(page And Picked(picks).Count = 1, " with its page", "") & ". " & IIf(n = 1, "It follows what it points to.", "Every part follows what it points to.") & " One Ctrl+Z takes it out."
    End If
End Function

' Puts words and fields at the cursor, in one Undo; selected words stay, and it goes after them. parts: Array(words, ""),
' Array("", a field's code), or Array("", a code, a place) where <n> stands for the bookmark on the place's number, <w> for the
' one on its label and number, <t> on its words and <h> on all of it. Returns "" or why it was put back.
Public Function SKW_RgPutParts(ByVal d As Object, ByVal title As String, ByVal parts As Collection) As String
    Dim r As Object, was As Boolean, codes As Boolean, bad As String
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
    bad = SKW_RgWrite(d, r, parts)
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

' The same parts in place of r. The caller has the Undo step open, hidden bookmarks showing and field codes off.
Public Function SKW_RgWrite(ByVal d As Object, ByVal r As Object, ByVal parts As Collection) As String
    Dim ready As New Collection, p As Variant, s As String
    For Each p In parts
        s = p(1)
        If InStr(s, "<n>") > 0 Then s = Replace(s, "<n>", NumberMark(d, p(2)))
        If InStr(s, "<w>") > 0 Then s = Replace(s, "<w>", NewMark(d, p(2)("whole")))
        If InStr(s, "<t>") > 0 Then s = Replace(s, "<t>", NewMark(d, SKW_RfPart(d, p(2), "words")))
        If InStr(s, "<h>") > 0 Then s = Replace(s, "<h>", NewMark(d, SKW_RfPart(d, p(2), "all")))
        ready.Add Array(p(0), s)
    Next
    SKW_RgWrite = WriteParts(d, r, ready)
End Function

' The bookmark on one part of a place, made when there is none yet.
Public Function SKW_RgMark(ByVal d As Object, ByVal c As Object, ByVal part As String) As String
    If part = "number" Then SKW_RgMark = NumberMark(d, c) Else SKW_RgMark = NewMark(d, SKW_RfPart(d, c, part))
End Function

' Opens one window for every cross-reference in the document: what each reads, where it points, and which to look at. Point one elsewhere, make a typed one live, fix the sure ones, or insert a new one: a table, figure, exhibit or section, a range such as Tables 2-1 through 2-6, or a list. Looking changes nothing.
Public Sub AddCrossReference()
    SKW_CrossRefs "list"
End Sub

' view: "list", "look" (those to look at, from Update Field Codes' Choose Now) or "insert" (from the right-click).
Public Sub SKW_CrossRefs(ByVal view As String)
    Dim msg As String
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    msg = SKW_RgDoc()
    If Len(msg) > 0 Then SKW_Say msg: Exit Sub
    frmSKWRefRange.Show vbModeless
    frmSKWRefRange.StartOn view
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
' already marks as deleted are passed over, so a range that was made live is not found again. startAt: where to start in what the
' paragraph shows; reads gets that text (1.68.0).
Public Function SKW_RgFind(ByVal pr As Object, ByVal typed As String, Optional ByVal startAt As Long = 1, Optional ByRef reads As String) As Object
    Dim t As String, f As Object, x As Object, r As Object, i As Long, k As Long, a As Long, b As Long, n As Long
    Dim s() As Long, e() As Long, off() As Long, inField() As Boolean, cut As Collection, at As Long, first As Long, last1 As Long, endAt As Long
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
    reads = t
    If Len(typed) = 0 Then Exit Function
    i = InStr(startAt, Loose(t), Loose(typed))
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
